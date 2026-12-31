/**
 * Crossfoot Institutional Commercial Real Estate (CRE) Debt, Construction Loan &
 * Debt-Fund Mezzanine Drawdown Engine
 * (v16.3.0 — Enterprise Super-Engine #41 · 1,760 Canonical Functions!)
 *
 * Deterministic, zero-LLM audit of Institutional Construction Loans, Transitional CRE Bridge Debt,
 * Debt-Fund Senior/Mezzanine Intercreditor Stacks & Monthly Construction Draw Schedules:
 *   1. Capital Stack, LTC, Stabilized LTV & Debt Yield (`CREDEBT_CAPITAL_STACK`):
 *      - Senior Construction Loan + Mezzanine Debt = Total Debt Bridge
 *      - Total Debt + Sponsor Equity = Total Project Cost (Sources = Uses Bridge)
 *      - Loan-to-Cost (LTC = Total Debt / Total Project Cost × 100 <= 75% PASS, WATCH 75..85%, non-overridable FAIL > 85%)
 *      - Stabilized Value Proof (Stabilized NOI / Exit Cap Rate = Stabilized Value)
 *      - Stabilized LTV Proof & Gate (Total Debt / Stabilized Value × 100 <= 65% PASS, WATCH 65..80%, non-overridable FAIL > 80%)
 *      - Debt Yield Proof & Gate (Stabilized NOI / Total Debt × 100 >= 8.5% PASS, WATCH 6.0..8.5%, non-overridable FAIL < 6.0%)
 *      - Stabilized DSCR Proof & Gate (Stabilized NOI / Annual Debt Service >= 1.25x PASS, WATCH 1.00..1.25x, non-overridable FAIL < 1.00x)
 *      - Sponsor Equity Co-Investment Gate (Sponsor Equity / Total Project Cost >= 15.0% PASS, WATCH 10..15%, FAIL < 10%)
 *   2. Construction In-Balance Test, Cost-to-Complete & Interest Reserve (`CREDEBT_IN_BALANCE`):
 *      - Cost-to-Complete Bridge (Total Project Cost − Costs Incurred to Date = Remaining Cost to Complete)
 *      - Loan In-Balance Test (Remaining Unfunded Debt + Remaining Sponsor Equity + Reserves − Cost to Complete >= 0 PASS, < 0 CRITICAL OUT-OF-BALANCE FAIL!)
 *      - Hard Cost Contingency Gate (Remaining Contingency / Remaining Hard Costs >= 5.0% PASS, WATCH 2.0..5.0%, non-overridable FAIL < 2.0%)
 *      - Interest Reserve Sufficiency Gate (Funded Interest Reserve / Projected Construction Interest >= 100% PASS, WATCH 85..100%, FAIL < 85%)
 *   3. Mezzanine Intercreditor & Blended Cost of Debt (`CREDEBT_MEZZ_INTERCREDITOR`):
 *      - Blended Interest Rate Proof ((Senior × Senior Rate + Mezz × Mezz Rate) / Total Debt)
 *      - Mezzanine DSCR Coverage Proof & Gate ((Stabilized NOI − Senior Debt Service) / Mezz Debt Service >= 1.10x PASS, WATCH 1.00..1.10x, FAIL < 1.00x)
 *   4. Construction Draw & Cost-Category Schedule (`CREDEBT_DRAW_SCHEDULE`):
 *      - Per-line Remaining Cost-to-Complete proof (Revised Budget − Drawn to Date = Remaining) & % Complete proof
 *      - Duplicate line detection, non-negativity guards, retainage % [0, 25%], footings & headline reconciliations
 *   5. Fail-Closed Formula Integrity Gate (`CREDEBT_EVAL_ERROR`) on active contributing sheets.
 */

import { CROSSFOOT_VERSION, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export type CreDebtCheckKind =
  | "CREDEBT_CAPITAL_STACK"
  | "CREDEBT_IN_BALANCE"
  | "CREDEBT_MEZZ_INTERCREDITOR"
  | "CREDEBT_DRAW_SCHEDULE"
  | "CREDEBT_EVAL_ERROR";

export type CreDebtCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface CreDebtCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind: "xlsx" | "pdf";
}

export interface CreDebtAuditCheck {
  id: string;
  kind: CreDebtCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "X";
  currency: string;
  status: CreDebtCheckStatus;
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: CreDebtCellRef[];
}

export interface CreDrawLineRow {
  lineItem: string;
  row: number;
  tableIdx: number;
  costCategory?: string;
  revisedBudget?: number;
  drawnToDate?: number;
  currentDraw?: number;
  remainingCost?: number;
  pctComplete?: number;
  retainagePct?: number;
  refs: {
    revisedBudget?: CreDebtCellRef;
    drawnToDate?: CreDebtCellRef;
    currentDraw?: CreDebtCellRef;
    remainingCost?: CreDebtCellRef;
  };
}

export interface CreDebtMetrics {
  currency: string;
  totalProjectCost?: number;
  seniorLoanCommitment?: number;
  mezzanineLoanCommitment?: number;
  totalDebtCommitment?: number;
  sponsorEquityCommitment?: number;
  ltcPct?: number;
  seniorLtcPct?: number;
  sponsorEquityPct?: number;
  stabilizedNoi?: number;
  exitCapRatePct?: number;
  stabilizedValue?: number;
  stabilizedLtvPct?: number;
  debtYieldPct?: number;
  annualDebtService?: number;
  seniorDebtService?: number;
  mezzDebtService?: number;
  stabilizedDscrX?: number;
  mezzDscrX?: number;
  seniorRatePct?: number;
  mezzRatePct?: number;
  blendedRatePct?: number;
  costsIncurredToDate?: number;
  costToComplete?: number;
  unfundedLoanAvailability?: number;
  remainingSponsorEquity?: number;
  inBalanceReserves?: number;
  balancingSurplusDeficit?: number;
  remainingHardCosts?: number;
  remainingContingency?: number;
  contingencyPct?: number;
  fundedInterestReserve?: number;
  projectedConstructionInterest?: number;
  interestReserveCoveragePct?: number;
  drawLineCount: number;
  scheduleTotalBudget?: number;
  scheduleTotalDrawn?: number;
  scheduleTotalCurrentDraw?: number;
  scheduleTotalRemaining?: number;
  creDebtScore: number;
  creDebtGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface CreDebtAuditOptions {
  currency?: string;
  materiality?: number;
  maxLtcPct?: number; // default 75.0% (non-overridable FAIL > 85%)
  maxLtvPct?: number; // default 65.0% (non-overridable FAIL > 80%)
  minDebtYieldPct?: number; // default 8.5% (non-overridable FAIL < 6.0%)
  minDscrX?: number; // default 1.25x (non-overridable FAIL < 1.00x)
  minContingencyPct?: number; // default 5.0% (non-overridable FAIL < 2.0%)
}

export interface CreDebtAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "combined";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CreDebtMetrics;
  checks: CreDebtAuditCheck[];
  drawLines: CreDrawLineRow[];
  warnings: string[];
}

export interface CreDebtAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  options?: CreDebtAuditOptions;
}

type FieldKey =
  | "totalProjectCost"
  | "seniorLoanCommitment"
  | "mezzanineLoanCommitment"
  | "totalDebtCommitment"
  | "sponsorEquityCommitment"
  | "ltcPct"
  | "seniorLtcPct"
  | "sponsorEquityPct"
  | "stabilizedNoi"
  | "exitCapRatePct"
  | "stabilizedValue"
  | "stabilizedLtvPct"
  | "debtYieldPct"
  | "annualDebtService"
  | "seniorDebtService"
  | "mezzDebtService"
  | "stabilizedDscrX"
  | "mezzDscrX"
  | "seniorRatePct"
  | "mezzRatePct"
  | "blendedRatePct"
  | "costsIncurredToDate"
  | "costToComplete"
  | "unfundedLoanAvailability"
  | "remainingSponsorEquity"
  | "inBalanceReserves"
  | "balancingSurplusDeficit"
  | "remainingHardCosts"
  | "remainingContingency"
  | "contingencyPct"
  | "fundedInterestReserve"
  | "projectedConstructionInterest"
  | "interestReserveCoveragePct";

interface ExtractedField {
  value: number;
  ref: CreDebtCellRef;
  score: number;
}

const PCT_FIELDS = new Set<FieldKey>([
  "ltcPct",
  "seniorLtcPct",
  "sponsorEquityPct",
  "exitCapRatePct",
  "stabilizedLtvPct",
  "debtYieldPct",
  "seniorRatePct",
  "mezzRatePct",
  "blendedRatePct",
  "contingencyPct",
  "interestReserveCoveragePct",
]);

const MULT_FIELDS = new Set<FieldKey>(["stabilizedDscrX", "mezzDscrX"]);

const DISTINCTIVE_CREDEBT_ANCHORS = new Set<FieldKey>([
  "seniorLoanCommitment",
  "mezzanineLoanCommitment",
  "ltcPct",
  "stabilizedLtvPct",
  "debtYieldPct",
  "costToComplete",
  "unfundedLoanAvailability",
  "fundedInterestReserve",
  "balancingSurplusDeficit",
  "remainingContingency",
]);

const CORE_CREDEBT_ANCHORS = new Set<FieldKey>([
  ...DISTINCTIVE_CREDEBT_ANCHORS,
  "totalProjectCost",
  "totalDebtCommitment",
  "sponsorEquityCommitment",
  "stabilizedNoi",
  "stabilizedValue",
  "exitCapRatePct",
  "stabilizedDscrX",
  "costsIncurredToDate",
  "projectedConstructionInterest",
]);

const EXPLICIT_CREDEBT_SHEET_RE =
  /(?:^|[_\s\-/])(?:cre[\s_-]*debt|construction[\s_-]*loan|draw[\s_-]*schedule|mezz(?:anine)?[\s_-]*(?:debt|loan)|in[\s_-]*balance|debt[\s_-]*fund|bridge[\s_-]*loan|loan[\s_-]*budget)(?:$|[_\s\-/])/i;

const NON_CREDEBT_EXCLUSION_RE =
  /(?:^|[\s_\-/(\[])(?:saas|arr|carbon|eu[\s_-]*ets|cbam|sbti|eetc|aircraft[\s_-]*abs|railcar|ppp[\s_-]*concession|availability[\s_-]*payment|sub[\s_-]*line|subscription[\s_-]*line|trade[\s_-]*finance|factoring|forfaiting|basel|cet1|solvency|asc[\s_-]*715|pbo|clo[\s_-]*waterfall|income[\s_-]*statement|p&l|lbo|buyout|corporate[\s_-]*debt|term[\s_-]*loan[\s_-]*b)(?:$|[\s_\-/)\]])/i;

const CURRENCY_SYM_MAP: Record<string, string> = {
  $: "USD", "US$": "USD", USD: "USD", "€": "EUR", EUR: "EUR", "£": "GBP", GBP: "GBP", "¥": "JPY", JPY: "JPY",
  CHF: "CHF", "C$": "CAD", CAD: "CAD", "A$": "AUD", AUD: "AUD", "NZ$": "NZD", NZD: "NZD", "S$": "SGD", SGD: "SGD",
  "HK$": "HKD", HKD: "HKD", "₹": "INR", INR: "INR", "₩": "KRW", KRW: "KRW", CNY: "CNY", SEK: "SEK", NOK: "NOK",
  DKK: "DKK", ZAR: "ZAR", "R$": "BRL", BRL: "BRL", "MX$": "MXN", MXN: "MXN", "NT$": "TWD", TWD: "TWD", PLN: "PLN",
  AED: "AED", SAR: "SAR",
};

const ROW_MONEY_EXACT_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*\)/i;
const ROW_MONEY_BILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|INR|CNY)?\s*(?:b|bn|billions?)\s*\)|\b(?:in\s+)?billions?\b|[$€£¥]\s*B\b/i;
const ROW_MONEY_MILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|INR|CNY)?\s*(?:m|mm|mn|millions?)\s*\)|\b(?:in\s+)?millions?\b|[$€£¥]\s*(?:M|MM|MN)\b/i;
const ROW_MONEY_THOUSAND_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|INR|CNY)?\s*(?:k|thousands?|\'000|000s?)\s*\)|\b(?:in\s+)?thousands?\b|[$€£¥]\s*K\b/i;
const NON_MONEY_QUANTITY_RE = /\b(?:millions?|billions?|thousands?)\s+of\s+(?:sq\.?\s*ft|sf|units?|keys?|beds?|rooms?|acres?|tonnes?)\b/i;

function detectMoneyScaleMultiplier(label: string, fallbackBanner: number): number {
  if (NON_MONEY_QUANTITY_RE.test(label)) return fallbackBanner;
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
    const isYrs = /\b(?:yrs?|years?|mos?|months?)\s*$/i.test(trimmed);
    const isDays = /\b(?:days?)\s*$/i.test(trimmed);
    const hasCurr = /[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|\b(?:USD|EUR|GBP|JPY|CAD|AUD|CHF|SGD|INR)\b/.test(trimmed);
    const stripped = trimmed.replace(/\s*(?:x|yrs?|years?|mos?|months?|days?|bps)\s*$/i, "").trim();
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

const FORMAT_CCY_PREFIX: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  SGD: "S$",
  HKD: "HK$",
  INR: "₹",
  KRW: "₩",
  BRL: "R$",
  MXN: "MX$",
  TWD: "NT$",
};

export function formatCreMoney(val: number | undefined, currency = "USD"): string {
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
  // 1. Capital Stack, LTC, Stabilized LTV & Debt Yield
  {
    key: "totalProjectCost",
    score: 14,
    re: /\b(?:total\s+(?:project|development|construction)\s+(?:cost|budget|uses)|total\s+uses\s+of\s+funds)\b/i,
    anti: /%|\b(?:remaining|incurred|to\s+complete|pct|percent|ltc|overrun|per\s+sf|per\s+unit)\b/i,
  },
  {
    key: "seniorLoanCommitment",
    score: 14,
    re: /\b(?:senior\s+(?:construction\s+|bridge\s+|mortgage\s+)?loan(?:\s+commitment)?|first\s+mortgage\s+loan|senior\s+debt\s+commitment)\b/i,
    anti: /%|\b(?:ltc|ltv|rate|coupon|spread|service|interest|unfunded|remaining|drawn|pct|percent)\b/i,
  },
  {
    key: "mezzanineLoanCommitment",
    score: 14,
    re: /\b(?:mezzanine\s+(?:loan|debt)(?:\s+commitment)?|mezz\s+(?:loan|debt)(?:\s+commitment)?|b[\s-]*note\s+commitment|subordinate\s+cre\s+debt)\b/i,
    anti: /%|\b(?:ltc|ltv|yield|loan[\s-]*to[\s-]*value|loan[\s-]*to[\s-]*cost|rate|coupon|spread|service|interest|dscr|pct|percent)\b/i,
  },
  {
    key: "totalDebtCommitment",
    score: 14,
    re: /\b(?:total\s+(?:cre\s+|construction\s+|whole[\s-]*loan\s+)?debt(?:\s+commitment)?|whole\s+loan\s+commitment|aggregate\s+debt\s+commitment)\b/i,
    anti: /%|\b(?:ltc|ltv|yield|service|rate|unfunded|remaining|pct|percent)\b/i,
  },
  {
    key: "sponsorEquityCommitment",
    score: 13,
    re: /\b(?:sponsor\s+(?:cash\s+)?equity(?:\s+commitment)?|borrower\s+equity(?:\s+commitment)?|total\s+equity\s+commitment)\b/i,
    anti: /%|\b(?:remaining|unfunded|pct|percent|share|ratio|irr|moic)\b/i,
  },
  {
    key: "ltcPct",
    score: 14,
    re: /\b(?:whole[\s-]*loan\s+ltc|total\s+ltc|loan[\s-]*to[\s-]*cost(?:\s+ratio)?|\bltc\b)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:senior|mezz|mezzanine|max|maximum|covenant|limit|cap)\b/i,
  },
  {
    key: "seniorLtcPct",
    score: 13,
    re: /\b(?:senior\s+ltc|senior\s+loan[\s-]*to[\s-]*cost)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:max|maximum|covenant|limit|cap)\b/i,
  },
  {
    key: "sponsorEquityPct",
    score: 12,
    re: /\b(?:sponsor\s+equity\s+(?:%|pct|share|contribution\s*%)|equity\s+to\s+cost)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|limit)\b/i,
  },
  {
    key: "stabilizedNoi",
    score: 14,
    re: /\b(?:stabilized\s+(?:net\s+operating\s+income|noi)|underwritten\s+stabilized\s+noi|projected\s+stabilized\s+noi)\b/i,
    anti: /%|\b(?:margin|yield|cap|pct|percent|growth)\b/i,
  },
  {
    key: "exitCapRatePct",
    score: 13,
    re: /\b(?:exit\s+cap\s+rate|stabilized\s+cap\s+rate|going[\s-]*out\s+cap\s+rate|terminal\s+cap\s+rate)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
  },
  {
    key: "stabilizedValue",
    score: 14,
    re: /\b(?:stabilized\s+(?:appraised\s+|as[\s-]*stabilized\s+)?value|as[\s-]*stabilized\s+(?:property\s+)?value|stabilized\s+valuation)\b/i,
    anti: /%|\b(?:ltv|cap|per\s+sf|per\s+unit|pct|percent)\b/i,
  },
  {
    key: "stabilizedLtvPct",
    score: 14,
    re: /\b(?:stabilized\s+ltv|as[\s-]*stabilized\s+ltv|whole[\s-]*loan\s+ltv|loan[\s-]*to[\s-]*value(?:\s+ratio)?)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:max|maximum|covenant|limit|cap|senior|mezz|mezzanine)\b/i,
  },
  {
    key: "debtYieldPct",
    score: 14,
    re: /\b(?:stabilized\s+debt\s+yield|whole[\s-]*loan\s+debt\s+yield|debt\s+yield)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|limit|trigger|senior|mezz|mezzanine)\b/i,
  },
  {
    key: "annualDebtService",
    score: 13,
    re: /\b(?:(?:total|stabilized|whole[\s-]*loan)\s+(?:annual\s+)?debt\s+service|annual\s+debt\s+service)\b/i,
    anti: /%|\b(?:dscr|coverage|ratio|senior|mezz|mezzanine)\b/i,
  },
  {
    key: "seniorDebtService",
    score: 13,
    re: /\b(?:senior\s+(?:annual\s+)?debt\s+service|senior\s+loan\s+debt\s+service)\b/i,
    anti: /%|\b(?:dscr|coverage|ratio)\b/i,
  },
  {
    key: "mezzDebtService",
    score: 13,
    re: /\b(?:mezz(?:anine)?\s+(?:annual\s+)?debt\s+service|mezz(?:anine)?\s+loan\s+debt\s+service)\b/i,
    anti: /%|\b(?:dscr|coverage|ratio)\b/i,
  },
  {
    key: "stabilizedDscrX",
    score: 14,
    re: /\b(?:stabilized\s+dscr|whole[\s-]*loan\s+dscr|total\s+dscr|debt\s+service\s+coverage(?:\s+ratio)?)(?:\s*\(x\)|\s*x)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:mezz|mezzanine|min|minimum|covenant|trigger)\b/i,
  },
  {
    key: "mezzDscrX",
    score: 14,
    re: /\b(?:mezz(?:anine)?\s+dscr|mezz(?:anine)?\s+debt\s+service\s+coverage)(?:\s*\(x\)|\s*x)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|trigger)\b/i,
  },
  {
    key: "seniorRatePct",
    score: 13,
    re: /\b(?:senior\s+(?:loan\s+|debt\s+)?(?:interest\s+)?rate|senior\s+all[\s-]*in\s+rate|senior\s+coupon)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
  },
  {
    key: "mezzRatePct",
    score: 13,
    re: /\b(?:mezz(?:anine)?\s+(?:loan\s+|debt\s+)?(?:interest\s+)?rate|mezz(?:anine)?\s+all[\s-]*in\s+rate|mezz(?:anine)?\s+coupon)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
  },
  {
    key: "blendedRatePct",
    score: 13,
    re: /\b(?:blended\s+(?:interest\s+|debt\s+|all[\s-]*in\s+)?rate|weighted\s+average\s+(?:debt\s+|interest\s+)?rate|wacd)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
  },

  // 2. Construction In-Balance, Cost-to-Complete & Interest Reserve
  {
    key: "costsIncurredToDate",
    score: 14,
    re: /\b(?:costs?\s+incurred\s+to\s+date|total\s+drawn\s+to\s+date|funded\s+project\s+costs?\s+to\s+date|cumulative\s+construction\s+draws?)\b/i,
    anti: /%|\b(?:pct|percent|remaining|complete)\b/i,
  },
  {
    key: "costToComplete",
    score: 14,
    re: /\b(?:remaining\s+cost\s+to\s+complete|cost\s+to\s+complete|remaining\s+construction\s+cost)\b/i,
    anti: /%|\b(?:pct|percent|ratio)\b/i,
  },
  {
    key: "unfundedLoanAvailability",
    score: 14,
    re: /\b(?:remaining\s+unfunded\s+(?:loan|debt)(?:\s+availability)?|unfunded\s+(?:loan|debt)\s+(?:commitment|availability|balance)|undrawn\s+construction\s+loan)\b/i,
    anti: /%|\b(?:pct|percent)\b/i,
  },
  {
    key: "remainingSponsorEquity",
    score: 13,
    re: /\b(?:remaining\s+(?:sponsor|borrower)\s+equity|unfunded\s+(?:sponsor|borrower)\s+equity)\b/i,
    anti: /%|\b(?:pct|percent)\b/i,
  },
  {
    key: "inBalanceReserves",
    score: 13,
    re: /\b(?:balancing\s+reserves?|cash\s+collateral\s+for\s+balancing|construction\s+completion\s+reserves?|other\s+available\s+reserves?)\b/i,
    anti: /%|\b(?:pct|percent|interest\s+reserve)\b/i,
  },
  {
    key: "balancingSurplusDeficit",
    score: 14,
    re: /\b(?:in[\s-]*balance\s+(?:surplus|deficiency|cushion|margin)|loan\s+balancing\s+(?:surplus|deficiency|position)|balancing\s+surplus\s*\/\s*\(?deficiency\)?)\b/i,
    anti: /%|\b(?:pct|percent)\b/i,
  },
  {
    key: "remainingHardCosts",
    score: 13,
    re: /\b(?:remaining\s+hard\s+costs?|unfunded\s+hard\s+costs?)\b/i,
    anti: /%|\b(?:contingency|pct|percent)\b/i,
  },
  {
    key: "remainingContingency",
    score: 13,
    re: /\b(?:remaining\s+(?:hard\s+cost\s+)?contingency|unallocated\s+contingency|hard\s+cost\s+contingency)\b/i,
    anti: /%|\b(?:pct|percent|ratio)\b/i,
  },
  {
    key: "contingencyPct",
    score: 13,
    re: /\b(?:hard\s+cost\s+contingency\s*(?:%|pct|ratio)|contingency\s+(?:%|as\s*%\s*of\s*remaining\s+hard\s+costs?|coverage))(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|floor)\b/i,
  },
  {
    key: "fundedInterestReserve",
    score: 14,
    re: /\b(?:funded\s+interest\s+reserve|interest\s+reserve\s+(?:balance|funded)|construction\s+interest\s+reserve)\b/i,
    anti: /%|\b(?:coverage|sufficiency|ratio|projected|required|pct|percent)\b/i,
  },
  {
    key: "projectedConstructionInterest",
    score: 14,
    re: /\b(?:projected\s+construction\s+interest|required\s+interest\s+reserve|estimated\s+remaining\s+interest)\b/i,
    anti: /%|\b(?:coverage|ratio|pct|percent)\b/i,
  },
  {
    key: "interestReserveCoveragePct",
    score: 13,
    re: /\b(?:interest\s+reserve\s+(?:coverage|sufficiency))(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant)\b/i,
  },
];

const PER_UNIT_MONEY_RE = /\bper\s*(?:sf|sq\.?\s*ft|unit|key|room|bed|acre)\b|\/\s*(?:sf|sq\.?\s*ft|unit|key|room|bed)\b|\bpsf\b/i;

function matchFieldKey(rawLabel: string): { key: FieldKey; score: number } | null {
  const lbl = normalizeLabel(rawLabel);
  if (!lbl) return null;
  const isPerUnit = PER_UNIT_MONEY_RE.test(lbl);
  let best: { key: FieldKey; score: number } | null = null;
  for (const r of FIELD_RULES) {
    if (isPerUnit && !PCT_FIELDS.has(r.key) && !MULT_FIELDS.has(r.key)) continue;
    if (r.anti && r.anti.test(lbl)) continue;
    if (r.re.test(lbl)) {
      if (!best || r.score > best.score) best = { key: r.key, score: r.score };
    }
  }
  return best;
}

const DRAW_SUBTOTAL_SKIP_RE = /(?:\bsub[\s-]*totals?\b|^(?:hard\s+costs?|soft\s+costs?|financing\s+costs?|land)\b.*\btotals?\b|^total\s+(?:hard\s+costs?|soft\s+costs?|financing\s+costs?)\b)/i;
const DRAW_TOTAL_STOP_RE = /^(?:grand\s+total|consolidated\s+total|totals?|total\s+(?:project\s+costs?|construction\s+budget|draw\s+schedule|budget|uses|development\s+budget)|all\s+costs?)(?:\s*[:\-–—]|\s*\(.*\))?$/i;

interface DrawFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  budget?: ExtractedField;
  drawn?: ExtractedField;
  currentDraw?: ExtractedField;
  remaining?: ExtractedField;
}

function parseSheetFieldsAndDraws(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  drawLines: CreDrawLineRow[],
  footings: DrawFooting[],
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

  const parseDrawHeaderBlocks = (rowIdx: number) => {
    type Cand = {
      startCol: number;
      endCol: number;
      item?: number;
      cat?: number;
      budget?: number;
      budgetPrio: number;
      drawn?: number;
      curDraw?: number;
      rem?: number;
      pctComp?: number;
      retain?: number;
    };
    const blocks: Cand[] = [];
    let cur: Cand = { startCol: 1, endCol: 1, budgetPrio: 0 };
    const flush = () => {
      if (cur.item !== undefined && cur.budget !== undefined && (cur.drawn !== undefined || cur.rem !== undefined || cur.curDraw !== undefined)) {
        blocks.push(cur);
      }
    };
    for (let c = 1; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`));
      if (!txt) {
        if (cur.item !== undefined || cur.budget !== undefined) {
          flush();
          cur = { startCol: c + 1, endCol: c + 1, budgetPrio: 0 };
        }
        continue;
      }
      const h = normalizeLabel(txt);
      if (!h) continue;
      const isItemHdr = /\b(?:cost\s+line|line\s+item|trade|budget\s+item|draw\s+item|description|scope\s+item)\b/i.test(h) && !/\b(?:budget|drawn|remaining|retainage|complete)\b/i.test(h);
      if (isItemHdr && cur.item !== undefined) {
        flush();
        cur = { startCol: c, endCol: c, budgetPrio: 0 };
      }
      if (cur.item === undefined && cur.budget === undefined) cur.startCol = c;
      cur.endCol = c;
      const budPrio = !/%|\bpct\b/i.test(h) && !/\boriginal\s+budget\b/i.test(h)
        ? /\brevised\s+budget\b/i.test(h)
          ? 3
          : /\b(?:total\s+budget|budgeted\s+cost)\b/i.test(h)
            ? 2
            : /\bbudget\b/i.test(h)
              ? 1
              : 0
        : 0;
      const isRetainPctHdr =
        /\bretainage\b/i.test(h) &&
        !/[$€£¥₹₩]|\b(?:usd|eur|gbp|cad|aud|chf|amount|held|dollars?|euros?|pounds?)\b/i.test(h);
      if (cur.item === undefined && isItemHdr) cur.item = c;
      else if (cur.cat === undefined && /\b(?:category|cost\s+type|bucket)\b/i.test(h)) cur.cat = c;
      else if (budPrio > cur.budgetPrio) {
        cur.budget = c;
        cur.budgetPrio = budPrio;
      } else if (cur.drawn === undefined && /\b(?:drawn\s+to\s+date|funded\s+to\s+date|incurred\s+to\s+date|cumulative\s+draw|prior\s+draws?)\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.drawn = c;
      else if (cur.curDraw === undefined && /\b(?:current\s+draw|draw\s+request|period\s+draw)\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.curDraw = c;
      else if (cur.rem === undefined && /\b(?:remaining|cost\s+to\s+complete|balance\s+to\s+finish|unfunded)\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.rem = c;
      else if (cur.pctComp === undefined && /\b(?:%\s*complete|pct\s*complete|completion\s*%)\b/i.test(h)) cur.pctComp = c;
      else if (cur.retain === undefined && isRetainPctHdr) cur.retain = c;
    }
    flush();
    return blocks;
  };

  let firstSchedRow = Infinity;
  for (let r = 1; r <= maxRow; r++) {
    if (parseDrawHeaderBlocks(r).length > 0) {
      firstSchedRow = r;
      break;
    }
  }

  let moneyBannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 6 && cell.row < firstSchedRow) {
      if (rowHasNumericCol2Plus.has(cell.row)) continue;
      const cnt = rowNonEmptyCounts.get(cell.row) ?? 0;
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
    const blocks = parseDrawHeaderBlocks(rScan);
    if (blocks.length > 0) {
      let maxEndRow = rScan;
      for (const cand of blocks) {
        if (cand.item === undefined) continue;
        markRangeOccupied(rScan, cand.startCol, cand.endCol);
        const start = drawLines.length;
        const curTableIdx = tableCounter.next;
        const hdrMoneyScale = (col?: number) => {
          if (col === undefined) return moneyBannerScale;
          return detectMoneyScaleMultiplier(getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`)), moneyBannerScale);
        };
        const budScale = hdrMoneyScale(cand.budget);
        const drwScale = hdrMoneyScale(cand.drawn);
        const curScale = hdrMoneyScale(cand.curDraw);
        const remScale = hdrMoneyScale(cand.rem);
        const compHdrPct = cand.pctComp !== undefined && /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(cand.pctComp)}${rScan}`)));
        const retHdrPct = cand.retain !== undefined && /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(cand.retain)}${rScan}`)));

        let totBud: ExtractedField | undefined;
        let totDrw: ExtractedField | undefined;
        let totCur: ExtractedField | undefined;
        let totRem: ExtractedField | undefined;
        let rr = rScan + 1;
        for (; rr <= maxRow; rr++) {
          const overlapHdr = parseDrawHeaderBlocks(rr).some((b) => !(b.endCol < cand.startCol || b.startCol > cand.endCol));
          if (overlapHdr) { rr--; break; }
          const rawItem = getCellText(sheet.cells.get(`${colIndexToLetter(cand.item)}${rr}`));
          if (!rawItem) {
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
            Boolean(getCellText(sheet.cells.get(`${colIndexToLetter(cand.item)}${rr + 1}`))) &&
            !parseDrawHeaderBlocks(rr + 1).some((b) => !(b.endCol < cand.startCol || b.startCol > cand.endCol));
          if (DRAW_SUBTOTAL_SKIP_RE.test(rawItem) && (!DRAW_TOTAL_STOP_RE.test(rawItem) || hasNextRow)) continue;

          const readMoney = (col: number | undefined, colScale: number): { val: number; ref: CreDebtCellRef } | undefined => {
            if (col === undefined) return undefined;
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || isPercentFormat(cell?.numFmt) || p.isMultiple) return undefined;
            const sc = p.hasExplicitScale ? 1 : colScale;
            return { val: p.value * sc, ref: { sheet: sheet.name, address: addr, label: rawItem, sourceKind: "xlsx" } };
          };
          const readPct = (col: number | undefined, hdrHasPct: boolean): number | undefined => {
            if (col === undefined) return undefined;
            const cell = sheet.cells.get(`${colIndexToLetter(col)}${rr}`);
            const p = getParsedCellVal(cell);
            if (!p || p.isZeroDash || p.isMultiple) return undefined;
            if (!p.isPercent && !p.isBps && !isPercentFormat(cell?.numFmt) && (p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(cell?.numFmt)))) {
              return undefined;
            }
            if (p.isBps) return p.value / 100;
            if (p.isPercent) return p.value;
            if (isPercentFormat(cell?.numFmt)) return p.value * 100;
            if (!hdrHasPct && p.value !== 0 && Math.abs(p.value) <= 1.0) return p.value * 100;
            return p.value;
          };

          if (DRAW_TOTAL_STOP_RE.test(rawItem)) {
            const bM = readMoney(cand.budget, budScale);
            const dM = readMoney(cand.drawn, drwScale);
            const cM = readMoney(cand.curDraw, curScale);
            const rM = readMoney(cand.rem, remScale);
            if (bM) totBud = { value: bM.val, ref: bM.ref, score: 10 };
            if (dM) totDrw = { value: dM.val, ref: dM.ref, score: 10 };
            if (cM) totCur = { value: cM.val, ref: cM.ref, score: 10 };
            if (rM) totRem = { value: rM.val, ref: rM.ref, score: 10 };
            break;
          }

          const bM = readMoney(cand.budget, budScale);
          const dM = readMoney(cand.drawn, drwScale);
          const cM = readMoney(cand.curDraw, curScale);
          const rM = readMoney(cand.rem, remScale);
          const pc = readPct(cand.pctComp, compHdrPct);
          const rt = readPct(cand.retain, retHdrPct);
          const catTxt = cand.cat !== undefined ? normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.cat)}${rr}`))) : undefined;

          if (bM || dM || rM) {
            drawLines.push({
              lineItem: normalizeLabel(rawItem),
              row: rr,
              tableIdx: curTableIdx,
              costCategory: catTxt || undefined,
              revisedBudget: bM?.val,
              drawnToDate: dM?.val,
              currentDraw: cM?.val,
              remainingCost: rM?.val,
              pctComplete: pc,
              retainagePct: rt,
              refs: {
                revisedBudget: bM?.ref,
                drawnToDate: dM?.ref,
                currentDraw: cM?.ref,
                remainingCost: rM?.ref,
              },
            });
          }
        }
        if (drawLines.length > start) {
          tableCounter.next++;
          if (totBud || totDrw || totCur || totRem) {
            footings.push({
              sheet: sheet.name,
              tableIdx: curTableIdx,
              start,
              end: drawLines.length,
              budget: totBud,
              drawn: totDrw,
              currentDraw: totCur,
              remaining: totRem,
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
      if (/\b(?:stress|downside|prior|original|closing)\b/i.test(h)) {
        projectedCols.add(c);
        continue;
      }
      let score = 0;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) score += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|draw|as\s+of|latest|underwritten|revised|fy|q[1-4])\b/i.test(h)) score += 500;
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
      const isMoney = !isPct && !isMult;

      if (isMoney && (isPercentFormat(nf) || p.isPercent || p.isBps || p.isMultiple || p.isYears || p.isDays)) continue;
      if (isMult && (isPercentFormat(nf) || p.isPercent || p.isBps || p.isYears || p.isDays || p.hasCurrencySymbol || p.hasExplicitScale)) continue;
      if (isPct && (p.isMultiple || p.isYears || p.isDays)) continue;
      if (isPct && !p.isPercent && !p.isBps && !isPercentFormat(nf) && (p.hasExplicitScale || p.hasCurrencySymbol)) continue;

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

function parsePdfCreDebt(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  drawLines: CreDrawLineRow[],
  footings: DrawFooting[],
  tableCounter: { next: number },
): void {
  const classifyDrawHdr = (h: string): "budget" | "drawn" | "curDraw" | "rem" | "pctComp" | "retain" | null => {
    const n = normalizeLabel(h);
    if (!n) return null;
    if (/\b(?:%\s*complete|pct\s*complete|completion\s*%)\b/i.test(n)) return "pctComp";
    if (/\b(?:retainage)\b/i.test(n) && !/[$€£¥₹₩]|\b(?:usd|eur|gbp|cad|aud|chf|amount|held|dollars?|euros?|pounds?)\b/i.test(n)) return "retain";
    if (/\b(?:current\s+draw|draw\s+request|period\s+draw)\b/i.test(n)) return "curDraw";
    if (/\b(?:drawn\s+to\s+date|funded\s+to\s+date|incurred\s+to\s+date|cumulative\s+draw)\b/i.test(n)) return "drawn";
    if (/\b(?:remaining|cost\s+to\s+complete|balance\s+to\s+finish|unfunded)\b/i.test(n)) return "rem";
    if (!/\boriginal\s+budget\b/i.test(n) && /\b(?:revised\s+budget|total\s+budget|budgeted\s+cost|budget)\b/i.test(n)) return "budget";
    return null;
  };
  const budgetHdrPrio = (h: string): number => {
    const n = normalizeLabel(h);
    if (/\boriginal\s+budget\b/i.test(n)) return 0;
    if (/\brevised\s+budget\b/i.test(n)) return 3;
    if (/\b(?:total\s+budget|budgeted\s+cost)\b/i.test(n)) return 2;
    return /\bbudget\b/i.test(n) ? 1 : 0;
  };

  for (const tbl of pdf.tables) {
    const bannerScale = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : 1;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const hasItemHdr = hdrs.length > 0 && /\b(?:cost\s+line|line\s+item|trade|budget\s+item|draw\s+item|description)\b/i.test(hdrs[0]!);
    const numericRoles: Array<{ role: "budget" | "drawn" | "curDraw" | "rem" | "pctComp" | "retain"; hdrHasPct: boolean }> = [];
    for (let i = 1; i < hdrs.length; i++) {
      const r = classifyDrawHdr(hdrs[i]!);
      if (r) numericRoles.push({ role: r, hdrHasPct: /%|\bpct\b|\bpercent/i.test(hdrs[i]!) });
    }
    if (hasItemHdr && numericRoles.some((x) => x.role === "budget")) {
      const start = drawLines.length;
      const curTableIdx = tableCounter.next;
      let totBud: ExtractedField | undefined, totDrw: ExtractedField | undefined, totCur: ExtractedField | undefined, totRem: ExtractedField | undefined;
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const lbl = normalizeLabel(row.label);
        const hasNextRow = ri + 1 < tbl.rows.length && Boolean(normalizeLabel(tbl.rows[ri + 1]!.label));
        if (!lbl || (DRAW_SUBTOTAL_SKIP_RE.test(lbl) && (!DRAW_TOTAL_STOP_RE.test(lbl) || hasNextRow))) continue;
        type PdfC = PdfExtractionResult["tables"][number]["rows"][number]["cells"][number];
        let bC: PdfC | undefined, dC: PdfC | undefined, cC: PdfC | undefined, rC: PdfC | undefined, pC: PdfC | undefined, tC: PdfC | undefined;
        let bPrio = 0;
        let pPctFlag = false, tPctFlag = false;
        for (let ci = 0; ci < row.cells.length; ci++) {
          const cell = row.cells[ci]!;
          const byH = classifyDrawHdr(cell.colHeader ?? "");
          const role = byH ?? numericRoles[ci]?.role ?? null;
          if (role === "budget") {
            const prio = budgetHdrPrio(cell.colHeader ?? "");
            if (!bC || prio > bPrio) { bC = cell; bPrio = prio; }
          } else if (role === "drawn" && !dC) dC = cell;
          else if (role === "curDraw" && !cC) cC = cell;
          else if (role === "rem" && !rC) rC = cell;
          else if (role === "pctComp" && !pC) { pC = cell; pPctFlag = /%|\bpct\b/i.test(cell.colHeader ?? ""); }
          else if (role === "retain" && !tC) { tC = cell; tPctFlag = /%|\bpct\b/i.test(cell.colHeader ?? ""); }
        }
        const pdfAddr = `${tbl.id}:R${row.rowIndex}`;
        const hasNonMoneySuf = (raw: string) => /\b(?:bps|yrs?|years?|mos?|months?|days?)\s*$/i.test(raw) || /\d\s*x\s*$/i.test(raw) || /\bx\s*$/i.test(raw);
        const readM = (c?: PdfC) => (c && !c.parsed.isPercent && !hasNonMoneySuf(c.rawText.trim()) ? pdfCellScaledMoney(c, bannerScale, c.colHeader ?? lbl) : undefined);
        const readP = (c: PdfC | undefined, hf: boolean) => {
          if (!c) return undefined;
          const raw = c.rawText.trim();
          const isBps = /\bbps\s*$/i.test(raw);
          if (!c.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(raw)) || c.parsed.scaleMultiplier > 1n || /\d\s*x\s*$/i.test(raw))) return undefined;
          const u = pdfCellUnscaled(c);
          if (isBps) return u / 100;
          if (c.parsed.isPercent) return u;
          return !hf && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
        };
        if (DRAW_TOTAL_STOP_RE.test(lbl)) {
          const bb = readM(bC), dd = readM(dC), cc = readM(cC), rr = readM(rC);
          if (bb !== undefined) totBud = { value: bb, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (dd !== undefined) totDrw = { value: dd, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (cc !== undefined) totCur = { value: cc, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (rr !== undefined) totRem = { value: rr, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          break;
        }
        const bud = readM(bC), drw = readM(dC), curD = readM(cC), rem = readM(rC);
        if (bud !== undefined || drw !== undefined || rem !== undefined) {
          drawLines.push({
            lineItem: lbl,
            row: row.rowIndex + 1,
            tableIdx: curTableIdx,
            revisedBudget: bud,
            drawnToDate: drw,
            currentDraw: curD,
            remainingCost: rem,
            pctComplete: readP(pC, pPctFlag),
            retainagePct: readP(tC, tPctFlag),
            refs: {
              revisedBudget: bud !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              drawnToDate: drw !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              currentDraw: curD !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              remainingCost: rem !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
            },
          });
        }
      }
      if (drawLines.length > start) {
        tableCounter.next++;
        if (totBud || totDrw || totCur || totRem) {
          footings.push({ sheet: `PDF p.${tbl.page}`, tableIdx: curTableIdx, start, end: drawLines.length, budget: totBud, drawn: totDrw, currentDraw: totCur, remaining: totRem });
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
      if (/\b(?:stress|downside|prior|original)\b/i.test(h)) sc -= 5000;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) sc += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|draw|underwritten|revised|latest)\b/i.test(h)) sc += 500;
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
      const isDurSuf = /\b(?:yrs?|years?|mos?|months?|days?)\s*$/i.test(raw);
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      if (!isPct && (cell.parsed.isPercent || isBps)) continue;
      if (isDurSuf) continue;
      if (!isMult && isMultSuf) continue;
      if (isPct && !cell.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      if (isMult && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      let val: number;
      if (cell.parsed.isZeroDash) {
        val = 0;
      } else if (isPct) {
        const u = pdfCellUnscaled(cell);
        val = isBps ? u / 100 : cell.parsed.isPercent ? u : !/%|\bpct\b/i.test(row.label) && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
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
    const isDurSuf = /\b(?:yrs?|years?|mos?|months?|days?)\s*$/i.test(rawNc);
    const isPct = PCT_FIELDS.has(matched.key);
    const isMult = MULT_FIELDS.has(matched.key);
    if (!isPct && (nc.parsed.isPercent || isBps)) continue;
    if (isDurSuf) continue;
    if (!isMult && isMultSuf) continue;
    if ((isPct || isMult) && !nc.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(rawNc)) || nc.parsed.scaleMultiplier > 1n)) continue;
    let base = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPct && isBps) base = base / 100;
    else if (isPct && !nc.parsed.isPercent && !/%|\bpct\b/i.test(nc.label) && base !== 0 && Math.abs(base) <= 1) base = base * 100;
    fields.set(matched.key, {
      value: base,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim:${nc.id}`, label: normalizeLabel(nc.label), sourceKind: "pdf" },
      score: matched.score - 2,
    });
  }
}

export function runCreDebtConstructionAudit(input: CreDebtAuditInput): CreDebtAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "cre_debt_construction";
  const sourceKind: CreDebtAuditReport["sourceKind"] =
    input.xlsxModel && input.pdfModel ? "combined" : input.xlsxModel ? "xlsx" : "pdf";

  const opt = input.options ?? {};
  const fin = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.max(lo, Math.min(hi, v)) : def;
  const maxLtcPct = fin(opt.maxLtcPct, 75.0, 20.0, 85.0);
  const maxLtvPct = fin(opt.maxLtvPct, 65.0, 20.0, 80.0);
  const minDebtYieldPct = fin(opt.minDebtYieldPct, 8.5, 6.0, 25.0);
  const minDscrX = fin(opt.minDscrX, 1.25, 1.0, 5.0);
  const minContingencyPct = fin(opt.minContingencyPct, 5.0, 2.0, 25.0);
  const hasExplicitMat = opt.materiality !== undefined && Number.isFinite(opt.materiality) && opt.materiality >= 0;
  const moneyTol = hasExplicitMat ? opt.materiality! : 1_000;

  let currency = opt.currency ? opt.currency.toUpperCase() : "";
  const fields = new Map<FieldKey, ExtractedField>();
  const drawLines: CreDrawLineRow[] = [];
  const footings: DrawFooting[] = [];
  const checks: CreDebtAuditCheck[] = [];
  const warnings: string[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  let primarySheet = "CRE_Debt_Summary";
  let hasNonCreDebtActive = false;

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    interface ParsedSheet {
      sheet: XlsxSheetModel;
      isExplicit: boolean;
      sFields: Map<FieldKey, ExtractedField>;
      sRows: CreDrawLineRow[];
      sFootings: DrawFooting[];
      sRank: number;
    }
    const parsedSheets: ParsedSheet[] = [];
    for (const sheet of sheets) {
      const isExp = EXPLICIT_CREDEBT_SHEET_RE.test(sheet.name);
      if (isExp) explicitSheetsCount++;
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: CreDrawLineRow[] = [];
      const sFootings: DrawFooting[] = [];
      parseSheetFieldsAndDraws(sheet, sFields, sRows, sFootings, tableCounter);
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
      const off = drawLines.length;
      if (ps.sRows.length > 0) contributed = true;
      drawLines.push(...ps.sRows);
      for (const f of ps.sFootings) footings.push({ ...f, start: f.start + off, end: f.end + off });
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    const sheetsToScan = activeSheetNames.size > 0 ? sheets.filter((s) => activeSheetNames.has(s.name)) : sheets;
    let errIdx = 0;
    for (const s of sheetsToScan) {
      if (NON_CREDEBT_EXCLUSION_RE.test(s.name) && !EXPLICIT_CREDEBT_SHEET_RE.test(s.name)) hasNonCreDebtActive = true;
      for (const [addr, cell] of s.cells.entries()) {
        if (cell.row <= 3) {
          const t = getCellText(cell);
          if (NON_CREDEBT_EXCLUSION_RE.test(t) && !EXPLICIT_CREDEBT_SHEET_RE.test(t)) hasNonCreDebtActive = true;
        }
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `CREDEBT-ERR-${errIdx}`,
              kind: "CREDEBT_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency: currency || "USD",
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Construction loan draw requests & in-balance certificates cannot be approved with broken formulas.`,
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
    parsePdfCreDebt(input.pdfModel, fields, drawLines, footings, tableCounter);
  }
  if (!currency) currency = "USD";

  let distinctiveCount = 0;
  for (const k of DISTINCTIVE_CREDEBT_ANCHORS) if (fields.has(k)) distinctiveCount++;
  let coreCount = 0;
  for (const k of CORE_CREDEBT_ANCHORS) if (fields.has(k)) coreCount++;

  const hasExplicitPdfCre = Boolean(
    input.pdfModel?.tables.some((t) => EXPLICIT_CREDEBT_SHEET_RE.test(`${t.title ?? ""} ${t.headers.join(" ")}`)),
  );
  const effectiveExplicit = explicitSheetsCount + (hasExplicitPdfCre ? 1 : 0);
  const hasHardAnchor =
    fields.has("seniorLoanCommitment") ||
    fields.has("mezzanineLoanCommitment") ||
    fields.has("costToComplete") ||
    fields.has("unfundedLoanAvailability") ||
    fields.has("fundedInterestReserve") ||
    fields.has("debtYieldPct") ||
    (fields.has("totalProjectCost") && fields.has("ltcPct")) ||
    (fields.has("stabilizedValue") && fields.has("exitCapRatePct"));

  if (
    (hasNonCreDebtActive && !hasHardAnchor) ||
    (distinctiveCount === 0 && !(effectiveExplicit > 0 && drawLines.length > 0)) ||
    (coreCount < 2 && drawLines.length === 0)
  ) {
    warnings.push(
      "Insufficient CRE Debt / Construction Loan anchors detected (need >= 1 distinctive anchor among Senior/Mezz Loan, LTC, Stabilized LTV, Debt Yield, Cost to Complete, Unfunded Loan, Interest Reserve, or In-Balance Surplus + >= 1 supporting metric or Draw Schedule).",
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
      metrics: { currency, drawLineCount: 0, creDebtScore: 0, creDebtGrade: "F" },
      checks: keptChecks,
      drawLines: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): CreDebtCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): CreDebtCellRef[] => keys.map((k) => getRef(k)).filter(Boolean) as CreDebtCellRef[];
  const addCheck = (c: Omit<CreDebtAuditCheck, "severity">) => {
    checks.push({
      ...c,
      severity: c.status === "PASS" ? "GREEN" : c.status === "WARNING" ? "AMBER" : "RED",
    });
  };

  const totalCost = getVal("totalProjectCost");
  const seniorLoan = getVal("seniorLoanCommitment");
  const mezzLoan = getVal("mezzanineLoanCommitment");
  const totalDebt = getVal("totalDebtCommitment");
  const sponsorEq = getVal("sponsorEquityCommitment");
  const ltcPct = getVal("ltcPct");
  const seniorLtcPct = getVal("seniorLtcPct");
  const sponsorEqPct = getVal("sponsorEquityPct");
  const stabNoi = getVal("stabilizedNoi");
  const exitCap = getVal("exitCapRatePct");
  const stabVal = getVal("stabilizedValue");
  const stabLtvPct = getVal("stabilizedLtvPct");
  const debtYieldPct = getVal("debtYieldPct");
  const annDs = getVal("annualDebtService");
  const seniorDs = getVal("seniorDebtService");
  const mezzDs = getVal("mezzDebtService");
  const stabDscr = getVal("stabilizedDscrX");
  const mezzDscr = getVal("mezzDscrX");
  const seniorRate = getVal("seniorRatePct");
  const mezzRate = getVal("mezzRatePct");
  const blendedRate = getVal("blendedRatePct");
  const incurred = getVal("costsIncurredToDate");
  const ctc = getVal("costToComplete");
  const unfundedLoan = getVal("unfundedLoanAvailability");
  const remEq = getVal("remainingSponsorEquity");
  const balReserves = getVal("inBalanceReserves");
  const balSurplus = getVal("balancingSurplusDeficit");
  const remHard = getVal("remainingHardCosts");
  const remCont = getVal("remainingContingency");
  const contPct = getVal("contingencyPct");
  const fundedIntRes = getVal("fundedInterestReserve");
  const projInt = getVal("projectedConstructionInterest");
  const intResCovPct = getVal("interestReserveCoveragePct");

  // Input integrity guards
  const checkNonNeg = (k: FieldKey, id: string, title: string, unit: CreDebtAuditCheck["unit"], strictPos = false) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (strictPos ? v <= 0 : v < 0) {
      addCheck({
        id,
        kind: "CREDEBT_CAPITAL_STACK",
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
  checkNonNeg("totalProjectCost", "CREDEBT-COST-NONPOS", "Total Project Cost Must Be Positive", "MONEY", true);
  checkNonNeg("seniorLoanCommitment", "CREDEBT-SENIOR-NEG", "Senior Loan Commitment Non-Negative", "MONEY");
  checkNonNeg("mezzanineLoanCommitment", "CREDEBT-MEZZ-NEG", "Mezzanine Loan Commitment Non-Negative", "MONEY");
  checkNonNeg("totalDebtCommitment", "CREDEBT-DEBT-NEG", "Total Debt Commitment Non-Negative", "MONEY");
  checkNonNeg("sponsorEquityCommitment", "CREDEBT-EQUITY-NEG", "Sponsor Equity Commitment Non-Negative", "MONEY");
  checkNonNeg("exitCapRatePct", "CREDEBT-CAPRATE-NONPOS", "Exit Cap Rate Must Be Positive", "PCT", true);
  checkNonNeg("stabilizedValue", "CREDEBT-STABVAL-NONPOS", "Stabilized Value Must Be Positive", "MONEY", true);
  checkNonNeg("stabilizedNoi", "CREDEBT-NOI-NONPOS", "Stabilized NOI Must Be Positive", "MONEY", true);
  checkNonNeg("annualDebtService", "CREDEBT-DS-NONPOS", "Annual Debt Service Must Be Positive", "MONEY", true);
  checkNonNeg("seniorDebtService", "CREDEBT-SENDS-NEG", "Senior Debt Service Non-Negative", "MONEY");
  checkNonNeg("mezzDebtService", "CREDEBT-MEZZDS-NEG", "Mezzanine Debt Service Non-Negative", "MONEY");
  checkNonNeg("costsIncurredToDate", "CREDEBT-INCURRED-NEG", "Costs Incurred to Date Non-Negative", "MONEY");
  checkNonNeg("costToComplete", "CREDEBT-CTC-NEG", "Cost to Complete Non-Negative", "MONEY");
  checkNonNeg("unfundedLoanAvailability", "CREDEBT-UNFUNDED-NEG", "Unfunded Loan Availability Non-Negative", "MONEY");
  checkNonNeg("remainingSponsorEquity", "CREDEBT-REMEQ-NEG", "Remaining Sponsor Equity Non-Negative", "MONEY");
  checkNonNeg("inBalanceReserves", "CREDEBT-RESERVES-NEG", "Balancing Reserves Non-Negative", "MONEY");
  checkNonNeg("remainingContingency", "CREDEBT-CONT-NEG", "Remaining Contingency Non-Negative", "MONEY");
  checkNonNeg("fundedInterestReserve", "CREDEBT-INTRES-NEG", "Funded Interest Reserve Non-Negative", "MONEY");
  checkNonNeg("projectedConstructionInterest", "CREDEBT-PROJINT-NEG", "Projected Construction Interest Non-Negative", "MONEY");

  // ── 1. CAPITAL STACK, LTC, STABILIZED LTV & DEBT YIELD ──
  const computedTotalDebt =
    seniorLoan !== undefined && mezzLoan !== undefined
      ? seniorLoan + mezzLoan
      : seniorLoan !== undefined && totalDebt === undefined
        ? seniorLoan
        : undefined;

  if (seniorLoan !== undefined && mezzLoan !== undefined && totalDebt !== undefined) {
    const exp = seniorLoan + mezzLoan;
    const diff = totalDebt - exp;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(exp) * 0.005);
    addCheck({
      id: "CREDEBT-TOTAL-DEBT-BRIDGE",
      kind: "CREDEBT_MEZZ_INTERCREDITOR",
      sheetName: getRef("totalDebtCommitment")?.sheet ?? primarySheet,
      category: "Capital Stack & Intercreditor",
      title: "Whole-Loan Debt Stack Bridge (Senior Loan + Mezzanine = Total Debt)",
      expectedValue: exp,
      actualValue: totalDebt,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Senior (${formatCreMoney(seniorLoan, currency)}) + Mezz (${formatCreMoney(mezzLoan, currency)}) = ${formatCreMoney(exp, currency)} vs Reported ${formatCreMoney(totalDebt, currency)}.`,
      refs: collectRefs("seniorLoanCommitment", "mezzanineLoanCommitment", "totalDebtCommitment"),
    });
  }

  const effTotalDebt = totalDebt ?? computedTotalDebt;

  if (effTotalDebt !== undefined && sponsorEq !== undefined && totalCost !== undefined) {
    const exp = effTotalDebt + sponsorEq;
    const diff = totalCost - exp;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(totalCost) * 0.005);
    addCheck({
      id: "CREDEBT-SOURCES-USES-BRIDGE",
      kind: "CREDEBT_CAPITAL_STACK",
      sheetName: getRef("totalProjectCost")?.sheet ?? primarySheet,
      category: "Capital Stack & Valuation",
      title: "Sources = Uses Bridge (Total Debt + Sponsor Equity = Total Project Cost)",
      expectedValue: exp,
      actualValue: totalCost,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Total Debt (${formatCreMoney(effTotalDebt, currency)}) + Sponsor Equity (${formatCreMoney(sponsorEq, currency)}) = ${formatCreMoney(exp, currency)} vs Total Project Cost (${formatCreMoney(totalCost, currency)}).`,
      refs: collectRefs("totalDebtCommitment", "sponsorEquityCommitment", "totalProjectCost"),
    });
  }

  let computedLtc: number | undefined;
  if (effTotalDebt !== undefined && totalCost !== undefined && totalCost > 0) {
    computedLtc = (effTotalDebt / totalCost) * 100;
    if (ltcPct !== undefined) {
      const diff = ltcPct - computedLtc;
      addCheck({
        id: "CREDEBT-LTC-PROOF",
        kind: "CREDEBT_CAPITAL_STACK",
        sheetName: getRef("ltcPct")?.sheet ?? primarySheet,
        category: "Capital Stack & Valuation",
        title: "Loan-to-Cost Proof (Total Debt / Total Project Cost)",
        expectedValue: computedLtc,
        actualValue: ltcPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed LTC = ${computedLtc.toFixed(2)}% vs Reported ${ltcPct.toFixed(2)}%.`,
        refs: collectRefs("totalDebtCommitment", "totalProjectCost", "ltcPct"),
      });
    }
  }
  const effLtc = computedLtc !== undefined && ltcPct !== undefined ? Math.max(computedLtc, ltcPct) : (ltcPct ?? computedLtc);
  if (effLtc !== undefined) {
    const status: CreDebtCheckStatus = effLtc > 85.0 ? "FAIL" : effLtc > maxLtcPct ? "WARNING" : "PASS";
    addCheck({
      id: "CREDEBT-LTC-GATE",
      kind: "CREDEBT_CAPITAL_STACK",
      sheetName: getRef("ltcPct")?.sheet ?? getRef("totalDebtCommitment")?.sheet ?? primarySheet,
      category: "Capital Stack & Valuation",
      title: `Maximum Loan-to-Cost Gate (<= ${maxLtcPct.toFixed(1)}% PASS, non-overridable FAIL > 85.0%)`,
      expectedValue: maxLtcPct,
      actualValue: effLtc,
      variance: effLtc - maxLtcPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Whole-loan LTC (${effLtc.toFixed(2)}%) clears <= ${maxLtcPct.toFixed(1)}% construction leverage limit.`
          : status === "WARNING"
            ? `WATCH: Whole-loan LTC (${effLtc.toFixed(2)}%) exceeds ${maxLtcPct.toFixed(1)}% policy target.`
            : `EXCESS LEVERAGE BREACH: Whole-loan LTC (${effLtc.toFixed(2)}%) breaches 85.0% institutional construction ceiling!`,
      refs: collectRefs("ltcPct", "totalDebtCommitment", "totalProjectCost"),
    });
  }

  let computedSeniorLtc: number | undefined;
  if (seniorLoan !== undefined && totalCost !== undefined && totalCost > 0) {
    computedSeniorLtc = (seniorLoan / totalCost) * 100;
    if (seniorLtcPct !== undefined) {
      const diff = seniorLtcPct - computedSeniorLtc;
      addCheck({
        id: "CREDEBT-SENIOR-LTC-PROOF",
        kind: "CREDEBT_CAPITAL_STACK",
        sheetName: getRef("seniorLtcPct")?.sheet ?? primarySheet,
        category: "Capital Stack & Valuation",
        title: "Senior LTC Proof (Senior Loan / Total Project Cost)",
        expectedValue: computedSeniorLtc,
        actualValue: seniorLtcPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Senior LTC = ${computedSeniorLtc.toFixed(2)}% vs Reported ${seniorLtcPct.toFixed(2)}%.`,
        refs: collectRefs("seniorLoanCommitment", "totalProjectCost", "seniorLtcPct"),
      });
    }
  }

  let computedSponsorEqPct: number | undefined;
  if (sponsorEq !== undefined && totalCost !== undefined && totalCost > 0) {
    computedSponsorEqPct = (sponsorEq / totalCost) * 100;
  }
  const effSponsorEqPct =
    computedSponsorEqPct !== undefined && sponsorEqPct !== undefined
      ? Math.min(computedSponsorEqPct, sponsorEqPct)
      : (sponsorEqPct ?? computedSponsorEqPct);
  if (effSponsorEqPct !== undefined) {
    const status: CreDebtCheckStatus = effSponsorEqPct < 10.0 ? "FAIL" : effSponsorEqPct < 15.0 ? "WARNING" : "PASS";
    addCheck({
      id: "CREDEBT-SPONSOR-EQUITY-GATE",
      kind: "CREDEBT_CAPITAL_STACK",
      sheetName: getRef("sponsorEquityCommitment")?.sheet ?? primarySheet,
      category: "Capital Stack & Valuation",
      title: "Sponsor Equity Skin-in-the-Game Gate (>= 15.0% PASS, FAIL < 10.0%)",
      expectedValue: 15.0,
      actualValue: effSponsorEqPct,
      variance: effSponsorEqPct - 15.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Sponsor equity (${effSponsorEqPct.toFixed(2)}% of cost) provides >= 15.0% first-loss subordination.`
          : status === "WARNING"
            ? `WATCH: Sponsor equity (${effSponsorEqPct.toFixed(2)}%) is thin (< 15.0% target).`
            : `THIN EQUITY BREACH: Sponsor equity (${effSponsorEqPct.toFixed(2)}%) fell below 10.0% minimum subordination floor!`,
      refs: collectRefs("sponsorEquityCommitment", "totalProjectCost"),
    });
  }

  let computedStabVal: number | undefined;
  if (stabNoi !== undefined && exitCap !== undefined && exitCap > 0) {
    if (stabNoi > 0) {
      computedStabVal = stabNoi / (exitCap / 100);
      if (stabVal !== undefined) {
        const diff = stabVal - computedStabVal;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedStabVal) * 0.01);
        addCheck({
          id: "CREDEBT-STAB-VALUE-PROOF",
          kind: "CREDEBT_CAPITAL_STACK",
          sheetName: getRef("stabilizedValue")?.sheet ?? primarySheet,
          category: "Capital Stack & Valuation",
          title: "As-Stabilized Value Proof (Stabilized NOI / Exit Cap Rate)",
          expectedValue: computedStabVal,
          actualValue: stabVal,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `NOI (${formatCreMoney(stabNoi, currency)}) / Cap Rate (${exitCap.toFixed(2)}%) = ${formatCreMoney(computedStabVal, currency)} vs Reported ${formatCreMoney(stabVal, currency)}.`,
          refs: collectRefs("stabilizedNoi", "exitCapRatePct", "stabilizedValue"),
        });
      }
    } else if (stabVal !== undefined && stabVal > 0) {
      addCheck({
        id: "CREDEBT-STAB-VALUE-PROOF",
        kind: "CREDEBT_CAPITAL_STACK",
        sheetName: getRef("stabilizedValue")?.sheet ?? primarySheet,
        category: "Capital Stack & Valuation",
        title: "As-Stabilized Value Proof (Stabilized NOI / Exit Cap Rate)",
        expectedValue: 0,
        actualValue: stabVal,
        variance: stabVal,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Non-positive Stabilized NOI (${formatCreMoney(stabNoi, currency)}) cannot support positive As-Stabilized Value (${formatCreMoney(stabVal, currency)}).`,
        refs: collectRefs("stabilizedNoi", "exitCapRatePct", "stabilizedValue"),
      });
    }
  }
  const effStabVal = stabVal ?? computedStabVal;

  let computedLtv: number | undefined;
  if (effTotalDebt !== undefined && effStabVal !== undefined && effStabVal > 0) {
    computedLtv = (effTotalDebt / effStabVal) * 100;
    if (stabLtvPct !== undefined) {
      const diff = stabLtvPct - computedLtv;
      addCheck({
        id: "CREDEBT-LTV-PROOF",
        kind: "CREDEBT_CAPITAL_STACK",
        sheetName: getRef("stabilizedLtvPct")?.sheet ?? primarySheet,
        category: "Capital Stack & Valuation",
        title: "As-Stabilized LTV Proof (Total Debt / Stabilized Value)",
        expectedValue: computedLtv,
        actualValue: stabLtvPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Stabilized LTV = ${computedLtv.toFixed(2)}% vs Reported ${stabLtvPct.toFixed(2)}%.`,
        refs: collectRefs("totalDebtCommitment", "stabilizedValue", "stabilizedLtvPct"),
      });
    }
  }
  const effLtv = computedLtv !== undefined && stabLtvPct !== undefined ? Math.max(computedLtv, stabLtvPct) : (stabLtvPct ?? computedLtv);
  if (effLtv !== undefined) {
    const status: CreDebtCheckStatus = effLtv > 80.0 ? "FAIL" : effLtv > maxLtvPct ? "WARNING" : "PASS";
    addCheck({
      id: "CREDEBT-LTV-GATE",
      kind: "CREDEBT_CAPITAL_STACK",
      sheetName: getRef("stabilizedLtvPct")?.sheet ?? primarySheet,
      category: "Capital Stack & Valuation",
      title: `As-Stabilized LTV Gate (<= ${maxLtvPct.toFixed(1)}% PASS, non-overridable FAIL > 80.0%)`,
      expectedValue: maxLtvPct,
      actualValue: effLtv,
      variance: effLtv - maxLtvPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Stabilized LTV (${effLtv.toFixed(2)}%) clears <= ${maxLtvPct.toFixed(1)}% permanent takeout threshold.`
          : status === "WARNING"
            ? `WATCH: Stabilized LTV (${effLtv.toFixed(2)}%) exceeds ${maxLtvPct.toFixed(1)}% refinance sizing bar.`
            : `REFINANCE CLIFF BREACH: Stabilized LTV (${effLtv.toFixed(2)}%) exceeds 80.0% takeout ceiling!`,
      refs: collectRefs("stabilizedLtvPct", "totalDebtCommitment", "stabilizedValue"),
    });
  }

  let computedDy: number | undefined;
  if (stabNoi !== undefined && effTotalDebt !== undefined && effTotalDebt > 0) {
    computedDy = (stabNoi / effTotalDebt) * 100;
    if (debtYieldPct !== undefined) {
      const diff = debtYieldPct - computedDy;
      addCheck({
        id: "CREDEBT-DEBT-YIELD-PROOF",
        kind: "CREDEBT_CAPITAL_STACK",
        sheetName: getRef("debtYieldPct")?.sheet ?? primarySheet,
        category: "Capital Stack & Valuation",
        title: "Stabilized Debt Yield Proof (Stabilized NOI / Total Debt)",
        expectedValue: computedDy,
        actualValue: debtYieldPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Debt Yield = ${computedDy.toFixed(2)}% vs Reported ${debtYieldPct.toFixed(2)}%.`,
        refs: collectRefs("stabilizedNoi", "totalDebtCommitment", "debtYieldPct"),
      });
    }
  }
  const effDy = computedDy !== undefined && debtYieldPct !== undefined ? Math.min(computedDy, debtYieldPct) : (debtYieldPct ?? computedDy);
  if (effDy !== undefined) {
    const status: CreDebtCheckStatus = effDy < 6.0 ? "FAIL" : effDy < minDebtYieldPct ? "WARNING" : "PASS";
    addCheck({
      id: "CREDEBT-DEBT-YIELD-GATE",
      kind: "CREDEBT_CAPITAL_STACK",
      sheetName: getRef("debtYieldPct")?.sheet ?? primarySheet,
      category: "Capital Stack & Valuation",
      title: `Minimum Debt Yield Gate (>= ${minDebtYieldPct.toFixed(1)}% PASS, non-overridable FAIL < 6.0%)`,
      expectedValue: minDebtYieldPct,
      actualValue: effDy,
      variance: effDy - minDebtYieldPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Stabilized Debt Yield (${effDy.toFixed(2)}%) clears >= ${minDebtYieldPct.toFixed(1)}% unlevered lender yield hurdle.`
          : status === "WARNING"
            ? `WATCH: Stabilized Debt Yield (${effDy.toFixed(2)}%) trails ${minDebtYieldPct.toFixed(1)}% credit target.`
            : `SUB-PAR DEBT YIELD BREACH: Debt Yield (${effDy.toFixed(2)}%) fell below 6.0% institutional floor!`,
      refs: collectRefs("debtYieldPct", "stabilizedNoi", "totalDebtCommitment"),
    });
  }

  const effAnnDs = annDs ?? (seniorDs !== undefined && mezzDs !== undefined ? seniorDs + mezzDs : undefined);
  let computedDscr: number | undefined;
  if (stabNoi !== undefined && effAnnDs !== undefined && effAnnDs > 0) {
    computedDscr = stabNoi / effAnnDs;
    if (stabDscr !== undefined) {
      const diff = stabDscr - computedDscr;
      addCheck({
        id: "CREDEBT-DSCR-PROOF",
        kind: "CREDEBT_CAPITAL_STACK",
        sheetName: getRef("stabilizedDscrX")?.sheet ?? primarySheet,
        category: "Capital Stack & Valuation",
        title: "Stabilized DSCR Proof (Stabilized NOI / Annual Debt Service)",
        expectedValue: computedDscr,
        actualValue: stabDscr,
        variance: diff,
        unit: "X",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `Computed Stabilized DSCR = ${computedDscr.toFixed(2)}x vs Reported ${stabDscr.toFixed(2)}x.`,
        refs: collectRefs("stabilizedNoi", "annualDebtService", "stabilizedDscrX"),
      });
    }
  }
  const effDscr = computedDscr !== undefined && stabDscr !== undefined ? Math.min(computedDscr, stabDscr) : (stabDscr ?? computedDscr);
  if (effDscr !== undefined) {
    const status: CreDebtCheckStatus = effDscr < 1.0 ? "FAIL" : effDscr < minDscrX ? "WARNING" : "PASS";
    addCheck({
      id: "CREDEBT-DSCR-GATE",
      kind: "CREDEBT_CAPITAL_STACK",
      sheetName: getRef("stabilizedDscrX")?.sheet ?? primarySheet,
      category: "Capital Stack & Valuation",
      title: `Stabilized DSCR Gate (>= ${minDscrX.toFixed(2)}x PASS, non-overridable FAIL < 1.00x)`,
      expectedValue: minDscrX,
      actualValue: effDscr,
      variance: effDscr - minDscrX,
      unit: "X",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Stabilized DSCR (${effDscr.toFixed(2)}x) clears >= ${minDscrX.toFixed(2)}x takeout covenant.`
          : status === "WARNING"
            ? `WATCH: Stabilized DSCR (${effDscr.toFixed(2)}x) falls below ${minDscrX.toFixed(2)}x target.`
            : `DEBT SERVICE SHORTFALL: Stabilized DSCR (${effDscr.toFixed(2)}x) is below 1.00x break-even!`,
      refs: collectRefs("stabilizedDscrX", "stabilizedNoi", "annualDebtService"),
    });
  }

  // ── 2. CONSTRUCTION IN-BALANCE TEST, COST-TO-COMPLETE & INTEREST RESERVE ──
  const computedCtc = totalCost !== undefined && incurred !== undefined ? totalCost - incurred : undefined;
  if (computedCtc !== undefined && ctc !== undefined) {
    const diff = ctc - computedCtc;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(totalCost!) * 0.005);
    addCheck({
      id: "CREDEBT-CTC-BRIDGE",
      kind: "CREDEBT_IN_BALANCE",
      sheetName: getRef("costToComplete")?.sheet ?? primarySheet,
      category: "Construction In-Balance & Reserves",
      title: "Cost-to-Complete Bridge (Total Project Cost − Costs Incurred = Remaining Cost)",
      expectedValue: computedCtc,
      actualValue: ctc,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Total Cost (${formatCreMoney(totalCost, currency)}) − Incurred (${formatCreMoney(incurred, currency)}) = ${formatCreMoney(computedCtc, currency)} vs Reported ${formatCreMoney(ctc, currency)}.`,
      refs: collectRefs("totalProjectCost", "costsIncurredToDate", "costToComplete"),
    });
  }
  const effCtc = ctc ?? computedCtc;

  let computedBalSurplus: number | undefined;
  if (effCtc !== undefined && unfundedLoan !== undefined) {
    const availSources = unfundedLoan + (remEq ?? 0) + (balReserves ?? 0);
    computedBalSurplus = availSources - effCtc;
    if (balSurplus !== undefined) {
      const diff = balSurplus - computedBalSurplus;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(effCtc) * 0.005);
      addCheck({
        id: "CREDEBT-IN-BALANCE-PROOF",
        kind: "CREDEBT_IN_BALANCE",
        sheetName: getRef("balancingSurplusDeficit")?.sheet ?? primarySheet,
        category: "Construction In-Balance & Reserves",
        title: "Construction In-Balance Formula Proof (Available Sources − Cost to Complete)",
        expectedValue: computedBalSurplus,
        actualValue: balSurplus,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Sources (${formatCreMoney(availSources, currency)}) − Cost to Complete (${formatCreMoney(effCtc, currency)}) = ${formatCreMoney(computedBalSurplus, currency)} vs Reported ${formatCreMoney(balSurplus, currency)}.`,
        refs: collectRefs("unfundedLoanAvailability", "remainingSponsorEquity", "inBalanceReserves", "costToComplete", "balancingSurplusDeficit"),
      });
    }
  }
  const effBalSurplus =
    computedBalSurplus !== undefined && balSurplus !== undefined
      ? Math.min(computedBalSurplus, balSurplus)
      : (balSurplus ?? computedBalSurplus);
  if (effBalSurplus !== undefined) {
    const tol = Math.min(hasExplicitMat ? moneyTol : 1_000, 1_000);
    const status: CreDebtCheckStatus = effBalSurplus < -tol ? "FAIL" : "PASS";
    addCheck({
      id: "CREDEBT-IN-BALANCE-GATE",
      kind: "CREDEBT_IN_BALANCE",
      sheetName: getRef("balancingSurplusDeficit")?.sheet ?? getRef("unfundedLoanAvailability")?.sheet ?? primarySheet,
      category: "Construction In-Balance & Reserves",
      title: "Construction Loan In-Balance Covenant Gate (Surplus >= 0 PASS, Deficiency < 0 CRITICAL FAIL)",
      expectedValue: 0,
      actualValue: effBalSurplus,
      variance: effBalSurplus,
      unit: "MONEY",
      currency,
      status,
      detail:
        status === "PASS"
          ? `IN BALANCE: Remaining committed funding covers Cost to Complete with ${formatCreMoney(effBalSurplus, currency)} cushion.`
          : `LOAN OUT OF BALANCE: Construction funding is short by ${formatCreMoney(Math.abs(effBalSurplus), currency)} — borrower balancing equity call required before next draw!`,
      refs: collectRefs("unfundedLoanAvailability", "remainingSponsorEquity", "costToComplete", "balancingSurplusDeficit"),
    });
  }

  let computedContPct: number | undefined;
  if (remCont !== undefined && remHard !== undefined && remHard > 0) {
    computedContPct = (remCont / remHard) * 100;
    if (contPct !== undefined) {
      const diff = contPct - computedContPct;
      addCheck({
        id: "CREDEBT-CONTINGENCY-PROOF",
        kind: "CREDEBT_IN_BALANCE",
        sheetName: getRef("contingencyPct")?.sheet ?? primarySheet,
        category: "Construction In-Balance & Reserves",
        title: "Hard Cost Contingency % Proof (Remaining Contingency / Remaining Hard Costs)",
        expectedValue: computedContPct,
        actualValue: contPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Contingency = ${computedContPct.toFixed(2)}% vs Reported ${contPct.toFixed(2)}%.`,
        refs: collectRefs("remainingContingency", "remainingHardCosts", "contingencyPct"),
      });
    }
  }
  const effContPct = computedContPct !== undefined && contPct !== undefined ? Math.min(computedContPct, contPct) : (contPct ?? computedContPct);
  if (effContPct !== undefined) {
    const status: CreDebtCheckStatus = effContPct < 2.0 ? "FAIL" : effContPct < minContingencyPct ? "WARNING" : "PASS";
    addCheck({
      id: "CREDEBT-CONTINGENCY-GATE",
      kind: "CREDEBT_IN_BALANCE",
      sheetName: getRef("contingencyPct")?.sheet ?? getRef("remainingContingency")?.sheet ?? primarySheet,
      category: "Construction In-Balance & Reserves",
      title: `Hard Cost Contingency Adequacy Gate (>= ${minContingencyPct.toFixed(1)}% PASS, non-overridable FAIL < 2.0%)`,
      expectedValue: minContingencyPct,
      actualValue: effContPct,
      variance: effContPct - minContingencyPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Remaining hard-cost contingency (${effContPct.toFixed(2)}%) clears >= ${minContingencyPct.toFixed(1)}% draw-audit benchmark.`
          : status === "WARNING"
            ? `WATCH: Remaining hard-cost contingency (${effContPct.toFixed(2)}%) is below ${minContingencyPct.toFixed(1)}% target.`
            : `CONTINGENCY EXHAUSTED: Remaining contingency (${effContPct.toFixed(2)}%) fell below 2.0% floor!`,
      refs: collectRefs("remainingContingency", "remainingHardCosts", "contingencyPct"),
    });
  }

  let computedIntResCov: number | undefined;
  if (fundedIntRes !== undefined && projInt !== undefined && projInt > 0) {
    computedIntResCov = (fundedIntRes / projInt) * 100;
    if (intResCovPct !== undefined) {
      const diff = intResCovPct - computedIntResCov;
      addCheck({
        id: "CREDEBT-INTRES-PROOF",
        kind: "CREDEBT_IN_BALANCE",
        sheetName: getRef("interestReserveCoveragePct")?.sheet ?? primarySheet,
        category: "Construction In-Balance & Reserves",
        title: "Interest Reserve Coverage Proof (Funded Interest Reserve / Projected Interest)",
        expectedValue: computedIntResCov,
        actualValue: intResCovPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `Funded (${formatCreMoney(fundedIntRes, currency)}) / Projected (${formatCreMoney(projInt, currency)}) = ${computedIntResCov.toFixed(2)}% vs Reported ${intResCovPct.toFixed(2)}%.`,
        refs: collectRefs("fundedInterestReserve", "projectedConstructionInterest", "interestReserveCoveragePct"),
      });
    }
  }
  const effIntResCov =
    computedIntResCov !== undefined && intResCovPct !== undefined
      ? Math.min(computedIntResCov, intResCovPct)
      : (intResCovPct ?? computedIntResCov);
  if (effIntResCov !== undefined) {
    const status: CreDebtCheckStatus = effIntResCov < 85.0 ? "FAIL" : effIntResCov < 100.0 ? "WARNING" : "PASS";
    addCheck({
      id: "CREDEBT-INTRES-GATE",
      kind: "CREDEBT_IN_BALANCE",
      sheetName: getRef("fundedInterestReserve")?.sheet ?? primarySheet,
      category: "Construction In-Balance & Reserves",
      title: "Construction Interest Reserve Sufficiency Gate (>= 100% PASS, FAIL < 85%)",
      expectedValue: 100.0,
      actualValue: effIntResCov,
      variance: effIntResCov - 100.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Interest reserve covers ${effIntResCov.toFixed(2)}% of projected construction carry.`
          : status === "WARNING"
            ? `WATCH: Interest reserve covers ${effIntResCov.toFixed(2)}% (< 100%) — replenishment may be required.`
            : `INTEREST RESERVE SHORTFALL: Funded reserve covers only ${effIntResCov.toFixed(2)}% (< 85% floor) of projected construction carry!`,
      refs: collectRefs("fundedInterestReserve", "projectedConstructionInterest", "interestReserveCoveragePct"),
    });
  }

  // ── 3. MEZZANINE INTERCREDITOR & BLENDED COST OF DEBT ──
  let computedBlendedRate: number | undefined;
  if (seniorLoan !== undefined && mezzLoan !== undefined && seniorRate !== undefined && mezzRate !== undefined && seniorLoan + mezzLoan > 0) {
    computedBlendedRate = (seniorLoan * seniorRate + mezzLoan * mezzRate) / (seniorLoan + mezzLoan);
    if (blendedRate !== undefined) {
      const diff = blendedRate - computedBlendedRate;
      addCheck({
        id: "CREDEBT-BLENDED-RATE-PROOF",
        kind: "CREDEBT_MEZZ_INTERCREDITOR",
        sheetName: getRef("blendedRatePct")?.sheet ?? primarySheet,
        category: "Capital Stack & Intercreditor",
        title: "Blended All-In Debt Rate Proof (Weighted Average Senior + Mezzanine)",
        expectedValue: computedBlendedRate,
        actualValue: blendedRate,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.15 ? "PASS" : "FAIL",
        detail: `Weighted Avg Rate = ${computedBlendedRate.toFixed(2)}% vs Reported ${blendedRate.toFixed(2)}%.`,
        refs: collectRefs("seniorLoanCommitment", "mezzanineLoanCommitment", "seniorRatePct", "mezzRatePct", "blendedRatePct"),
      });
    }
  }

  let computedMezzDscr: number | undefined;
  if (stabNoi !== undefined && seniorDs !== undefined && seniorDs >= 0 && mezzDs !== undefined && mezzDs > 0) {
    computedMezzDscr = (stabNoi - seniorDs) / mezzDs;
    if (mezzDscr !== undefined) {
      const diff = mezzDscr - computedMezzDscr;
      addCheck({
        id: "CREDEBT-MEZZ-DSCR-PROOF",
        kind: "CREDEBT_MEZZ_INTERCREDITOR",
        sheetName: getRef("mezzDscrX")?.sheet ?? primarySheet,
        category: "Capital Stack & Intercreditor",
        title: "Mezzanine Intercreditor DSCR Proof ((Stabilized NOI − Senior DS) / Mezz DS)",
        expectedValue: computedMezzDscr,
        actualValue: mezzDscr,
        variance: diff,
        unit: "X",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `Computed Mezz DSCR = ${computedMezzDscr.toFixed(2)}x vs Reported ${mezzDscr.toFixed(2)}x.`,
        refs: collectRefs("stabilizedNoi", "seniorDebtService", "mezzDebtService", "mezzDscrX"),
      });
    }
  }
  const effMezzDscr = computedMezzDscr !== undefined && mezzDscr !== undefined ? Math.min(computedMezzDscr, mezzDscr) : (mezzDscr ?? computedMezzDscr);
  if (effMezzDscr !== undefined) {
    const status: CreDebtCheckStatus = effMezzDscr < 1.0 ? "FAIL" : effMezzDscr < 1.1 ? "WARNING" : "PASS";
    addCheck({
      id: "CREDEBT-MEZZ-DSCR-GATE",
      kind: "CREDEBT_MEZZ_INTERCREDITOR",
      sheetName: getRef("mezzDscrX")?.sheet ?? primarySheet,
      category: "Capital Stack & Intercreditor",
      title: "Mezzanine Intercreditor Coverage Gate (>= 1.10x PASS, FAIL < 1.00x)",
      expectedValue: 1.1,
      actualValue: effMezzDscr,
      variance: effMezzDscr - 1.1,
      unit: "X",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Mezzanine cash flow coverage (${effMezzDscr.toFixed(2)}x) clears >= 1.10x intercreditor hurdle.`
          : status === "WARNING"
            ? `WATCH: Mezzanine coverage (${effMezzDscr.toFixed(2)}x) is tight (< 1.10x).`
            : `MEZZANINE PAYMENT DEFAULT RISK: Post-senior NOI covers only ${effMezzDscr.toFixed(2)}x (< 1.00x) of mezzanine debt service!`,
      refs: collectRefs("mezzDscrX", "stabilizedNoi", "seniorDebtService", "mezzDebtService"),
    });
  }

  // ── 4. CONSTRUCTION DRAW & COST-CATEGORY SCHEDULE ──
  let schedTotalBud: number | undefined;
  let schedTotalDrw: number | undefined;
  let schedTotalCur: number | undefined;
  let schedTotalRem: number | undefined;

  if (drawLines.length > 0) {
    const primaryIdx = drawLines[0]!.tableIdx;
    const distinctTables = new Set(drawLines.map((d) => d.tableIdx));
    const multiTbl = distinctTables.size > 1;
    if (multiTbl) warnings.push(`Multiple Construction Draw tables (${distinctTables.size}) detected; headline reconciliation scoped to primary table.`);
    const tid = (t: number) => (multiTbl ? `-T${t}` : "");

    const seen = new Set<string>();
    let dupIdx = 0;
    for (const d of drawLines) {
      const k = `${d.tableIdx}:${d.lineItem.toLowerCase()}`;
      if (seen.has(k)) {
        dupIdx++;
        addCheck({
          id: dupIdx === 1 ? `CREDEBT-DRAW-DUP${tid(d.tableIdx)}` : `CREDEBT-DRAW-DUP-${dupIdx}${tid(d.tableIdx)}`,
          kind: "CREDEBT_DRAW_SCHEDULE",
          sheetName: d.refs.revisedBudget?.sheet ?? primarySheet,
          category: "Construction Draw Schedule",
          title: `Duplicate Cost Line in Draw Schedule (${d.lineItem})`,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Line item "${d.lineItem}" appears multiple times in the same construction draw schedule.`,
          refs: [d.refs.revisedBudget, d.refs.drawnToDate].filter(Boolean) as CreDebtCellRef[],
        });
      }
      seen.add(k);

      if (d.revisedBudget !== undefined && d.revisedBudget < 0) {
        addCheck({
          id: `CREDEBT-DRAW-NEG-BUD-${d.row}${tid(d.tableIdx)}`,
          kind: "CREDEBT_DRAW_SCHEDULE",
          sheetName: d.refs.revisedBudget?.sheet ?? primarySheet,
          category: "Construction Draw Schedule",
          title: `Negative Revised Budget — ${d.lineItem}`,
          expectedValue: 0,
          actualValue: d.revisedBudget,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Line "${d.lineItem}" reports negative revised budget (${formatCreMoney(d.revisedBudget, currency)}).`,
          refs: d.refs.revisedBudget ? [d.refs.revisedBudget] : [],
        });
      }
      if (d.drawnToDate !== undefined && d.drawnToDate < 0) {
        addCheck({
          id: `CREDEBT-DRAW-NEG-DRW-${d.row}${tid(d.tableIdx)}`,
          kind: "CREDEBT_DRAW_SCHEDULE",
          sheetName: d.refs.drawnToDate?.sheet ?? primarySheet,
          category: "Construction Draw Schedule",
          title: `Negative Drawn-to-Date — ${d.lineItem}`,
          expectedValue: 0,
          actualValue: d.drawnToDate,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Line "${d.lineItem}" reports negative drawn-to-date (${formatCreMoney(d.drawnToDate, currency)}).`,
          refs: d.refs.drawnToDate ? [d.refs.drawnToDate] : [],
        });
      }
      if (d.currentDraw !== undefined && d.currentDraw < 0) {
        addCheck({
          id: `CREDEBT-DRAW-NEG-CUR-${d.row}${tid(d.tableIdx)}`,
          kind: "CREDEBT_DRAW_SCHEDULE",
          sheetName: d.refs.currentDraw?.sheet ?? primarySheet,
          category: "Construction Draw Schedule",
          title: `Negative Current Draw Request — ${d.lineItem}`,
          expectedValue: 0,
          actualValue: d.currentDraw,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Line "${d.lineItem}" reports negative current draw request (${formatCreMoney(d.currentDraw, currency)}).`,
          refs: d.refs.currentDraw ? [d.refs.currentDraw] : [],
        });
      }
      if (d.remainingCost !== undefined && d.remainingCost < -moneyTol) {
        addCheck({
          id: `CREDEBT-DRAW-OVERDRAWN-${d.row}${tid(d.tableIdx)}`,
          kind: "CREDEBT_DRAW_SCHEDULE",
          sheetName: d.refs.remainingCost?.sheet ?? primarySheet,
          category: "Construction Draw Schedule",
          title: `Overdrawn Line Item — ${d.lineItem}`,
          expectedValue: 0,
          actualValue: d.remainingCost,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Line "${d.lineItem}" is overdrawn with negative remaining cost (${formatCreMoney(d.remainingCost, currency)}) — budget reallocation required.`,
          refs: [d.refs.revisedBudget, d.refs.drawnToDate, d.refs.remainingCost].filter(Boolean) as CreDebtCellRef[],
        });
      }
      if (d.retainagePct !== undefined && (d.retainagePct < 0 || d.retainagePct > 25)) {
        addCheck({
          id: `CREDEBT-DRAW-RETAIN-RANGE-${d.row}${tid(d.tableIdx)}`,
          kind: "CREDEBT_DRAW_SCHEDULE",
          sheetName: d.refs.revisedBudget?.sheet ?? primarySheet,
          category: "Construction Draw Schedule",
          title: `Out-of-Range Retainage % — ${d.lineItem}`,
          expectedValue: 10,
          actualValue: d.retainagePct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Line "${d.lineItem}" reports Retainage % of ${d.retainagePct.toFixed(2)}% (expected within [0%, 25%]).`,
          refs: d.refs.revisedBudget ? [d.refs.revisedBudget] : [],
        });
      }

      if (d.revisedBudget !== undefined && d.drawnToDate !== undefined && d.remainingCost !== undefined) {
        const expRem = d.revisedBudget - d.drawnToDate;
        const diff = d.remainingCost - expRem;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(d.revisedBudget) * 0.005);
        addCheck({
          id: `CREDEBT-DRAW-REM-${d.row}${tid(d.tableIdx)}`,
          kind: "CREDEBT_DRAW_SCHEDULE",
          sheetName: d.refs.remainingCost?.sheet ?? primarySheet,
          category: "Construction Draw Schedule",
          title: `Line Remaining Cost Proof — ${d.lineItem}`,
          expectedValue: expRem,
          actualValue: d.remainingCost,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Budget (${formatCreMoney(d.revisedBudget, currency)}) − Drawn (${formatCreMoney(d.drawnToDate, currency)}) = ${formatCreMoney(expRem, currency)} vs Reported ${formatCreMoney(d.remainingCost, currency)}.`,
          refs: [d.refs.revisedBudget, d.refs.drawnToDate, d.refs.remainingCost].filter(Boolean) as CreDebtCellRef[],
        });
      }

      if (d.revisedBudget !== undefined && d.revisedBudget > 0 && d.drawnToDate !== undefined && d.pctComplete !== undefined) {
        const expPct = (d.drawnToDate / d.revisedBudget) * 100;
        const diff = d.pctComplete - expPct;
        addCheck({
          id: `CREDEBT-DRAW-PCT-${d.row}${tid(d.tableIdx)}`,
          kind: "CREDEBT_DRAW_SCHEDULE",
          sheetName: d.refs.drawnToDate?.sheet ?? primarySheet,
          category: "Construction Draw Schedule",
          title: `Line % Complete Proof — ${d.lineItem}`,
          expectedValue: expPct,
          actualValue: d.pctComplete,
          variance: diff,
          unit: "PCT",
          currency,
          status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
          detail: `Drawn / Budget = ${expPct.toFixed(1)}% vs Reported ${d.pctComplete.toFixed(1)}%.`,
          refs: [d.refs.revisedBudget, d.refs.drawnToDate].filter(Boolean) as CreDebtCellRef[],
        });
      }
    }

    const pRows = drawLines.filter((d) => d.tableIdx === primaryIdx);
    if (pRows.some((r) => r.revisedBudget !== undefined)) schedTotalBud = pRows.reduce((a, r) => a + (r.revisedBudget ?? 0), 0);
    if (pRows.some((r) => r.drawnToDate !== undefined)) schedTotalDrw = pRows.reduce((a, r) => a + (r.drawnToDate ?? 0), 0);
    if (pRows.some((r) => r.currentDraw !== undefined)) schedTotalCur = pRows.reduce((a, r) => a + (r.currentDraw ?? 0), 0);
    if (pRows.some((r) => r.remainingCost !== undefined)) schedTotalRem = pRows.reduce((a, r) => a + (r.remainingCost ?? 0), 0);

    for (const ft of footings) {
      const slice = drawLines.slice(ft.start, ft.end);
      const checkFt = (ef: ExtractedField | undefined, sumVal: number, suf: string, label: string) => {
        if (!ef) return;
        const diff = ef.value - sumVal;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(sumVal) * 0.005);
        addCheck({
          id: `CREDEBT-DRAW-FOOT-${suf}${tid(ft.tableIdx)}`,
          kind: "CREDEBT_DRAW_SCHEDULE",
          sheetName: ft.sheet,
          category: "Construction Draw Schedule",
          title: `Draw Schedule ${label} Footing Proof`,
          expectedValue: sumVal,
          actualValue: ef.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of ${label} (${formatCreMoney(sumVal, currency)}) vs Total Row (${formatCreMoney(ef.value, currency)}).`,
          refs: [ef.ref],
        });
      };
      checkFt(ft.budget, slice.reduce((a, r) => a + (r.revisedBudget ?? 0), 0), "BUD", "Revised Budget");
      checkFt(ft.drawn, slice.reduce((a, r) => a + (r.drawnToDate ?? 0), 0), "DRW", "Drawn to Date");
      checkFt(ft.currentDraw, slice.reduce((a, r) => a + (r.currentDraw ?? 0), 0), "CUR", "Current Draw");
      checkFt(ft.remaining, slice.reduce((a, r) => a + (r.remainingCost ?? 0), 0), "REM", "Remaining Cost");
    }

    if (schedTotalBud !== undefined && totalCost !== undefined) {
      const diff = schedTotalBud - totalCost;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(totalCost) * 0.005);
      addCheck({
        id: "CREDEBT-DRAW-HEADLINE-BUD",
        kind: "CREDEBT_DRAW_SCHEDULE",
        sheetName: pRows[0]?.refs.revisedBudget?.sheet ?? primarySheet,
        category: "Construction Draw Schedule",
        title: "Draw Schedule Total Budget Reconciles to Headline Total Project Cost",
        expectedValue: totalCost,
        actualValue: schedTotalBud,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Draw Schedule Budget (${formatCreMoney(schedTotalBud, currency)}) vs Headline Project Cost (${formatCreMoney(totalCost, currency)}).`,
        refs: collectRefs("totalProjectCost"),
      });
    }
    if (schedTotalDrw !== undefined && incurred !== undefined) {
      const diff = schedTotalDrw - incurred;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(incurred) * 0.005);
      addCheck({
        id: "CREDEBT-DRAW-HEADLINE-DRW",
        kind: "CREDEBT_DRAW_SCHEDULE",
        sheetName: pRows[0]?.refs.drawnToDate?.sheet ?? primarySheet,
        category: "Construction Draw Schedule",
        title: "Draw Schedule Drawn-to-Date Reconciles to Headline Costs Incurred",
        expectedValue: incurred,
        actualValue: schedTotalDrw,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Draw Schedule Drawn (${formatCreMoney(schedTotalDrw, currency)}) vs Headline Costs Incurred (${formatCreMoney(incurred, currency)}).`,
        refs: collectRefs("costsIncurredToDate"),
      });
    }
    if (schedTotalRem !== undefined && effCtc !== undefined) {
      const diff = schedTotalRem - effCtc;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(effCtc) * 0.005);
      addCheck({
        id: "CREDEBT-DRAW-HEADLINE-REM",
        kind: "CREDEBT_DRAW_SCHEDULE",
        sheetName: pRows[0]?.refs.remainingCost?.sheet ?? primarySheet,
        category: "Construction Draw Schedule",
        title: "Draw Schedule Remaining Cost Reconciles to Headline Cost to Complete",
        expectedValue: effCtc,
        actualValue: schedTotalRem,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Draw Schedule Remaining (${formatCreMoney(schedTotalRem, currency)}) vs Headline Cost to Complete (${formatCreMoney(effCtc, currency)}).`,
        refs: collectRefs("costToComplete"),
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
      (c.kind === "CREDEBT_EVAL_ERROR" ||
        c.id === "CREDEBT-IN-BALANCE-GATE" ||
        c.id === "CREDEBT-LTC-GATE" ||
        c.id === "CREDEBT-LTV-GATE" ||
        c.id === "CREDEBT-DEBT-YIELD-GATE" ||
        c.id === "CREDEBT-DSCR-GATE" ||
        c.id === "CREDEBT-SPONSOR-EQUITY-GATE" ||
        c.id === "CREDEBT-CONTINGENCY-GATE" ||
        c.id === "CREDEBT-INTRES-GATE" ||
        c.id === "CREDEBT-MEZZ-DSCR-GATE" ||
        c.id.endsWith("-PROOF") ||
        c.id.endsWith("-BRIDGE") ||
        c.id.endsWith("-NEG") ||
        c.id.endsWith("-NONPOS") ||
        c.id.endsWith("-RANGE") ||
        c.id.startsWith("CREDEBT-DRAW-")),
  );

  let creDebtScore = totalChecks === 0 ? 0 : Math.round(((passCount + warningCount * 0.6) / totalChecks) * 100);
  if (hasCritical && creDebtScore > 55) creDebtScore = 55;
  creDebtScore = Math.max(0, Math.min(100, creDebtScore));

  const creDebtGrade: CreDebtMetrics["creDebtGrade"] =
    creDebtScore >= 95 ? "A+" : creDebtScore >= 85 ? "A" : creDebtScore >= 75 ? "B" : creDebtScore >= 65 ? "C" : creDebtScore >= 50 ? "D" : "F";
  const overallStatus: CreDebtAuditReport["overallStatus"] =
    totalChecks === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  if (totalChecks === 0) warnings.push("CRE Debt / Construction anchors were detected, but insufficient paired metrics were present to run deterministic proofs.");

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
      totalProjectCost: totalCost,
      seniorLoanCommitment: seniorLoan,
      mezzanineLoanCommitment: mezzLoan,
      totalDebtCommitment: effTotalDebt,
      sponsorEquityCommitment: sponsorEq,
      ltcPct: ltcPct ?? computedLtc,
      seniorLtcPct: seniorLtcPct ?? computedSeniorLtc,
      sponsorEquityPct: sponsorEqPct ?? computedSponsorEqPct,
      stabilizedNoi: stabNoi,
      exitCapRatePct: exitCap,
      stabilizedValue: effStabVal,
      stabilizedLtvPct: stabLtvPct ?? computedLtv,
      debtYieldPct: debtYieldPct ?? computedDy,
      annualDebtService: effAnnDs,
      seniorDebtService: seniorDs,
      mezzDebtService: mezzDs,
      stabilizedDscrX: stabDscr ?? computedDscr,
      mezzDscrX: mezzDscr ?? computedMezzDscr,
      seniorRatePct: seniorRate,
      mezzRatePct: mezzRate,
      blendedRatePct: blendedRate ?? computedBlendedRate,
      costsIncurredToDate: incurred,
      costToComplete: effCtc,
      unfundedLoanAvailability: unfundedLoan,
      remainingSponsorEquity: remEq,
      inBalanceReserves: balReserves,
      balancingSurplusDeficit: balSurplus ?? computedBalSurplus,
      remainingHardCosts: remHard,
      remainingContingency: remCont,
      contingencyPct: contPct ?? computedContPct,
      fundedInterestReserve: fundedIntRes,
      projectedConstructionInterest: projInt,
      interestReserveCoveragePct: intResCovPct ?? computedIntResCov,
      drawLineCount: overallStatus === "INCOMPLETE" ? 0 : drawLines.length,
      scheduleTotalBudget: schedTotalBud,
      scheduleTotalDrawn: schedTotalDrw,
      scheduleTotalCurrentDraw: schedTotalCur,
      scheduleTotalRemaining: schedTotalRem,
      creDebtScore,
      creDebtGrade,
    },
    checks,
    drawLines: overallStatus === "INCOMPLETE" ? [] : drawLines,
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

export function renderCreDebtConstructionMarkdown(
  report: CreDebtAuditReport,
  engagement?: { clientName?: string; engagementPeriod?: string; periodLabel?: string; preparedBy?: string; reviewer?: string },
): string {
  const m = report.metrics;
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const periodStr = engagement?.engagementPeriod ?? engagement?.periodLabel;
  const lines: string[] = [
    `# Crossfoot Institutional CRE Debt, Construction Loan & Mezzanine Drawdown Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${report.version} (Enterprise Super-Engine #41 · 1,760 Canonical Functions!)`,
    `- **Source:** ${escMdCodeSpan(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
  ];
  if (engagement?.clientName) lines.push(`- **Sponsor / Asset:** ${escMdInline(engagement.clientName)}`);
  if (periodStr) lines.push(`- **Draw Period:** ${escMdInline(periodStr)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMdInline(engagement.reviewer)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.creDebtScore}/100 (${m.creDebtGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Construction Loan, Capital Stack & In-Balance Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Total Project Cost / Senior / Mezz / Sponsor Equity | ${formatCreMoney(m.totalProjectCost, m.currency)} / ${formatCreMoney(m.seniorLoanCommitment, m.currency)} / ${formatCreMoney(m.mezzanineLoanCommitment, m.currency)} / ${formatCreMoney(m.sponsorEquityCommitment, m.currency)} |`,
    `| Whole-Loan LTC / Stabilized LTV / Debt Yield / Stabilized DSCR | ${fp(m.ltcPct)} / ${fp(m.stabilizedLtvPct)} / ${fp(m.debtYieldPct)} / ${fx(m.stabilizedDscrX)} |`,
    `| Stabilized NOI / Exit Cap Rate / As-Stabilized Value | ${formatCreMoney(m.stabilizedNoi, m.currency)} / ${fp(m.exitCapRatePct)} / ${formatCreMoney(m.stabilizedValue, m.currency)} |`,
    `| Cost to Complete / Unfunded Loan / In-Balance Surplus | ${formatCreMoney(m.costToComplete, m.currency)} / ${formatCreMoney(m.unfundedLoanAvailability, m.currency)} / ${formatCreMoney(m.balancingSurplusDeficit, m.currency)} |`,
    `| Hard-Cost Contingency / Interest Reserve Coverage / Blended Rate / Mezz DSCR | ${fp(m.contingencyPct)} / ${fp(m.interestReserveCoveragePct)} / ${fp(m.blendedRatePct)} / ${fx(m.mezzDscrX)} |`,
    "",
  );
  if (report.drawLines.length > 0) {
    lines.push(
      "## Construction Draw & Cost-Category Schedule",
      "",
      "| Cost Line | Category | Revised Budget | Drawn to Date | Current Draw | Remaining | % Complete | Retainage |",
      "|---|---|---:|---:|---:|---:|---:|---:|",
    );
    for (const d of report.drawLines) {
      lines.push(
        `| ${escMdInline(d.lineItem)} | ${escMdInline(d.costCategory ?? "—")} | ${formatCreMoney(d.revisedBudget, m.currency)} | ${formatCreMoney(d.drawnToDate, m.currency)} | ${formatCreMoney(d.currentDraw, m.currency)} | ${formatCreMoney(d.remainingCost, m.currency)} | ${fp(d.pctComplete)} | ${fp(d.retainagePct)} |`,
      );
    }
    lines.push("");
  }
  lines.push(
    "## Deterministic Construction Loan & Mezzanine Proofs",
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

/**
 * Crossfoot v4.1.0 — Institutional ASC 326 / IFRS 9 CECL Allowance for Credit Losses,
 * Accounts Receivable Aging Loss-Rate Matrix, Provision Expense, Write-Offs,
 * Recoveries & Net Realizable AR Rollforward Audit Engine (Round 31 Hardened: RT31-01 .. RT31-18)!
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type CeclCheckKind =
  | "CECL_AGING_BUCKET_SUM_PROOF"
  | "CECL_EXPECTED_LOSS_MATRIX_PROOF"
  | "CECL_ALLOWANCE_ROLLFORWARD_PROOF"
  | "CECL_NET_AR_PROOF"
  | "CECL_EVAL_ERROR";

export type CeclCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface CeclCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface CeclAuditCheck {
  id: string;
  kind: CeclCheckKind;
  sheet?: string;
  period?: string;
  title: string;
  status: CeclCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: CeclCellRef[];
}

export interface CeclPeriodSnapshot {
  period: string;
  periodIndex: number;
  agingCurrent?: number;
  aging1To30?: number;
  aging31To60?: number;
  aging61To90?: number;
  aging91To120?: number;
  agingOver90?: number;
  rateCurrent?: number;
  rate1To30?: number;
  rate31To60?: number;
  rate61To90?: number;
  rate91To120?: number;
  rateOver90?: number;
  begGrossAr?: number;
  grossAr?: number;
  begNetAr?: number;
  netAr?: number;
  begAllowance?: number;
  creditLossProvision?: number;
  writeOffs?: number;
  recoveries?: number;
  fxAcqAllowance?: number;
  requiredAllowance?: number;
  endAllowance?: number;
  refs: CeclCellRef[];
}

export interface CeclSummaryMetrics {
  standardLabel: "ASC 326 / IFRS 9";
  periodCount: number;
  latestPeriod?: string;
  latestGrossAr?: number;
  latestEndAllowance?: number;
  latestNetAr?: number;
  latestProvisionExpense?: number;
  latestWriteOffs?: number;
  latestAllowanceCoveragePct?: number;
  latestPastDue90PlusPct?: number;
}

export interface CeclAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  sheetEvaluated?: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: CeclSummaryMetrics;
  schedule: CeclPeriodSnapshot[];
  checks: CeclAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface CeclAuditOptions {
  materiality?: number;
}

type CeclSeriesKey =
  | "AGING_CURRENT"
  | "AGING_1_30"
  | "AGING_31_60"
  | "AGING_61_90"
  | "AGING_91_120"
  | "AGING_OVER_90"
  | "RATE_CURRENT"
  | "RATE_1_30"
  | "RATE_31_60"
  | "RATE_61_90"
  | "RATE_91_120"
  | "RATE_OVER_90"
  | "BEG_GROSS_AR"
  | "GROSS_AR"
  | "BEG_NET_AR"
  | "NET_AR"
  | "BEG_ALLOWANCE"
  | "PROVISION_EXPENSE"
  | "WRITE_OFFS"
  | "RECOVERIES"
  | "FX_ACQ_ALLOWANCE"
  | "REQUIRED_ALLOWANCE"
  | "END_ALLOWANCE";

type PeriodGranularity = "MONTH" | "QUARTER" | "HALF" | "YEAR" | "GENERIC";
type CeclSectionHint = "DEFAULT" | "AGING_BALANCES" | "LOSS_RATES" | "ROLLFORWARD";

interface ExtractedCeclCell {
  value: number;
  rawNumber: number;
  scale: number;
  isPercentFmt: boolean;
  isBpsLabel: boolean;
  label: string;
  ref: CeclCellRef;
  extraRefs?: CeclCellRef[];
}

const EXCEL_ERROR_LITERAL_RE =
  /^#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A!?|NULL!|CALC!|SPILL!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/i;

const SHEET_STRONG_CECL_HINT_RE =
  /\b(asc\s*326|ifrs\s*9|cecl|expected\s+credit\s+loss|allowance\s+for\s+(?:credit\s+losses|doubtful\s+accounts)|ar\s+aging|a\/r\s+aging|receivables?\s+aging|bad\s+debt\s+(?:reserve|rollforward|sched|allowance)|credit\s+loss\s+(?:reserve|rollforward|sched|matrix))\b/i;

const PCT_KEYS = new Set<CeclSeriesKey>([
  "RATE_CURRENT",
  "RATE_1_30",
  "RATE_31_60",
  "RATE_61_90",
  "RATE_91_120",
  "RATE_OVER_90",
]);

const DEDICATED_CECL_KEYS = new Set<CeclSeriesKey>([
  "AGING_CURRENT",
  "AGING_1_30",
  "AGING_31_60",
  "AGING_61_90",
  "AGING_91_120",
  "AGING_OVER_90",
  "RATE_CURRENT",
  "RATE_1_30",
  "RATE_31_60",
  "RATE_61_90",
  "RATE_91_120",
  "RATE_OVER_90",
  "GROSS_AR",
  "BEG_ALLOWANCE",
  "WRITE_OFFS",
  "RECOVERIES",
  "REQUIRED_ALLOWANCE",
  "END_ALLOWANCE",
]);

function normLabel(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function currencySymbol(currency: string): string {
  if (currency === "EUR") return "€";
  if (currency === "GBP") return "£";
  return "$";
}

function formatMoney(val: number, currency = "USD"): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(val);
  const sign = val < 0 && abs >= 0.005 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function formatMoneyExact(val: number, currency = "USD"): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(val);
  const sign = val < 0 && abs >= 1e-6 ? "-" : "";
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function formatMoneyPair(expected: number, actual: number, currency: string, isFail: boolean): [string, string] {
  const fe = formatMoney(expected, currency);
  const fa = formatMoney(actual, currency);
  if (isFail && fe === fa) return [formatMoneyExact(expected, currency), formatMoneyExact(actual, currency)];
  return [fe, fa];
}

function formatPct(val: number): string {
  return `${(val * 100).toFixed(2)}%`;
}

function mdEsc(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

function isErrorVal(v: unknown): string | null {
  if (typeof v === "string" && EXCEL_ERROR_LITERAL_RE.test(v.trim())) return v.trim().toUpperCase();
  return null;
}

function detectDollarScale(bannerText: string): number {
  const lower = bannerText.toLowerCase();
  if (/\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:billions?|bn|b)|in\s+billions?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+billions?\b/.test(lower)) {
    return 1_000_000_000;
  }
  if (/\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:millions?|mm|m)|in\s+millions?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+millions?\b/.test(lower)) {
    return 1_000_000;
  }
  if (/\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:thousands?|000'?s?|k)|in\s+thousands?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+thousands?\b/.test(lower)) {
    return 1_000;
  }
  return 1;
}

function detectSheetCurrency(bannerText: string): string {
  if (/\bEUR\b|€/.test(bannerText)) return "EUR";
  if (/\bGBP\b|£/.test(bannerText)) return "GBP";
  return "USD";
}

function getPeriodGranularity(raw: string): PeriodGranularity | null {
  const s = normLabel(raw);
  if (!s) return null;
  if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s-]+\d{2,4}$/i.test(s)) return "MONTH";
  if (/^(?:month|mo|m)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "MONTH";
  if (/^q[1-4](?:\s*['’]?\d{2,4}|\s+fy\d{2,4})?$/i.test(s) || /^(?:q|qtr|quarter)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "QUARTER";
  if (/^(?:h[12]|ytd)(?:\s*['’]?\d{2,4}|\s+fy\d{2,4})?$/i.test(s)) return "HALF";
  if (/^(?:fy\s*)?(?:19|20)\d{2}[ae]?$/i.test(s) || /^(?:year|yr|fy)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "YEAR";
  if (/^(?:period|per|segment|portfolio|region|entity)\s*#?\s*[a-z0-9-]+$/i.test(s)) return "GENERIC";
  return null;
}

function isTotalHeader(raw: string): boolean {
  const s = normLabel(raw).toLowerCase();
  return /^(?:grand\s+total|sub[\s-]?total|total(?:\s+(?:all|ar|receivables?|portfolio))?|consolidated|(?:fy\s*)?20\d{2}\s+total)$/.test(s);
}

function isCrossSectionalHeader(raw: string): boolean {
  return /^(?:segment|portfolio|region|entity|customer|division|channel)\b/i.test(normLabel(raw));
}

const MONTH_IDX: Record<string, number> = {
  jan: 1, january: 1, feb: 2, february: 2, mar: 3, march: 3, apr: 4, april: 4,
  may: 5, jun: 6, june: 6, jul: 7, july: 7, aug: 8, august: 8,
  sep: 9, sept: 9, september: 9, oct: 10, october: 10, nov: 11, november: 11, dec: 12, december: 12,
};

/** RT31-14: Support FY YYYY, Q[1-4] (FY)YYYY, YYYY Q[1-4], H[12] (FY)YYYY, and Month YYYY/YY! */
function extractChronoKey(raw: string): number | null {
  const s = normLabel(raw);
  const ym = /^(?:fy\s*)?(19\d{2}|20\d{2})[ae]?$/i.exec(s);
  if (ym) return Number(ym[1]!) * 100;
  const qm = /^q([1-4])\s*(?:fy\s*)?['’]?(20\d{2}|\d{2})$/i.exec(s);
  if (qm) {
    const yr = qm[2]!.length === 2 ? 2000 + Number(qm[2]!) : Number(qm[2]!);
    return yr * 100 + Number(qm[1]!) * 3;
  }
  const qm2 = /^(?:fy\s*)?(20\d{2})\s*q([1-4])$/i.exec(s);
  if (qm2) return Number(qm2[1]!) * 100 + Number(qm2[2]!) * 3;
  const hm = /^h([12])\s*(?:fy\s*)?['’]?(20\d{2}|\d{2})$/i.exec(s);
  if (hm) {
    const yr = hm[2]!.length === 2 ? 2000 + Number(hm[2]!) : Number(hm[2]!);
    return yr * 100 + Number(hm[1]!) * 6;
  }
  const mm = /^([a-z]+)[\s-]+['’]?(20\d{2}|\d{2})$/i.exec(s);
  if (mm) {
    const mo = MONTH_IDX[mm[1]!.toLowerCase()];
    if (mo) {
      const yr = mm[2]!.length === 2 ? 2000 + Number(mm[2]!) : Number(mm[2]!);
      return yr * 100 + mo;
    }
  }
  return null;
}

function getNumericFromCell(cell: XlsxCellModel): number | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  return null;
}

function getErrorFromCell(cell: XlsxCellModel): string | null {
  const lit = isErrorVal(cell.evaluatedValue) ?? isErrorVal(cell.cachedValue);
  if (lit) return lit;
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && v.trim()) return v.trim();
  return null;
}

function getHeaderLabelFromCell(cell: XlsxCellModel): string | null {
  const s = getStringFromCell(cell);
  if (s) return s;
  const n = getNumericFromCell(cell);
  if (n !== null && Number.isInteger(n) && n >= 1990 && n <= 2100) return String(n);
  return null;
}

/** RT31-01: Honor cell.isPercentFmt AND strip quoted/escaped literals from custom numFmt! */
function isPercentFormat(fmt?: string): boolean {
  if (!fmt) return false;
  const cleaned = fmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function isBpsRateLabel(rawLabel: string): boolean {
  return /\b(?:bps|basis\s+points?)\b/i.test(rawLabel);
}

function detectSectionHint(rawLabel: string): CeclSectionHint | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;
  const hasRates = /\b(expected\s+(?:credit\s+)?loss\s+rates?|cecl\s+loss\s+rates?|loss\s+rate\s+matrix|default\s+rates?|reserve\s+rates?)\b/.test(s);
  const hasAging = /\b(ar\s+aging|a\/r\s+aging|accounts?\s+receivable\s+aging|receivables?\s+aging|aging\s+buckets?|aging\s+schedule)\b/.test(s);
  // RT31-05: Combined "AR Aging and Expected Loss Rate Matrix" banner MUST NOT poison dollar columns into LOSS_RATES!
  if (hasRates && hasAging) return null;
  if (hasRates) return "LOSS_RATES";
  if (/\b(allowance\s+(?:rollforward|for\s+credit\s+losses\s+rollforward|activity)|credit\s+loss\s+rollforward|bad\s+debt\s+rollforward)\b/.test(s)) {
    return "ROLLFORWARD";
  }
  if (hasAging) return "AGING_BALANCES";
  return null;
}

function classifyCeclLabel(rawLabel: string, sectionHint: CeclSectionHint): CeclSeriesKey | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;

  // RT31-07: Exclude aging mix/share/concentration (% of Total) & BS cash lines, WITHOUT dropping "Non-Cash Credit Loss Provision" or "Cash Recoveries"!
  if (
    /\b(dso|days\s+sales|revenue|net\s+sales|inventory|pp\s*&\s*e|goodwill|accounts?\s+payable|deferred\s+tax|growth|yoy|qoq|coverage\s+ratio|aging\s+mix|bucket\s+mix|share\s+of|concentration|distribution)\b|%\s+of\s+(?:ar|gross|total|portfolio|receivables?|loans?)|\bcash\s*(?:&|and)?\s*(?:equivalents?|balance|on\s+hand)\b|^cash$/.test(
      s,
    )
  ) {
    return null;
  }

  // ── 1. Explicit Allowance / Write-Offs / Recoveries / Provision / Net AR / Gross AR FIRST (RT31-07: prevents "Write-Offs 90+ Days" from mapping to AGING_OVER_90!) ──
  if (/\b(write[\s-]?offs?|charge[\s-]?offs?|uncollectible\s+accounts?\s+written[\s-]?off)\b/.test(s)) {
    return "WRITE_OFFS";
  }
  if (/\b(recover(?:y|ies))\b/.test(s)) {
    return "RECOVERIES";
  }
  if (/\b(credit\s+loss\s+provision|provision\s+for\s+(?:credit\s+losses|doubtful\s+accounts|bad\s+debts?)|bad\s+debt\s+expense|cecl\s+provision|ecl\s+provision)\b/.test(s)) {
    return "PROVISION_EXPENSE";
  }
  if (/\b(required\s+(?:cecl\s+|ecl\s+)?(?:allowance|reserve)|indicated\s+(?:cecl\s+)?(?:allowance|reserve)|expected\s+credit\s+loss\s+allowance\s+required)\b/.test(s)) {
    return "REQUIRED_ALLOWANCE";
  }
  if (
    /\b(net\s+(?:accounts?\s+receivable|trade\s+receivables?|ar|a\/r)|(?:accounts?\s+receivable|trade\s+receivables?|ar|a\/r),?\s*net(?:\s+of\s+allowance)?)\b/.test(
      s,
    )
  ) {
    if (/\b(beg(?:inning)?|opening)\b/.test(s)) return "BEG_NET_AR";
    return "NET_AR";
  }
  if (/\b(gross\s+(?:accounts?\s+receivable|trade\s+receivables?|ar|a\/r)|total\s+(?:gross\s+)?(?:accounts?\s+receivable|trade\s+receivables?|ar|a\/r)|(?:accounts?\s+receivable|trade\s+receivables?),?\s*gross)\b/.test(s)) {
    if (/\b(beg(?:inning)?|opening)\b/.test(s)) return "BEG_GROSS_AR";
    return "GROSS_AR";
  }

  // ── 2. Aging Loss Rates (explicit rate/%/bps indicator OR LOSS_RATES section!) ──
  const isRateLabel =
    /\b(loss\s+rate|cecl\s+rate|ecl\s+rate|reserve\s+rate|default\s+rate|rate|bps|basis\s+points?)\b|%/.test(s) ||
    sectionHint === "LOSS_RATES";
  if (isRateLabel) {
    if (
      /\b(current|not\s+past\s+due|0\s*days?)\b/.test(s) &&
      !/(?:1\s*[-–to]+\s*30|31\s*[-–to]+\s*60|61\s*[-–to]+\s*90|90\s*\+|91\s*[-–to]+\s*120|120\s*\+|over\s+90|91\s*\+)/.test(s)
    ) {
      return "RATE_CURRENT";
    }
    if (/\b(1\s*[-–to]+\s*30|0\s*[-–to]+\s*30)\s*(?:days?|d)?\b/.test(s)) return "RATE_1_30";
    if (/\b(31\s*[-–to]+\s*60|30\s*[-–to]+\s*60)\s*(?:days?|d)?\b/.test(s)) return "RATE_31_60";
    if (/\b(61\s*[-–to]+\s*90|60\s*[-–to]+\s*90)\s*(?:days?|d)?\b/.test(s)) return "RATE_61_90";
    // RT31-07: Distinct 91-120d bucket vs 120+/90+ bucket!
    if (/\b(?:90|91)\s*[-–to]+\s*120\s*(?:days?|d)?\b/.test(s)) return "RATE_91_120";
    if (/(?:\b(?:90|91|120|121|180)\s*\+|>\s*(?:90|120|180)|\bover\s+(?:90|120|180))(?:\s*(?:days?|d))?/i.test(s)) {
      return "RATE_OVER_90";
    }
  }

  // ── 3. Aging Bucket Balances ($) ──
  if (!isRateLabel) {
    if (/\b(current\s+(?:ar|a\/r|receivables?|balance)|not\s+past\s+due|^current$)\b/.test(s)) {
      if (sectionHint === "AGING_BALANCES" || /\b(ar|a\/r|receivables?|not\s+past\s+due)\b/.test(s) || /^current$/i.test(s)) {
        if (!/\b(tax|assets?|liab|portion|debt|ratio|lease)\b/.test(s)) return "AGING_CURRENT";
      }
    }
    if (/\b(1\s*[-–to]+\s*30|0\s*[-–to]+\s*30)\s*(?:days?|d)(?:\s+past\s+due)?\b/.test(s) || /^(?:1\s*[-–]\s*30)$/i.test(s)) {
      return "AGING_1_30";
    }
    if (/\b(31\s*[-–to]+\s*60|30\s*[-–to]+\s*60)\s*(?:days?|d)(?:\s+past\s+due)?\b/.test(s) || /^(?:31\s*[-–]\s*60)$/i.test(s)) {
      return "AGING_31_60";
    }
    if (/\b(61\s*[-–to]+\s*90|60\s*[-–to]+\s*90)\s*(?:days?|d)(?:\s+past\s+due)?\b/.test(s) || /^(?:61\s*[-–]\s*90)$/i.test(s)) {
      return "AGING_61_90";
    }
    // RT31-07: Support 6-bucket schedules with 91-120 Days + 120+ Days!
    if (/\b(?:90|91)\s*[-–to]+\s*120\s*(?:days?|d)?(?:\s+past\s+due)?\b/.test(s)) {
      return "AGING_91_120";
    }
    if (/(?:\b(?:90|91|120|121|180)\s*\+|>\s*(?:90|120|180)|\bover\s+(?:90|120|180))(?:\s*(?:days?|d))?/i.test(s)) {
      return "AGING_OVER_90";
    }
  }

  // ── 4. Allowance Rollforward lines (RT31-06: strictly exclude non-allowance nouns under ROLLFORWARD hint!) ──
  const isNonAllowanceNoun =
    /\b(ar|a\/r|receivables?|interest|tax|sg&a|depreciation|amortization|operating|payroll|rent|bank|deferred\s+rev|debt|headcount|shares?|fx\s+gain|gain\s*\/?\s*\(?loss\)?)\b/.test(
      s,
    );
  const explicitAllowance = /\b(allowance|credit\s+loss\s+reserve|bad\s+debt\s+reserve|cecl\s+reserve|ecl\s+reserve)\b/.test(s);
  if (explicitAllowance || (sectionHint === "ROLLFORWARD" && !isNonAllowanceNoun)) {
    if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_ALLOWANCE";
    if (/\b(end(?:ing)?|closing)\b/.test(s)) return "END_ALLOWANCE";
    if (/\b(provision|expense|charge)\b/.test(s)) return "PROVISION_EXPENSE";
    if (/\b(fx|foreign\s+exchange|translation|acquisitions?|reclass|other\s+adj)\b/.test(s)) return "FX_ACQ_ALLOWANCE";
    if (/\b(allowance\s+for\s+(?:credit\s+losses|doubtful\s+accounts)|ending\s+allowance|cecl\s+allowance|credit\s+loss\s+allowance)\b/.test(s)) {
      return "END_ALLOWANCE";
    }
  }

  return null;
}

interface ExtractedCeclPeriod {
  period: string;
  granularity: PeriodGranularity;
  isCrossSectional: boolean;
  cells: Partial<Record<CeclSeriesKey, ExtractedCeclCell>>;
  errorKeys: Set<CeclSeriesKey>;
}

interface SheetCeclExtraction {
  sheetName: string;
  currency: string;
  dollarScale: number;
  strongHint: boolean;
  evalErrors: Array<{ ref: CeclCellRef; code: string }>;
  periods: ExtractedCeclPeriod[];
  conflicts: Array<{ period: string; key: CeclSeriesKey; existing: ExtractedCeclCell; incoming: ExtractedCeclCell }>;
}

function setCeclCell(
  target: Partial<Record<CeclSeriesKey, ExtractedCeclCell>>,
  key: CeclSeriesKey,
  cell: ExtractedCeclCell,
  period: string,
  conflicts: SheetCeclExtraction["conflicts"],
): void {
  const existing = target[key];
  if (!existing) {
    target[key] = cell;
    return;
  }
  const tol = PCT_KEYS.has(key)
    ? 1e-4
    : Math.max(1e-4, Math.abs(existing.value) * 1e-4, Math.max(existing.scale, cell.scale) * 0.01);
  if (Math.abs(existing.value - cell.value) <= tol) {
    existing.extraRefs = [...(existing.extraRefs ?? []), cell.ref];
    return;
  }
  conflicts.push({ period, key, existing, incoming: cell });
}

/** RT31-02: Normalize period rate cells cohesively (bps -> /10_000; whole-% mode across unformatted sibling rates -> /100)! */
function normalizePeriodRateCells(periods: ExtractedCeclPeriod[]): void {
  for (const pd of periods) {
    const unformattedNonBpsRates: ExtractedCeclCell[] = [];
    let anyWholePct = false;
    for (const rk of PCT_KEYS) {
      const cell = pd.cells[rk];
      if (!cell) continue;
      if (cell.isBpsLabel) {
        cell.value = cell.rawNumber / 10_000;
        continue;
      }
      if (cell.isPercentFmt) {
        cell.value = cell.rawNumber;
        continue;
      }
      unformattedNonBpsRates.push(cell);
      if (cell.rawNumber > 1 && cell.rawNumber <= 100) {
        anyWholePct = true;
      }
    }
    for (const cell of unformattedNonBpsRates) {
      if (anyWholePct && cell.rawNumber >= 0 && cell.rawNumber <= 100) {
        cell.value = cell.rawNumber / 100;
      } else {
        cell.value = cell.rawNumber;
      }
    }
  }
}

function extractCeclFromSheet(sheet: XlsxSheetModel): SheetCeclExtraction {
  const rowsByIdx = new Map<number, XlsxCellModel[]>();
  let maxRow = 0;
  for (const cell of sheet.cells.values()) {
    const arr = rowsByIdx.get(cell.row);
    if (arr) arr.push(cell);
    else rowsByIdx.set(cell.row, [cell]);
    if (cell.row > maxRow) maxRow = cell.row;
  }
  for (const arr of rowsByIdx.values()) arr.sort((a, b) => a.col - b.col);

  const bannerParts: string[] = [sheet.name];
  for (let r = 1; r <= Math.min(5, maxRow); r++) {
    for (const c of rowsByIdx.get(r) ?? []) {
      const s = getStringFromCell(c);
      if (s) bannerParts.push(s);
    }
  }
  const bannerText = bannerParts.join(" ");
  const dollarScale = detectDollarScale(bannerText);
  const currency = detectSheetCurrency(bannerText);
  const strongHint = SHEET_STRONG_CECL_HINT_RE.test(bannerText);

  const evalErrors: Array<{ ref: CeclCellRef; code: string }> = [];
  for (const cell of sheet.cells.values()) {
    const err = getErrorFromCell(cell);
    if (err) evalErrors.push({ ref: { sheet: sheet.name, address: cell.address }, code: err });
  }

  // RT31-04: Separate conflicts per layout strategy so discarded strategy never leaks phantom FAILs!
  const horizConflicts: SheetCeclExtraction["conflicts"] = [];
  const vertConflicts: SheetCeclExtraction["conflicts"] = [];

  // Strategy A: Horizontal layout
  let bestPeriodRow = -1;
  let bestPeriodCols: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
  for (let r = 1; r <= Math.min(14, maxRow); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    const found: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
    for (const c of row) {
      const s = getHeaderLabelFromCell(c);
      if (!s) continue;
      const g = getPeriodGranularity(s);
      if (g) found.push({ col: c.col, period: normLabel(s), granularity: g });
      else if (isTotalHeader(s)) found.push({ col: c.col, period: normLabel(s), granularity: "GENERIC" });
    }
    if (found.length > bestPeriodCols.length) {
      bestPeriodCols = found;
      bestPeriodRow = r;
    }
  }

  const horizPeriods: ExtractedCeclPeriod[] = [];
  if (bestPeriodCols.length >= 1) {
    const firstDataCol = bestPeriodCols[0]!.col;
    const pMap = new Map<number, ExtractedCeclPeriod>();
    const horizIsCross = bestPeriodCols.some((pc) => !isTotalHeader(pc.period) && isCrossSectionalHeader(pc.period));
    for (const pc of bestPeriodCols) {
      const obj: ExtractedCeclPeriod = {
        period: pc.period,
        granularity: pc.granularity,
        isCrossSectional: horizIsCross,
        cells: {},
        errorKeys: new Set(),
      };
      pMap.set(pc.col, obj);
      horizPeriods.push(obj);
    }

    let sectionHint: CeclSectionHint = detectSectionHint(sheet.name) ?? "DEFAULT";
    for (let r = bestPeriodRow + 1; r <= maxRow; r++) {
      const row = rowsByIdx.get(r);
      // RT31-06: Reset sectionHint on blank separator rows!
      if (!row || row.length === 0) {
        sectionHint = "DEFAULT";
        continue;
      }
      const labelParts: string[] = [];
      let hasDataInPeriodCols = false;
      for (const c of row) {
        if (c.col < firstDataCol) {
          const s = getStringFromCell(c);
          if (s) labelParts.push(s);
        } else if (pMap.has(c.col) && (getNumericFromCell(c) !== null || getErrorFromCell(c) !== null)) {
          hasDataInPeriodCols = true;
        }
      }
      const rawLabel = labelParts.join(" ").trim();
      if (!rawLabel) {
        if (!hasDataInPeriodCols) sectionHint = "DEFAULT";
        continue;
      }

      if (!hasDataInPeriodCols) {
        sectionHint = detectSectionHint(rawLabel) ?? "DEFAULT";
        continue;
      }

      const key = classifyCeclLabel(rawLabel, sectionHint);
      if (!key) continue;
      // Implicit section transition: once inside an Allowance Rollforward block, recognize sibling FX/Other Adj lines,
      // and close the implicit rollforward block after Ending Allowance so downstream P&L rows aren't misclassified!
      if (
        key === "BEG_ALLOWANCE" ||
        key === "PROVISION_EXPENSE" ||
        key === "WRITE_OFFS" ||
        key === "RECOVERIES" ||
        key === "FX_ACQ_ALLOWANCE"
      ) {
        sectionHint = "ROLLFORWARD";
      } else if (key === "END_ALLOWANCE") {
        sectionHint = "DEFAULT";
      }

      for (const c of row) {
        const pObj = pMap.get(c.col);
        if (!pObj) continue;
        if (getErrorFromCell(c) !== null) {
          pObj.errorKeys.add(key);
          continue;
        }
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        // RT31-01: Check BOTH c.isPercentFmt (built-in Excel 9/10 & CSV %) AND isPercentFormat(c.numFmt)!
        const pctFmt = Boolean(c.isPercentFmt || isPercentFormat(c.numFmt));
        const bpsLbl = isBpsRateLabel(rawLabel);
        const effScale = PCT_KEYS.has(key) ? 1 : dollarScale;
        const val = PCT_KEYS.has(key) ? rawNum : rawNum * effScale;
        setCeclCell(
          pObj.cells,
          key,
          {
            value: val,
            rawNumber: rawNum,
            scale: effScale,
            isPercentFmt: pctFmt,
            isBpsLabel: bpsLbl,
            label: rawLabel,
            ref: { sheet: sheet.name, address: c.address, label: rawLabel },
          },
          pObj.period,
          horizConflicts,
        );
      }
    }
    normalizePeriodRateCells(horizPeriods);
  }

  // Strategy B: Vertical layout (RT31-05: always classify headers with "DEFAULT" so combined banners don't poison dollar columns!)
  let bestVertRow = -1;
  let bestVertCols: Array<{ col: number; key: CeclSeriesKey; label: string }> = [];
  let vertFirstColHeader = "";
  for (let r = 1; r <= Math.min(14, maxRow); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    const matched: Array<{ col: number; key: CeclSeriesKey; label: string }> = [];
    for (const c of row) {
      const s = getStringFromCell(c);
      if (!s) continue;
      const k = classifyCeclLabel(s, "DEFAULT");
      if (k) matched.push({ col: c.col, key: k, label: s });
    }
    if (matched.length > bestVertCols.length) {
      bestVertCols = matched;
      bestVertRow = r;
      const minC = matched.length > 0 ? Math.min(...matched.map((m) => m.col)) : 1;
      const firstLblCell = row.find((c) => c.col < minC && getStringFromCell(c));
      vertFirstColHeader = firstLblCell ? getStringFromCell(firstLblCell) ?? "" : "";
    }
  }

  const vertPeriods: ExtractedCeclPeriod[] = [];
  if (bestVertCols.length >= 2) {
    const minMetricCol = Math.min(...bestVertCols.map((m) => m.col));
    const colKeyMap = new Map<number, { key: CeclSeriesKey; label: string }>();
    for (const m of bestVertCols) colKeyMap.set(m.col, { key: m.key, label: m.label });

    for (let r = bestVertRow + 1; r <= maxRow; r++) {
      const row = rowsByIdx.get(r);
      if (!row) continue;
      const labelParts: string[] = [];
      for (const c of row) {
        if (c.col < minMetricCol) {
          const s = getHeaderLabelFromCell(c);
          if (s) labelParts.push(s);
        }
      }
      const pLabel = labelParts.join(" ").trim();
      if (!pLabel || /^notes?$/i.test(pLabel)) continue;

      const gran = getPeriodGranularity(pLabel) ?? "GENERIC";
      const cells: Partial<Record<CeclSeriesKey, ExtractedCeclCell>> = {};
      const errorKeys = new Set<CeclSeriesKey>();
      let count = 0;
      for (const c of row) {
        const meta = colKeyMap.get(c.col);
        if (!meta) continue;
        if (getErrorFromCell(c) !== null) {
          errorKeys.add(meta.key);
          continue;
        }
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        const pctFmt = Boolean(c.isPercentFmt || isPercentFormat(c.numFmt));
        const bpsLbl = isBpsRateLabel(meta.label);
        const effScale = PCT_KEYS.has(meta.key) ? 1 : dollarScale;
        const val = PCT_KEYS.has(meta.key) ? rawNum : rawNum * effScale;
        setCeclCell(
          cells,
          meta.key,
          {
            value: val,
            rawNumber: rawNum,
            scale: effScale,
            isPercentFmt: pctFmt,
            isBpsLabel: bpsLbl,
            label: meta.label,
            ref: { sheet: sheet.name, address: c.address, label: `${pLabel} — ${meta.label}` },
          },
          pLabel,
          vertConflicts,
        );
        count++;
      }
      if (count >= 2 || errorKeys.size > 0) {
        vertPeriods.push({ period: pLabel, granularity: gran, isCrossSectional: false, cells, errorKeys });
      }
    }
    const vertHasTemporal = vertPeriods.some((p) => !isTotalHeader(p.period) && p.granularity !== "GENERIC");
    const vertIsCross = isCrossSectionalHeader(vertFirstColHeader) || !vertHasTemporal;
    for (const vp of vertPeriods) vp.isCrossSectional = vertIsCross;
    normalizePeriodRateCells(vertPeriods);
  }

  const countFilled = (ps: ExtractedCeclPeriod[]) => ps.reduce((acc, p) => acc + Object.keys(p.cells).length, 0);
  const useVert = countFilled(vertPeriods) > countFilled(horizPeriods);
  const periods = useVert ? vertPeriods : horizPeriods;
  const conflicts = useVert ? vertConflicts : horizConflicts;

  return {
    sheetName: sheet.name,
    currency,
    dollarScale,
    strongHint,
    evalErrors,
    periods,
    conflicts,
  };
}

function sheetQualifiesForCeclAudit(ex: SheetCeclExtraction): boolean {
  const presentKeys = new Set<CeclSeriesKey>();
  for (const p of ex.periods) {
    for (const k of Object.keys(p.cells) as CeclSeriesKey[]) presentKeys.add(k);
  }
  if (presentKeys.size === 0) return ex.strongHint && ex.evalErrors.length > 0;
  let dedicatedCount = 0;
  for (const k of presentKeys) {
    if (DEDICATED_CECL_KEYS.has(k)) dedicatedCount++;
  }
  if (dedicatedCount >= 2) return true;
  if (ex.strongHint && presentKeys.size >= 2) return true;
  if (presentKeys.has("GROSS_AR") && presentKeys.has("END_ALLOWANCE") && presentKeys.has("NET_AR")) return true;
  return false;
}

/**
 * Execute Institutional ASC 326 / IFRS 9 CECL Allowance for Credit Losses & AR Aging Audit.
 */
export function runCeclAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: CeclAuditOptions,
): CeclAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "cecl_model";
  const warnings: string[] = [];
  const checks: CeclAuditCheck[] = [];

  const pushCheck = (c: Omit<CeclAuditCheck, "id">) => {
    checks.push({ id: `CECL-${checks.length + 1}`, ...c });
  };

  const emptyReport = (status: CeclAuditReport["overallStatus"] = "INCOMPLETE"): CeclAuditReport => ({
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: "USD",
    overallStatus: status,
    metrics: { standardLabel: "ASC 326 / IFRS 9", periodCount: 0 },
    schedule: [],
    checks,
    passCount: checks.filter((c) => c.status === "PASS").length,
    warningCount: checks.filter((c) => c.status === "WARNING").length,
    failCount: checks.filter((c) => c.status === "FAIL").length,
    warnings,
  });

  if (!input.xlsxModel) {
    warnings.push("CECL / AR Aging credit loss audit requires an Excel (.xlsx/.csv) workpaper.");
    return emptyReport("INCOMPLETE");
  }

  const extractions = input.xlsxModel.sheets.map(extractCeclFromSheet);
  const qualified = extractions.filter(sheetQualifiesForCeclAudit);
  if (qualified.length === 0) return emptyReport("INCOMPLETE");

  const primaryCurrency = qualified[0]!.currency;
  const compatibleSheets: SheetCeclExtraction[] = [];
  for (const s of qualified) {
    if (s.currency !== primaryCurrency) {
      warnings.push(
        `Excluded sheet "${s.sheetName}" (${s.currency}) from cross-sheet CECL consolidation to prevent mixing currencies with primary currency ${primaryCurrency}.`,
      );
      continue;
    }
    compatibleSheets.push(s);
  }

  for (const s of compatibleSheets) {
    for (const err of s.evalErrors) {
      pushCheck({
        kind: "CECL_EVAL_ERROR",
        sheet: s.sheetName,
        title: `Formula Error on ${s.sheetName}!${err.ref.address}`,
        status: "FAIL",
        severity: "RED",
        detail: `Excel formula error "${err.code}" detected on CECL / AR Aging workpaper cell ${s.sheetName}!${err.ref.address}. Resolve before sign-off.`,
        refs: [err.ref],
      });
    }
  }

  const mergedPeriods: ExtractedCeclPeriod[] = [];
  const periodByKey = new Map<string, ExtractedCeclPeriod>();
  const allConflicts: SheetCeclExtraction["conflicts"] = [];
  for (const s of compatibleSheets) {
    allConflicts.push(...s.conflicts);
    for (const p of s.periods) {
      const pKey = p.period.toLowerCase();
      let dest = periodByKey.get(pKey);
      if (!dest) {
        dest = {
          period: p.period,
          granularity: p.granularity,
          isCrossSectional: p.isCrossSectional,
          cells: {},
          errorKeys: new Set(),
        };
        periodByKey.set(pKey, dest);
        mergedPeriods.push(dest);
      } else if (!p.isCrossSectional) {
        dest.isCrossSectional = false;
      }
      for (const ek of p.errorKeys) dest.errorKeys.add(ek);
      for (const [k, cell] of Object.entries(p.cells) as Array<[CeclSeriesKey, ExtractedCeclCell]>) {
        setCeclCell(dest.cells, k, cell, dest.period, allConflicts);
      }
    }
  }

  // Chronological sort for descending 10-K / quarterly / monthly columns!
  const temporalPeriods = mergedPeriods.filter((p) => !isTotalHeader(p.period) && !p.isCrossSectional);
  const temporalChrono = temporalPeriods.map((p) => extractChronoKey(p.period));
  if (
    temporalChrono.length >= 2 &&
    temporalChrono.every((k) => k !== null) &&
    temporalChrono.every((k, i) => i === 0 || k! < temporalChrono[i - 1]!)
  ) {
    const others = mergedPeriods.filter((p) => isTotalHeader(p.period) || p.isCrossSectional);
    const reversed = [...temporalPeriods].reverse();
    mergedPeriods.length = 0;
    mergedPeriods.push(...reversed, ...others);
  }

  const seriesKeyToCheckKind = (key: CeclSeriesKey): CeclCheckKind => {
    if (key.startsWith("RATE_") || key === "REQUIRED_ALLOWANCE") return "CECL_EXPECTED_LOSS_MATRIX_PROOF";
    if (key.startsWith("AGING_")) return "CECL_AGING_BUCKET_SUM_PROOF";
    if (key === "NET_AR" || key === "BEG_NET_AR" || key === "GROSS_AR" || key === "BEG_GROSS_AR") return "CECL_NET_AR_PROOF";
    return "CECL_ALLOWANCE_ROLLFORWARD_PROOF";
  };

  for (const conf of allConflicts) {
    const fmt = (v: number) => (PCT_KEYS.has(conf.key) ? formatPct(v) : formatMoney(v, primaryCurrency));
    pushCheck({
      kind: seriesKeyToCheckKind(conf.key),
      sheet: conf.incoming.ref.sheet,
      period: conf.period,
      title: `${conf.period}: Conflicting ${conf.key} Values Across Workpaper`,
      status: "FAIL",
      severity: "RED",
      expectedValue: conf.existing.value,
      actualValue: conf.incoming.value,
      formattedExpected: fmt(conf.existing.value),
      formattedActual: fmt(conf.incoming.value),
      detail: `Conflicting values for ${conf.key} in ${conf.period}: ${conf.existing.ref.sheet}!${conf.existing.ref.address} (${fmt(conf.existing.value)}) vs ${conf.incoming.ref.sheet}!${conf.incoming.ref.address} (${fmt(conf.incoming.value)}).`,
      refs: [conf.existing.ref, conf.incoming.ref],
    });
  }

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? opts.materiality
      : undefined;

  const moneyTol = (mag: number, cells: Array<ExtractedCeclCell | undefined>): number => {
    if (userMat !== undefined) return Math.max(userMat, 1e-9, Math.abs(mag) * 1e-12);
    let maxScale = 1;
    for (const c of cells) {
      if (c && c.scale > maxScale) maxScale = c.scale;
    }
    return Math.max(0.5, maxScale * 0.01, Math.abs(mag) * 1e-4);
  };

  const collectRefs = (...cells: Array<ExtractedCeclCell | undefined>): CeclCellRef[] => {
    const out: CeclCellRef[] = [];
    const seen = new Set<string>();
    for (const c of cells) {
      if (!c) continue;
      for (const r of [c.ref, ...(c.extraRefs ?? [])]) {
        const k = `${r.sheet}!${r.address}`;
        if (!seen.has(k)) {
          seen.add(k);
          out.push(r);
        }
      }
    }
    return out;
  };

  const hasSubAnnual = mergedPeriods.some((p) => p.granularity === "MONTH" || p.granularity === "QUARTER" || p.granularity === "HALF");
  const isSummaryRollup = (p: ExtractedCeclPeriod): boolean => {
    if (isTotalHeader(p.period)) return true;
    if (hasSubAnnual && p.granularity === "YEAR") return true;
    return false;
  };

  const hasAnyErrorKey = (pd: ExtractedCeclPeriod, keys: CeclSeriesKey[]) => keys.some((k) => pd.errorKeys.has(k));

  const schedule: CeclPeriodSnapshot[] = [];
  let prevNonSummaryTemporal: ExtractedCeclPeriod | null = null;

  for (let idx = 0; idx < mergedPeriods.length; idx++) {
    const pd = mergedPeriods[idx]!;
    const c = pd.cells;
    const isTotalCol = isSummaryRollup(pd);
    const snapRefs = collectRefs(...Object.values(c));

    schedule.push({
      period: pd.period,
      periodIndex: idx,
      agingCurrent: c.AGING_CURRENT?.value,
      aging1To30: c.AGING_1_30?.value,
      aging31To60: c.AGING_31_60?.value,
      aging61To90: c.AGING_61_90?.value,
      aging91To120: c.AGING_91_120?.value,
      agingOver90: c.AGING_OVER_90?.value,
      rateCurrent: c.RATE_CURRENT?.value,
      rate1To30: c.RATE_1_30?.value,
      rate31To60: c.RATE_31_60?.value,
      rate61To90: c.RATE_61_90?.value,
      rate91To120: c.RATE_91_120?.value,
      rateOver90: c.RATE_OVER_90?.value,
      begGrossAr: c.BEG_GROSS_AR?.value,
      grossAr: c.GROSS_AR?.value,
      begNetAr: c.BEG_NET_AR?.value,
      netAr: c.NET_AR?.value,
      begAllowance: c.BEG_ALLOWANCE?.value,
      creditLossProvision: c.PROVISION_EXPENSE?.value,
      writeOffs: c.WRITE_OFFS?.value,
      recoveries: c.RECOVERIES?.value,
      fxAcqAllowance: c.FX_ACQ_ALLOWANCE?.value,
      requiredAllowance: c.REQUIRED_ALLOWANCE?.value,
      endAllowance: c.END_ALLOWANCE?.value,
      refs: snapRefs,
    });

    // ── 1. AR Aging Bucket Sum Proof (ASC 326-20-50-5) ──
    const bucketKeys: CeclSeriesKey[] = ["AGING_CURRENT", "AGING_1_30", "AGING_31_60", "AGING_61_90", "AGING_91_120", "AGING_OVER_90"];
    const bucketCells = bucketKeys.map((k) => c[k]).filter(Boolean) as ExtractedCeclCell[];
    if (!hasAnyErrorKey(pd, [...bucketKeys, "GROSS_AR"])) {
      for (const bCell of bucketCells) {
        const bTol = moneyTol(Math.abs(bCell.value), [bCell]);
        if (bCell.value < -bTol) {
          pushCheck({
            kind: "CECL_AGING_BUCKET_SUM_PROOF",
            sheet: bCell.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Negative AR Aging Bucket (${bCell.label})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: bCell.value,
            formattedExpected: `>= ${formatMoney(0, primaryCurrency)}`,
            formattedActual: formatMoneyExact(bCell.value, primaryCurrency),
            detail: `AR Aging bucket "${bCell.label}" (${formatMoneyExact(bCell.value, primaryCurrency)}) is negative — customer credit memos should be reclassified as contract liabilities / customer deposits.`,
            refs: collectRefs(bCell),
          });
        }
      }
      if (bucketCells.length >= 2 && c.GROSS_AR) {
        const sumBuckets = bucketCells.reduce((acc, x) => acc + x.value, 0);
        const tol = moneyTol(Math.max(Math.abs(sumBuckets), Math.abs(c.GROSS_AR.value)), [...bucketCells, c.GROSS_AR]);
        const diff = c.GROSS_AR.value - sumBuckets;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(sumBuckets, c.GROSS_AR.value, primaryCurrency, !ok);
        pushCheck({
          kind: "CECL_AGING_BUCKET_SUM_PROOF",
          sheet: c.GROSS_AR.ref.sheet,
          period: pd.period,
          title: `${pd.period}: AR Aging Buckets Sum to Gross AR`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: sumBuckets,
          actualValue: c.GROSS_AR.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Sum of AR aging buckets (${fmtExp}) ties exactly to Gross Accounts Receivable.`
            : `AR aging bucket tie-out break of ${formatMoneyExact(diff, primaryCurrency)} (bucket sum ${fmtExp} vs Gross AR ${fmtAct}).`,
          refs: collectRefs(...bucketCells, c.GROSS_AR),
        });
      }
    }

    // ── 2. CECL Expected Loss Rate Matrix Proof (ASC 326-20-30) ──
    const rateKeys: CeclSeriesKey[] = ["RATE_CURRENT", "RATE_1_30", "RATE_31_60", "RATE_61_90", "RATE_91_120", "RATE_OVER_90"];
    const pairedBuckets: Array<{ bucket: ExtractedCeclCell; rate: ExtractedCeclCell }> = [];
    const unratedNonZeroBuckets: ExtractedCeclCell[] = [];
    for (let i = 0; i < bucketKeys.length; i++) {
      const b = c[bucketKeys[i]!];
      const r = c[rateKeys[i]!];
      if (b && r) pairedBuckets.push({ bucket: b, rate: r });
      else if (b && Math.abs(b.value) > moneyTol(Math.abs(b.value), [b])) unratedNonZeroBuckets.push(b);
    }
    if (!hasAnyErrorKey(pd, [...bucketKeys, ...rateKeys, "REQUIRED_ALLOWANCE", "END_ALLOWANCE"])) {
      let ratesValid = true;
      for (const rk of rateKeys) {
        const rc = c[rk];
        if (!rc) continue;
        if (rc.value < -1e-6 || rc.value > 1 + 1e-6) {
          ratesValid = false;
          pushCheck({
            kind: "CECL_EXPECTED_LOSS_MATRIX_PROOF",
            sheet: rc.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Invalid CECL Loss Rate Domain (${rc.label})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: rc.value,
            formattedExpected: "0.00% .. 100.00%",
            formattedActual: formatPct(rc.value),
            detail: `Expected Credit Loss rate (${formatPct(rc.value)}) must lie in [0%, 100%].`,
            refs: collectRefs(rc),
          });
        }
      }

      const orderedRates = rateKeys.map((k) => c[k]).filter(Boolean) as ExtractedCeclCell[];
      if (ratesValid && orderedRates.length >= 2) {
        for (let i = 1; i < orderedRates.length; i++) {
          if (orderedRates[i]!.value + 1e-4 < orderedRates[i - 1]!.value) {
            pushCheck({
              kind: "CECL_EXPECTED_LOSS_MATRIX_PROOF",
              sheet: orderedRates[i]!.ref.sheet,
              period: pd.period,
              title: `${pd.period}: Non-Monotonic Aging Loss Rate (${orderedRates[i]!.label})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: orderedRates[i - 1]!.value,
              actualValue: orderedRates[i]!.value,
              formattedExpected: `>= ${formatPct(orderedRates[i - 1]!.value)}`,
              formattedActual: formatPct(orderedRates[i]!.value),
              detail: `Older delinquency bucket loss rate (${formatPct(orderedRates[i]!.value)}) is lower than fresher bucket (${formatPct(orderedRates[i - 1]!.value)}) — document ASC 326 qualitative/collateral support.`,
              refs: collectRefs(orderedRates[i - 1], orderedRates[i]),
            });
            break;
          }
        }
      }

      if (ratesValid && pairedBuckets.length >= 2) {
        // RT31-16: Warn if non-zero aging buckets are missing loss rates so we never silently certify partial coverage as clean PASS!
        if (unratedNonZeroBuckets.length > 0) {
          pushCheck({
            kind: "CECL_EXPECTED_LOSS_MATRIX_PROOF",
            sheet: unratedNonZeroBuckets[0]!.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Unrated Non-Zero AR Aging Bucket(s)`,
            status: "WARNING",
            severity: "AMBER",
            detail: `${unratedNonZeroBuckets.map((b) => `${b.label} (${formatMoney(b.value, primaryCurrency)})`).join(", ")} have non-zero AR balances without a matching CECL loss rate — verify explicit 0% rate or supply missing rate.`,
            refs: collectRefs(...unratedNonZeroBuckets),
          });
        }
        const expectedReq = pairedBuckets.reduce((acc, p) => acc + p.bucket.value * p.rate.value, 0);
        const targetAllow = c.REQUIRED_ALLOWANCE ?? c.END_ALLOWANCE;
        if (targetAllow) {
          const actualMag = Math.abs(targetAllow.value);
          const tol = moneyTol(Math.max(Math.abs(expectedReq), actualMag), [...pairedBuckets.map((p) => p.bucket), targetAllow]);
          const diff = actualMag - expectedReq;
          const ok = Math.abs(diff) <= tol;
          const [fmtExp, fmtAct] = formatMoneyPair(expectedReq, actualMag, primaryCurrency, !ok);
          pushCheck({
            kind: "CECL_EXPECTED_LOSS_MATRIX_PROOF",
            sheet: targetAllow.ref.sheet,
            period: pd.period,
            title: `${pd.period}: CECL Expected Loss Rate Matrix Proof`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedReq,
            actualValue: actualMag,
            formattedExpected: fmtExp,
            formattedActual: fmtAct,
            detail: ok
              ? `Allowance (${fmtAct}) matches Σ(Aging Bucket × Expected Loss Rate) = ${fmtExp} across ${pairedBuckets.length} aging buckets.`
              : `CECL loss-matrix variance of ${formatMoneyExact(diff, primaryCurrency)}: Σ(Bucket × Loss Rate) = ${fmtExp}, reported ${fmtAct}.`,
            refs: collectRefs(...pairedBuckets.flatMap((p) => [p.bucket, p.rate]), targetAllow),
          });
        }
      }
    }

    // ── 3. Allowance for Credit Losses Rollforward & Ceiling (ASC 326-20-50-13) ──
    if (!hasAnyErrorKey(pd, ["BEG_ALLOWANCE", "PROVISION_EXPENSE", "WRITE_OFFS", "RECOVERIES", "FX_ACQ_ALLOWANCE", "END_ALLOWANCE"])) {
      if (c.BEG_ALLOWANCE && c.END_ALLOWANCE) {
        const isContraNeg =
          c.BEG_ALLOWANCE.value <= 0 &&
          c.END_ALLOWANCE.value <= 0 &&
          (c.BEG_ALLOWANCE.value < 0 || c.END_ALLOWANCE.value < 0);
        const signFlip =
          (c.BEG_ALLOWANCE.value > 0 && c.END_ALLOWANCE.value < 0) ||
          (c.BEG_ALLOWANCE.value < 0 && c.END_ALLOWANCE.value > 0);
        const begMag = Math.abs(c.BEG_ALLOWANCE.value);
        const endMag = Math.abs(c.END_ALLOWANCE.value);
        const provSigned = c.PROVISION_EXPENSE ? (isContraNeg ? -c.PROVISION_EXPENSE.value : c.PROVISION_EXPENSE.value) : 0;
        const woMag = c.WRITE_OFFS ? Math.abs(c.WRITE_OFFS.value) : 0;
        const recMag = c.RECOVERIES ? Math.abs(c.RECOVERIES.value) : 0;
        const fxRaw = c.FX_ACQ_ALLOWANCE?.value ?? 0;
        const fxMag = isContraNeg ? -fxRaw : fxRaw;
        const expectedEndMag = begMag + provSigned - woMag + recMag + fxMag;
        const expectedEndSigned = isContraNeg ? -expectedEndMag : expectedEndMag;
        const tol = moneyTol(Math.max(Math.abs(expectedEndMag), endMag), [
          c.BEG_ALLOWANCE,
          c.PROVISION_EXPENSE,
          c.WRITE_OFFS,
          c.RECOVERIES,
          c.FX_ACQ_ALLOWANCE,
          c.END_ALLOWANCE,
        ]);
        const diff = c.END_ALLOWANCE.value - expectedEndSigned;
        const ok = !signFlip && Math.abs(diff) <= tol && expectedEndMag >= -tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedEndSigned, c.END_ALLOWANCE.value, primaryCurrency, !ok);
        // RT31-16: Include FX/Acq in PASS audit detail when non-zero!
        const fxNote = Math.abs(fxMag) > 0 ? ` ${fxMag >= 0 ? "+" : "-"} FX/Acq ${formatMoney(Math.abs(fxMag), primaryCurrency)}` : "";
        pushCheck({
          kind: "CECL_ALLOWANCE_ROLLFORWARD_PROOF",
          sheet: c.END_ALLOWANCE.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Allowance for Credit Losses Rollforward`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedEndSigned,
          actualValue: c.END_ALLOWANCE.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: signFlip
            ? `Allowance balance flipped sign mid-period (Beg ${formatMoney(c.BEG_ALLOWANCE.value, primaryCurrency)} -> End ${formatMoney(c.END_ALLOWANCE.value, primaryCurrency)}).`
            : ok
              ? `Ending Allowance (${fmtAct}) reconciles exactly: Beg ${formatMoney(begMag, primaryCurrency)} + Provision ${formatMoney(provSigned, primaryCurrency)} - Write-Offs ${formatMoney(woMag, primaryCurrency)}${recMag > 0 ? ` + Recoveries ${formatMoney(recMag, primaryCurrency)}` : ""}${fxNote}.`
              : `CECL Allowance rollforward break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(c.BEG_ALLOWANCE, c.PROVISION_EXPENSE, c.WRITE_OFFS, c.RECOVERIES, c.FX_ACQ_ALLOWANCE, c.END_ALLOWANCE),
        });
      }

      // RT31-15: Enforce per-period temporal carryforward even when another sheet in the workbook is cross-sectional!
      if (!pd.isCrossSectional && !isTotalCol && prevNonSummaryTemporal?.cells.END_ALLOWANCE && c.BEG_ALLOWANCE) {
        const prevEnd = prevNonSummaryTemporal.cells.END_ALLOWANCE;
        const tol = moneyTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_ALLOWANCE.value)), [prevEnd, c.BEG_ALLOWANCE]);
        const diff = c.BEG_ALLOWANCE.value - prevEnd.value;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(prevEnd.value, c.BEG_ALLOWANCE.value, primaryCurrency, !ok);
        pushCheck({
          kind: "CECL_ALLOWANCE_ROLLFORWARD_PROOF",
          sheet: c.BEG_ALLOWANCE.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Allowance Opening Carryforward`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevEnd.value,
          actualValue: c.BEG_ALLOWANCE.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Beginning Allowance (${fmtAct}) ties to prior ${prevNonSummaryTemporal.period} Ending Allowance.`
            : `Allowance opening carryforward break of ${formatMoneyExact(diff, primaryCurrency)} (${pd.period} Beg ${fmtAct} != ${prevNonSummaryTemporal.period} End ${fmtExp}).`,
          refs: collectRefs(prevEnd, c.BEG_ALLOWANCE),
        });
      }
    }

    // Ceiling & Net AR Proof
    if (!hasAnyErrorKey(pd, ["GROSS_AR", "END_ALLOWANCE", "NET_AR", "BEG_GROSS_AR", "BEG_ALLOWANCE", "BEG_NET_AR"])) {
      if (c.GROSS_AR && c.END_ALLOWANCE) {
        const allowMag = Math.abs(c.END_ALLOWANCE.value);
        const tol = moneyTol(Math.max(Math.abs(c.GROSS_AR.value), allowMag), [c.GROSS_AR, c.END_ALLOWANCE]);
        const ok = allowMag <= c.GROSS_AR.value + tol && c.GROSS_AR.value >= -tol;
        // RT31-16: Upgrade ceiling proof formatting to exact precision on collision!
        const [fmtGross, fmtAllow] = formatMoneyPair(c.GROSS_AR.value, allowMag, primaryCurrency, !ok);
        pushCheck({
          kind: "CECL_ALLOWANCE_ROLLFORWARD_PROOF",
          sheet: c.END_ALLOWANCE.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Allowance Ceiling Proof (<= Gross AR)`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: c.GROSS_AR.value,
          actualValue: allowMag,
          formattedExpected: `<= ${fmtGross}`,
          formattedActual: fmtAllow,
          detail: ok
            ? `Ending Allowance (${fmtAllow}) is within Gross AR ceiling (${fmtGross}).`
            : `Allowance (${formatMoneyExact(allowMag, primaryCurrency)}) exceeds Gross Accounts Receivable (${formatMoneyExact(c.GROSS_AR.value, primaryCurrency)})!`,
          refs: collectRefs(c.GROSS_AR, c.END_ALLOWANCE),
        });
      }

      if (c.GROSS_AR && c.END_ALLOWANCE && c.NET_AR) {
        const allowMag = Math.abs(c.END_ALLOWANCE.value);
        const expectedNet = c.GROSS_AR.value - allowMag;
        const tol = moneyTol(Math.max(Math.abs(expectedNet), Math.abs(c.NET_AR.value)), [c.GROSS_AR, c.END_ALLOWANCE, c.NET_AR]);
        const diff = c.NET_AR.value - expectedNet;
        const ok = Math.abs(diff) <= tol && c.NET_AR.value >= -tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedNet, c.NET_AR.value, primaryCurrency, !ok);
        pushCheck({
          kind: "CECL_NET_AR_PROOF",
          sheet: c.NET_AR.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Ending Net Accounts Receivable Tie-Out`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedNet,
          actualValue: c.NET_AR.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Net Accounts Receivable (${fmtAct}) equals Gross AR (${formatMoney(c.GROSS_AR.value, primaryCurrency)}) - Allowance (${formatMoney(allowMag, primaryCurrency)}).`
            : `Net AR tie-out break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(c.GROSS_AR, c.END_ALLOWANCE, c.NET_AR),
        });
      }

      if (c.BEG_GROSS_AR && c.BEG_ALLOWANCE && c.BEG_NET_AR) {
        const allowMag = Math.abs(c.BEG_ALLOWANCE.value);
        const expectedNet = c.BEG_GROSS_AR.value - allowMag;
        const tol = moneyTol(Math.max(Math.abs(expectedNet), Math.abs(c.BEG_NET_AR.value)), [c.BEG_GROSS_AR, c.BEG_ALLOWANCE, c.BEG_NET_AR]);
        const diff = c.BEG_NET_AR.value - expectedNet;
        const ok = Math.abs(diff) <= tol && c.BEG_NET_AR.value >= -tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedNet, c.BEG_NET_AR.value, primaryCurrency, !ok);
        pushCheck({
          kind: "CECL_NET_AR_PROOF",
          sheet: c.BEG_NET_AR.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Beginning Net Accounts Receivable Tie-Out`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedNet,
          actualValue: c.BEG_NET_AR.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Beginning Net AR (${fmtAct}) equals Beg Gross AR (${formatMoney(c.BEG_GROSS_AR.value, primaryCurrency)}) - Beg Allowance (${formatMoney(allowMag, primaryCurrency)}).`
            : `Beginning Net AR tie-out break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(c.BEG_GROSS_AR, c.BEG_ALLOWANCE, c.BEG_NET_AR),
        });
      }
    }

    if (!isTotalCol && !pd.isCrossSectional) prevNonSummaryTemporal = pd;
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CeclAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let latestIdx = schedule.length - 1;
  for (let i = mergedPeriods.length - 1; i >= 0; i--) {
    if (!isSummaryRollup(mergedPeriods[i]!)) {
      latestIdx = i;
      break;
    }
  }
  const latest = latestIdx >= 0 ? schedule[latestIdx] : undefined;
  const latestAllowMag = latest?.endAllowance !== undefined ? Math.abs(latest.endAllowance) : undefined;
  // RT31-13: Normalize latestProvisionExpense sign consistently with positive End Allowance when schedule is contra-negative!
  const latestIsContraNeg =
    latest !== undefined &&
    (latest.begAllowance ?? 0) <= 0 &&
    (latest.endAllowance ?? 0) <= 0 &&
    ((latest.begAllowance ?? 0) < 0 || (latest.endAllowance ?? 0) < 0);
  const latestProvisionNorm =
    latest?.creditLossProvision !== undefined
      ? latestIsContraNeg
        ? -latest.creditLossProvision
        : latest.creditLossProvision
      : undefined;
  const latestOver90Total = (latest?.aging91To120 ?? 0) + (latest?.agingOver90 ?? 0);
  const latestHasOver90 = latest?.aging91To120 !== undefined || latest?.agingOver90 !== undefined;
  const latestCoveragePct =
    latest?.grossAr !== undefined && latest.grossAr > 0 && latestAllowMag !== undefined ? latestAllowMag / latest.grossAr : undefined;
  const latestPastDue90Pct =
    latest?.grossAr !== undefined && latest.grossAr > 0 && latestHasOver90 ? latestOver90Total / latest.grossAr : undefined;

  const metrics: CeclSummaryMetrics = {
    standardLabel: "ASC 326 / IFRS 9",
    periodCount: schedule.length,
    latestPeriod: latest?.period,
    latestGrossAr: latest?.grossAr,
    latestEndAllowance: latestAllowMag,
    latestNetAr: latest?.netAr,
    latestProvisionExpense: latestProvisionNorm,
    latestWriteOffs: latest?.writeOffs !== undefined ? Math.abs(latest.writeOffs) : undefined,
    latestAllowanceCoveragePct: latestCoveragePct,
    latestPastDue90PlusPct: latestPastDue90Pct,
  };

  if (checks.length === 0) {
    warnings.push("CECL / AR Aging labels detected, but insufficient paired components to execute ASC 326 / IFRS 9 checks.");
  }

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    sheetEvaluated: compatibleSheets.map((s) => s.sheetName).join(", "),
    currency: primaryCurrency,
    overallStatus,
    metrics,
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

/** Build Big 4 / Controllership ASC 326 / IFRS 9 CECL Credit Loss & AR Aging Audit Memo Markdown! */
export function buildCeclMemoMarkdown(
  report: CeclAuditReport,
  engagement?: EngagementMetadata,
): string {
  const cur = report.currency;
  const m = report.metrics;
  const lines: string[] = [
    `# Crossfoot Institutional ASC 326 / IFRS 9 CECL Allowance for Credit Losses Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Source:** ${mdEsc(report.sourceName)}${report.sheetEvaluated ? ` (${mdEsc(report.sheetEvaluated)})` : ""}`,
    `- **Accounting Standard:** ${m.standardLabel}`,
    `- **Currency:** ${cur}`,
    `- **Overall Verdict:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
  ];
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${mdEsc(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdEsc(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdEsc(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdEsc(engagement.reviewer)}`);
  lines.push(``);

  if (m.periodCount > 0) {
    lines.push(`## Executive CECL Summary (${mdEsc(m.latestPeriod ?? "Latest Period")})`, ``);
    if (m.latestGrossAr !== undefined) lines.push(`- **Gross Accounts Receivable:** ${formatMoney(m.latestGrossAr, cur)}`);
    if (m.latestEndAllowance !== undefined) {
      lines.push(
        `- **Ending CECL Allowance:** ${formatMoney(m.latestEndAllowance, cur)}${
          m.latestAllowanceCoveragePct !== undefined ? ` (${formatPct(m.latestAllowanceCoveragePct)} of Gross AR)` : ""
        }`,
      );
    }
    if (m.latestNetAr !== undefined) lines.push(`- **Net Accounts Receivable:** ${formatMoney(m.latestNetAr, cur)}`);
    if (m.latestProvisionExpense !== undefined) lines.push(`- **Credit Loss Provision:** ${formatMoney(m.latestProvisionExpense, cur)}`);
    if (m.latestWriteOffs !== undefined) lines.push(`- **Write-Offs:** ${formatMoney(m.latestWriteOffs, cur)}`);
    if (m.latestPastDue90PlusPct !== undefined) lines.push(`- **90+ Days Past Due Share:** ${formatPct(m.latestPastDue90PlusPct)}`);
    lines.push(``);
  }

  if (report.checks.length > 0) {
    lines.push(
      `## ASC 326 / IFRS 9 Mathematical Verification Schedule`,
      ``,
      `| ID | Period | Check | Expected | Actual | Status | Cells | Detail |`,
      `| --- | --- | --- | ---: | ---: | :---: | --- | --- |`,
    );
    for (const c of report.checks) {
      const refsStr = c.refs.length > 0 ? c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") : "—";
      lines.push(
        `| ${c.id} | ${mdEsc(c.period ?? "—")} | ${mdEsc(c.title)} | ${mdEsc(c.formattedExpected ?? "—")} | ${mdEsc(c.formattedActual ?? "—")} | **${c.status}** | ${mdEsc(refsStr)} | ${mdEsc(c.detail)} |`,
      );
    }
    lines.push(``);
  }

  if (report.warnings.length > 0) {
    lines.push(`## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${mdEsc(w)}`);
    lines.push(``);
  }
  return lines.join("\n");
}

/**
 * Crossfoot v3.5.0 — Institutional ASC 842 / IFRS 16 Lease Liability & Right-of-Use (ROU) Asset
 * Amortization Audit Engine (Round 25 Hardened)!
 *
 * Deterministically audits corporate lease schedules, Big 4 ASC 842 / IFRS 16 audit workpapers,
 * real-estate / equipment lease amortization tables (both vertical period-row AND horizontal
 * period-column layouts!):
 *  1. Initial Lease Liability Present Value Proof (`LEASE_PV_INITIAL_LIABILITY`):
 *     Proves Initial Lease Liability === PV(IBR * periodFraction, Cash Lease Payments) under
 *     End-of-Period (ordinary annuity), Beginning-of-Period (annuity due), AND ASC 842 Annuity Due
 *     Convention A (Day-1 payment recorded in Prepaid Rent, Beg_1 = PV(payments 2..N)) (RT25-08!),
 *     supporting fixed, escalating, step-rent, and $0 free-rent payment schedules!
 *  2. Initial ROU Asset Proof (`ROU_ASSET_INITIAL_PROOF`, ASC 842-20-30-5 / IFRS 16.24):
 *     Initial ROU Asset === Initial Lease Liability + Initial Direct Costs + Prepaid Rent - Lease Incentives
 *  3. Periodic Interest Accretion Proof (`LEASE_INTEREST_ACCRETION`):
 *     - End-of-period: Interest(t) === Beginning Liability(t) * IBR * periodFraction
 *     - Beginning-of-period (annuity due): Interest(t) === (Beginning Liability(t) - Payment(t)) * IBR * periodFraction
 *     (RT25-03: preserves exact signs & never silently clamps overpayments to 0!)
 *  4. Lease Liability Rollforward & Inter-Period Carryforward (`LEASE_LIABILITY_ROLLFORWARD`):
 *     Ending Liability(t) === Beginning Liability(t) + Interest(t) - Cash Payment(t), plus Beg(t) === End(t-1),
 *     plus explicit non-negativity proof on Lease Liability (RT25-03!)
 *  5. ROU Asset Rollforward & Inter-Period Carryforward (`ROU_ASSET_ROLLFORWARD`):
 *     Ending ROU(t) === Beginning ROU(t) - ROU Amortization(t) (preserving legitimate negative Operating
 *     ROU Amortization during free-rent periods where Interest > SL Expense — RT25-03!), plus Beg(t) === End(t-1)
 *     and explicit non-negativity proof on ROU Asset!
 *  6. ASC 842 Operating vs. Finance / IFRS 16 Expense & Amortization Proof (`ASC842_EXPENSE_AMORTIZATION`):
 *     - Operating Lease (ASC 842): Straight-Line Lease Expense === (Total Payments + IDC + Prepaid - Incentives) / N,
 *       and signed ROU Amortization(t) === Straight-Line Expense - Interest Accretion(t)
 *     - Finance Lease / IFRS 16: Straight-Line ROU Amortization(t) === (Initial ROU - Residual) / N,
 *       and Total Lease Expense(t) === Interest Accretion(t) + ROU Amortization(t)
 *     (RT25-05: normalizes term units Years/Quarters/Months & guards partial-term schedules!)
 *  7. Terminal Zero-Balance Proof (`LEASE_TERMINAL_ZERO_PROOF`):
 *     Final-period Ending Lease Liability === 0 AND Ending ROU Asset === 0 (guarded on full-term rollforward schedules — RT25-04/RT25-05!)
 *  8. Current / Non-Current Classification Split (`SHORT_LONG_TERM_SPLIT`):
 *     Current >= 0, Non-Current >= 0, Current <= Total, AND Current + Non-Current === Total Ending Lease Liability (RT25-03!)
 *  9. Fail-closed `LEASE_EVAL_ERROR` halting across ALL cells in schedule bounding box & assumptions (RT25-09!)
 *     & strict non-lease 3-statement Balance Sheet exclusion (RT25-04!)
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
  type XlsxSheetModel,
} from "./types.ts";

export type LeaseCheckKind =
  | "LEASE_PV_INITIAL_LIABILITY"
  | "ROU_ASSET_INITIAL_PROOF"
  | "LEASE_INTEREST_ACCRETION"
  | "LEASE_LIABILITY_ROLLFORWARD"
  | "ROU_ASSET_ROLLFORWARD"
  | "ASC842_EXPENSE_AMORTIZATION"
  | "LEASE_TERMINAL_ZERO_PROOF"
  | "SHORT_LONG_TERM_SPLIT"
  | "LEASE_EVAL_ERROR";

export type LeaseCheckStatus = "PASS" | "WARNING" | "FAIL";

export type LeaseClassification = "OPERATING" | "FINANCE";
export type LeasePaymentTiming = "END" | "BEGINNING";
export type LeasePeriodFrequency = "ANNUAL" | "QUARTERLY" | "MONTHLY";
type TermUnit = "YEARS" | "QUARTERS" | "MONTHS" | "PERIODS";

export interface LeaseCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface LeaseAuditCheck {
  id: string;
  kind: LeaseCheckKind;
  sheet?: string;
  period?: string;
  title: string;
  status: LeaseCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: LeaseCellRef[];
}

export interface LeasePeriodSnapshot {
  period: string;
  periodIndex: number;
  beginningLiability?: number;
  cashPayment?: number;
  interestAccretion?: number;
  endingLiability?: number;
  beginningRou?: number;
  rouAmortization?: number;
  endingRou?: number;
  straightLineExpense?: number;
  totalLeaseExpense?: number;
  currentLiability?: number;
  nonCurrentLiability?: number;
  refs: LeaseCellRef[];
}

export interface LeaseSummaryMetrics {
  leaseType: LeaseClassification;
  standardLabel: "ASC 842 Operating" | "ASC 842 Finance / IFRS 16";
  paymentTiming: LeasePaymentTiming;
  frequency: LeasePeriodFrequency;
  discountRateIbr?: number;
  termPeriods?: number;
  initialLeaseLiability?: number;
  computedPvLiability?: number;
  initialDirectCosts?: number;
  prepaidRent?: number;
  leaseIncentives?: number;
  initialRouAsset?: number;
  totalUndiscountedPayments?: number;
  straightLineExpensePerPeriod?: number;
  endingLeaseLiability?: number;
  endingRouAsset?: number;
  periodCount: number;
}

export interface LeaseAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  sheetEvaluated?: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: LeaseSummaryMetrics;
  schedule: LeasePeriodSnapshot[];
  checks: LeaseAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface LeaseAuditOptions {
  materiality?: number;
  leaseType?: LeaseClassification;
  paymentTiming?: LeasePaymentTiming;
}

type LeaseAssumptionKey =
  | "IBR"
  | "TERM_PERIODS"
  | "INITIAL_LIABILITY"
  | "INITIAL_DIRECT_COSTS"
  | "PREPAID_RENT"
  | "LEASE_INCENTIVES"
  | "INITIAL_ROU_ASSET"
  | "STRAIGHT_LINE_EXPENSE"
  | "RESIDUAL_VALUE"
  | "USEFUL_LIFE";

type LeaseSeriesKey =
  | "BEG_LIABILITY"
  | "CASH_PAYMENT"
  | "INTEREST_ACCRETION"
  | "END_LIABILITY"
  | "BEG_ROU"
  | "ROU_AMORTIZATION"
  | "END_ROU"
  | "STRAIGHT_LINE_EXPENSE"
  | "TOTAL_LEASE_EXPENSE"
  | "CURRENT_LIABILITY"
  | "NON_CURRENT_LIABILITY";

interface ExtractedCell {
  value: number;
  rawNumber: number;
  ref: LeaseCellRef;
  termUnit?: TermUnit;
}

const SHEET_STRONG_LEASE_HINT_RE = /\b(asc\s*842|ifrs\s*16|lease\s+(?:sched|amort|audit|model|account|workpaper|table)|rou\s+asset\s+sched)\b/i;
const SHEET_WEAK_LEASE_HINT_RE = /\b(lease|rou\b|right[\s-]of[\s-]use|rent\s+sched)\b/i;
const FINANCE_HINT_RE = /\b(finance\s+lease|capital\s+lease|ifrs\s*16)\b/i;
const OPERATING_HINT_RE = /\b(operating\s+lease|asc\s*842\s+operating)\b/i;
const BEGINNING_TIMING_RE = /\b(annuity\s+due|beginning\s+of\s+period|beg(?:inning)?[\s-]+of[\s-]+period|paid\s+in\s+advance|advance\s+payment|type\s*=\s*1)\b/i;
const END_TIMING_RE = /\b(ordinary\s+annuity|end\s+of\s+period|end[\s-]+of[\s-]+period|paid\s+in\s+arrears|arrears|type\s*=\s*0)\b/i;
const ZERO_PERIOD_RE = /^(?:0|period\s*0|per\s*0|year\s*0|yr\s*0|m\s*0|mo\s*0|month\s*0|q\s*0|commencement|day\s*0|day\s*1|initial|inception)\b/i;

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

function formatPct(dec: number): string {
  return `${(dec * 100).toFixed(2)}%`;
}

function mdEsc(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

// RT25-09: Case-insensitive check covering ALL Excel 365 error literals!
const EXCEL_ERROR_LITERAL_RE = /^#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A!?|NULL!|CALC!|SPILL!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/i;

function isErrorVal(v: unknown): string | null {
  if (typeof v === "string" && EXCEL_ERROR_LITERAL_RE.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return null;
}

// RT25-06: Only inspect top banner/title text and require explicit currency/unit phrases (never trigger on bare `(b)`/`(m)`/`(k)` footnotes!)
function detectSheetScaleMultiplier(bannerText: string): number {
  const lower = bannerText.toLowerCase();
  if (/\(\s*(?:(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:billions?|bn|b)|in\s+billions?)\s*\)|\b(?:usd|eur|gbp|\$|€|£)?\s*in\s+billions?\b/.test(lower)) {
    return 1_000_000_000;
  }
  if (/\(\s*(?:(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:millions?|mm|m)|in\s+millions?)\s*\)|\b(?:usd|eur|gbp|\$|€|£)?\s*in\s+millions?\b/.test(lower)) {
    return 1_000_000;
  }
  if (/\(\s*(?:(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:thousands?|000'?s?|k)|in\s+thousands?)\s*\)|\b(?:usd|eur|gbp|\$|€|£)?\s*in\s+thousands?\b/.test(lower)) {
    return 1_000;
  }
  return 1;
}

function detectSheetCurrency(sheetText: string): string {
  if (/\bEUR\b|€/.test(sheetText)) return "EUR";
  if (/\bGBP\b|£/.test(sheetText)) return "GBP";
  return "USD";
}

// RT25-19: Convert unformatted percentage numbers (e.g. `1.0` for 1% or `6.0` for 6% when `%` numFmt is absent)!
function normalizeRateDecimal(raw: number, numFmt?: string, labelText?: string): number {
  if (numFmt && numFmt.includes("%")) return raw;
  const lbl = (labelText ?? "").toLowerCase();
  if (/\(%\)|%\s*$/.test(lbl) && Math.abs(raw) >= 0.5) return raw / 100;
  if (Math.abs(raw) >= 0.5) return raw / 100;
  return raw;
}

function parseTermUnit(label: string): TermUnit {
  const s = label.toLowerCase();
  if (/\b(months?|mos?\.?)\b/.test(s)) return "MONTHS";
  if (/\b(quarters?|qtrs?\.?)\b/.test(s)) return "QUARTERS";
  if (/\b(years?|yrs?\.?)\b/.test(s)) return "YEARS";
  return "PERIODS";
}

function normalizeTermToFrequency(termVal: number, unit: TermUnit, freq: LeasePeriodFrequency): number {
  if (unit === "PERIODS") return termVal;
  const years = unit === "YEARS" ? termVal : unit === "QUARTERS" ? termVal / 4 : termVal / 12;
  if (freq === "MONTHLY") return years * 12;
  if (freq === "QUARTERLY") return years * 4;
  return years;
}

// RT25-07: Treat `Period 1..60` as frequency-neutral so monthly/quarterly banner cues are NEVER overridden!
function parsePeriodFrequency(periodLabels: string[], sheetText: string): LeasePeriodFrequency {
  let monthlyHits = 0;
  let quarterlyHits = 0;
  let annualHits = 0;
  for (const p of periodLabels) {
    const s = p.trim();
    if (/^(?:m|mo|month)\s*\d+\b|^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\b/i.test(s)) {
      monthlyHits++;
    } else if (/^q[1-4]\b|^qtr\s*\d+\b|^quarter\s*\d+\b/i.test(s)) {
      quarterlyHits++;
    } else if (/^(?:yr|year|fy)\s*\d+\b|^20\d{2}[ae]?$/i.test(s)) {
      annualHits++;
    }
  }
  if (monthlyHits > 0 && monthlyHits >= quarterlyHits && monthlyHits >= annualHits) return "MONTHLY";
  if (quarterlyHits > 0 && quarterlyHits >= annualHits) return "QUARTERLY";
  if (annualHits > 0) return "ANNUAL";
  if (/\bmonthly\b/i.test(sheetText)) return "MONTHLY";
  if (/\bquarterly\b/i.test(sheetText)) return "QUARTERLY";
  return "ANNUAL";
}

function frequencyFraction(freq: LeasePeriodFrequency): number {
  if (freq === "MONTHLY") return 1 / 12;
  if (freq === "QUARTERLY") return 1 / 4;
  return 1;
}

function isPeriodLabel(raw: string): boolean {
  const s = normLabel(raw);
  if (!s) return false;
  if (/^(?:year|yr|fy|period|per|q|qtr|quarter|month|mo|m)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return true;
  if (/^q[1-4](?:\s*['’]?\d{2,4}|\s+fy\d{2,4})?$/i.test(s)) return true;
  if (/^(?:fy\s*)?20\d{2}[ae]?$/i.test(s)) return true;
  if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s-]+\d{2,4}$/i.test(s)) return true;
  return false;
}

function classifyAssumptionLabel(rawLabel: string): LeaseAssumptionKey | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;

  if (/\b(incremental\s+borrowing\s+rate|ibr\b|implicit\s+(?:lease\s+)?rate|lease\s+discount\s+rate|discount\s+rate\s*\(ibr\)|discount\s+rate)\b/.test(s)) {
    return "IBR";
  }
  if (/\b(lease\s+term|term\s*\((?:years?|yrs?|months?|mos?|quarters?|qtrs?|periods?)\)|number\s+of\s+(?:lease\s+)?periods)\b/.test(s)) {
    return "TERM_PERIODS";
  }
  if (/\b(initial\s+lease\s+liability|present\s+value\s+of\s+(?:lease\s+)?payments|pv\s+of\s+lease\s+payments|day\s*1\s+lease\s+liability|commencement\s+lease\s+liability)\b/.test(s)) {
    return "INITIAL_LIABILITY";
  }
  if (/\b(initial\s+direct\s+costs?|idc\b|direct\s+origination\s+costs?)\b/.test(s)) {
    return "INITIAL_DIRECT_COSTS";
  }
  if (/\b(prepaid\s+(?:lease\s+)?(?:rent|payments?)|rent\s+paid\s+at\s+commencement)\b/.test(s)) {
    return "PREPAID_RENT";
  }
  if (/\b(lease\s+incentives?(?:\s+received)?|ti\s+allowance|tenant\s+improvement\s+allowance)\b/.test(s)) {
    return "LEASE_INCENTIVES";
  }
  if (/\b(initial\s+(?:rou|right[\s-]of[\s-]use)\s+asset|day\s*1\s+(?:rou|right[\s-]of[\s-]use)\s+asset|commencement\s+(?:rou|right[\s-]of[\s-]use)\s+asset)\b/.test(s)) {
    return "INITIAL_ROU_ASSET";
  }
  if (/\b(straight[\s-]line\s+(?:lease\s+)?expense|annual\s+straight[\s-]line\s+expense|periodic\s+lease\s+expense)\b/.test(s)) {
    return "STRAIGHT_LINE_EXPENSE";
  }
  if (/\b(guaranteed\s+residual\s+value|residual\s+value|bargain\s+purchase\s+option|purchase\s+option\s+price)\b/.test(s)) {
    return "RESIDUAL_VALUE";
  }
  if (/\b(useful\s+life|economic\s+life)\b/.test(s)) {
    return "USEFUL_LIFE";
  }
  return null;
}

function classifySeriesLabel(rawLabel: string): LeaseSeriesKey | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;

  // Exclude initial Day-1 assumption rows from periodic schedule series
  if (/^\s*(initial|day\s*1|commencement)\b/.test(s)) return null;

  // Check NON_CURRENT before CURRENT because `-` creates a word boundary before `current` in `non-current`!
  if (/\b(non[\s-]?current|long[\s-]?term)\s+(?:portion\s+of\s+)?lease\s+liabilit/.test(s)) {
    return "NON_CURRENT_LIABILITY";
  }
  if (/\b(current|short[\s-]?term)\s+(?:portion\s+of\s+)?lease\s+liabilit/.test(s)) {
    return "CURRENT_LIABILITY";
  }

  if (/\b(beg(?:inning)?|opening|start(?:ing)?)\s+(?:lease\s+)?liabilit/.test(s)) {
    return "BEG_LIABILITY";
  }
  if (/\b(end(?:ing)?|closing)\s+(?:lease\s+)?liabilit/.test(s) || /^total\s+lease\s+liabilit/.test(s)) {
    return "END_LIABILITY";
  }
  if (/\b(beg(?:inning)?|opening|start(?:ing)?)\s+(?:rou|right[\s-]of[\s-]use)(?:\s+asset)?\b/.test(s)) {
    return "BEG_ROU";
  }
  if (/\b(end(?:ing)?|closing)\s+(?:rou|right[\s-]of[\s-]use)(?:\s+asset)?\b/.test(s) || /^total\s+(?:rou|right[\s-]of[\s-]use)\s+asset/.test(s)) {
    return "END_ROU";
  }
  // RT25-18: Include IFRS 16 "Depreciation of ROU Asset" / "ROU Asset Depreciation"
  if (
    /\b((?:rou|right[\s-]of[\s-]use)(?:\s+asset)?\s+(?:amort(?:ization)?|deprec(?:iation)?)|(?:amort(?:ization)?|deprec(?:iation)?)\s+of\s+(?:rou|right[\s-]of[\s-]use))\b/.test(
      s,
    )
  ) {
    return "ROU_AMORTIZATION";
  }
  // RT25-18: Include IFRS 16 "Unwind of Discount" & "Interest Expense" inside lease schedules
  if (
    /\b(interest\s+accretion|lease\s+interest(?:\s+expense)?|accretion\s+of\s+(?:lease\s+)?liability|imputed\s+interest|interest\s+on\s+lease|unwind\s+of\s+discount|finance\s+cost)\b/.test(
      s,
    ) ||
    /^interest\s+expense$/.test(s)
  ) {
    return "INTEREST_ACCRETION";
  }
  if (/\b(cash\s+(?:lease\s+)?payment|lease\s+payment|rent\s+payment|scheduled\s+(?:lease\s+)?payment|cash\s+rent)\b/.test(s)) {
    return "CASH_PAYMENT";
  }
  if (/\b(straight[\s-]line\s+(?:lease\s+)?expense|sl\s+lease\s+expense)\b/.test(s)) {
    return "STRAIGHT_LINE_EXPENSE";
  }
  if (/\b(total\s+(?:lease\s+)?(?:expense|cost)|periodic\s+lease\s+(?:expense|cost)|operating\s+lease\s+cost|finance\s+lease\s+cost)\b/.test(s)) {
    return "TOTAL_LEASE_EXPENSE";
  }
  return null;
}

function getNumericFromCell(cell: {
  evaluatedValue?: unknown;
  cachedValue?: unknown;
  rawValue?: unknown;
}): number | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue !== undefined ? cell.cachedValue : cell.rawValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  return null;
}

function getErrorFromCell(cell: {
  evaluatedValue?: unknown;
  cachedValue?: unknown;
  rawValue?: unknown;
  rawType?: string;
  staleCheckStatus?: string;
}): string | null {
  const lit = isErrorVal(cell.evaluatedValue) ?? isErrorVal(cell.cachedValue) ?? isErrorVal(cell.rawValue);
  if (lit) return lit;
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function getStringFromCell(cell: {
  evaluatedValue?: unknown;
  cachedValue?: unknown;
  rawValue?: unknown;
}): string | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue !== undefined ? cell.cachedValue : cell.rawValue;
  if (typeof v === "string" && v.trim()) return v.trim();
  return null;
}

interface ParsedSheetLeaseData {
  sheetName: string;
  currency: string;
  scale: number;
  sheetText: string;
  assumptions: Map<LeaseAssumptionKey, ExtractedCell>;
  periods: {
    period: string;
    periodIndex: number;
    values: Map<LeaseSeriesKey, ExtractedCell>;
  }[];
  evalErrors: { ref: LeaseCellRef; err: string; isDay1: boolean }[];
  hasRollforwardSeries: boolean;
  score: number;
}

function parseSheetForLease(sh: XlsxSheetModel): ParsedSheetLeaseData {
  const rowsMap = new Map<number, { col: number; address: string; cell: any }[]>();
  const textSnippets: string[] = [sh.name];
  const bannerSnippets: string[] = [sh.name];

  for (const c of sh.cells.values()) {
    const arr = rowsMap.get(c.row) ?? [];
    arr.push({ col: c.col, address: c.address, cell: c });
    rowsMap.set(c.row, arr);
    const s = getStringFromCell(c);
    if (s) {
      if (textSnippets.length < 400) textSnippets.push(s);
      // RT25-06: Restrict scale detection to top header/banner rows (rows 1..5)!
      if (c.row <= 5 && bannerSnippets.length < 40) bannerSnippets.push(s);
    }
  }
  for (const arr of rowsMap.values()) arr.sort((a, b) => a.col - b.col);

  const sheetText = textSnippets.join(" | ");
  const bannerText = bannerSnippets.join(" | ");
  const scale = detectSheetScaleMultiplier(bannerText);
  const currency = detectSheetCurrency(sheetText);

  const assumptions = new Map<LeaseAssumptionKey, ExtractedCell>();
  const evalErrors: { ref: LeaseCellRef; err: string; isDay1: boolean }[] = [];
  const seenErrAddrs = new Set<string>();
  const pushErr = (address: string, label: string | undefined, err: string, isDay1: boolean) => {
    const key = `${sh.name}!${address}`;
    if (seenErrAddrs.has(key)) return;
    seenErrAddrs.add(key);
    evalErrors.push({ ref: { sheet: sh.name, address, label }, err, isDay1 });
  };

  const sortedRowNums = [...rowsMap.keys()].sort((a, b) => a - b);

  // 1) Scan top / side assumption rows (key-value pairs)
  for (const r of sortedRowNums) {
    const rowCells = rowsMap.get(r)!;
    for (let i = 0; i < rowCells.length; i++) {
      const labelStr = getStringFromCell(rowCells[i]!.cell);
      if (!labelStr) continue;
      const aKey = classifyAssumptionLabel(labelStr);
      if (!aKey) continue;

      for (let j = i + 1; j < rowCells.length; j++) {
        const cand = rowCells[j]!;
        const err = getErrorFromCell(cand.cell);
        if (err) {
          pushErr(cand.address, labelStr, err, true);
          break;
        }
        const num = getNumericFromCell(cand.cell);
        if (num !== null) {
          let scaled = num;
          if (aKey === "IBR") {
            scaled = normalizeRateDecimal(num, cand.cell.numFmt, labelStr);
          } else if (aKey === "TERM_PERIODS" || aKey === "USEFUL_LIFE") {
            scaled = num;
          } else {
            scaled = num * scale;
          }
          if (!assumptions.has(aKey)) {
            assumptions.set(aKey, {
              value: scaled,
              rawNumber: num,
              ref: { sheet: sh.name, address: cand.address, label: normLabel(labelStr) },
              termUnit: aKey === "TERM_PERIODS" || aKey === "USEFUL_LIFE" ? parseTermUnit(labelStr) : undefined,
            });
          }
          break;
        }
      }
    }
  }

  // 2A) Try VERTICAL table layout: header row has >= 2 LeaseSeriesKey columns; subsequent rows are periods!
  const verticalPeriods: { period: string; periodIndex: number; values: Map<LeaseSeriesKey, ExtractedCell> }[] = [];
  let bestHeaderRow = -1;
  let bestColMap = new Map<number, { key: LeaseSeriesKey; label: string }>();

  for (const r of sortedRowNums) {
    const rowCells = rowsMap.get(r)!;
    const colMap = new Map<number, { key: LeaseSeriesKey; label: string }>();
    for (const item of rowCells) {
      const s = getStringFromCell(item.cell);
      if (!s) continue;
      const sKey = classifySeriesLabel(s);
      if (sKey && ![...colMap.values()].some((v) => v.key === sKey)) {
        colMap.set(item.col, { key: sKey, label: normLabel(s) });
      }
    }
    if (colMap.size >= 2 && colMap.size > bestColMap.size) {
      bestColMap = colMap;
      bestHeaderRow = r;
    }
  }

  const verticalErrors: { address: string; label?: string; err: string }[] = [];
  if (bestHeaderRow >= 0 && bestColMap.size >= 2) {
    const minSeriesCol = Math.min(...bestColMap.keys());
    const cashPaymentCol = [...bestColMap.entries()].find(([, v]) => v.key === "CASH_PAYMENT")?.[0];
    let pIdx = 0;
    for (const r of sortedRowNums) {
      if (r <= bestHeaderRow) continue;
      const rowCells = rowsMap.get(r)!;
      const labelCandidate = rowCells
        .filter((x) => x.col < minSeriesCol)
        .map((x) => getStringFromCell(x.cell) ?? (getNumericFromCell(x.cell) !== null ? String(getNumericFromCell(x.cell)) : ""))
        .filter(Boolean)
        .join(" ")
        .trim();

      // RT25-09: Scan ALL cells on schedule rows (including unmapped Check / Principal / Total columns!) for formula errors!
      if (/^(?:total|sum|grand\s+total|check|subtotal|summary)\b/i.test(labelCandidate)) {
        for (const item of rowCells) {
          const err = getErrorFromCell(item.cell);
          if (err) verticalErrors.push({ address: item.address, label: labelCandidate, err });
        }
        // RT25-18: Stop accumulating periods after a terminal Total row so maturity disclosures below aren't absorbed!
        if (verticalPeriods.length > 0 && /^(?:total|grand\s+total|sum)\b/i.test(labelCandidate)) break;
        continue;
      }

      const values = new Map<LeaseSeriesKey, ExtractedCell>();
      let hasAnyNumeric = false;
      for (const item of rowCells) {
        const err = getErrorFromCell(item.cell);
        if (err) {
          const mappedLbl = bestColMap.get(item.col)?.label ?? "schedule cell";
          verticalErrors.push({ address: item.address, label: `${labelCandidate || `Period ${pIdx + 1}`} ${mappedLbl}`, err });
          continue;
        }
        const mapped = bestColMap.get(item.col);
        if (!mapped) continue;
        const num = getNumericFromCell(item.cell);
        if (num !== null) {
          hasAnyNumeric = true;
          values.set(mapped.key, {
            value: num * scale,
            rawNumber: num,
            ref: { sheet: sh.name, address: item.address, label: `${labelCandidate || `Period ${pIdx + 1}`} — ${mapped.label}` },
          });
        }
      }
      if (!hasAnyNumeric) {
        if (verticalPeriods.length > 0 && !labelCandidate) break;
        continue;
      }
      // RT25-18: Treat blank Cash Payment cell on a populated period row as $0 (free-rent period!)
      if (cashPaymentCol !== undefined && !values.has("CASH_PAYMENT")) {
        const hasErrOnCash = rowCells.some((it) => it.col === cashPaymentCol && getErrorFromCell(it.cell) !== null);
        if (!hasErrOnCash) {
          values.set("CASH_PAYMENT", {
            value: 0,
            rawNumber: 0,
            ref: { sheet: sh.name, address: `R${r}C${cashPaymentCol}`, label: `${labelCandidate || `Period ${pIdx + 1}`} — Cash Payment (Blank = 0)` },
          });
        }
      }
      // Exclude Commencement / Period 0 row from amortization periods, capturing Initial Liability / Initial ROU if absent!
      if (ZERO_PERIOD_RE.test(labelCandidate)) {
        const endLiab = values.get("END_LIABILITY") ?? values.get("BEG_LIABILITY");
        if (endLiab && !assumptions.has("INITIAL_LIABILITY")) {
          assumptions.set("INITIAL_LIABILITY", endLiab);
        }
        const endRou = values.get("END_ROU") ?? values.get("BEG_ROU");
        if (endRou && !assumptions.has("INITIAL_ROU_ASSET")) {
          assumptions.set("INITIAL_ROU_ASSET", endRou);
        }
        continue;
      }

      pIdx++;
      const periodName = labelCandidate || `Period ${pIdx}`;
      verticalPeriods.push({ period: periodName, periodIndex: pIdx, values });
    }
  }

  // 2B) Try HORIZONTAL table layout: header row has period labels (`Year 1`, `Year 2`, ...), rows are LeaseSeriesKeys!
  let horizontalPeriods: { period: string; periodIndex: number; values: Map<LeaseSeriesKey, ExtractedCell> }[] = [];
  let bestPeriodRow = -1;
  let bestPeriodCols: { col: number; label: string; isZeroPeriod: boolean }[] = [];

  for (const r of sortedRowNums) {
    const rowCells = rowsMap.get(r)!;
    const pCols: { col: number; label: string; isZeroPeriod: boolean }[] = [];
    for (const item of rowCells) {
      const s = getStringFromCell(item.cell);
      if (s && (isPeriodLabel(s) || ZERO_PERIOD_RE.test(s))) {
        pCols.push({ col: item.col, label: normLabel(s), isZeroPeriod: ZERO_PERIOD_RE.test(s) });
      }
    }
    if (pCols.length >= 2 && pCols.length > bestPeriodCols.length) {
      bestPeriodCols = pCols;
      bestPeriodRow = r;
    }
  }

  const horizontalErrors: { address: string; label?: string; err: string }[] = [];
  if (bestPeriodRow >= 0 && bestPeriodCols.length >= 2) {
    const minPCol = bestPeriodCols[0]!.col;
    const zeroCols = new Set(bestPeriodCols.filter((pc) => pc.isZeroPeriod).map((pc) => pc.col));
    const activePeriodCols = bestPeriodCols.filter((pc) => !pc.isZeroPeriod);
    const periodBuckets = activePeriodCols.map((pc, idx) => ({
      col: pc.col,
      period: pc.label,
      periodIndex: idx + 1,
      values: new Map<LeaseSeriesKey, ExtractedCell>(),
    }));
    const colToBucket = new Map(periodBuckets.map((b) => [b.col, b]));
    let hasCashPaymentRow = false;

    for (const r of sortedRowNums) {
      if (r <= bestPeriodRow) continue;
      const rowCells = rowsMap.get(r)!;
      const labelCell = rowCells.find((x) => x.col < minPCol && getStringFromCell(x.cell) !== null);
      const labelStr = labelCell ? getStringFromCell(labelCell.cell)! : "";
      const sKey = labelStr ? classifySeriesLabel(labelStr) : null;

      // RT25-09: Scan ALL cells in the schedule row (even unmapped rows like Total/Check!) for formula errors
      for (const item of rowCells) {
        if (item.col < minPCol) continue;
        const err = getErrorFromCell(item.cell);
        if (err) {
          horizontalErrors.push({ address: item.address, label: labelStr || `Row ${r}`, err });
        }
      }
      if (!sKey) continue;
      if (sKey === "CASH_PAYMENT") hasCashPaymentRow = true;

      for (const item of rowCells) {
        if (item.col < minPCol) continue;
        if (getErrorFromCell(item.cell)) continue;
        const num = getNumericFromCell(item.cell);
        if (num === null) continue;
        // RT25-18: Capture Period 0 column into Day-1 assumptions instead of treating it as Period 1!
        if (zeroCols.has(item.col)) {
          if ((sKey === "END_LIABILITY" || sKey === "BEG_LIABILITY") && !assumptions.has("INITIAL_LIABILITY")) {
            assumptions.set("INITIAL_LIABILITY", {
              value: num * scale,
              rawNumber: num,
              ref: { sheet: sh.name, address: item.address, label: `Commencement — ${normLabel(labelStr)}` },
            });
          }
          if ((sKey === "END_ROU" || sKey === "BEG_ROU") && !assumptions.has("INITIAL_ROU_ASSET")) {
            assumptions.set("INITIAL_ROU_ASSET", {
              value: num * scale,
              rawNumber: num,
              ref: { sheet: sh.name, address: item.address, label: `Commencement — ${normLabel(labelStr)}` },
            });
          }
          continue;
        }
        const bucket = colToBucket.get(item.col);
        if (!bucket) continue;
        if (!bucket.values.has(sKey)) {
          bucket.values.set(sKey, {
            value: num * scale,
            rawNumber: num,
            ref: { sheet: sh.name, address: item.address, label: `${bucket.period} — ${normLabel(labelStr)}` },
          });
        }
      }
    }

    horizontalPeriods = periodBuckets
      .filter((b) => b.values.size > 0)
      .map((b, i) => {
        if (hasCashPaymentRow && !b.values.has("CASH_PAYMENT")) {
          b.values.set("CASH_PAYMENT", {
            value: 0,
            rawNumber: 0,
            ref: { sheet: sh.name, address: `${b.period}`, label: `${b.period} — Cash Payment (Blank = 0)` },
          });
        }
        return { period: b.period, periodIndex: i + 1, values: b.values };
      });
  }

  const verticalScore = verticalPeriods.reduce((acc, p) => acc + p.values.size, 0);
  const horizontalScore = horizontalPeriods.reduce((acc, p) => acc + p.values.size, 0);
  const useVertical = verticalScore >= horizontalScore;
  const periods = useVertical ? verticalPeriods : horizontalPeriods;

  // Record schedule-level eval errors from the chosen layout
  const chosenErrors = useVertical ? verticalErrors : horizontalErrors;
  for (const e of chosenErrors) pushErr(e.address, e.label, e.err, false);

  // RT25-04: Require genuine lease-amortization rollforward semantics to activate (prevent false positives on generic 3-statement Balance Sheets!)
  const hasRollforwardSeries = periods.some(
    (p) =>
      p.values.has("BEG_LIABILITY") ||
      p.values.has("INTEREST_ACCRETION") ||
      p.values.has("ROU_AMORTIZATION") ||
      p.values.has("CASH_PAYMENT"),
  );
  const distinctSeriesKeys = new Set<LeaseSeriesKey>();
  for (const p of periods) for (const k of p.values.keys()) distinctSeriesKeys.add(k);

  const hasStrongHint = SHEET_STRONG_LEASE_HINT_RE.test(sheetText);
  const hasWeakHint = SHEET_WEAK_LEASE_HINT_RE.test(sheetText);
  const hasLeaseSpecificAssumptions =
    assumptions.has("INITIAL_LIABILITY") || assumptions.has("INITIAL_ROU_ASSET") || assumptions.has("LEASE_INCENTIVES");

  const isGenuineLeaseSheet =
    (hasRollforwardSeries && distinctSeriesKeys.size >= 2) ||
    (hasStrongHint && (periods.length > 0 || assumptions.size >= 2)) ||
    (hasLeaseSpecificAssumptions && assumptions.size >= 2);

  const totalScore = isGenuineLeaseSheet
    ? (hasStrongHint ? 30 : hasWeakHint ? 10 : 0) +
      assumptions.size * 5 +
      periods.reduce((acc, p) => acc + p.values.size, 0) +
      (hasRollforwardSeries ? 20 : 0)
    : 0;

  return {
    sheetName: sh.name,
    currency,
    scale,
    sheetText,
    assumptions,
    periods,
    evalErrors,
    hasRollforwardSeries,
    score: totalScore,
  };
}

function computePvOfPayments(
  payments: number[],
  periodRate: number,
  timing: LeasePaymentTiming,
): number {
  let pv = 0;
  for (let i = 0; i < payments.length; i++) {
    const exp = timing === "BEGINNING" ? i : i + 1;
    pv += payments[i]! / Math.pow(1 + periodRate, exp);
  }
  return pv;
}

/**
 * RT25-03: Normalize a single explicit column-level presentation sign convention ONCE per schedule
 * (e.g. if every non-zero cash payment is entered as a negative outflow `-100000`, flip the column to `+100000`
 * without masking individual sign errors via per-cell `Math.abs()`!).
 */
function detectOutflowSignFactor(values: Array<number | undefined>): 1 | -1 {
  const nonZero = values.filter((v): v is number => v !== undefined && Math.abs(v) > 1e-9);
  if (nonZero.length > 0 && nonZero.every((v) => v < 0)) return -1;
  return 1;
}

/**
 * Execute the Crossfoot v3.5.0 Institutional ASC 842 / IFRS 16 Lease Audit Engine.
 */
export function runLeaseAudit(
  input: {
    xlsxModel?: XlsxWorkbookModel;
    pdfModel?: PdfExtractionResult;
  },
  opts?: LeaseAuditOptions,
): LeaseAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "lease_schedule";
  const warnings: string[] = [];
  const checks: LeaseAuditCheck[] = [];

  const defaultMetrics: LeaseSummaryMetrics = {
    leaseType: opts?.leaseType ?? "OPERATING",
    standardLabel: (opts?.leaseType ?? "OPERATING") === "FINANCE" ? "ASC 842 Finance / IFRS 16" : "ASC 842 Operating",
    paymentTiming: opts?.paymentTiming ?? "END",
    frequency: "ANNUAL",
    periodCount: 0,
  };

  if (!input.xlsxModel || input.xlsxModel.sheets.length === 0) {
    warnings.push("ASC 842 / IFRS 16 Lease Audit requires an Excel workbook (.xlsx / .csv) with a lease amortization schedule.");
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: defaultMetrics,
      schedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  // Pick the highest-scoring genuine lease sheet (strict per-sheet isolation!)
  let best: ParsedSheetLeaseData | null = null;
  for (const sh of input.xlsxModel.sheets) {
    const parsed = parseSheetForLease(sh);
    if (parsed.score > 0 && (!best || parsed.score > best.score)) {
      best = parsed;
    }
  }

  if (!best || (best.periods.length === 0 && best.assumptions.size < 2)) {
    warnings.push("No ASC 842 / IFRS 16 lease schedule or ROU asset amortization table detected in workbook.");
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: defaultMetrics,
      schedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  const currency = best.currency;
  const sheetName = best.sheetName;
  const tol =
    typeof opts?.materiality === "number" && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? Math.max(opts.materiality, 1e-6)
      : Math.max(1.0, best.scale * 0.01);

  let checkIdx = 0;
  const pushCheck = (c: Omit<LeaseAuditCheck, "id">) => {
    checkIdx++;
    checks.push({ id: `LSE-${checkIdx}`, sheet: sheetName, ...c });
  };

  // 0) Fail-closed formula evaluation errors (tagged with Day 1 vs Schedule period for clean attribution — RT25-25!)
  if (best.evalErrors.length > 0) {
    for (const e of best.evalErrors) {
      pushCheck({
        kind: "LEASE_EVAL_ERROR",
        period: e.isDay1 ? "Day 1" : "Schedule",
        title: `Formula Evaluation Error (${e.err}) in ${e.ref.sheet}!${e.ref.address}`,
        status: "FAIL",
        severity: "RED",
        detail: `Cell ${e.ref.sheet}!${e.ref.address} (${e.ref.label ?? "lease schedule"}) evaluated to ${e.err} — halting sign-off until resolved.`,
        refs: [e.ref],
      });
    }
  }

  // Determine frequency, normalized term, classification, and column sign conventions
  const freq = parsePeriodFrequency(
    best.periods.map((p) => p.period),
    best.sheetText,
  );
  const pFrac = frequencyFraction(freq);

  const termCell = best.assumptions.get("TERM_PERIODS");
  const normalizedDeclaredTerm =
    termCell !== undefined && termCell.value > 0
      ? normalizeTermToFrequency(termCell.value, termCell.termUnit ?? "PERIODS", freq)
      : undefined;
  if (termCell !== undefined && termCell.value <= 0) {
    warnings.push(`Invalid non-positive Lease Term (${termCell.value}) ignored.`);
  }
  const isFullTerm =
    normalizedDeclaredTerm === undefined ||
    (best.periods.length > 0 && Math.abs(normalizedDeclaredTerm - best.periods.length) < 0.5);

  const cashSignFactor = detectOutflowSignFactor(best.periods.map((p) => p.values.get("CASH_PAYMENT")?.value));
  const amortSignFactor = detectOutflowSignFactor(best.periods.map((p) => p.values.get("ROU_AMORTIZATION")?.value));
  const slSignFactor = detectOutflowSignFactor(best.periods.map((p) => p.values.get("STRAIGHT_LINE_EXPENSE")?.value));
  const totExpSignFactor = detectOutflowSignFactor(best.periods.map((p) => p.values.get("TOTAL_LEASE_EXPENSE")?.value));

  let leaseType: LeaseClassification = opts?.leaseType ?? "OPERATING";
  if (!opts?.leaseType) {
    if (FINANCE_HINT_RE.test(best.sheetText) && !OPERATING_HINT_RE.test(best.sheetText)) {
      leaseType = "FINANCE";
    } else if (OPERATING_HINT_RE.test(best.sheetText)) {
      leaseType = "OPERATING";
    } else if (best.periods.length >= 2) {
      const a0 = best.periods[0]!.values.get("ROU_AMORTIZATION")?.value;
      const a1 = best.periods[1]!.values.get("ROU_AMORTIZATION")?.value;
      if (a0 !== undefined && a1 !== undefined) {
        const s0 = a0 * amortSignFactor;
        const s1 = a1 * amortSignFactor;
        const diff = Math.abs(s0 - s1);
        const base = Math.max(Math.abs(s0), Math.abs(s1), 1);
        if (diff / base < 0.005) {
          leaseType = "FINANCE";
        }
      }
    }
  }

  const ibrCell = best.assumptions.get("IBR");
  const initLiabCell = best.assumptions.get("INITIAL_LIABILITY") ?? best.periods[0]?.values.get("BEG_LIABILITY");
  const idcCell = best.assumptions.get("INITIAL_DIRECT_COSTS");
  const prepaidCell = best.assumptions.get("PREPAID_RENT");
  const incentivesCell = best.assumptions.get("LEASE_INCENTIVES");
  const initRouCell = best.assumptions.get("INITIAL_ROU_ASSET") ?? best.periods[0]?.values.get("BEG_ROU");
  const residualCell = best.assumptions.get("RESIDUAL_VALUE");
  const usefulLifeCell = best.assumptions.get("USEFUL_LIFE");

  const ibr = ibrCell?.value;
  const periodRate = ibr !== undefined ? ibr * pFrac : undefined;

  const paymentsAll = best.periods
    .map((p) => {
      const raw = p.values.get("CASH_PAYMENT")?.value;
      return raw !== undefined ? raw * cashSignFactor : undefined;
    })
    .filter((v): v is number => v !== undefined);
  const hasFullPayments = paymentsAll.length === best.periods.length && best.periods.length > 0;

  // RT25-08: Smart payment timing inference across non-zero periods + PV fallback (handles Period 1 free-rent!)
  let paymentTiming: LeasePaymentTiming = opts?.paymentTiming ?? "END";
  if (!opts?.paymentTiming) {
    if (BEGINNING_TIMING_RE.test(best.sheetText) && !END_TIMING_RE.test(best.sheetText)) {
      paymentTiming = "BEGINNING";
    } else if (END_TIMING_RE.test(best.sheetText)) {
      paymentTiming = "END";
    } else if (ibr !== undefined && periodRate !== undefined && initLiabCell && best.periods.length > 0) {
      let inferred: LeasePaymentTiming | null = null;
      for (const p of best.periods) {
        const beg = p.values.get("BEG_LIABILITY")?.value;
        const rawPmt = p.values.get("CASH_PAYMENT")?.value;
        const intVal = p.values.get("INTEREST_ACCRETION")?.value;
        if (beg !== undefined && rawPmt !== undefined && intVal !== undefined) {
          const pmt = rawPmt * cashSignFactor;
          if (Math.abs(pmt) <= 1e-6) continue; // Skip free-rent period!
          const expEnd = beg * periodRate;
          const expBeg = (beg - pmt) * periodRate;
          if (Math.abs(intVal - expBeg) < Math.abs(intVal - expEnd) && Math.abs(intVal - expBeg) <= tol * 2) {
            inferred = "BEGINNING";
            break;
          }
          if (Math.abs(intVal - expEnd) <= tol * 2) {
            inferred = "END";
            break;
          }
        }
      }
      if (!inferred && hasFullPayments && isFullTerm) {
        const pvEnd = computePvOfPayments(paymentsAll, periodRate, "END");
        const pvBeg = computePvOfPayments(paymentsAll, periodRate, "BEGINNING");
        const pvTol = Math.max(tol, Math.abs(pvEnd) * 0.0005);
        if (Math.abs(initLiabCell.value - pvBeg) <= pvTol && Math.abs(initLiabCell.value - pvBeg) < Math.abs(initLiabCell.value - pvEnd)) {
          inferred = "BEGINNING";
        }
      }
      if (inferred) paymentTiming = inferred;
    }
  }

  // Build schedule snapshot (preserving raw/signed values)
  const schedule: LeasePeriodSnapshot[] = best.periods.map((p) => {
    const refs: LeaseCellRef[] = [];
    for (const v of p.values.values()) refs.push(v.ref);
    return {
      period: p.period,
      periodIndex: p.periodIndex,
      beginningLiability: p.values.get("BEG_LIABILITY")?.value,
      cashPayment: p.values.get("CASH_PAYMENT")?.value,
      interestAccretion: p.values.get("INTEREST_ACCRETION")?.value,
      endingLiability: p.values.get("END_LIABILITY")?.value,
      beginningRou: p.values.get("BEG_ROU")?.value,
      rouAmortization: p.values.get("ROU_AMORTIZATION")?.value,
      endingRou: p.values.get("END_ROU")?.value,
      straightLineExpense: p.values.get("STRAIGHT_LINE_EXPENSE")?.value,
      totalLeaseExpense: p.values.get("TOTAL_LEASE_EXPENSE")?.value,
      currentLiability: p.values.get("CURRENT_LIABILITY")?.value,
      nonCurrentLiability: p.values.get("NON_CURRENT_LIABILITY")?.value,
      refs,
    };
  });

  // ── Check 1: Initial Lease Liability Present Value Proof ──
  let computedPvLiability: number | undefined;
  const totalUndiscountedPayments = hasFullPayments
    ? paymentsAll.reduce((acc, x) => acc + x, 0)
    : undefined;
  const prepaidVal = prepaidCell ? prepaidCell.value : 0;

  // RT25-08: Detect ASC 842 Annuity Due Convention A (Day-1 payment paid at commencement in Prepaid Rent, Beg_1 = PV(payments[1..N-1]))
  let isConventionA = false;
  if (periodRate !== undefined && initLiabCell && hasFullPayments && isFullTerm) {
    if (initLiabCell.value < -tol) {
      pushCheck({
        kind: "LEASE_PV_INITIAL_LIABILITY",
        period: "Day 1",
        title: "Negative Initial Lease Liability Detected",
        status: "FAIL",
        severity: "RED",
        expectedValue: 0,
        actualValue: initLiabCell.value,
        formattedExpected: `>= ${formatMoney(0, currency)}`,
        formattedActual: formatMoney(initLiabCell.value, currency),
        detail: `Initial Lease Liability (${formatMoney(initLiabCell.value, currency)}) is negative — lease liability must be non-negative.`,
        refs: [initLiabCell.ref],
      });
    } else {
      const pvStandard = computePvOfPayments(paymentsAll, periodRate, paymentTiming);
      const pvTol = Math.max(tol, Math.abs(pvStandard) * 0.0005);
      let expectedPv = pvStandard;
      if (
        paymentTiming === "BEGINNING" &&
        paymentsAll.length >= 2 &&
        Math.abs(prepaidVal - paymentsAll[0]!) <= Math.max(tol, Math.abs(paymentsAll[0]!) * 0.001)
      ) {
        const pvConvA = computePvOfPayments(paymentsAll.slice(1), periodRate, "END");
        if (Math.abs(initLiabCell.value - pvConvA) <= pvTol && Math.abs(initLiabCell.value - pvStandard) > pvTol) {
          expectedPv = pvConvA;
          isConventionA = true;
        }
      }
      computedPvLiability = expectedPv;
      const reportedInitLiab = initLiabCell.value;
      const diff = reportedInitLiab - expectedPv;
      const pass = Math.abs(diff) <= pvTol;
      const refs: LeaseCellRef[] = [initLiabCell.ref];
      if (ibrCell) refs.push(ibrCell.ref);
      const timingNote = isConventionA
        ? "annuity due (Convention A: Day-1 payment in Prepaid Rent)"
        : paymentTiming === "BEGINNING"
          ? "annuity due (beginning-of-period)"
          : "ordinary annuity (end-of-period)";
      const altPv = computePvOfPayments(paymentsAll, periodRate, paymentTiming === "BEGINNING" ? "END" : "BEGINNING");
      const timingMismatchHint =
        !pass && Math.abs(reportedInitLiab - altPv) <= pvTol
          ? ` Diagnosis: reported value matches ${paymentTiming === "BEGINNING" ? "end-of-period" : "beginning-of-period"} discounting instead of ${timingNote}!`
          : "";
      pushCheck({
        kind: "LEASE_PV_INITIAL_LIABILITY",
        period: "Day 1",
        title: "Initial Lease Liability Present Value Proof (IBR Discounting)",
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: expectedPv,
        actualValue: reportedInitLiab,
        formattedExpected: formatMoney(expectedPv, currency),
        formattedActual: formatMoney(reportedInitLiab, currency),
        detail: pass
          ? `Initial Lease Liability (${formatMoney(reportedInitLiab, currency)}) matches PV of ${paymentsAll.length} scheduled payments discounted at ${formatPct(ibr!)} IBR (${freq.toLowerCase()}, ${timingNote}).`
          : `Initial Lease Liability (${formatMoney(reportedInitLiab, currency)}) differs from PV of scheduled payments (${formatMoney(expectedPv, currency)}) at ${formatPct(ibr!)} IBR by ${formatMoney(diff, currency)}.${timingMismatchHint}`,
        refs,
      });
    }
  } else if (!isFullTerm && normalizedDeclaredTerm !== undefined) {
    warnings.push(
      `Normalized lease term (${normalizedDeclaredTerm} ${freq.toLowerCase()} periods) differs from observed schedule rows (${best.periods.length}) — skipping full-term PV, SL expense & terminal zero-balance checks.`,
    );
  }

  // ── Check 2: Initial ROU Asset Proof (ASC 842-20-30-5 / IFRS 16.24) ──
  const idcVal = idcCell ? idcCell.value : 0;
  const incentivesVal = incentivesCell ? Math.abs(incentivesCell.value) : 0;

  if (initLiabCell && initRouCell) {
    const expectedRou = initLiabCell.value + idcVal + prepaidVal - incentivesVal;
    const actualRou = initRouCell.value;
    const diff = actualRou - expectedRou;
    const pass = actualRou >= -tol && Math.abs(diff) <= tol;
    const refs: LeaseCellRef[] = [initRouCell.ref, initLiabCell.ref];
    if (idcCell) refs.push(idcCell.ref);
    if (prepaidCell) refs.push(prepaidCell.ref);
    if (incentivesCell) refs.push(incentivesCell.ref);

    const addedIncentivesHint =
      !pass && incentivesVal > 0 && Math.abs(actualRou - (initLiabCell.value + idcVal + prepaidVal + incentivesVal)) <= tol
        ? " Diagnosis: Lease Incentives were ADDED instead of SUBTRACTED from Initial ROU Asset (ASC 842-20-30-5 violation)!"
        : "";
    pushCheck({
      kind: "ROU_ASSET_INITIAL_PROOF",
      period: "Day 1",
      title: "Initial ROU Asset Proof (ASC 842-20-30-5 / IFRS 16.24)",
      status: pass ? "PASS" : "FAIL",
      severity: pass ? "GREEN" : "RED",
      expectedValue: expectedRou,
      actualValue: actualRou,
      formattedExpected: formatMoney(expectedRou, currency),
      formattedActual: formatMoney(actualRou, currency),
      detail: pass
        ? `Initial ROU Asset (${formatMoney(actualRou, currency)}) equals Initial Lease Liability (${formatMoney(initLiabCell.value, currency)}) + IDC (${formatMoney(idcVal, currency)}) + Prepaid (${formatMoney(prepaidVal, currency)}) - Incentives (${formatMoney(incentivesVal, currency)}).`
        : `Initial ROU Asset (${formatMoney(actualRou, currency)}) does not equal Liability + IDC + Prepaid - Incentives (${formatMoney(expectedRou, currency)}); variance = ${formatMoney(diff, currency)}.${addedIncentivesHint}`,
      refs,
    });
  }

  // ── Checks 3, 4, 5, 6, 8 across every schedule period ──
  const totalLeaseTermPeriods = normalizedDeclaredTerm ?? best.periods.length;
  // RT25-05: Only compute Straight-Line Operating Expense when full term is present (don't divide partial excerpt by partial N!)
  const slExpenseExpected =
    leaseType === "OPERATING" && isFullTerm && totalUndiscountedPayments !== undefined && best.periods.length > 0
      ? (totalUndiscountedPayments + idcVal + (isConventionA ? 0 : prepaidVal) - incentivesVal) / best.periods.length
      : undefined;

  // RT25-08: Finance/IFRS 16 straight-line ROU amortization accounts for optional residual value & useful life!
  const residualVal = residualCell ? Math.max(0, residualCell.value) : 0;
  const normUsefulLife =
    usefulLifeCell !== undefined && usefulLifeCell.value > 0
      ? normalizeTermToFrequency(usefulLifeCell.value, usefulLifeCell.termUnit ?? "PERIODS", freq)
      : undefined;
  if (leaseType === "FINANCE" && (residualVal > 0 || normUsefulLife !== undefined)) {
    warnings.push(
      `Finance / IFRS 16 schedule includes ${residualVal > 0 ? `residual value (${formatMoney(residualVal, currency)})` : ""}${residualVal > 0 && normUsefulLife ? " and " : ""}${normUsefulLife ? `useful life (${normUsefulLife} periods)` : ""} — amortization & terminal balance adjusted accordingly.`,
    );
  }
  const financeAmortDenom = normUsefulLife ?? (totalLeaseTermPeriods > 0 ? totalLeaseTermPeriods : best.periods.length);
  const financeRouAmortExpected =
    leaseType === "FINANCE" && initRouCell && financeAmortDenom > 0
      ? (initRouCell.value - residualVal) / financeAmortDenom
      : undefined;

  let prevEndLiab: ExtractedCell | undefined;
  let prevEndRou: ExtractedCell | undefined;

  for (let idx = 0; idx < best.periods.length; idx++) {
    const p = best.periods[idx]!;
    const begLiab = p.values.get("BEG_LIABILITY");
    const cashPmt = p.values.get("CASH_PAYMENT");
    const intAcc = p.values.get("INTEREST_ACCRETION");
    const endLiab = p.values.get("END_LIABILITY");
    const begRou = p.values.get("BEG_ROU");
    const rouAmort = p.values.get("ROU_AMORTIZATION");
    const endRou = p.values.get("END_ROU");
    const slExp = p.values.get("STRAIGHT_LINE_EXPENSE");
    const totExp = p.values.get("TOTAL_LEASE_EXPENSE");
    const curLiab = p.values.get("CURRENT_LIABILITY");
    const nonCurLiab = p.values.get("NON_CURRENT_LIABILITY");

    const pmtSigned = cashPmt !== undefined ? cashPmt.value * cashSignFactor : undefined;
    const amortSigned = rouAmort !== undefined ? rouAmort.value * amortSignFactor : undefined;
    const slSigned = slExp !== undefined ? slExp.value * slSignFactor : undefined;
    const totExpSigned = totExp !== undefined ? totExp.value * totExpSignFactor : undefined;

    // 3) Interest Accretion Proof (RT25-03: preserve exact signs, never clamp overpayments to 0!)
    if (periodRate !== undefined && begLiab && intAcc) {
      const interestBase =
        paymentTiming === "BEGINNING" && !isConventionA && pmtSigned !== undefined
          ? begLiab.value - pmtSigned
          : begLiab.value;
      const expectedInt = interestBase * periodRate;
      const actualInt = intAcc.value;
      const diff = actualInt - expectedInt;
      const pass = actualInt >= -tol && Math.abs(diff) <= Math.max(tol, Math.abs(expectedInt) * 0.001);
      const refs = [intAcc.ref, begLiab.ref];
      if (ibrCell) refs.push(ibrCell.ref);
      pushCheck({
        kind: "LEASE_INTEREST_ACCRETION",
        period: p.period,
        title: `Lease Interest Accretion (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: expectedInt,
        actualValue: actualInt,
        formattedExpected: formatMoney(expectedInt, currency),
        formattedActual: formatMoney(actualInt, currency),
        detail: pass
          ? `${p.period} Interest Accretion (${formatMoney(actualInt, currency)}) equals ${formatMoney(interestBase, currency)} × ${formatPct(ibr!)} × ${pFrac === 1 ? "1" : freq === "QUARTERLY" ? "1/4" : "1/12"}.`
          : `${p.period} Interest Accretion (${formatMoney(actualInt, currency)}) deviates from expected (${formatMoney(expectedInt, currency)}) by ${formatMoney(diff, currency)}.`,
        refs,
      });
    }

    // 4A) Inter-period Lease Liability Carryforward: signed Beg(t) === End(t-1) (RT25-03!)
    if (prevEndLiab && begLiab) {
      const diff = begLiab.value - prevEndLiab.value;
      if (Math.abs(diff) > tol) {
        pushCheck({
          kind: "LEASE_LIABILITY_ROLLFORWARD",
          period: p.period,
          title: `Lease Liability Carryforward Break (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: prevEndLiab.value,
          actualValue: begLiab.value,
          formattedExpected: formatMoney(prevEndLiab.value, currency),
          formattedActual: formatMoney(begLiab.value, currency),
          detail: `${p.period} Beginning Lease Liability (${formatMoney(begLiab.value, currency)}) does not match prior Ending Lease Liability (${formatMoney(prevEndLiab.value, currency)}); variance = ${formatMoney(diff, currency)}.`,
          refs: [begLiab.ref, prevEndLiab.ref],
        });
      }
    }

    // 4B) Periodic Lease Liability Rollforward + Non-Negativity Proof (RT25-03!)
    if (begLiab && pmtSigned !== undefined && cashPmt && intAcc && endLiab) {
      const expectedEnd = begLiab.value + intAcc.value - pmtSigned;
      const actualEnd = endLiab.value;
      const diff = actualEnd - expectedEnd;
      const nonNegativeOk = actualEnd >= -tol && begLiab.value >= -tol;
      const pass = nonNegativeOk && Math.abs(diff) <= tol;
      const negNote = !nonNegativeOk ? " (Negative lease liability balance detected!)" : "";
      pushCheck({
        kind: "LEASE_LIABILITY_ROLLFORWARD",
        period: p.period,
        title: `Lease Liability Rollforward (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: expectedEnd,
        actualValue: actualEnd,
        formattedExpected: formatMoney(expectedEnd, currency),
        formattedActual: formatMoney(actualEnd, currency),
        detail: pass
          ? `${p.period} Ending Lease Liability (${formatMoney(actualEnd, currency)}) ties: Beg (${formatMoney(begLiab.value, currency)}) + Interest (${formatMoney(intAcc.value, currency)}) - Payment (${formatMoney(pmtSigned, currency)}).`
          : `${p.period} Ending Lease Liability (${formatMoney(actualEnd, currency)}) breaks rollforward (expected ${formatMoney(expectedEnd, currency)}, variance = ${formatMoney(diff, currency)}).${negNote}`,
        refs: [endLiab.ref, begLiab.ref, intAcc.ref, cashPmt.ref],
      });
    } else if (endLiab && endLiab.value < -tol) {
      pushCheck({
        kind: "LEASE_LIABILITY_ROLLFORWARD",
        period: p.period,
        title: `Negative Ending Lease Liability (${p.period})`,
        status: "FAIL",
        severity: "RED",
        expectedValue: 0,
        actualValue: endLiab.value,
        formattedExpected: `>= ${formatMoney(0, currency)}`,
        formattedActual: formatMoney(endLiab.value, currency),
        detail: `${p.period} Ending Lease Liability (${formatMoney(endLiab.value, currency)}) is negative.`,
        refs: [endLiab.ref],
      });
    }

    // 5A) Inter-period ROU Asset Carryforward: signed Beg(t) === End(t-1) (RT25-03!)
    if (prevEndRou && begRou) {
      const diff = begRou.value - prevEndRou.value;
      if (Math.abs(diff) > tol) {
        pushCheck({
          kind: "ROU_ASSET_ROLLFORWARD",
          period: p.period,
          title: `ROU Asset Carryforward Break (${p.period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: prevEndRou.value,
          actualValue: begRou.value,
          formattedExpected: formatMoney(prevEndRou.value, currency),
          formattedActual: formatMoney(begRou.value, currency),
          detail: `${p.period} Beginning ROU Asset (${formatMoney(begRou.value, currency)}) does not match prior Ending ROU Asset (${formatMoney(prevEndRou.value, currency)}); variance = ${formatMoney(diff, currency)}.`,
          refs: [begRou.ref, prevEndRou.ref],
        });
      }
    }

    // 5B) Periodic ROU Asset Rollforward (RT25-03: preserves signed ROU amortization for free-rent periods + non-negative ROU balance!)
    if (begRou && amortSigned !== undefined && rouAmort && endRou) {
      const expectedEndRou = begRou.value - amortSigned;
      const actualEndRou = endRou.value;
      const diff = actualEndRou - expectedEndRou;
      const nonNegativeOk = actualEndRou >= -tol && begRou.value >= -tol;
      const pass = nonNegativeOk && Math.abs(diff) <= tol;
      const negNote = !nonNegativeOk ? " (Negative ROU asset balance detected!)" : "";
      pushCheck({
        kind: "ROU_ASSET_ROLLFORWARD",
        period: p.period,
        title: `ROU Asset Rollforward (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: expectedEndRou,
        actualValue: actualEndRou,
        formattedExpected: formatMoney(expectedEndRou, currency),
        formattedActual: formatMoney(actualEndRou, currency),
        detail: pass
          ? `${p.period} Ending ROU Asset (${formatMoney(actualEndRou, currency)}) ties: Beg (${formatMoney(begRou.value, currency)}) - Amort (${formatMoney(amortSigned, currency)}).`
          : `${p.period} Ending ROU Asset (${formatMoney(actualEndRou, currency)}) breaks rollforward (expected ${formatMoney(expectedEndRou, currency)}, variance = ${formatMoney(diff, currency)}).${negNote}`,
        refs: [endRou.ref, begRou.ref, rouAmort.ref],
      });
    } else if (endRou && endRou.value < -tol) {
      pushCheck({
        kind: "ROU_ASSET_ROLLFORWARD",
        period: p.period,
        title: `Negative Ending ROU Asset (${p.period})`,
        status: "FAIL",
        severity: "RED",
        expectedValue: 0,
        actualValue: endRou.value,
        formattedExpected: `>= ${formatMoney(0, currency)}`,
        formattedActual: formatMoney(endRou.value, currency),
        detail: `${p.period} Ending ROU Asset (${formatMoney(endRou.value, currency)}) is negative.`,
        refs: [endRou.ref],
      });
    }

    // 6) ASC 842 Operating vs. Finance / IFRS 16 Expense & ROU Amortization Proof
    if (leaseType === "OPERATING") {
      const targetSl = slSigned !== undefined ? slSigned : slExpenseExpected;
      if (slExp && slSigned !== undefined && slExpenseExpected !== undefined) {
        const slDiff = slSigned - slExpenseExpected;
        if (Math.abs(slDiff) > tol) {
          pushCheck({
            kind: "ASC842_EXPENSE_AMORTIZATION",
            period: p.period,
            title: `ASC 842 Straight-Line Lease Expense (${p.period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: slExpenseExpected,
            actualValue: slSigned,
            formattedExpected: formatMoney(slExpenseExpected, currency),
            formattedActual: formatMoney(slSigned, currency),
            detail: `${p.period} reported Straight-Line Lease Expense (${formatMoney(slSigned, currency)}) differs from (Total Payments + IDC + Prepaid - Incentives)/N (${formatMoney(slExpenseExpected, currency)}).`,
            refs: [slExp.ref],
          });
        }
      }
      if (targetSl !== undefined && intAcc && amortSigned !== undefined && rouAmort) {
        // RT25-03: Signed comparison — legitimately supports negative Operating ROU Amortization during free-rent periods!
        const expectedAmort = targetSl - intAcc.value;
        const actualAmort = amortSigned;
        const diff = actualAmort - expectedAmort;
        const pass = Math.abs(diff) <= tol;
        const refs = [rouAmort.ref, intAcc.ref];
        if (slExp) refs.push(slExp.ref);
        pushCheck({
          kind: "ASC842_EXPENSE_AMORTIZATION",
          period: p.period,
          title: `ASC 842 Operating ROU Amortization Proof (${p.period})`,
          status: pass ? "PASS" : "FAIL",
          severity: pass ? "GREEN" : "RED",
          expectedValue: expectedAmort,
          actualValue: actualAmort,
          formattedExpected: formatMoney(expectedAmort, currency),
          formattedActual: formatMoney(actualAmort, currency),
          detail: pass
            ? `${p.period} Operating ROU Amortization (${formatMoney(actualAmort, currency)}) equals Straight-Line Expense (${formatMoney(targetSl, currency)}) - Interest Accretion (${formatMoney(intAcc.value, currency)}).`
            : `${p.period} Operating ROU Amortization (${formatMoney(actualAmort, currency)}) breaks ASC 842-20-25-6 (expected SL Expense - Interest = ${formatMoney(expectedAmort, currency)}, variance = ${formatMoney(diff, currency)}).`,
          refs,
        });
      }
    } else {
      // FINANCE / IFRS 16: Straight-line ROU amortization & Total Expense = Interest + ROU Amort
      if (financeRouAmortExpected !== undefined && amortSigned !== undefined && rouAmort) {
        const diff = amortSigned - financeRouAmortExpected;
        const pass = Math.abs(diff) <= tol;
        pushCheck({
          kind: "ASC842_EXPENSE_AMORTIZATION",
          period: p.period,
          title: `Finance / IFRS 16 Straight-Line ROU Amortization (${p.period})`,
          status: pass ? "PASS" : "FAIL",
          severity: pass ? "GREEN" : "RED",
          expectedValue: financeRouAmortExpected,
          actualValue: amortSigned,
          formattedExpected: formatMoney(financeRouAmortExpected, currency),
          formattedActual: formatMoney(amortSigned, currency),
          detail: pass
            ? `${p.period} Finance/IFRS 16 ROU Amortization (${formatMoney(amortSigned, currency)}) matches depreciable ROU / Term (${formatMoney(financeRouAmortExpected, currency)}).`
            : `${p.period} Finance/IFRS 16 ROU Amortization (${formatMoney(amortSigned, currency)}) deviates from straight-line depreciable ROU / Term (${formatMoney(financeRouAmortExpected, currency)}) by ${formatMoney(diff, currency)}.`,
          refs: initRouCell ? [rouAmort.ref, initRouCell.ref] : [rouAmort.ref],
        });
      }
      if (totExp && totExpSigned !== undefined && intAcc && amortSigned !== undefined && rouAmort) {
        const expectedTot = intAcc.value + amortSigned;
        const diff = totExpSigned - expectedTot;
        const pass = Math.abs(diff) <= tol;
        pushCheck({
          kind: "ASC842_EXPENSE_AMORTIZATION",
          period: p.period,
          title: `Finance / IFRS 16 Total Lease Cost (${p.period})`,
          status: pass ? "PASS" : "FAIL",
          severity: pass ? "GREEN" : "RED",
          expectedValue: expectedTot,
          actualValue: totExpSigned,
          formattedExpected: formatMoney(expectedTot, currency),
          formattedActual: formatMoney(totExpSigned, currency),
          detail: pass
            ? `${p.period} Total Lease Cost (${formatMoney(totExpSigned, currency)}) equals Interest (${formatMoney(intAcc.value, currency)}) + ROU Amortization (${formatMoney(amortSigned, currency)}).`
            : `${p.period} Total Lease Cost (${formatMoney(totExpSigned, currency)}) deviates from Interest + ROU Amortization (${formatMoney(expectedTot, currency)}) by ${formatMoney(diff, currency)}.`,
          refs: [totExp.ref, intAcc.ref, rouAmort.ref],
        });
      }
    }

    // 8) Current + Non-Current Liability Split (RT25-03: strictly signed, non-negative, Current <= Total!)
    if (curLiab && nonCurLiab && endLiab) {
      const expectedTotal = endLiab.value;
      const actualSum = curLiab.value + nonCurLiab.value;
      const diff = actualSum - expectedTotal;
      const boundsOk = curLiab.value >= -tol && nonCurLiab.value >= -tol && curLiab.value <= expectedTotal + tol;
      const pass = boundsOk && Math.abs(diff) <= tol;
      const boundsNote = !boundsOk ? " (Invalid negative portion or Current > Total Lease Liability!)" : "";
      pushCheck({
        kind: "SHORT_LONG_TERM_SPLIT",
        period: p.period,
        title: `Current / Non-Current Lease Liability Split (${p.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: expectedTotal,
        actualValue: actualSum,
        formattedExpected: formatMoney(expectedTotal, currency),
        formattedActual: formatMoney(actualSum, currency),
        detail: pass
          ? `${p.period} Current (${formatMoney(curLiab.value, currency)}) + Non-Current (${formatMoney(nonCurLiab.value, currency)}) equals Total Ending Lease Liability (${formatMoney(expectedTotal, currency)}).`
          : `${p.period} Current (${formatMoney(curLiab.value, currency)}) + Non-Current (${formatMoney(nonCurLiab.value, currency)}) = ${formatMoney(actualSum, currency)} vs Total Ending Lease Liability (${formatMoney(expectedTotal, currency)}); variance = ${formatMoney(diff, currency)}.${boundsNote}`,
        refs: [endLiab.ref, curLiab.ref, nonCurLiab.ref],
      });
    }

    prevEndLiab = endLiab;
    prevEndRou = endRou;
  }

  // ── Check 7: Terminal Zero-Balance Proof (Final Period — guarded on full-term rollforward schedule! RT25-04/RT25-05) ──
  const lastPeriod = best.periods[best.periods.length - 1];
  if (lastPeriod && isFullTerm && best.hasRollforwardSeries) {
    const finalEndLiab = lastPeriod.values.get("END_LIABILITY");
    if (finalEndLiab) {
      const pass = Math.abs(finalEndLiab.value) <= Math.max(tol, 1.0);
      pushCheck({
        kind: "LEASE_TERMINAL_ZERO_PROOF",
        period: lastPeriod.period,
        title: `Terminal Lease Liability Zero-Balance Proof (${lastPeriod.period})`,
        status: pass ? "PASS" : "FAIL",
        severity: pass ? "GREEN" : "RED",
        expectedValue: 0,
        actualValue: finalEndLiab.value,
        formattedExpected: formatMoney(0, currency),
        formattedActual: formatMoney(finalEndLiab.value, currency),
        detail: pass
          ? `Lease Liability fully amortizes to ${formatMoney(0, currency)} at expiration (${lastPeriod.period}).`
          : `Ending Lease Liability at lease expiration (${lastPeriod.period}) has a residual balance of ${formatMoney(finalEndLiab.value, currency)} instead of ${formatMoney(0, currency)}.`,
        refs: [finalEndLiab.ref],
      });
    }
    const finalEndRou = lastPeriod.values.get("END_ROU");
    if (finalEndRou) {
      const expectedFinalRou = leaseType === "FINANCE" && normUsefulLife === undefined ? residualVal : 0;
      if (leaseType === "FINANCE" && normUsefulLife !== undefined && normUsefulLife > best.periods.length) {
        // Asset continues depreciating over useful life past lease term; do not false-fail terminal zero!
      } else {
        const pass = Math.abs(finalEndRou.value - expectedFinalRou) <= Math.max(tol, 1.0);
        pushCheck({
          kind: "LEASE_TERMINAL_ZERO_PROOF",
          period: lastPeriod.period,
          title: `Terminal ROU Asset Zero-Balance Proof (${lastPeriod.period})`,
          status: pass ? "PASS" : "FAIL",
          severity: pass ? "GREEN" : "RED",
          expectedValue: expectedFinalRou,
          actualValue: finalEndRou.value,
          formattedExpected: formatMoney(expectedFinalRou, currency),
          formattedActual: formatMoney(finalEndRou.value, currency),
          detail: pass
            ? `ROU Asset amortizes to expected terminal balance (${formatMoney(expectedFinalRou, currency)}) at expiration (${lastPeriod.period}).`
            : `Ending ROU Asset at lease expiration (${lastPeriod.period}) has a residual balance of ${formatMoney(finalEndRou.value, currency)} instead of ${formatMoney(expectedFinalRou, currency)}.`,
          refs: [finalEndRou.ref],
        });
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: LeaseAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const metrics: LeaseSummaryMetrics = {
    leaseType,
    standardLabel: leaseType === "FINANCE" ? "ASC 842 Finance / IFRS 16" : "ASC 842 Operating",
    paymentTiming,
    frequency: freq,
    discountRateIbr: ibr,
    termPeriods: normalizedDeclaredTerm ?? best.periods.length,
    initialLeaseLiability: initLiabCell?.value,
    computedPvLiability,
    initialDirectCosts: idcCell?.value,
    prepaidRent: prepaidCell?.value,
    leaseIncentives: incentivesCell ? Math.abs(incentivesCell.value) : undefined,
    initialRouAsset: initRouCell?.value,
    totalUndiscountedPayments,
    straightLineExpensePerPeriod: slExpenseExpected,
    endingLeaseLiability: lastPeriod?.values.get("END_LIABILITY")?.value,
    endingRouAsset: lastPeriod?.values.get("END_ROU")?.value,
    periodCount: best.periods.length,
  };

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    sheetEvaluated: sheetName,
    currency,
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

/**
 * Render an institutional Big 4 / Technical Accounting ASC 842 / IFRS 16 Lease Audit Workpaper Memo (Markdown).
 */
export function buildLeaseAuditMemoMarkdown(
  report: LeaseAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 842 / IFRS 16 Lease Accounting Audit Workpaper");
  lines.push("");
  lines.push(`- **Source Workbook:** \`${mdEsc(report.sourceName)}\``);
  if (report.sheetEvaluated) lines.push(`- **Schedule Sheet:** \`${mdEsc(report.sheetEvaluated)}\``);
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${mdEsc(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdEsc(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdEsc(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdEsc(engagement.reviewer)}`);
  lines.push(`- **Accounting Standard:** **${report.metrics.standardLabel}** (${report.metrics.frequency}, ${report.metrics.paymentTiming === "BEGINNING" ? "Annuity Due" : "Ordinary Annuity"})`);
  lines.push(`- **Overall Audit Verdict:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warning · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency}`);
  lines.push("");

  lines.push("## Day-1 Commencement & Lease Summary");
  lines.push("| Metric | Value |");
  lines.push("| --- | --- |");
  if (report.metrics.discountRateIbr !== undefined) {
    lines.push(`| Incremental Borrowing Rate (IBR) | ${formatPct(report.metrics.discountRateIbr)} |`);
  }
  if (report.metrics.termPeriods !== undefined) {
    lines.push(`| Lease Term (${report.metrics.frequency.toLowerCase()} periods) | ${report.metrics.termPeriods} |`);
  }
  if (report.metrics.initialLeaseLiability !== undefined) {
    lines.push(`| Initial Lease Liability (Reported) | ${formatMoney(report.metrics.initialLeaseLiability, report.currency)} |`);
  }
  if (report.metrics.computedPvLiability !== undefined) {
    lines.push(`| PV of Future Lease Payments (Computed) | ${formatMoney(report.metrics.computedPvLiability, report.currency)} |`);
  }
  if (report.metrics.initialDirectCosts !== undefined) {
    lines.push(`| Initial Direct Costs (IDC) | ${formatMoney(report.metrics.initialDirectCosts, report.currency)} |`);
  }
  if (report.metrics.prepaidRent !== undefined) {
    lines.push(`| Prepaid Lease Payments | ${formatMoney(report.metrics.prepaidRent, report.currency)} |`);
  }
  if (report.metrics.leaseIncentives !== undefined) {
    lines.push(`| Lease Incentives Received | ${formatMoney(report.metrics.leaseIncentives, report.currency)} |`);
  }
  if (report.metrics.initialRouAsset !== undefined) {
    lines.push(`| Initial ROU Asset | ${formatMoney(report.metrics.initialRouAsset, report.currency)} |`);
  }
  if (report.metrics.straightLineExpensePerPeriod !== undefined) {
    lines.push(`| Straight-Line Lease Expense / Period | ${formatMoney(report.metrics.straightLineExpensePerPeriod, report.currency)} |`);
  }
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## Deterministic ASC 842 / IFRS 16 Audit Checks");
    lines.push("| ID | Status | Check | Expected | Actual | Detail |");
    lines.push("| --- | --- | --- | --- | --- | --- |");
    for (const c of report.checks) {
      lines.push(
        `| ${c.id} | **${c.status}** | ${mdEsc(c.title)} | ${mdEsc(c.formattedExpected ?? "—")} | ${mdEsc(c.formattedActual ?? "—")} | ${mdEsc(c.detail)} |`,
      );
    }
    lines.push("");
  }

  if (report.warnings.length > 0) {
    lines.push("## Warnings & Scope Notes");
    for (const w of report.warnings) lines.push(`- ${mdEsc(w)}`);
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 842 / IFRS 16 verification)._`);
  return lines.join("\n");
}

/**
 * Crossfoot v4.3.0 — Institutional ASC 350-20 / IAS 36 Goodwill & Indefinite-Lived Intangibles
 * Quantitative Impairment Test & Carrying Amount Rollforward Audit Engine!
 *
 * Deterministic mathematical verification of Big 4 / Fortune 500 Goodwill & CGU/Reporting Unit Impairment binders:
 *  1. Goodwill Rollforward & Gross-to-Net Proof (ASC 350-20-50-1 / IAS 36.134):
 *       Beg Goodwill + Acquisitions - Disposals - |Goodwill Impairment| + Measurement Period Adj + FX === End Goodwill
 *       Net Goodwill === Gross Goodwill - |Accumulated Impairment|
 *       + Opening Carryforward (`Beg Goodwill[t] === End Goodwill[t-1]`) + Non-negative Ending Goodwill guard
 *  2. Recoverable Amount (IAS 36) & Reporting Unit Headroom / Cushion Proof (ASC 350-20-35-3C / IAS 36.18):
 *       Recoverable Amount === max(Value in Use, Fair Value Less Costs of Disposal)
 *       Headroom ($) === Fair Value (or Recoverable Amount) - Carrying Amount
 *       Headroom (%) === Headroom / Carrying Amount
 *       + Zero/Negative Carrying Amount Trap warning (ASC 350-20-35-8A)
 *       + Narrow Headroom (<10% cushion) SEC Item 303 Critical Accounting Estimate watch warning
 *  3. Single-Step Quantitative Goodwill Impairment Charge & Cap Proof (ASC 350-20-35-30 / ASU 2017-04):
 *       Expected Goodwill Impairment === max(0, min(Carrying Amount - Fair Value, Allocated/Pre-Impairment Goodwill))
 *       + Post-Impairment Goodwill === Pre-Impairment Goodwill - |Goodwill Impairment|
 *  4. DCF Valuation, Gordon Growth Convergence & Indefinite-Lived Intangibles Proof (ASC 350-30):
 *       WACC in (0%, 30%], Terminal Growth < WACC (else RED FAIL — terminal value diverges!)
 *       Fair Value === PV of Projected Cash Flows + PV of Terminal Value (when components present)
 *       Indefinite-Lived Intangible Impairment === max(0, Intangible Carrying Amount - Intangible Fair Value)
 *  5. Workpaper Formula Error Audit (`GW_EVAL_ERROR`)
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

export type GoodwillCheckKind =
  | "GW_ROLLFORWARD_PROOF"
  | "GW_CARRYING_AMOUNT_AND_HEADROOM_PROOF"
  | "GW_IMPAIRMENT_CHARGE_PROOF"
  | "GW_DCF_AND_INTANGIBLE_PROOF"
  | "GW_EVAL_ERROR";

export interface GoodwillCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface GoodwillAuditCheck {
  id: string;
  kind: GoodwillCheckKind;
  sheet: string;
  period?: string;
  title: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: GoodwillCellRef[];
}

export interface GoodwillPeriodSnapshot {
  period: string;
  periodIndex: number;
  begGoodwill?: number;
  acquisitions?: number;
  disposals?: number;
  impairmentLoss?: number;
  measurementAdj?: number;
  fxTranslation?: number;
  endGoodwill?: number;
  grossGoodwill?: number;
  accumImpairment?: number;
  allocatedGoodwill?: number;
  carryingAmount?: number;
  fairValue?: number;
  valueInUse?: number;
  fvlcd?: number;
  recoverableAmount?: number;
  headroomAmount?: number;
  headroomPct?: number;
  pvCashFlows?: number;
  pvTerminalValue?: number;
  waccRate?: number;
  terminalGrowthRate?: number;
  indefIntangCarrying?: number;
  indefIntangFairValue?: number;
  indefIntangImpairment?: number;
  refs: GoodwillCellRef[];
}

export interface GoodwillAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestEndGoodwill?: number;
  latestCarryingAmount?: number;
  latestFairValue?: number;
  latestHeadroomAmount?: number;
  latestHeadroomPct?: number;
  latestImpairmentLoss?: number;
  latestWaccPct?: number;
  latestTerminalGrowthPct?: number;
}

export interface GoodwillAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: GoodwillAuditMetrics;
  schedule: GoodwillPeriodSnapshot[];
  checks: GoodwillAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface GoodwillAuditOptions {
  materiality?: number;
}

type GoodwillSeriesKey =
  | "BEG_GOODWILL"
  | "ACQUISITIONS"
  | "DISPOSALS"
  | "IMPAIRMENT_LOSS"
  | "IMPAIRMENT_REVERSAL"
  | "MEASUREMENT_ADJ"
  | "FX_TRANSLATION"
  | "END_GOODWILL"
  | "GROSS_GOODWILL"
  | "ACCUM_IMPAIRMENT"
  | "ALLOCATED_GOODWILL"
  | "CARRYING_AMOUNT"
  | "FAIR_VALUE"
  | "ENTERPRISE_VALUE"
  | "VALUE_IN_USE"
  | "FVLCD"
  | "RECOVERABLE_AMOUNT"
  | "HEADROOM_AMOUNT"
  | "HEADROOM_PCT"
  | "PV_CASH_FLOWS"
  | "PV_TERMINAL_VALUE"
  | "WACC_RATE"
  | "TERMINAL_GROWTH_RATE"
  | "INDEF_INTANG_CARRYING"
  | "INDEF_INTANG_FAIR_VALUE"
  | "INDEF_INTANG_IMPAIRMENT";

type GoodwillSectionHint = "ROLLFORWARD" | "IMPAIRMENT_TEST" | "INDEF_INTANG" | "ASSUMPTIONS" | "DEFAULT";
type PeriodGranularity = "YEAR" | "HALF" | "QUARTER" | "MONTH" | "GENERIC";

const PCT_KEYS = new Set<GoodwillSeriesKey>(["HEADROOM_PCT", "WACC_RATE", "TERMINAL_GROWTH_RATE"]);

const DEDICATED_GOODWILL_KEYS = new Set<GoodwillSeriesKey>([
  "BEG_GOODWILL",
  "END_GOODWILL",
  "GROSS_GOODWILL",
  "ACCUM_IMPAIRMENT",
  "ALLOCATED_GOODWILL",
  "IMPAIRMENT_LOSS",
  "IMPAIRMENT_REVERSAL",
  "MEASUREMENT_ADJ",
  "CARRYING_AMOUNT",
  "VALUE_IN_USE",
  "FVLCD",
  "RECOVERABLE_AMOUNT",
  "HEADROOM_AMOUNT",
  "HEADROOM_PCT",
  "INDEF_INTANG_CARRYING",
  "INDEF_INTANG_FAIR_VALUE",
  "INDEF_INTANG_IMPAIRMENT",
]);

interface ExtractedGoodwillCell {
  value: number;
  rawNumber: number;
  scale: number;
  isPercentFmt: boolean;
  isBpsLabel: boolean;
  label: string;
  ref: GoodwillCellRef;
  extraRefs?: GoodwillCellRef[];
}

const EXCEL_ERROR_RE = /^#[A-Z0-9/]+[!?]$/;

function getNumericFromCell(cell: XlsxCellModel): number | null {
  if (cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error") return null;
  if (cell.evaluatedValue !== undefined) {
    return typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue) ? cell.evaluatedValue : null;
  }
  if (cell.cachedValue !== undefined) {
    return typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue) ? cell.cachedValue : null;
  }
  return null;
}

function getErrorFromCell(cell: XlsxCellModel): string | null {
  if (typeof cell.evaluatedValue === "string" && EXCEL_ERROR_RE.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") {
    return typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())
      ? cell.cachedValue.trim().toUpperCase()
      : "#EVAL!";
  }
  if (cell.rawType === "error" || (typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim()))) {
    return typeof cell.cachedValue === "string" ? cell.cachedValue.trim().toUpperCase() : "#ERROR!";
  }
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string {
  const v = cell.evaluatedValue ?? cell.cachedValue;
  return typeof v === "string" ? v.trim() : "";
}

function isPercentFormat(numFmt?: string): boolean {
  if (!numFmt) return false;
  return /%/.test(numFmt.replace(/"[^"]*"/g, ""));
}

function isBpsRateLabel(rawLabel: string): boolean {
  return /\b(?:bps|basis\s+points?)\b/i.test(rawLabel);
}

function currencySymbol(code: string): string {
  if (code === "EUR") return "€";
  if (code === "GBP") return "£";
  if (code === "JPY") return "¥";
  if (code === "CHF") return "CHF ";
  if (code === "CAD") return "CA$";
  if (code === "AUD") return "A$";
  return "$";
}

function formatMoney(v: number, currency: string): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) {
    return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 0, maximumFractionDigits: 2 })}`;
  }
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function formatMoneyExact(v: number, currency: string): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function formatMoneyPair(expected: number, actual: number, currency: string, isBreak: boolean): [string, string] {
  const a = formatMoney(expected, currency);
  const b = formatMoney(actual, currency);
  if (isBreak && a === b) return [formatMoneyExact(expected, currency), formatMoneyExact(actual, currency)];
  return [a, b];
}

function formatPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function detectCurrency(sheet: XlsxSheetModel): string {
  const headerCounts = new Map<string, number>();
  const bumpH = (c: string, n = 1) => headerCounts.set(c, (headerCounts.get(c) ?? 0) + n);
  const scanH = (s: string, w: number) => {
    if (/\bEUR\b|€/i.test(s)) bumpH("EUR", w);
    if (/\bGBP\b|£/i.test(s)) bumpH("GBP", w);
    if (/\bJPY\b|¥/i.test(s)) bumpH("JPY", w);
    if (/\bCHF\b/i.test(s)) bumpH("CHF", w);
    if (/\bCAD\b|CA\$/i.test(s)) bumpH("CAD", w);
    if (/\bAUD\b|A\$/i.test(s)) bumpH("AUD", w);
    if (/\bUSD\b|US\$|(?<![A-Za-z])\$(?!\s*(?:cad|aud))/i.test(s)) bumpH("USD", w);
  };
  scanH(sheet.name, 2);
  for (const c of sheet.cells.values()) {
    if (c.row <= 6) {
      const s = getStringFromCell(c);
      if (s) scanH(s, 3);
    }
  }
  if (headerCounts.size > 0) {
    let best = "USD";
    let bestScore = 0;
    for (const [k, v] of headerCounts.entries()) {
      if (v > bestScore) {
        bestScore = v;
        best = k;
      }
    }
    return best;
  }
  const fmtCounts = new Map<string, number>();
  const bumpF = (c: string) => fmtCounts.set(c, (fmtCounts.get(c) ?? 0) + 1);
  let scanned = 0;
  for (const c of sheet.cells.values()) {
    if (c.numFmt && scanned < 200) {
      scanned++;
      if (/€|\[€/.test(c.numFmt)) bumpF("EUR");
      else if (/£|\[£/.test(c.numFmt)) bumpF("GBP");
      else if (/¥|\[¥/.test(c.numFmt)) bumpF("JPY");
      else if (/\$/.test(c.numFmt)) bumpF("USD");
    }
  }
  let best = "USD";
  let bestScore = 0;
  for (const [k, v] of fmtCounts.entries()) {
    if (v > bestScore) {
      bestScore = v;
      best = k;
    }
  }
  return best;
}

function detectDollarScale(sheet: XlsxSheetModel): number {
  const texts: string[] = [];
  for (const c of sheet.cells.values()) {
    if (c.row <= 6) {
      const raw = getStringFromCell(c);
      if (raw) texts.push(raw);
    }
  }
  texts.push(sheet.name);
  for (const raw of texts) {
    const s = raw
      .toLowerCase()
      .replace(/[\s,]+/g, " ")
      .replace(/\b(?:in\s+)?(?:thousands?|millions?|billions?)\s+of\s+(?:units?|shares?|employees?|customers?|stores?|patents?)\b/g, "");
    if (
      /\b(?:in|expressed\s+in|amounts?\s+in)\s+(?:ca\$|a\$|us\$|[$€£¥]|usd|eur|gbp|jpy|chf|cad|aud)?\s*billions?\b|\(\s*(?:ca\$|a\$|us\$|[$€£¥]|usd|eur|gbp|jpy|chf|cad|aud)\s*(?:in\s+)?(?:billions?|bn|b)\s*\)/i.test(
        s,
      )
    ) {
      return 1e9;
    }
    if (
      /\b(?:in|expressed\s+in|amounts?\s+in)\s+(?:ca\$|a\$|us\$|[$€£¥]|usd|eur|gbp|jpy|chf|cad|aud)?\s*millions?\b|\(\s*(?:ca\$|a\$|us\$|[$€£¥]|usd|eur|gbp|jpy|chf|cad|aud)\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)/i.test(
        s,
      )
    ) {
      return 1e6;
    }
    if (
      /\b(?:in|expressed\s+in|amounts?\s+in)\s+(?:ca\$|a\$|us\$|[$€£¥]|usd|eur|gbp|jpy|chf|cad|aud)?\s*(?:thousands?|000'?s?)\b|\(\s*(?:ca\$|a\$|us\$|[$€£¥]|usd|eur|gbp|jpy|chf|cad|aud)\s*(?:in\s+)?(?:thousands?|000'?s?|k)\s*\)/i.test(
        s,
      )
    ) {
      return 1e3;
    }
  }
  return 1;
}

function hasStrongGoodwillSheetHint(sheet: XlsxSheetModel): boolean {
  const name = sheet.name.toLowerCase();
  if (/\b(goodwill|impairment|asc\s*350|ias\s*36|cgu|reporting\s+unit)\b/.test(name)) return true;
  for (const c of sheet.cells.values()) {
    if (c.row > 6) continue;
    const s = getStringFromCell(c).toLowerCase();
    if (/\b(asc\s*350[- ]?20|asc\s*350[- ]?30|ias\s*36|goodwill\s+(?:impairment|rollforward|testing|carrying)|quantitative\s+impairment|reporting\s+unit\s+impairment|cash[- ]generating\s+unit|recoverable\s+amount)\b/.test(s)) {
      return true;
    }
  }
  return false;
}

function detectSectionHint(text: string): GoodwillSectionHint | null {
  const s = text.toLowerCase().trim();
  if (!s) return null;
  if (/\b(goodwill\s+rollforward|changes?\s+in\s+(?:the\s+carrying\s+amount\s+of\s+)?goodwill|goodwill\s+activity)\b/.test(s)) {
    return "ROLLFORWARD";
  }
  if (/\b(indefinite[- ]lived\s+intangibles?|trademarks?\s+impairment|trade\s+names?\s+impairment|asc\s*350[- ]?30)\b/.test(s)) {
    return "INDEF_INTANG";
  }
  if (/\b(quantitative\s+(?:goodwill\s+)?impairment|reporting\s+unit\s+(?:valuation|impairment|test)|cgu\s+impairment|recoverable\s+amount\s+test|headroom\s+analysis)\b/.test(s)) {
    return "IMPAIRMENT_TEST";
  }
  if (/\b(valuation\s+assumptions?|dcf\s+assumptions?|key\s+assumptions?|discount\s+rate\s+assumptions?)\b/.test(s)) {
    return "ASSUMPTIONS";
  }
  return null;
}

function isTotalHeader(label: string): boolean {
  // RT33-13: Match `"Total Reporting Units"`, `"Total Goodwill"`, `"Consolidated Total"`, etc.!
  return /^(?:total\b|grand\s+total\b|consolidated\b|combined\b|all\s+(?:reporting\s+units?|cgus?|segments?)\b)|\btotal$/i.test(
    label.trim(),
  );
}

function isCrossSectionalHeader(label: string): boolean {
  return /\b(reporting\s+unit|ru\b|cgu\b|segment|division|north\s+america|emea|apac|latam|americas|europe|asia|consumer|enterprise|cloud|retail|industrial|healthcare|software|hardware|services|brand|subsidiary|entity)\b/i.test(
    label.trim(),
  );
}

function parsePeriodHeader(raw: string): { period: string; granularity: PeriodGranularity } | null {
  const s = raw.trim();
  if (!s || s.length > 56) return null;
  if (/^(?:line\s*item|item|description|metric|account|component|category|notes?|ref|#|schedule|disclosure|goodwill\s+metric)$/i.test(s)) {
    return null;
  }
  if (/^(?:fy\s*\d{2,4}[ae]?|20\d{2}[ae]?|19\d{2}|cy\s*\d{2,4}|year\s*\d+|y\d+|t\d+)$/i.test(s)) {
    return { period: s, granularity: "YEAR" };
  }
  if (/^(?:h[12]\s*['’]?\d{2,4}|(?:fy)?\d{2,4}\s*h[12])$/i.test(s)) {
    return { period: s, granularity: "HALF" };
  }
  if (/^(?:q[1-4]\s*(?:fy\s*)?['’]?\d{2,4}|(?:fy\s*)?\d{2,4}\s*q[1-4]|q[1-4])$/i.test(s)) {
    return { period: s, granularity: "QUARTER" };
  }
  if (/^(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*[\s-]*['’]?\d{2,4}|\d{4}[-/]\d{2}|m\d{1,2})$/i.test(s)) {
    return { period: s, granularity: "MONTH" };
  }
  if (/\b(?:as\s+of|ended|ending|dec(?:ember)?\s*31|mar(?:ch)?\s*31|jun(?:e)?\s*30|sep(?:t(?:ember)?)?\s*30)\b.*\d{4}/i.test(s)) {
    return { period: s, granularity: "YEAR" };
  }
  if (isTotalHeader(s) || isCrossSectionalHeader(s)) {
    return { period: s, granularity: "GENERIC" };
  }
  return null;
}

function extractChronoKey(period: string): number | null {
  const s = period.trim();
  const q1 = s.match(/^q([1-4])\s*(?:fy\s*)?['’]?(\d{2,4})/i);
  if (q1) {
    const yr = q1[2]!.length === 2 ? 2000 + Number(q1[2]) : Number(q1[2]);
    return yr * 100 + Number(q1[1]) * 3;
  }
  const q2 = s.match(/^(?:fy\s*)?(\d{2,4})\s*q([1-4])/i);
  if (q2) {
    const yr = q2[1]!.length === 2 ? 2000 + Number(q2[1]) : Number(q2[1]);
    return yr * 100 + Number(q2[2]) * 3;
  }
  const h1 = s.match(/^h([12])\s*['’]?(\d{2,4})/i);
  if (h1) {
    const yr = h1[2]!.length === 2 ? 2000 + Number(h1[2]) : Number(h1[2]);
    return yr * 100 + Number(h1[1]) * 6;
  }
  const ym = s.match(/^(\d{4})[-/](\d{2})$/);
  if (ym) return Number(ym[1]) * 100 + Number(ym[2]);
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mMatch = s.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*[\s-]*['’]?(\d{2,4})/i);
  if (mMatch) {
    const yr = mMatch[2]!.length === 2 ? 2000 + Number(mMatch[2]) : Number(mMatch[2]);
    return yr * 100 + (monMap[mMatch[1]!.toLowerCase()] ?? 1);
  }
  const y = s.match(/\b(19\d{2}|20\d{2})\b/);
  if (y) return Number(y[1]) * 100;
  const fy2 = s.match(/^fy\s*(\d{2})[ae]?\b/i);
  if (fy2) return (2000 + Number(fy2[1])) * 100;
  const yNum = s.match(/^(?:year|y|t)\s*(\d+)$/i);
  if (yNum) return Number(yNum[1]) * 100;
  return null;
}

function classifyGoodwillLabel(rawLabel: string, sectionHint: GoodwillSectionHint): GoodwillSeriesKey | null {
  const s = rawLabel
    .toLowerCase()
    .replace(/[–—−]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
  if (!s) return null;

  // Exclude unrelated M&A PPA / PPE / Lease / Pension / Inventory / CECL lines!
  if (
    /\b(purchase\s+price|consideration\s+paid|dtl|deferred\s+tax|pbo|plan\s+assets|lease|rou\s+asset|inventory|accounts?\s+receivable|allowance\s+for\s+credit|depreciation|ebitda|pp&e|property,?\s+plant)\b/.test(
      s,
    )
  ) {
    return null;
  }

  // ── 1. Indefinite-Lived Intangibles (ASC 350-30) (RT33-06: pluralize trademarks/trade names/intangibles!) ──
  const isIndefIntang =
    sectionHint === "INDEF_INTANG" ||
    /\b(indefinite[- ]lived(?:\s+intangibles?)?|trademarks?|trade\s+names?|brand\s+intangibles?)\b/.test(s);
  if (isIndefIntang && !/\bgoodwill\b/.test(s)) {
    if (/\b(impairment|write[- ]?down|charge|loss)\b/.test(s)) return "INDEF_INTANG_IMPAIRMENT";
    if (/\b(fair\s+value|estimated\s+fair\s+value|recoverable\s+amount)\b/.test(s)) return "INDEF_INTANG_FAIR_VALUE";
    if (/\b(carrying\s+(?:amount|value)|book\s+value)\b/.test(s)) return "INDEF_INTANG_CARRYING";
  }

  // ── 2. DCF Valuation & Assumptions ──
  if (/\b(wacc|weighted[- ]average\s+cost\s+of\s+capital|discount\s+rate)\b/.test(s)) {
    return "WACC_RATE";
  }
  if (/\b(terminal\s+(?:growth\s+)?rate|long[- ]term\s+growth\s+rate|perpetuity\s+growth\s+rate|perpetual\s+growth)\b/.test(s)) {
    return "TERMINAL_GROWTH_RATE";
  }
  if (/\b(pv\s+of\s+(?:projected\s+|explicit\s+|forecast\s+)?(?:free\s+)?cash\s+flows?|present\s+value\s+of\s+(?:projected\s+)?cash\s+flows?|pv\s+of\s+fcfs?)\b/.test(s)) {
    return "PV_CASH_FLOWS";
  }
  if (/\b(pv\s+of\s+terminal\s+value|present\s+value\s+of\s+terminal\s+value|discounted\s+terminal\s+value)\b/.test(s)) {
    return "PV_TERMINAL_VALUE";
  }
  // RT33-10: Recognize Enterprise Value so EV-to-Equity bridge DCF schedules don't false-fail against Equity Fair Value!
  if (/\b(enterprise\s+value|indicated\s+enterprise\s+value|dcf\s+enterprise\s+value)\b/.test(s)) {
    return "ENTERPRISE_VALUE";
  }

  // ── 3. Quantitative Impairment Test Lines (ASC 350-20 / IAS 36) ──
  if (/(?:headroom\s*%|%\s*headroom|cushion\s*%|%\s*cushion|\b(?:headroom|cushion)\s+(?:pct|percent|percentage|ratio)\b)/.test(s)) {
    return "HEADROOM_PCT";
  }
  // RT33-12: Match `"Excess / (Deficit)"` without trailing `\b` after `)`!
  if (
    /\b(headroom|fair\s+value\s+(?:excess|cushion|surplus)|excess\s+of\s+fair\s+value|impairment\s+cushion|recoverable\s+headroom)\b/.test(s) ||
    /\bexcess\s*\/?\s*(?:\(deficit\)|deficit\b)/.test(s)
  ) {
    return "HEADROOM_AMOUNT";
  }
  if (/\b(value\s+in\s+use|viu)\b/.test(s)) {
    return "VALUE_IN_USE";
  }
  if (/\b(fair\s+value\s+less\s+costs?\s+(?:of|to)\s+(?:disposal|sell)|fvlcd|fvlcs)\b/.test(s)) {
    return "FVLCD";
  }
  if (/\b(recoverable\s+amount)\b/.test(s)) {
    return "RECOVERABLE_AMOUNT";
  }
  if (/\b((?:reporting\s+unit|cgu)?\s*carrying\s+(?:amount|value)|net\s+carrying\s+(?:amount|value)|carrying\s+value\s+of\s+(?:reporting\s+unit|cgu|net\s+assets))\b/.test(s)) {
    return "CARRYING_AMOUNT";
  }
  if (/\b((?:reporting\s+unit|cgu|estimated)?\s*fair\s+value|indicated\s+fair\s+value)\b/.test(s) && !/\bplan\s+assets\b/.test(s)) {
    return "FAIR_VALUE";
  }

  // ── 4. Goodwill Rollforward & Gross-to-Net Lines (ASC 350-20-50-1) ──
  if (/\b(gross\s+goodwill|goodwill,?\s+gross|gross\s+carrying\s+amount\s+of\s+goodwill)\b/.test(s)) {
    return "GROSS_GOODWILL";
  }
  if (/\b(accum(?:ulated)?\s+(?:goodwill\s+)?impairment(?:\s+losses?)?)\b/.test(s)) {
    return "ACCUM_IMPAIRMENT";
  }
  if (/\b((?:allocated|pre[- ]impairment|assigned)\s+goodwill|goodwill\s+(?:allocated|assigned|before\s+impairment|subject\s+to\s+impairment))\b/.test(s)) {
    return "ALLOCATED_GOODWILL";
  }
  if (
    /\b(beg(?:inning)?|opening|start(?:ing)?|at\s+jan(?:uary)?\s*1)\b/.test(s) &&
    (/\bgoodwill\b/.test(s) || sectionHint === "ROLLFORWARD")
  ) {
    return "BEG_GOODWILL";
  }
  if (
    /\b(end(?:ing)?|closing|at\s+dec(?:ember)?\s*31|net\s+goodwill|goodwill,?\s+net|post[- ]impairment\s+goodwill)\b/.test(s) &&
    (/\bgoodwill\b/.test(s) || sectionHint === "ROLLFORWARD")
  ) {
    return "END_GOODWILL";
  }
  // RT33-11: Detect prohibited Goodwill Impairment Reversals (ASC 350-20-35-13 / IAS 36.124) BEFORE IMPAIRMENT_LOSS!
  if (/\bgoodwill\b/.test(s) && /\bimpairment\b/.test(s) && /\breversal\b/.test(s)) {
    return "IMPAIRMENT_REVERSAL";
  }
  if (/\b(goodwill\s+impairment(?:\s+(?:loss|charge))?|impairment\s+(?:loss|charge)\s+(?:on\s+goodwill|recognized)|impairment\s+losses?)\b/.test(s)) {
    return "IMPAIRMENT_LOSS";
  }
  if (/\b(acquisitions?|additions?|business\s+combinations?)\b/.test(s) && (/\bgoodwill\b/.test(s) || sectionHint === "ROLLFORWARD")) {
    return "ACQUISITIONS";
  }
  if (/\b(disposals?|divestitures?|assets?\s+held\s+for\s+sale|derecognition)\b/.test(s) && (/\bgoodwill\b/.test(s) || sectionHint === "ROLLFORWARD")) {
    return "DISPOSALS";
  }
  if (/\b(measurement\s+period\s+adj(?:ustments?)?|ppa\s+adj(?:ustments?)?|purchase\s+accounting\s+adj)\b/.test(s)) {
    return "MEASUREMENT_ADJ";
  }
  if (/\b(fx|foreign\s+exchange|foreign\s+currency|currency\s+translation|translation\s+adj)\b/.test(s) && sectionHint === "ROLLFORWARD") {
    return "FX_TRANSLATION";
  }

  return null;
}

interface ExtractedGoodwillPeriod {
  period: string;
  granularity: PeriodGranularity;
  isCrossSectional: boolean;
  cells: Partial<Record<GoodwillSeriesKey, ExtractedGoodwillCell>>;
  errorKeys: Set<GoodwillSeriesKey>;
}

interface SheetGoodwillExtraction {
  sheetName: string;
  currency: string;
  dollarScale: number;
  strongHint: boolean;
  evalErrors: Array<{ ref: GoodwillCellRef; code: string }>;
  periods: ExtractedGoodwillPeriod[];
  conflicts: Array<{ period: string; key: GoodwillSeriesKey; existing: ExtractedGoodwillCell; incoming: ExtractedGoodwillCell }>;
}

function preNormalizeRateValue(key: GoodwillSeriesKey, rawNum: number, pctFmt: boolean, bpsLbl: boolean): number {
  if (!PCT_KEYS.has(key)) return rawNum;
  if (bpsLbl) return rawNum / 10_000;
  if (pctFmt) return rawNum;
  if (key === "HEADROOM_PCT") return Math.abs(rawNum) > 2.5 ? rawNum / 100 : rawNum;
  return Math.abs(rawNum) > 1 && Math.abs(rawNum) <= 100 ? rawNum / 100 : rawNum;
}

function setGoodwillCell(
  target: Partial<Record<GoodwillSeriesKey, ExtractedGoodwillCell>>,
  key: GoodwillSeriesKey,
  cell: ExtractedGoodwillCell,
  period: string,
  conflicts: SheetGoodwillExtraction["conflicts"],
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

function normalizePeriodRateCells(periods: ExtractedGoodwillPeriod[]): void {
  // RT33-09: Normalize each DCF rate cell independently (never divide decimal WACC 0.095 by 100 because sibling Terminal Growth is whole-% 2.5!),
  // and normalize unformatted HEADROOM_PCT consistently across the sheet (whole-% mode if any cell has |raw| > 2.5 OR matches whole-% scale!).
  const DCF_RATE_KEYS: GoodwillSeriesKey[] = ["WACC_RATE", "TERMINAL_GROWTH_RATE"];
  const unformattedHeadrooms: ExtractedGoodwillCell[] = [];
  let headroomWholePctMode = false;
  for (const pd of periods) {
    const hp = pd.cells.HEADROOM_PCT;
    if (hp) {
      if (hp.isBpsLabel) hp.value = hp.rawNumber / 10_000;
      else if (hp.isPercentFmt) hp.value = hp.rawNumber;
      else {
        unformattedHeadrooms.push(hp);
        if (Math.abs(hp.rawNumber) > 2.5) headroomWholePctMode = true;
      }
    }
    for (const rk of DCF_RATE_KEYS) {
      const cell = pd.cells[rk];
      if (!cell) continue;
      if (cell.isBpsLabel) cell.value = cell.rawNumber / 10_000;
      else if (cell.isPercentFmt) cell.value = cell.rawNumber;
      else cell.value = Math.abs(cell.rawNumber) > 1 && Math.abs(cell.rawNumber) <= 100 ? cell.rawNumber / 100 : cell.rawNumber;
    }
  }
  for (const hp of unformattedHeadrooms) {
    hp.value = headroomWholePctMode ? hp.rawNumber / 100 : hp.rawNumber;
  }
}

function extractGoodwillFromSheet(sheet: XlsxSheetModel): SheetGoodwillExtraction {
  const currency = detectCurrency(sheet);
  const dollarScale = detectDollarScale(sheet);
  const strongHint = hasStrongGoodwillSheetHint(sheet);
  const evalErrors: Array<{ ref: GoodwillCellRef; code: string }> = [];
  const horizConflicts: SheetGoodwillExtraction["conflicts"] = [];
  const vertConflicts: SheetGoodwillExtraction["conflicts"] = [];

  const rowsByIdx = new Map<number, XlsxCellModel[]>();
  let maxRow = 0;
  for (const c of sheet.cells.values()) {
    if (c.row > maxRow) maxRow = c.row;
    const arr = rowsByIdx.get(c.row) ?? [];
    arr.push(c);
    rowsByIdx.set(c.row, arr);
    const err = getErrorFromCell(c);
    if (err) evalErrors.push({ ref: { sheet: sheet.name, address: c.address }, code: err });
  }
  for (const arr of rowsByIdx.values()) arr.sort((a, b) => a.col - b.col);

  // Strategy A: Horizontal table (metrics down left column, periods or reporting units across columns)
  let bestPeriodRow = -1;
  let bestPeriodCols: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
  for (let r = 1; r <= Math.min(maxRow, 15); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    const found: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
    for (const c of row) {
      if (c.col <= 1) continue;
      let raw = getStringFromCell(c);
      if (!raw) {
        const n = getNumericFromCell(c);
        if (n !== null && Number.isInteger(n) && n >= 1980 && n <= 2099) raw = String(n);
      }
      if (!raw) continue;
      const parsed = parsePeriodHeader(raw);
      if (parsed) found.push({ col: c.col, ...parsed });
    }
    if (found.length > bestPeriodCols.length) {
      bestPeriodCols = found;
      bestPeriodRow = r;
    }
  }

  // RT33-13: On strong-hint Goodwill sheets, also include plain Reporting Unit column headers (e.g. "Widgets", "Gadgets")
  // even when paired with a "Total Reporting Units" column on the same header row!
  if (strongHint) {
    const startR = bestPeriodRow > 0 ? bestPeriodRow : 1;
    const endR = bestPeriodRow > 0 ? bestPeriodRow : Math.min(maxRow, 10);
    for (let r = startR; r <= endR; r++) {
      const row = rowsByIdx.get(r);
      if (!row || row.length < 2) continue;
      const existingCols = new Set(bestPeriodRow === r ? bestPeriodCols.map((x) => x.col) : []);
      const cands: Array<{ col: number; period: string; granularity: PeriodGranularity }> =
        bestPeriodRow === r ? [...bestPeriodCols] : [];
      let addedPlain = 0;
      for (const c of row) {
        if (c.col <= 1 || existingCols.has(c.col)) continue;
        const s = getStringFromCell(c);
        if (s && s.length <= 48 && !classifyGoodwillLabel(s, "DEFAULT") && !detectSectionHint(s)) {
          cands.push({ col: c.col, period: s, granularity: "GENERIC" });
          addedPlain++;
        }
      }
      if (addedPlain > 0 && cands.length >= 1) {
        cands.sort((a, b) => a.col - b.col);
        let matchedRows = 0;
        const colSet = new Set(cands.map((x) => x.col));
        for (let rr = r + 1; rr <= Math.min(maxRow, r + 35); rr++) {
          const dRow = rowsByIdx.get(rr);
          if (!dRow) continue;
          const lbl = dRow.filter((x) => x.col < cands[0]!.col).map(getStringFromCell).filter(Boolean).join(" ");
          const hasNum = dRow.some((x) => colSet.has(x.col) && getNumericFromCell(x) !== null);
          if (lbl && hasNum && classifyGoodwillLabel(lbl, "DEFAULT")) matchedRows++;
        }
        if (matchedRows >= 2) {
          bestPeriodCols = cands;
          bestPeriodRow = r;
          break;
        }
      }
    }
  }

  const horizPeriods: ExtractedGoodwillPeriod[] = [];
  if (bestPeriodCols.length >= 1) {
    const firstDataCol = bestPeriodCols[0]!.col;
    const pMap = new Map<number, ExtractedGoodwillPeriod>();
    const chronoKeyCounts = new Map<number, number>();
    for (const pc of bestPeriodCols) {
      if (isTotalHeader(pc.period)) continue;
      const ck = extractChronoKey(pc.period);
      if (ck !== null) chronoKeyCounts.set(ck, (chronoKeyCounts.get(ck) ?? 0) + 1);
    }
    for (const pc of bestPeriodCols) {
      const ck = extractChronoKey(pc.period);
      const isUniqueTemporal = ck !== null && (chronoKeyCounts.get(ck) ?? 0) === 1;
      const colIsCross = !isTotalHeader(pc.period) && !isUniqueTemporal && (isCrossSectionalHeader(pc.period) || pc.granularity === "GENERIC");
      const obj: ExtractedGoodwillPeriod = {
        period: pc.period,
        granularity: pc.granularity,
        isCrossSectional: colIsCross,
        cells: {},
        errorKeys: new Set(),
      };
      pMap.set(pc.col, obj);
      horizPeriods.push(obj);
    }

    let sectionHint: GoodwillSectionHint = detectSectionHint(sheet.name) ?? "DEFAULT";
    let sawIndefCarrying = false;
    let sawIndefFv = false;
    for (let r = bestPeriodRow + 1; r <= maxRow; r++) {
      const row = rowsByIdx.get(r);
      // RT33-07: Reset INDEF_INTANG after blank row once Carrying+FV were seen; reset on any unrecognized non-data subheading!
      if (!row || row.length === 0) {
        if (sectionHint === "INDEF_INTANG" && sawIndefCarrying && sawIndefFv) sectionHint = "DEFAULT";
        else if (sectionHint !== "ROLLFORWARD" && sectionHint !== "INDEF_INTANG") sectionHint = "DEFAULT";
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
        if (!hasDataInPeriodCols) {
          if (sectionHint === "INDEF_INTANG" && sawIndefCarrying && sawIndefFv) sectionHint = "DEFAULT";
          else if (sectionHint !== "ROLLFORWARD" && sectionHint !== "INDEF_INTANG") sectionHint = "DEFAULT";
        }
        continue;
      }
      if (!hasDataInPeriodCols) {
        const nextHint = detectSectionHint(rawLabel);
        sectionHint = nextHint ?? "DEFAULT";
        if (sectionHint === "INDEF_INTANG") {
          sawIndefCarrying = false;
          sawIndefFv = false;
        }
        continue;
      }

      const key = classifyGoodwillLabel(rawLabel, sectionHint);
      if (!key) continue;

      if (key === "BEG_GOODWILL") sectionHint = "ROLLFORWARD";
      else if (key === "END_GOODWILL") sectionHint = "DEFAULT";
      else if (key === "INDEF_INTANG_CARRYING") sawIndefCarrying = true;
      else if (key === "INDEF_INTANG_FAIR_VALUE") sawIndefFv = true;
      else if (key === "INDEF_INTANG_IMPAIRMENT") sectionHint = "DEFAULT";

      for (const c of row) {
        const pObj = pMap.get(c.col);
        if (!pObj) continue;
        if (getErrorFromCell(c) !== null) {
          pObj.errorKeys.add(key);
          continue;
        }
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        const pctFmt = Boolean(c.isPercentFmt || isPercentFormat(c.numFmt));
        const bpsLbl = isBpsRateLabel(rawLabel);
        const effScale = PCT_KEYS.has(key) ? 1 : dollarScale;
        const val = PCT_KEYS.has(key)
          ? preNormalizeRateValue(key, rawNum, pctFmt, bpsLbl)
          : rawNum * effScale;
        setGoodwillCell(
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

  // Strategy B: Vertical table (Reporting Units / CGUs / Periods down rows, metrics across columns!)
  let bestVertRow = -1;
  let bestVertCols = new Map<number, { key: GoodwillSeriesKey; label: string }>();
  let vertFirstColHeader = "";
  for (let r = 1; r <= Math.min(maxRow, 12); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    const matched = new Map<number, { key: GoodwillSeriesKey; label: string }>();
    let firstColHdr = "";
    let vHint: GoodwillSectionHint = detectSectionHint(sheet.name) ?? "DEFAULT";
    for (const c of row) {
      const s = getStringFromCell(c);
      if (!s) continue;
      if (c.col === 1) firstColHdr = s;
      const k = classifyGoodwillLabel(s, vHint);
      if (k) {
        matched.set(c.col, { key: k, label: s });
        if (k === "BEG_GOODWILL") vHint = "ROLLFORWARD";
        else if (k === "END_GOODWILL") vHint = "DEFAULT";
      }
    }
    if (matched.size >= 3 && matched.size > bestVertCols.size) {
      bestVertCols = matched;
      bestVertRow = r;
      vertFirstColHeader = firstColHdr;
    }
  }

  const vertPeriods: ExtractedGoodwillPeriod[] = [];
  if (bestVertRow > 0) {
    for (let r = bestVertRow + 1; r <= maxRow; r++) {
      const row = rowsByIdx.get(r);
      if (!row || row.length === 0) continue;
      let pLabel = "";
      for (const c of row) {
        if (!bestVertCols.has(c.col)) {
          const s = getStringFromCell(c);
          if (s) {
            pLabel = s;
            break;
          }
          const n = getNumericFromCell(c);
          if (n !== null && Number.isInteger(n) && n >= 1980 && n <= 2099) {
            pLabel = String(n);
            break;
          }
        }
      }
      if (!pLabel) continue;
      const parsedP = parsePeriodHeader(pLabel);
      const gran: PeriodGranularity = parsedP ? parsedP.granularity : "GENERIC";
      const cells: Partial<Record<GoodwillSeriesKey, ExtractedGoodwillCell>> = {};
      const errorKeys = new Set<GoodwillSeriesKey>();
      let count = 0;
      for (const c of row) {
        const meta = bestVertCols.get(c.col);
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
        const val = PCT_KEYS.has(meta.key)
          ? preNormalizeRateValue(meta.key, rawNum, pctFmt, bpsLbl)
          : rawNum * effScale;
        setGoodwillCell(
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

  const countFilled = (ps: ExtractedGoodwillPeriod[]) => ps.reduce((acc, p) => acc + Object.keys(p.cells).length, 0);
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

function sheetQualifiesForGoodwillAudit(ex: SheetGoodwillExtraction): boolean {
  const presentKeys = new Set<GoodwillSeriesKey>();
  for (const p of ex.periods) {
    for (const k of Object.keys(p.cells) as GoodwillSeriesKey[]) presentKeys.add(k);
  }
  if (presentKeys.size === 0) return ex.strongHint && ex.evalErrors.length > 0;
  let dedicatedCount = 0;
  for (const k of presentKeys) {
    if (DEDICATED_GOODWILL_KEYS.has(k)) dedicatedCount++;
  }
  if (dedicatedCount >= 2) return true;
  if (ex.strongHint && presentKeys.size >= 2) return true;
  return false;
}

/**
 * Execute Institutional ASC 350-20 / IAS 36 Goodwill & Indefinite-Lived Intangibles Impairment Audit.
 */
export function runGoodwillAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: GoodwillAuditOptions,
): GoodwillAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "goodwill_model";
  const warnings: string[] = [];
  const checks: GoodwillAuditCheck[] = [];

  const pushCheck = (c: Omit<GoodwillAuditCheck, "id">) => {
    checks.push({ id: `GW-${checks.length + 1}`, ...c });
  };

  const emptyReport = (status: GoodwillAuditReport["overallStatus"] = "INCOMPLETE"): GoodwillAuditReport => ({
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: "USD",
    overallStatus: status,
    metrics: { standardLabel: "ASC 350-20 / IAS 36", periodCount: 0 },
    schedule: [],
    checks,
    passCount: checks.filter((c) => c.status === "PASS").length,
    warningCount: checks.filter((c) => c.status === "WARNING").length,
    failCount: checks.filter((c) => c.status === "FAIL").length,
    warnings,
  });

  if (!input.xlsxModel) {
    warnings.push("Goodwill & Impairment ASC 350 / IAS 36 audit requires an Excel (.xlsx/.csv) workpaper.");
    return emptyReport("INCOMPLETE");
  }

  const extractions = input.xlsxModel.sheets.map(extractGoodwillFromSheet);
  const qualified = extractions.filter(sheetQualifiesForGoodwillAudit);
  if (qualified.length === 0) return emptyReport("INCOMPLETE");

  const primaryCurrency = qualified[0]!.currency;
  const compatibleSheets: SheetGoodwillExtraction[] = [];
  for (const s of qualified) {
    if (s.currency !== primaryCurrency) {
      warnings.push(
        `Excluded sheet "${s.sheetName}" (${s.currency}) from cross-sheet Goodwill consolidation to prevent mixing currencies with primary currency ${primaryCurrency}.`,
      );
      continue;
    }
    compatibleSheets.push(s);
  }

  for (const s of compatibleSheets) {
    for (const err of s.evalErrors) {
      pushCheck({
        kind: "GW_EVAL_ERROR",
        sheet: s.sheetName,
        title: `Formula Error on ${s.sheetName}!${err.ref.address}`,
        status: "FAIL",
        severity: "RED",
        detail: `Excel formula error "${err.code}" detected on ASC 350 Goodwill / Impairment workpaper cell ${s.sheetName}!${err.ref.address}. Resolve before sign-off.`,
        refs: [err.ref],
      });
    }
  }

  const mergedPeriods: ExtractedGoodwillPeriod[] = [];
  const periodByKey = new Map<string, ExtractedGoodwillPeriod>();
  const allConflicts: SheetGoodwillExtraction["conflicts"] = [];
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
      for (const [k, cell] of Object.entries(p.cells) as Array<[GoodwillSeriesKey, ExtractedGoodwillCell]>) {
        setGoodwillCell(dest.cells, k, cell, dest.period, allConflicts);
      }
    }
  }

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

  const seriesKeyToCheckKind = (key: GoodwillSeriesKey): GoodwillCheckKind => {
    if (key === "CARRYING_AMOUNT" || key === "FAIR_VALUE" || key === "VALUE_IN_USE" || key === "FVLCD" || key === "RECOVERABLE_AMOUNT" || key === "HEADROOM_AMOUNT" || key === "HEADROOM_PCT") {
      return "GW_CARRYING_AMOUNT_AND_HEADROOM_PROOF";
    }
    if (key === "IMPAIRMENT_LOSS" || key === "ALLOCATED_GOODWILL") return "GW_IMPAIRMENT_CHARGE_PROOF";
    if (key.startsWith("INDEF_INTANG") || key.startsWith("PV_") || key === "WACC_RATE" || key === "TERMINAL_GROWTH_RATE") {
      return "GW_DCF_AND_INTANGIBLE_PROOF";
    }
    return "GW_ROLLFORWARD_PROOF";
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

  const moneyTol = (mag: number, cells: Array<ExtractedGoodwillCell | undefined>): number => {
    if (userMat !== undefined) return Math.max(userMat, 1e-9, Math.abs(mag) * 1e-12);
    let maxScale = 1;
    for (const c of cells) {
      if (c && c.scale > maxScale) maxScale = c.scale;
    }
    return Math.max(0.5, maxScale * 0.01, Math.abs(mag) * 1e-4);
  };

  const collectRefs = (...cells: Array<ExtractedGoodwillCell | undefined>): GoodwillCellRef[] => {
    const out: GoodwillCellRef[] = [];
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
  const isSummaryRollup = (p: ExtractedGoodwillPeriod): boolean => {
    if (isTotalHeader(p.period)) return true;
    if (hasSubAnnual && p.granularity === "YEAR") return true;
    return false;
  };

  const hasAnyErrorKey = (pd: ExtractedGoodwillPeriod, keys: GoodwillSeriesKey[]) => keys.some((k) => pd.errorKeys.has(k));

  const schedule: GoodwillPeriodSnapshot[] = [];
  let prevNonSummaryTemporal: ExtractedGoodwillPeriod | null = null;

  for (let idx = 0; idx < mergedPeriods.length; idx++) {
    const pd = mergedPeriods[idx]!;
    const c = pd.cells;
    const isTotalCol = isSummaryRollup(pd);
    const snapRefs = collectRefs(...Object.values(c));

    schedule.push({
      period: pd.period,
      periodIndex: idx,
      begGoodwill: c.BEG_GOODWILL?.value,
      acquisitions: c.ACQUISITIONS?.value,
      disposals: c.DISPOSALS?.value,
      impairmentLoss: c.IMPAIRMENT_LOSS?.value,
      measurementAdj: c.MEASUREMENT_ADJ?.value,
      fxTranslation: c.FX_TRANSLATION?.value,
      endGoodwill: c.END_GOODWILL?.value,
      grossGoodwill: c.GROSS_GOODWILL?.value,
      accumImpairment: c.ACCUM_IMPAIRMENT?.value,
      allocatedGoodwill: c.ALLOCATED_GOODWILL?.value,
      carryingAmount: c.CARRYING_AMOUNT?.value,
      fairValue: c.FAIR_VALUE?.value,
      valueInUse: c.VALUE_IN_USE?.value,
      fvlcd: c.FVLCD?.value,
      recoverableAmount: c.RECOVERABLE_AMOUNT?.value,
      headroomAmount: c.HEADROOM_AMOUNT?.value,
      headroomPct: c.HEADROOM_PCT?.value,
      pvCashFlows: c.PV_CASH_FLOWS?.value,
      pvTerminalValue: c.PV_TERMINAL_VALUE?.value,
      waccRate: c.WACC_RATE?.value,
      terminalGrowthRate: c.TERMINAL_GROWTH_RATE?.value,
      indefIntangCarrying: c.INDEF_INTANG_CARRYING?.value,
      indefIntangFairValue: c.INDEF_INTANG_FAIR_VALUE?.value,
      indefIntangImpairment: c.INDEF_INTANG_IMPAIRMENT?.value,
      refs: snapRefs,
    });

    // ── 1. Goodwill Rollforward & Gross-to-Net Proof (ASC 350-20-50-1) (RT33-08 granular error gating & RT33-11 reversal guard!) ──
    if (c.IMPAIRMENT_REVERSAL && !pd.errorKeys.has("IMPAIRMENT_REVERSAL")) {
      const revMag = Math.abs(c.IMPAIRMENT_REVERSAL.value);
      if (revMag > moneyTol(revMag, [c.IMPAIRMENT_REVERSAL])) {
        pushCheck({
          kind: "GW_IMPAIRMENT_CHARGE_PROOF",
          sheet: c.IMPAIRMENT_REVERSAL.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Prohibited Goodwill Impairment Reversal (ASC 350-20 / IAS 36.124)`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: c.IMPAIRMENT_REVERSAL.value,
          formattedExpected: formatMoney(0, primaryCurrency),
          formattedActual: formatMoneyExact(c.IMPAIRMENT_REVERSAL.value, primaryCurrency),
          detail: `Reversal of previously recognized goodwill impairment (${formatMoneyExact(c.IMPAIRMENT_REVERSAL.value, primaryCurrency)}) is strictly prohibited under both US GAAP (ASC 350-20-35-13) and IFRS (IAS 36.124).`,
          refs: collectRefs(c.IMPAIRMENT_REVERSAL),
        });
      }
    }

    if (c.END_GOODWILL && !pd.errorKeys.has("END_GOODWILL")) {
      if (c.END_GOODWILL.value < -moneyTol(Math.abs(c.END_GOODWILL.value), [c.END_GOODWILL])) {
        pushCheck({
          kind: "GW_ROLLFORWARD_PROOF",
          sheet: c.END_GOODWILL.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Negative Ending Goodwill Balance`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: c.END_GOODWILL.value,
          formattedExpected: `>= ${formatMoney(0, primaryCurrency)}`,
          formattedActual: formatMoneyExact(c.END_GOODWILL.value, primaryCurrency),
          detail: `Ending Goodwill (${formatMoneyExact(c.END_GOODWILL.value, primaryCurrency)}) cannot be negative under ASC 350 / IFRS 3 (bargain purchases are recognized immediately in earnings).`,
          refs: collectRefs(c.END_GOODWILL),
        });
      }
    }

    const rfOnlyKeys: GoodwillSeriesKey[] = [
      "BEG_GOODWILL",
      "ACQUISITIONS",
      "DISPOSALS",
      "IMPAIRMENT_LOSS",
      "MEASUREMENT_ADJ",
      "FX_TRANSLATION",
      "END_GOODWILL",
    ];
    if (!hasAnyErrorKey(pd, rfOnlyKeys) && c.BEG_GOODWILL && c.END_GOODWILL) {
      const beg = c.BEG_GOODWILL.value;
      const acq = c.ACQUISITIONS?.value ?? 0;
      const disp = c.DISPOSALS ? Math.abs(c.DISPOSALS.value) : 0;
      const imp = c.IMPAIRMENT_LOSS ? Math.abs(c.IMPAIRMENT_LOSS.value) : 0;
      const mpa = c.MEASUREMENT_ADJ?.value ?? 0;
      const fx = c.FX_TRANSLATION?.value ?? 0;
      const expectedEnd = beg + acq - disp - imp + mpa + fx;
      const tol = moneyTol(Math.max(Math.abs(expectedEnd), Math.abs(c.END_GOODWILL.value)), [
        c.BEG_GOODWILL,
        c.ACQUISITIONS,
        c.DISPOSALS,
        c.IMPAIRMENT_LOSS,
        c.MEASUREMENT_ADJ,
        c.FX_TRANSLATION,
        c.END_GOODWILL,
      ]);
      const diff = c.END_GOODWILL.value - expectedEnd;
      const ok = Math.abs(diff) <= tol;
      const [fmtExp, fmtAct] = formatMoneyPair(expectedEnd, c.END_GOODWILL.value, primaryCurrency, !ok);
      pushCheck({
        kind: "GW_ROLLFORWARD_PROOF",
        sheet: c.END_GOODWILL.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Goodwill Carrying Amount Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedEnd,
        actualValue: c.END_GOODWILL.value,
        formattedExpected: fmtExp,
        formattedActual: fmtAct,
        detail: ok
          ? `Ending Goodwill (${fmtAct}) reconciles exactly: Beg ${formatMoney(beg, primaryCurrency)}${acq !== 0 ? ` + Acq ${formatMoney(acq, primaryCurrency)}` : ""}${disp > 0 ? ` - Disposals ${formatMoney(disp, primaryCurrency)}` : ""}${imp > 0 ? ` - Impairment ${formatMoney(imp, primaryCurrency)}` : ""}${mpa !== 0 ? ` + MPA ${formatMoney(mpa, primaryCurrency)}` : ""}${fx !== 0 ? ` + FX ${formatMoney(fx, primaryCurrency)}` : ""}.`
          : `Goodwill rollforward break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
        refs: collectRefs(
          c.BEG_GOODWILL,
          c.ACQUISITIONS,
          c.DISPOSALS,
          c.IMPAIRMENT_LOSS,
          c.MEASUREMENT_ADJ,
          c.FX_TRANSLATION,
          c.END_GOODWILL,
        ),
      });
    }

    if (!hasAnyErrorKey(pd, ["GROSS_GOODWILL", "ACCUM_IMPAIRMENT", "END_GOODWILL"]) && c.GROSS_GOODWILL && c.ACCUM_IMPAIRMENT && c.END_GOODWILL) {
      const expectedNet = c.GROSS_GOODWILL.value - Math.abs(c.ACCUM_IMPAIRMENT.value);
      const tol = moneyTol(Math.max(Math.abs(expectedNet), Math.abs(c.END_GOODWILL.value)), [
        c.GROSS_GOODWILL,
        c.ACCUM_IMPAIRMENT,
        c.END_GOODWILL,
      ]);
      const diff = c.END_GOODWILL.value - expectedNet;
      const ok = Math.abs(diff) <= tol;
      const [fmtExp, fmtAct] = formatMoneyPair(expectedNet, c.END_GOODWILL.value, primaryCurrency, !ok);
      pushCheck({
        kind: "GW_ROLLFORWARD_PROOF",
        sheet: c.END_GOODWILL.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Gross Goodwill - Accumulated Impairment = Net Goodwill`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedNet,
        actualValue: c.END_GOODWILL.value,
        formattedExpected: fmtExp,
        formattedActual: fmtAct,
        detail: ok
          ? `Net Goodwill (${fmtAct}) equals Gross Goodwill (${formatMoney(c.GROSS_GOODWILL.value, primaryCurrency)}) minus Accumulated Impairment (${formatMoney(Math.abs(c.ACCUM_IMPAIRMENT.value), primaryCurrency)}).`
          : `Gross-to-Net Goodwill break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
        refs: collectRefs(c.GROSS_GOODWILL, c.ACCUM_IMPAIRMENT, c.END_GOODWILL),
      });
    }

    if (
      !pd.isCrossSectional &&
      !isTotalCol &&
      prevNonSummaryTemporal?.cells.END_GOODWILL &&
      !prevNonSummaryTemporal.errorKeys.has("END_GOODWILL") &&
      c.BEG_GOODWILL &&
      !pd.errorKeys.has("BEG_GOODWILL")
    ) {
      const prevEnd = prevNonSummaryTemporal.cells.END_GOODWILL;
      const tol = moneyTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_GOODWILL.value)), [prevEnd, c.BEG_GOODWILL]);
      const diff = c.BEG_GOODWILL.value - prevEnd.value;
      const ok = Math.abs(diff) <= tol;
      const [fmtExp, fmtAct] = formatMoneyPair(prevEnd.value, c.BEG_GOODWILL.value, primaryCurrency, !ok);
      pushCheck({
        kind: "GW_ROLLFORWARD_PROOF",
        sheet: c.BEG_GOODWILL.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Goodwill Opening Carryforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: prevEnd.value,
        actualValue: c.BEG_GOODWILL.value,
        formattedExpected: fmtExp,
        formattedActual: fmtAct,
        detail: ok
          ? `Beginning Goodwill (${fmtAct}) ties to prior ${prevNonSummaryTemporal.period} Ending Goodwill.`
          : `Goodwill opening carryforward break of ${formatMoneyExact(diff, primaryCurrency)} (${pd.period} Beg ${fmtAct} != ${prevNonSummaryTemporal.period} End ${fmtExp}).`,
        refs: collectRefs(prevEnd, c.BEG_GOODWILL),
      });
    }

    // ── 2. Recoverable Amount (IAS 36) & Reporting Unit Headroom / Cushion Proof (RT33-02, RT33-08, RT33-13!) ──
    // RT33-02: Under IAS 36.18, when both VIU & FVLCD exist without explicit Recoverable Amount, effective FV = max(VIU, FVLCD)!
    let effectiveFairValCell: ExtractedGoodwillCell | undefined;
    let effectiveFairValExtraCells: Array<ExtractedGoodwillCell | undefined> = [];
    let effectiveFvErrKeys: GoodwillSeriesKey[] = [];
    if (c.RECOVERABLE_AMOUNT) {
      effectiveFairValCell = c.RECOVERABLE_AMOUNT;
      effectiveFvErrKeys = ["RECOVERABLE_AMOUNT"];
    } else if (c.FAIR_VALUE) {
      effectiveFairValCell = c.FAIR_VALUE;
      effectiveFvErrKeys = ["FAIR_VALUE"];
    } else if (c.VALUE_IN_USE && c.FVLCD) {
      effectiveFairValCell = c.FVLCD.value > c.VALUE_IN_USE.value ? c.FVLCD : c.VALUE_IN_USE;
      effectiveFairValExtraCells = [c.VALUE_IN_USE, c.FVLCD];
      effectiveFvErrKeys = ["VALUE_IN_USE", "FVLCD"];
    } else if (c.VALUE_IN_USE) {
      effectiveFairValCell = c.VALUE_IN_USE;
      effectiveFvErrKeys = ["VALUE_IN_USE", "FVLCD"];
    } else if (c.FVLCD) {
      effectiveFairValCell = c.FVLCD;
      effectiveFvErrKeys = ["VALUE_IN_USE", "FVLCD"];
    }

    if (!hasAnyErrorKey(pd, ["VALUE_IN_USE", "FVLCD", "RECOVERABLE_AMOUNT"]) && c.VALUE_IN_USE && c.FVLCD && c.RECOVERABLE_AMOUNT) {
      const expectedRec = Math.max(c.VALUE_IN_USE.value, c.FVLCD.value);
      const tol = moneyTol(Math.max(Math.abs(expectedRec), Math.abs(c.RECOVERABLE_AMOUNT.value)), [
        c.VALUE_IN_USE,
        c.FVLCD,
        c.RECOVERABLE_AMOUNT,
      ]);
      const diff = c.RECOVERABLE_AMOUNT.value - expectedRec;
      const ok = Math.abs(diff) <= tol;
      const [fmtExp, fmtAct] = formatMoneyPair(expectedRec, c.RECOVERABLE_AMOUNT.value, primaryCurrency, !ok);
      pushCheck({
        kind: "GW_CARRYING_AMOUNT_AND_HEADROOM_PROOF",
        sheet: c.RECOVERABLE_AMOUNT.ref.sheet,
        period: pd.period,
        title: `${pd.period}: IAS 36 Recoverable Amount = max(VIU, FVLCD)`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedRec,
        actualValue: c.RECOVERABLE_AMOUNT.value,
        formattedExpected: fmtExp,
        formattedActual: fmtAct,
        detail: ok
          ? `Recoverable Amount (${fmtAct}) equals max(Value in Use ${formatMoney(c.VALUE_IN_USE.value, primaryCurrency)}, FVLCD ${formatMoney(c.FVLCD.value, primaryCurrency)}).`
          : `IAS 36 Recoverable Amount break of ${formatMoneyExact(diff, primaryCurrency)} (expected max(VIU, FVLCD) = ${fmtExp}, reported ${fmtAct}).`,
        refs: collectRefs(c.VALUE_IN_USE, c.FVLCD, c.RECOVERABLE_AMOUNT),
      });
    }

    if (!hasAnyErrorKey(pd, ["CARRYING_AMOUNT", ...effectiveFvErrKeys]) && c.CARRYING_AMOUNT && effectiveFairValCell) {
      const carrying = c.CARRYING_AMOUNT.value;
      const fv = effectiveFairValCell.value;
      const expectedHeadroom = fv - carrying;

      // Zero / Negative Carrying Amount Trap (ASC 350-20-35-8A) — skip consolidated Total rows (RT33-13)!
      const allocGw = c.ALLOCATED_GOODWILL?.value ?? c.BEG_GOODWILL?.value ?? c.END_GOODWILL?.value ?? 0;
      if (!isTotalCol && carrying <= 0 && allocGw > 0) {
        pushCheck({
          kind: "GW_CARRYING_AMOUNT_AND_HEADROOM_PROOF",
          sheet: c.CARRYING_AMOUNT.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Zero/Negative Carrying Amount Reporting Unit (ASC 350-20-35-8A)`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0,
          actualValue: carrying,
          formattedExpected: "> $0.00",
          formattedActual: formatMoney(carrying, primaryCurrency),
          detail: `Reporting Unit has zero/negative carrying amount (${formatMoney(carrying, primaryCurrency)}) with allocated Goodwill (${formatMoney(allocGw, primaryCurrency)}) — ASC 350-20-35-8A requires disclosure of the goodwill amount and segment.`,
          refs: collectRefs(c.CARRYING_AMOUNT, c.ALLOCATED_GOODWILL ?? c.BEG_GOODWILL ?? c.END_GOODWILL),
        });
      }

      if (c.HEADROOM_AMOUNT && !pd.errorKeys.has("HEADROOM_AMOUNT")) {
        const tol = moneyTol(Math.max(Math.abs(expectedHeadroom), Math.abs(c.HEADROOM_AMOUNT.value)), [
          effectiveFairValCell,
          ...effectiveFairValExtraCells,
          c.CARRYING_AMOUNT,
          c.HEADROOM_AMOUNT,
        ]);
        const diff = c.HEADROOM_AMOUNT.value - expectedHeadroom;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedHeadroom, c.HEADROOM_AMOUNT.value, primaryCurrency, !ok);
        pushCheck({
          kind: "GW_CARRYING_AMOUNT_AND_HEADROOM_PROOF",
          sheet: c.HEADROOM_AMOUNT.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Reporting Unit Headroom = Fair Value - Carrying Amount`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedHeadroom,
          actualValue: c.HEADROOM_AMOUNT.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Headroom (${fmtAct}) reconciles exactly: Fair Value (${formatMoney(fv, primaryCurrency)}) minus Carrying Amount (${formatMoney(carrying, primaryCurrency)}).`
            : `Headroom break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(effectiveFairValCell, ...effectiveFairValExtraCells, c.CARRYING_AMOUNT, c.HEADROOM_AMOUNT),
        });
      }

      if (carrying > 0) {
        const expectedHeadroomPct = expectedHeadroom / carrying;
        if (c.HEADROOM_PCT && !pd.errorKeys.has("HEADROOM_PCT")) {
          const tol = 0.0025; // 25 bps rounding tolerance
          const diff = c.HEADROOM_PCT.value - expectedHeadroomPct;
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "GW_CARRYING_AMOUNT_AND_HEADROOM_PROOF",
            sheet: c.HEADROOM_PCT.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Headroom % = Headroom / Carrying Amount`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedHeadroomPct,
            actualValue: c.HEADROOM_PCT.value,
            formattedExpected: formatPct(expectedHeadroomPct),
            formattedActual: formatPct(c.HEADROOM_PCT.value),
            detail: ok
              ? `Headroom % (${formatPct(c.HEADROOM_PCT.value)}) ties to (Fair Value - Carrying Amount) / Carrying Amount (${formatPct(expectedHeadroomPct)}).`
              : `Headroom % break: computed ${formatPct(expectedHeadroomPct)} vs reported ${formatPct(c.HEADROOM_PCT.value)}.`,
            refs: collectRefs(effectiveFairValCell, ...effectiveFairValExtraCells, c.CARRYING_AMOUNT, c.HEADROOM_PCT),
          });
        }

        // SEC Staff Comment Letter At-Risk Threshold: 0% <= Headroom < 10% (skip consolidated Total rows per RT33-13!)
        if (!isTotalCol && expectedHeadroom >= 0 && expectedHeadroomPct < 0.1) {
          pushCheck({
            kind: "GW_CARRYING_AMOUNT_AND_HEADROOM_PROOF",
            sheet: effectiveFairValCell.ref.sheet,
            period: pd.period,
            title: `${pd.period}: At-Risk Reporting Unit — Narrow Headroom (<10% Cushion)`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.1,
            actualValue: expectedHeadroomPct,
            formattedExpected: ">= 10.00%",
            formattedActual: formatPct(expectedHeadroomPct),
            detail: `Reporting Unit headroom is only ${formatPct(expectedHeadroomPct)} (${formatMoney(expectedHeadroom, primaryCurrency)} cushion). SEC Item 303 Critical Accounting Estimates disclosure & WACC sensitivity table recommended.`,
            refs: collectRefs(effectiveFairValCell, ...effectiveFairValExtraCells, c.CARRYING_AMOUNT),
          });
        }
      }
    }

    // ── 3. Single-Step Quantitative Goodwill Impairment Charge & Cap Proof (ASC 350-20-35-30) (RT33-01, RT33-04, RT33-08!) ──
    const preImpCapKeys: GoodwillSeriesKey[] = c.ALLOCATED_GOODWILL
      ? ["ALLOCATED_GOODWILL"]
      : c.BEG_GOODWILL
        ? ["BEG_GOODWILL", "ACQUISITIONS", "DISPOSALS", "MEASUREMENT_ADJ", "FX_TRANSLATION"]
        : [];
    const impErrKeys: GoodwillSeriesKey[] = [
      "CARRYING_AMOUNT",
      ...effectiveFvErrKeys,
      ...preImpCapKeys,
      "IMPAIRMENT_LOSS",
    ];
    if (!hasAnyErrorKey(pd, impErrKeys) && c.CARRYING_AMOUNT && effectiveFairValCell) {
      // RT33-01: When Allocated Goodwill is absent, compute pre-impairment goodwill (`Beg + Acq - |Disp| + MPA + FX`)!
      let capGw: number | undefined;
      let capCells: Array<ExtractedGoodwillCell | undefined> = [];
      if (c.ALLOCATED_GOODWILL) {
        capGw = Math.max(0, c.ALLOCATED_GOODWILL.value);
        capCells = [c.ALLOCATED_GOODWILL];
      } else if (c.BEG_GOODWILL) {
        const preImp =
          c.BEG_GOODWILL.value +
          (c.ACQUISITIONS?.value ?? 0) -
          (c.DISPOSALS ? Math.abs(c.DISPOSALS.value) : 0) +
          (c.MEASUREMENT_ADJ?.value ?? 0) +
          (c.FX_TRANSLATION?.value ?? 0);
        capGw = Math.max(0, preImp);
        capCells = [c.BEG_GOODWILL, c.ACQUISITIONS, c.DISPOSALS, c.MEASUREMENT_ADJ, c.FX_TRANSLATION];
      }

      if (c.IMPAIRMENT_LOSS) {
        const deficit = Math.max(0, c.CARRYING_AMOUNT.value - effectiveFairValCell.value);
        const expectedImp = capGw !== undefined ? Math.min(deficit, capGw) : deficit;
        const actualImp = Math.abs(c.IMPAIRMENT_LOSS.value);
        const tol = moneyTol(Math.max(expectedImp, actualImp), [
          c.CARRYING_AMOUNT,
          effectiveFairValCell,
          ...effectiveFairValExtraCells,
          ...capCells,
          c.IMPAIRMENT_LOSS,
        ]);
        const diff = actualImp - expectedImp;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedImp, actualImp, primaryCurrency, !ok);
        pushCheck({
          kind: "GW_IMPAIRMENT_CHARGE_PROOF",
          sheet: c.IMPAIRMENT_LOSS.ref.sheet,
          period: pd.period,
          title: `${pd.period}: ASC 350-20 Quantitative Goodwill Impairment Charge & Cap Proof`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedImp,
          actualValue: actualImp,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Goodwill Impairment Loss (${fmtAct}) reconciles exactly to ${capGw !== undefined ? `min(max(0, Carrying - FV), Pre-Impairment Goodwill ${formatMoney(capGw, primaryCurrency)})` : "max(0, Carrying - FV)"} = ${fmtExp}.`
            : `Goodwill Impairment variance of ${formatMoneyExact(diff, primaryCurrency)}: expected ${fmtExp}${capGw !== undefined && deficit > capGw ? ` (capped at pre-impairment goodwill ${formatMoney(capGw, primaryCurrency)})` : ""}, reported ${fmtAct}.`,
          refs: collectRefs(c.CARRYING_AMOUNT, effectiveFairValCell, ...effectiveFairValExtraCells, ...capCells, c.IMPAIRMENT_LOSS),
        });
      } else {
        // RT33-04: Cap unrecorded impairment trigger by `capGw` (so Allocated Goodwill = 0 never triggers a false FAIL!)
        const deficit = Math.max(0, c.CARRYING_AMOUNT.value - effectiveFairValCell.value);
        const expectedImp = capGw !== undefined ? Math.min(deficit, capGw) : deficit;
        const tol = moneyTol(Math.max(Math.abs(c.CARRYING_AMOUNT.value), Math.abs(effectiveFairValCell.value)), [
          c.CARRYING_AMOUNT,
          effectiveFairValCell,
          ...capCells,
        ]);
        if (expectedImp > tol) {
          pushCheck({
            kind: "GW_IMPAIRMENT_CHARGE_PROOF",
            sheet: effectiveFairValCell.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Unrecorded Goodwill Impairment Trigger (Fair Value < Carrying Amount)`,
            status: "FAIL",
            severity: "RED",
            expectedValue: expectedImp,
            actualValue: 0,
            formattedExpected: formatMoney(expectedImp, primaryCurrency),
            formattedActual: formatMoney(0, primaryCurrency),
            detail: `Fair Value (${formatMoney(effectiveFairValCell.value, primaryCurrency)}) is below Carrying Amount (${formatMoney(c.CARRYING_AMOUNT.value, primaryCurrency)}) — expected Goodwill Impairment of ${formatMoney(expectedImp, primaryCurrency)}, but no Goodwill Impairment Loss line was recorded.`,
            refs: collectRefs(c.CARRYING_AMOUNT, effectiveFairValCell, ...effectiveFairValExtraCells, ...capCells),
          });
        }
      }
    }

    // ── 4. DCF Valuation, Gordon Growth Convergence & Indefinite-Lived Intangibles Proof (RT33-05, RT33-08, RT33-10, RT33-18!) ──
    // RT33-10: Tie PV(CF)+PV(TV) to ENTERPRISE_VALUE when present (so EV-to-Equity bridge doesn't false-fail against Equity FV!)
    const dcfTarget = c.ENTERPRISE_VALUE ?? c.VALUE_IN_USE ?? c.FVLCD ?? c.FAIR_VALUE;
    const dcfTargetKey: GoodwillSeriesKey | null = c.ENTERPRISE_VALUE
      ? "ENTERPRISE_VALUE"
      : c.VALUE_IN_USE
        ? "VALUE_IN_USE"
        : c.FVLCD
          ? "FVLCD"
          : c.FAIR_VALUE
            ? "FAIR_VALUE"
            : null;
    if (
      dcfTarget &&
      dcfTargetKey &&
      c.PV_CASH_FLOWS &&
      c.PV_TERMINAL_VALUE &&
      !hasAnyErrorKey(pd, ["PV_CASH_FLOWS", "PV_TERMINAL_VALUE", dcfTargetKey])
    ) {
      const expectedDcf = c.PV_CASH_FLOWS.value + c.PV_TERMINAL_VALUE.value;
      const tol = moneyTol(Math.max(Math.abs(expectedDcf), Math.abs(dcfTarget.value)), [
        c.PV_CASH_FLOWS,
        c.PV_TERMINAL_VALUE,
        dcfTarget,
      ]);
      const diff = dcfTarget.value - expectedDcf;
      const ok = Math.abs(diff) <= tol;
      const [fmtExp, fmtAct] = formatMoneyPair(expectedDcf, dcfTarget.value, primaryCurrency, !ok);
      pushCheck({
        kind: "GW_DCF_AND_INTANGIBLE_PROOF",
        sheet: dcfTarget.ref.sheet,
        period: pd.period,
        title: `${pd.period}: DCF Valuation = PV(Cash Flows) + PV(Terminal Value)`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedDcf,
        actualValue: dcfTarget.value,
        formattedExpected: fmtExp,
        formattedActual: fmtAct,
        detail: ok
          ? `DCF ${c.ENTERPRISE_VALUE ? "Enterprise Value" : "Fair Value"} (${fmtAct}) ties exactly to PV of Cash Flows (${formatMoney(c.PV_CASH_FLOWS.value, primaryCurrency)}) + PV of Terminal Value (${formatMoney(c.PV_TERMINAL_VALUE.value, primaryCurrency)}).`
          : `DCF Valuation tie-out break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
        refs: collectRefs(c.PV_CASH_FLOWS, c.PV_TERMINAL_VALUE, dcfTarget),
      });
    }

    if (c.WACC_RATE && !pd.errorKeys.has("WACC_RATE") && (c.WACC_RATE.value <= 0 || c.WACC_RATE.value > 0.30)) {
      pushCheck({
        kind: "GW_DCF_AND_INTANGIBLE_PROOF",
        sheet: c.WACC_RATE.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Out-of-Range WACC / Discount Rate`,
        status: "FAIL",
        severity: "RED",
        expectedValue: 0.1,
        actualValue: c.WACC_RATE.value,
        formattedExpected: "0.01% – 30.00%",
        formattedActual: formatPct(c.WACC_RATE.value),
        detail: `Reporting Unit WACC / Discount Rate (${formatPct(c.WACC_RATE.value)}) is outside valid institutional DCF bounds (0%..30%).`,
        refs: collectRefs(c.WACC_RATE),
      });
    }

    if (
      c.WACC_RATE &&
      c.TERMINAL_GROWTH_RATE &&
      !hasAnyErrorKey(pd, ["WACC_RATE", "TERMINAL_GROWTH_RATE"]) &&
      c.TERMINAL_GROWTH_RATE.value >= c.WACC_RATE.value
    ) {
      pushCheck({
        kind: "GW_DCF_AND_INTANGIBLE_PROOF",
        sheet: c.TERMINAL_GROWTH_RATE.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Gordon Growth Convergence Violation (Terminal Growth >= WACC)`,
        status: "FAIL",
        severity: "RED",
        expectedValue: c.WACC_RATE.value,
        actualValue: c.TERMINAL_GROWTH_RATE.value,
        formattedExpected: `< ${formatPct(c.WACC_RATE.value)}`,
        formattedActual: formatPct(c.TERMINAL_GROWTH_RATE.value),
        detail: `Terminal Growth Rate (${formatPct(c.TERMINAL_GROWTH_RATE.value)}) must be strictly below WACC (${formatPct(c.WACC_RATE.value)}) — otherwise Gordon Growth Terminal Value diverges.`,
        refs: collectRefs(c.WACC_RATE, c.TERMINAL_GROWTH_RATE),
      });
    } else if (c.TERMINAL_GROWTH_RATE && !pd.errorKeys.has("TERMINAL_GROWTH_RATE")) {
      // RT33-18: Split > 6% vs < -5% titles & explanations cleanly!
      if (c.TERMINAL_GROWTH_RATE.value > 0.06) {
        pushCheck({
          kind: "GW_DCF_AND_INTANGIBLE_PROOF",
          sheet: c.TERMINAL_GROWTH_RATE.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Aggressive Terminal Growth Rate Assumption (>6% Long-Term GDP)`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0.03,
          actualValue: c.TERMINAL_GROWTH_RATE.value,
          formattedExpected: "-5.00% – 6.00%",
          formattedActual: formatPct(c.TERMINAL_GROWTH_RATE.value),
          detail: `Terminal Growth Rate (${formatPct(c.TERMINAL_GROWTH_RATE.value)}) exceeds standard long-term GDP/inflation ceiling (6.00%). Verify Big 4 valuation specialist support.`,
          refs: collectRefs(c.TERMINAL_GROWTH_RATE),
        });
      } else if (c.TERMINAL_GROWTH_RATE.value < -0.05) {
        pushCheck({
          kind: "GW_DCF_AND_INTANGIBLE_PROOF",
          sheet: c.TERMINAL_GROWTH_RATE.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Steep Perpetual Contraction Assumption (Terminal Growth < -5%)`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0,
          actualValue: c.TERMINAL_GROWTH_RATE.value,
          formattedExpected: "-5.00% – 6.00%",
          formattedActual: formatPct(c.TERMINAL_GROWTH_RATE.value),
          detail: `Terminal Growth Rate (${formatPct(c.TERMINAL_GROWTH_RATE.value)}) implies steep perpetual contraction below -5.00%. Verify wind-down / finite-life assumption.`,
          refs: collectRefs(c.TERMINAL_GROWTH_RATE),
        });
      }
    }

    // RT33-05 & RT33-08: Indefinite-Lived Intangibles checked on its OWN error keys + unrecorded impairment trigger!
    if (!hasAnyErrorKey(pd, ["INDEF_INTANG_CARRYING", "INDEF_INTANG_FAIR_VALUE", "INDEF_INTANG_IMPAIRMENT"])) {
      if (c.INDEF_INTANG_CARRYING && c.INDEF_INTANG_FAIR_VALUE && c.INDEF_INTANG_IMPAIRMENT) {
        const expectedImp = Math.max(0, c.INDEF_INTANG_CARRYING.value - c.INDEF_INTANG_FAIR_VALUE.value);
        const actualImp = Math.abs(c.INDEF_INTANG_IMPAIRMENT.value);
        const tol = moneyTol(Math.max(expectedImp, actualImp), [
          c.INDEF_INTANG_CARRYING,
          c.INDEF_INTANG_FAIR_VALUE,
          c.INDEF_INTANG_IMPAIRMENT,
        ]);
        const diff = actualImp - expectedImp;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedImp, actualImp, primaryCurrency, !ok);
        pushCheck({
          kind: "GW_DCF_AND_INTANGIBLE_PROOF",
          sheet: c.INDEF_INTANG_IMPAIRMENT.ref.sheet,
          period: pd.period,
          title: `${pd.period}: ASC 350-30 Indefinite-Lived Intangible Impairment Proof`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedImp,
          actualValue: actualImp,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Indefinite-Lived Intangible Impairment (${fmtAct}) equals max(0, Carrying ${formatMoney(c.INDEF_INTANG_CARRYING.value, primaryCurrency)} - Fair Value ${formatMoney(c.INDEF_INTANG_FAIR_VALUE.value, primaryCurrency)}).`
            : `Indefinite-Lived Intangible Impairment break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(c.INDEF_INTANG_CARRYING, c.INDEF_INTANG_FAIR_VALUE, c.INDEF_INTANG_IMPAIRMENT),
        });
      } else if (c.INDEF_INTANG_CARRYING && c.INDEF_INTANG_FAIR_VALUE && !c.INDEF_INTANG_IMPAIRMENT) {
        const deficit = c.INDEF_INTANG_CARRYING.value - c.INDEF_INTANG_FAIR_VALUE.value;
        const tol = moneyTol(Math.max(Math.abs(c.INDEF_INTANG_CARRYING.value), Math.abs(c.INDEF_INTANG_FAIR_VALUE.value)), [
          c.INDEF_INTANG_CARRYING,
          c.INDEF_INTANG_FAIR_VALUE,
        ]);
        if (deficit > tol) {
          pushCheck({
            kind: "GW_DCF_AND_INTANGIBLE_PROOF",
            sheet: c.INDEF_INTANG_FAIR_VALUE.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Unrecorded ASC 350-30 Indefinite-Lived Intangible Impairment`,
            status: "FAIL",
            severity: "RED",
            expectedValue: deficit,
            actualValue: 0,
            formattedExpected: formatMoney(deficit, primaryCurrency),
            formattedActual: formatMoney(0, primaryCurrency),
            detail: `Indefinite-Lived Intangible Fair Value (${formatMoney(c.INDEF_INTANG_FAIR_VALUE.value, primaryCurrency)}) is below Carrying Amount (${formatMoney(c.INDEF_INTANG_CARRYING.value, primaryCurrency)}) by ${formatMoney(deficit, primaryCurrency)}, but no impairment loss was recorded.`,
            refs: collectRefs(c.INDEF_INTANG_CARRYING, c.INDEF_INTANG_FAIR_VALUE),
          });
        }
      }
    }

    if (!pd.isCrossSectional && !isTotalCol) {
      prevNonSummaryTemporal = pd;
    }
  }

  const nonSummarySnaps = schedule.filter((s, i) => !isSummaryRollup(mergedPeriods[i]!));
  const latestSnap = nonSummarySnaps[nonSummarySnaps.length - 1] ?? schedule[schedule.length - 1];
  const latestFv = latestSnap?.recoverableAmount ?? latestSnap?.fairValue ?? latestSnap?.valueInUse ?? latestSnap?.fvlcd;
  const latestHeadroomAmount =
    latestSnap?.headroomAmount ??
    (latestFv !== undefined && latestSnap?.carryingAmount !== undefined ? latestFv - latestSnap.carryingAmount : undefined);
  const latestHeadroomPct =
    latestSnap?.headroomPct ??
    (latestHeadroomAmount !== undefined && latestSnap?.carryingAmount !== undefined && latestSnap.carryingAmount > 0
      ? latestHeadroomAmount / latestSnap.carryingAmount
      : undefined);

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: GoodwillAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency,
    overallStatus,
    metrics: {
      standardLabel: "ASC 350-20 / IAS 36",
      periodCount: schedule.length,
      latestEndGoodwill: latestSnap?.endGoodwill ?? latestSnap?.allocatedGoodwill,
      latestCarryingAmount: latestSnap?.carryingAmount,
      latestFairValue: latestFv,
      latestHeadroomAmount,
      latestHeadroomPct,
      latestImpairmentLoss: latestSnap?.impairmentLoss !== undefined ? Math.abs(latestSnap.impairmentLoss) : undefined,
      latestWaccPct: latestSnap?.waccRate,
      latestTerminalGrowthPct: latestSnap?.terminalGrowthRate,
    },
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

function escapeMd(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/([|\\`*_~<>])/g, "\\$1").trim();
}

export function buildGoodwillAuditMemoMarkdown(
  report: GoodwillAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const lines: string[] = [
    `# Crossfoot ASC 350-20 / IAS 36 Goodwill & Indefinite-Lived Intangibles Impairment Audit Memo`,
    ``,
    `- **Workbook:** \`${escapeMd(report.sourceName)}\``,
    ...(engagement?.clientName ? [`- **Client:** ${escapeMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Engagement Period:** ${escapeMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escapeMd(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escapeMd(engagement.reviewer)}`] : []),
    `- **Standard:** ${m.standardLabel} · **Currency:** ${report.currency} · **Status:** **${report.overallStatus}**`,
    `- **Summary:** ${report.passCount} Pass · ${report.warningCount} Warning · ${report.failCount} Fail (${m.periodCount} periods/units)`,
  ];
  const metricParts: string[] = [];
  if (m.latestEndGoodwill !== undefined) metricParts.push(`End Goodwill: ${formatMoney(m.latestEndGoodwill, report.currency)}`);
  if (m.latestCarryingAmount !== undefined) metricParts.push(`Carrying Amount: ${formatMoney(m.latestCarryingAmount, report.currency)}`);
  if (m.latestFairValue !== undefined) metricParts.push(`Fair Value: ${formatMoney(m.latestFairValue, report.currency)}`);
  if (m.latestHeadroomAmount !== undefined) metricParts.push(`Headroom: ${formatMoney(m.latestHeadroomAmount, report.currency)}`);
  if (m.latestHeadroomPct !== undefined) metricParts.push(`Headroom %: ${formatPct(m.latestHeadroomPct)}`);
  if (m.latestImpairmentLoss !== undefined) metricParts.push(`Impairment: ${formatMoney(m.latestImpairmentLoss, report.currency)}`);
  if (metricParts.length > 0) lines.push(`- **Latest Metrics:** ${metricParts.join(" · ")}`);

  lines.push(``, `## Verification Checks`, ``, `| ID | Period / RU | Check | Expected | Actual | Status |`, `| --- | --- | --- | --- | --- | --- |`);
  for (const c of report.checks) {
    lines.push(
      `| ${c.id} | ${escapeMd(c.period ?? "—")} | ${escapeMd(c.title)} | ${escapeMd(c.formattedExpected ?? "—")} | ${escapeMd(c.formattedActual ?? "—")} | **${c.status}** |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`);
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
  }
  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload browser/CLI engine)._`);
  return lines.join("\n");
}

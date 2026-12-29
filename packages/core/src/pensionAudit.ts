/**
 * Crossfoot v4.2.0 — Institutional ASC 715 / IAS 19 Defined Benefit Pension & OPEB Plan Audit Engine!
 *
 * Deterministic mathematical verification of Big 4 / Fortune 500 Pension & Postretirement Benefit (OPEB) disclosures:
 *  1. Projected Benefit Obligation (PBO / DBO) Rollforward Proof (ASC 715-30-50-1(a) / IAS 19.140):
 *       Beg PBO + Service Cost + Interest Cost + Plan Amendments + Actuarial Loss/(Gain)
 *       + Participant Contributions + Acq/Sett/Curtailment + FX - |Benefits Paid| === End PBO
 *     + Opening Carryforward (`Beg PBO[t] === End PBO[t-1]`) + Implied Interest Cost check (`Beg PBO × Discount Rate`)
 *  2. Fair Value of Plan Assets Rollforward Proof (ASC 715-30-50-1(b) / IAS 19.140):
 *       Beg Plan Assets + Actual Return on Plan Assets + Employer Contributions + Participant Contributions
 *       + Acq/Sett + FX - |Benefits Paid| === End Plan Assets
 *     + Opening Carryforward (`Beg Plan Assets[t] === End Plan Assets[t-1]`) + Benefits Paid consistency
 *  3. Funded Status & Funded Ratio Proof (ASC 715-20-50-1(c) / IAS 19.138):
 *       Funded Status === End Plan Assets - End PBO
 *       Funded Ratio (%) === End Plan Assets / End PBO
 *       Net Pension Liability === End PBO - End Plan Assets
 *  4. Net Periodic Benefit Cost (NPBC) Proof (ASC 715-30-35-4):
 *       NPBC === Service Cost + Interest Cost - |Expected Return on Plan Assets|
 *                + Amort of Prior Service Cost + Amort of Actuarial Loss/(Gain) + Settlement/Curtailment Loss/(Gain)
 *     + Implied Expected Return on Plan Assets check (`Beg Plan Assets × EROA Rate`)
 *  5. 10% Corridor & Actuarial Assumptions Proof (ASC 715-30-35-24):
 *       Corridor === 10% × max(Beg PBO, Beg Plan Assets)
 *       Excess Unrecognized Gain/(Loss) === max(0, |Unrecognized Actuarial Loss/(Gain)| - Corridor)
 *       Minimum Corridor Amortization === Excess / Average Remaining Service Life (ARSL)
 *       + Discount Rate, Expected Return on Plan Assets (EROA), and Compensation Growth bounds
 *  6. Workpaper Formula Error Audit (`PENSION_EVAL_ERROR`)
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

export type PensionCheckKind =
  | "PENSION_PBO_ROLLFORWARD_PROOF"
  | "PENSION_PLAN_ASSETS_ROLLFORWARD_PROOF"
  | "PENSION_FUNDED_STATUS_PROOF"
  | "PENSION_NPBC_PROOF"
  | "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF"
  | "PENSION_EVAL_ERROR";

export interface PensionCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface PensionAuditCheck {
  id: string;
  kind: PensionCheckKind;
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
  refs: PensionCellRef[];
}

export interface PensionPeriodSnapshot {
  period: string;
  periodIndex: number;
  begPbo?: number;
  serviceCost?: number;
  interestCost?: number;
  planAmendments?: number;
  actuarialLossGain?: number;
  participantContribPbo?: number;
  acqSettPbo?: number;
  fxPbo?: number;
  benefitsPaidPbo?: number;
  endPbo?: number;
  begPlanAssets?: number;
  actualReturnAssets?: number;
  employerContrib?: number;
  participantContribAssets?: number;
  acqSettAssets?: number;
  fxAssets?: number;
  benefitsPaidAssets?: number;
  endPlanAssets?: number;
  fundedStatus?: number;
  fundedRatio?: number;
  netPensionLiability?: number;
  expectedReturnAssets?: number;
  amortPriorServiceCost?: number;
  amortActuarialLoss?: number;
  settlementCurtailmentCost?: number;
  netPeriodicBenefitCost?: number;
  discountRate?: number;
  eroaRate?: number;
  compGrowthRate?: number;
  unrecognizedActuarialLoss?: number;
  corridorThreshold?: number;
  corridorExcess?: number;
  avgRemainingServiceLife?: number;
  refs: PensionCellRef[];
}

export interface PensionAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestEndPbo?: number;
  latestEndPlanAssets?: number;
  latestFundedStatus?: number;
  latestFundedRatioPct?: number;
  latestNetPeriodicBenefitCost?: number;
  latestDiscountRatePct?: number;
  latestEroaRatePct?: number;
}

export interface PensionAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: PensionAuditMetrics;
  schedule: PensionPeriodSnapshot[];
  checks: PensionAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface PensionAuditOptions {
  materiality?: number;
}

type PensionSeriesKey =
  | "BEG_PBO"
  | "SERVICE_COST"
  | "INTEREST_COST"
  | "PLAN_AMENDMENTS"
  | "ACTUARIAL_LOSS_GAIN"
  | "PARTICIPANT_CONTRIB_PBO"
  | "ACQ_SETT_PBO"
  | "FX_PBO"
  | "BENEFITS_PAID_PBO"
  | "END_PBO"
  | "BEG_PLAN_ASSETS"
  | "ACTUAL_RETURN_ASSETS"
  | "EMPLOYER_CONTRIB"
  | "PARTICIPANT_CONTRIB_ASSETS"
  | "ACQ_SETT_ASSETS"
  | "FX_ASSETS"
  | "BENEFITS_PAID_ASSETS"
  | "END_PLAN_ASSETS"
  | "FUNDED_STATUS"
  | "FUNDED_RATIO"
  | "NET_PENSION_LIABILITY"
  | "EXPECTED_RETURN_ASSETS"
  | "AMORT_PRIOR_SERVICE"
  | "AMORT_ACTUARIAL_LOSS"
  | "SETTLEMENT_CURTAILMENT_COST"
  | "NET_PERIODIC_COST"
  | "DISCOUNT_RATE"
  | "EROA_RATE"
  | "COMP_GROWTH_RATE"
  | "UNRECOGNIZED_ACTUARIAL_LOSS"
  | "CORRIDOR_THRESHOLD"
  | "CORRIDOR_EXCESS"
  | "ARSL_YEARS";

type PensionSectionHint = "PBO" | "PLAN_ASSETS" | "NPBC" | "FUNDED_STATUS" | "ASSUMPTIONS" | "DEFAULT";
type PeriodGranularity = "YEAR" | "HALF" | "QUARTER" | "MONTH" | "GENERIC";

const PCT_KEYS = new Set<PensionSeriesKey>(["FUNDED_RATIO", "DISCOUNT_RATE", "EROA_RATE", "COMP_GROWTH_RATE"]);
const UNITLESS_KEYS = new Set<PensionSeriesKey>(["ARSL_YEARS"]);

const DEDICATED_PENSION_KEYS = new Set<PensionSeriesKey>([
  "BEG_PBO",
  "END_PBO",
  "SERVICE_COST",
  "PLAN_AMENDMENTS",
  "ACTUARIAL_LOSS_GAIN",
  "BENEFITS_PAID_PBO",
  "BEG_PLAN_ASSETS",
  "END_PLAN_ASSETS",
  "ACTUAL_RETURN_ASSETS",
  "EMPLOYER_CONTRIB",
  "BENEFITS_PAID_ASSETS",
  "FUNDED_STATUS",
  "FUNDED_RATIO",
  "NET_PENSION_LIABILITY",
  "EXPECTED_RETURN_ASSETS",
  "AMORT_PRIOR_SERVICE",
  "AMORT_ACTUARIAL_LOSS",
  "SETTLEMENT_CURTAILMENT_COST",
  "NET_PERIODIC_COST",
  "EROA_RATE",
  "UNRECOGNIZED_ACTUARIAL_LOSS",
  "CORRIDOR_THRESHOLD",
  "CORRIDOR_EXCESS",
]);

interface ExtractedPensionCell {
  value: number;
  rawNumber: number;
  scale: number;
  isPercentFmt: boolean;
  isBpsLabel: boolean;
  label: string;
  ref: PensionCellRef;
  extraRefs?: PensionCellRef[];
}

const EXCEL_ERROR_RE = /^#[A-Z0-9/]+[!?]$/;

function getNumericFromCell(cell: XlsxCellModel): number | null {
  if (cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error") return null;
  if (cell.evaluatedValue !== undefined) {
    return typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue)
      ? cell.evaluatedValue
      : null;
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
  if (isBreak && a === b) {
    return [formatMoneyExact(expected, currency), formatMoneyExact(actual, currency)];
  }
  return [a, b];
}

function formatPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function detectCurrency(sheet: XlsxSheetModel): string {
  // RT32-07: Prioritize explicit header/sheet currency tags (so CA$/A$/CHF aren't drowned out by 200 generic `$` cell numFmts!)
  const headerCounts = new Map<string, number>();
  const bumpHeader = (c: string, n = 1) => headerCounts.set(c, (headerCounts.get(c) ?? 0) + n);
  const scanHeader = (s: string, w: number) => {
    if (/\bEUR\b|€/i.test(s)) bumpHeader("EUR", w);
    if (/\bGBP\b|£/i.test(s)) bumpHeader("GBP", w);
    if (/\bJPY\b|¥/i.test(s)) bumpHeader("JPY", w);
    if (/\bCHF\b/i.test(s)) bumpHeader("CHF", w);
    if (/\bCAD\b|CA\$/i.test(s)) bumpHeader("CAD", w);
    if (/\bAUD\b|A\$/i.test(s)) bumpHeader("AUD", w);
    // Avoid counting `$` inside `CA$` / `A$` as USD!
    if (/\bUSD\b|US\$|(?<![A-Za-z])\$(?!\s*(?:cad|aud))/i.test(s)) bumpHeader("USD", w);
  };
  scanHeader(sheet.name, 2);
  for (const c of sheet.cells.values()) {
    if (c.row <= 6) {
      const s = getStringFromCell(c);
      if (s) scanHeader(s, 3);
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
  const bumpFmt = (c: string) => fmtCounts.set(c, (fmtCounts.get(c) ?? 0) + 1);
  let scanned = 0;
  for (const c of sheet.cells.values()) {
    if (c.numFmt && scanned < 200) {
      scanned++;
      if (/€|\[€/.test(c.numFmt)) bumpFmt("EUR");
      else if (/£|\[£/.test(c.numFmt)) bumpFmt("GBP");
      else if (/¥|\[¥/.test(c.numFmt)) bumpFmt("JPY");
      else if (/\$/.test(c.numFmt)) bumpFmt("USD");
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
  // RT32-07: Scan top 6 rows AND sheet.name; exclude headcount/participant scales (`in thousands of participants`) and allow `($ millions)` / `(USD millions)`!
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
      .replace(/\b(?:in\s+)?(?:thousands?|millions?|billions?)\s+of\s+(?:participants?|employees?|retirees?|members?|people|shares?|units?|headcount)\b/g, "");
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

function hasStrongPensionSheetHint(sheet: XlsxSheetModel): boolean {
  const name = sheet.name.toLowerCase();
  if (/\b(pension|opeb|asc\s*715|ias\s*19|defined\s+benefit|pbo|postretirement|retiree|retirement\s+plan)\b/.test(name)) {
    return true;
  }
  for (const c of sheet.cells.values()) {
    if (c.row > 6) continue;
    const s = getStringFromCell(c).toLowerCase();
    if (
      /\b(asc\s*715|ias\s*19|defined\s+benefit|projected\s+benefit\s+obligation|pension\s+(?:plan|audit|schedule|rollforward|disclosure)|postretirement\s+benefit|opeb|net\s+periodic\s+benefit\s+cost)\b/.test(
        s,
      )
    ) {
      return true;
    }
  }
  return false;
}

function detectSectionHint(text: string): PensionSectionHint | null {
  const s = text.toLowerCase().trim();
  if (!s) return null;
  if (/\b(change\s+in\s+(?:projected\s+)?benefit\s+obligation|pbo\s+rollforward|dbo\s+rollforward|benefit\s+obligation\s+rollforward|projected\s+benefit\s+obligation)\b/.test(s)) {
    return "PBO";
  }
  if (/\b(change\s+in\s+(?:fair\s+value\s+of\s+)?plan\s+assets|plan\s+assets?\s+rollforward|fair\s+value\s+of\s+plan\s+assets)\b/.test(s)) {
    return "PLAN_ASSETS";
  }
  if (/\b(net\s+periodic\s+(?:benefit|pension)\s+cost|components?\s+of\s+net\s+periodic|pension\s+expense\s+components?)\b/.test(s)) {
    return "NPBC";
  }
  if (/\b(funded\s+status|reconciliation\s+of\s+funded\s+status|amounts?\s+recognized\s+in\s+(?:the\s+)?balance\s+sheet)\b/.test(s)) {
    return "FUNDED_STATUS";
  }
  if (/\b(actuarial\s+assumptions?|weighted[- ]average\s+assumptions?|corridor\s+amortization|key\s+assumptions?)\b/.test(s)) {
    return "ASSUMPTIONS";
  }
  return null;
}

function isTotalHeader(label: string): boolean {
  return /^(?:total|grand\s+total|cumulative|all\s+plans?|consolidated|combined)$/i.test(label.trim());
}

function isCrossSectionalHeader(label: string): boolean {
  return /\b(plan|domestic|u\.?s\.?|international|non[- ]u\.?s\.?|foreign|opeb|medical|retiree|salaried|hourly|qualified|non[- ]qualified|executive|subsidiary|segment|entity|region|country)\b/i.test(
    label.trim(),
  );
}

function parsePeriodHeader(raw: string): { period: string; granularity: PeriodGranularity } | null {
  const s = raw.trim();
  if (!s || s.length > 48) return null;
  if (/^(?:line\s*item|item|description|metric|account|component|category|notes?|ref|#|schedule|disclosure)$/i.test(s)) {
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
  const q1 = s.match(/^q([1-4])\s*(?:fy\s*)?['’]?(\d{2,4})$/i);
  if (q1) {
    const yr = q1[2]!.length === 2 ? 2000 + Number(q1[2]) : Number(q1[2]);
    return yr * 100 + Number(q1[1]) * 3;
  }
  const q2 = s.match(/^(?:fy\s*)?(\d{2,4})\s*q([1-4])$/i);
  if (q2) {
    const yr = q2[1]!.length === 2 ? 2000 + Number(q2[1]) : Number(q2[1]);
    return yr * 100 + Number(q2[2]) * 3;
  }
  const h1 = s.match(/^h([12])\s*['’]?(\d{2,4})$/i);
  if (h1) {
    const yr = h1[2]!.length === 2 ? 2000 + Number(h1[2]) : Number(h1[2]);
    return yr * 100 + Number(h1[1]) * 6;
  }
  const h2 = s.match(/^(?:fy)?(\d{2,4})\s*h([12])$/i);
  if (h2) {
    const yr = h2[1]!.length === 2 ? 2000 + Number(h2[1]) : Number(h2[1]);
    return yr * 100 + Number(h2[2]) * 6;
  }
  const ym = s.match(/^(\d{4})[-/](\d{2})$/);
  if (ym) return Number(ym[1]) * 100 + Number(ym[2]);
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mMatch = s.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*[\s-]*['’]?(\d{2,4})$/i);
  if (mMatch) {
    const yr = mMatch[2]!.length === 2 ? 2000 + Number(mMatch[2]) : Number(mMatch[2]);
    return yr * 100 + (monMap[mMatch[1]!.toLowerCase()] ?? 1);
  }
  const y = s.match(/\b(19\d{2}|20\d{2})\b/);
  if (y) return Number(y[1]) * 100;
  const fy2 = s.match(/^fy\s*(\d{2})[ae]?$/i);
  if (fy2) return (2000 + Number(fy2[1])) * 100;
  const yNum = s.match(/^(?:year|y|t)\s*(\d+)$/i);
  if (yNum) return Number(yNum[1]) * 100;
  return null;
}

function classifyPensionLabel(rawLabel: string, sectionHint: PensionSectionHint): PensionSeriesKey | null {
  const s = rawLabel
    .toLowerCase()
    .replace(/[–—−]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
  if (!s) return null;

  // Exclude unrelated financial statement lines
  if (/\b(lease|rou\s+asset|goodwill|inventory|accounts?\s+receivable|deferred\s+revenue|rpo|depreciation|ebitda|capex|headcount|share\s+price)\b/.test(s)) {
    return null;
  }

  // ── 1. Actuarial Assumptions & 10% Corridor (RT32-06 hardened regexes!) ──
  if (/\b(discount\s+rate|weighted[- ]average\s+discount\s+rate|pbo\s+discount\s+rate|dbo\s+discount\s+rate)\b/.test(s)) {
    return "DISCOUNT_RATE";
  }
  if (/\b(expected\s+(?:long[- ]term\s+)?(?:rate\s+of\s+)?return\s+on\s+plan\s+assets?|eroa(?:\s*(?:rate|%))?|expected\s+return\s+rate)\b/.test(s)) {
    // RT32-06: Match `%` without broken `\b%\b`!
    const isRate =
      /%|\b(?:rate|pct|percent|bps|assumption)\b/.test(s) ||
      sectionHint === "ASSUMPTIONS" ||
      /^eroa$/i.test(s);
    if (isRate && !/\(\s*[$€£¥]\s*\)|\b(?:amount|dollars?|credit|income)\b/.test(s)) {
      return "EROA_RATE";
    }
    return "EXPECTED_RETURN_ASSETS";
  }
  if (/\b((?:rate\s+of\s+)?compensation\s+(?:increase|growth)|salary\s+(?:increase|growth)\s+rate|wage\s+inflation)\b/.test(s)) {
    return "COMP_GROWTH_RATE";
  }
  if (/\b(10%\s*corridor|corridor\s+(?:threshold|limit|amount|10%)|pension\s+corridor)\b/.test(s)) {
    return "CORRIDOR_THRESHOLD";
  }
  // RT32-06: Match `"Unrecognized Actuarial Loss in Excess of Corridor"` BEFORE `UNRECOGNIZED_ACTUARIAL_LOSS`!
  if (/\b((?:excess|amortizable)\s+(?:unrecognized\s+)?(?:actuarial\s+)?(?:gain|loss)|corridor\s+excess|(?:in\s+)?excess\s+(?:of|over)\s+(?:the\s+)?(?:10%\s*)?corridor)\b/.test(s)) {
    return "CORRIDOR_EXCESS";
  }
  if (/\b(unrecognized\s+(?:net\s+)?actuarial\s+(?:loss|gain)|aoci\s+(?:net\s+)?actuarial\s+(?:loss|gain)|cumulative\s+unrecognized\s+(?:loss|gain))\b/.test(s)) {
    return "UNRECOGNIZED_ACTUARIAL_LOSS";
  }
  if (/\b(average\s+remaining\s+service\s+(?:life|period)|arsl|remaining\s+service\s+years?)\b/.test(s)) {
    return "ARSL_YEARS";
  }

  // ── 2. Funded Status / Funded Ratio / Net Pension Liability ──
  // RT32-06: Match `% funded` without broken `\b` before `%`!
  if (/(?:%\s*funded|\b(?:funded\s+ratio|funding\s+ratio|funded\s+status\s*%|percent\s+funded)\b)/.test(s)) {
    return "FUNDED_RATIO";
  }
  if (/\b(funded\s+status|overfunded\s*\/?\s*\(?underfunded\)?|net\s+(?:pension\s+)?asset\s*\/?\s*\(?liability\)?|plan\s+surplus\s*\/?\s*\(?deficit\)?)\b/.test(s)) {
    return "FUNDED_STATUS";
  }
  if (/\b(net\s+(?:pension|benefit|opeb)\s+liability|accrued\s+(?:pension|benefit)\s+liability|underfunded\s+(?:pension\s+)?liability)\b/.test(s)) {
    return "NET_PENSION_LIABILITY";
  }

  // ── 3. Net Periodic Benefit Cost (NPBC) lines (RT32-06: include Income / (Income) Cost / Prior Service Credit Amort!) ──
  if (
    /\b(net\s+periodic\s+(?:benefit|pension|postretirement)\s+(?:\(?(?:income|credit)\)?\s*\/?\s*)?(?:cost|expense|income|credit)|total\s+net\s+periodic|total\s+pension\s+(?:cost|expense|income|credit)|npbc|defined\s+benefit\s+(?:cost|income))\b/.test(
      s,
    )
  ) {
    return "NET_PERIODIC_COST";
  }
  if (/\b(amort(?:ization)?\s+of\s+prior\s+service\s+(?:cost|credit)|prior\s+service\s+(?:(?:cost|credit)\s+)?amort(?:ization)?)\b/.test(s)) {
    return "AMORT_PRIOR_SERVICE";
  }
  if (/\b(amort(?:ization)?\s+of\s+(?:net\s+)?(?:actuarial\s+)?(?:loss|gain)|recognized\s+(?:net\s+)?actuarial\s+(?:loss|gain)|corridor\s+amort(?:ization)?)\b/.test(s)) {
    return "AMORT_ACTUARIAL_LOSS";
  }
  if (/\b(settlement|curtailment)\b/.test(s) && /\b(cost|expense|charge|loss|gain|recognition)\b/.test(s)) {
    if (sectionHint === "PBO") return "ACQ_SETT_PBO";
    if (sectionHint === "PLAN_ASSETS") return "ACQ_SETT_ASSETS";
    return "SETTLEMENT_CURTAILMENT_COST";
  }

  // ── 4. PBO / DBO explicit lines (RT32-06: include `at January 1` / `at December 31`!) ──
  if (
    /\b(beg(?:inning)?|opening|start(?:ing)?|at\s+jan(?:uary)?\s*1)\b/.test(s) &&
    /\b(pbo|dbo|benefit\s+obligation|projected\s+benefit|pension\s+obligation)\b/.test(s)
  ) {
    return "BEG_PBO";
  }
  if (
    /\b(end(?:ing)?|closing|at\s+dec(?:ember)?\s*31)\b/.test(s) &&
    /\b(pbo|dbo|benefit\s+obligation|projected\s+benefit|pension\s+obligation)\b/.test(s)
  ) {
    return "END_PBO";
  }
  if (/\b(service\s+cost|current\s+service\s+cost)\b/.test(s) && !/\bprior\s+service\b/.test(s)) {
    return "SERVICE_COST";
  }
  if (/\b(interest\s+cost|pension\s+interest\s+cost|pbo\s+interest)\b/.test(s) && !/\bexpense\b/.test(s)) {
    return "INTEREST_COST";
  }
  if (/\b(plan\s+amendments?|prior\s+service\s+cost\s+amendment|past\s+service\s+cost)\b/.test(s) && !/\bamort/.test(s)) {
    return "PLAN_AMENDMENTS";
  }
  if (/\b(actuarial\s+(?:loss|gain)|remeasurement\s+(?:loss|gain))\b/.test(s) && !/\b(amort|unrecognized|aoci|cumulative)\b/.test(s)) {
    return "ACTUARIAL_LOSS_GAIN";
  }

  // ── 5. Fair Value of Plan Assets explicit lines (RT32-06: include `at January 1` / `at December 31`!) ──
  if (
    /\b(beg(?:inning)?|opening|start(?:ing)?|at\s+jan(?:uary)?\s*1)\b/.test(s) &&
    /\b(plan\s+assets?|fair\s+value\s+of\s+(?:plan\s+)?assets?)\b/.test(s)
  ) {
    return "BEG_PLAN_ASSETS";
  }
  if (
    /\b(end(?:ing)?|closing|at\s+dec(?:ember)?\s*31)\b/.test(s) &&
    /\b(plan\s+assets?|fair\s+value\s+of\s+(?:plan\s+)?assets?)\b/.test(s)
  ) {
    return "END_PLAN_ASSETS";
  }
  if (/\b(actual\s+return\s+on\s+plan\s+assets?|actual\s+return\s+on\s+assets?|return\s+on\s+plan\s+assets?)\b/.test(s) && !/\bexpected\b/.test(s)) {
    return "ACTUAL_RETURN_ASSETS";
  }
  if (/\b(employer\s+contributions?|company\s+contributions?|sponsor\s+contributions?|contributions?\s+by\s+employer)\b/.test(s)) {
    return "EMPLOYER_CONTRIB";
  }

  // ── 6. Shared Rollforward Items (disambiguated by explicit tag or sectionHint!) ──
  if (/\b(benefits?\s+paid|benefit\s+payments?|distributions?\s+paid)\b/.test(s)) {
    if (/\b(plan\s+assets?|from\s+plan|assets?)\b/.test(s)) return "BENEFITS_PAID_ASSETS";
    if (/\b(pbo|dbo|obligation)\b/.test(s)) return "BENEFITS_PAID_PBO";
    if (sectionHint === "PLAN_ASSETS") return "BENEFITS_PAID_ASSETS";
    if (sectionHint === "PBO") return "BENEFITS_PAID_PBO";
    return "BENEFITS_PAID_PBO";
  }
  if (/\b(participant\s+contributions?|employee\s+contributions?|plan\s+participants?)\b/.test(s)) {
    if (/\b(plan\s+assets?|assets?)\b/.test(s)) return "PARTICIPANT_CONTRIB_ASSETS";
    if (/\b(pbo|dbo|obligation)\b/.test(s)) return "PARTICIPANT_CONTRIB_PBO";
    return sectionHint === "PLAN_ASSETS" ? "PARTICIPANT_CONTRIB_ASSETS" : "PARTICIPANT_CONTRIB_PBO";
  }
  if (/\b(acquisitions?|divestitures?|settlements?|curtailments?|business\s+combinations?)\b/.test(s)) {
    if (sectionHint === "PBO") return "ACQ_SETT_PBO";
    if (sectionHint === "PLAN_ASSETS") return "ACQ_SETT_ASSETS";
    if (sectionHint === "NPBC") return "SETTLEMENT_CURTAILMENT_COST";
  }
  if (/\b(fx|foreign\s+exchange|foreign\s+currency|currency\s+translation|translation\s+adj)\b/.test(s)) {
    if (sectionHint === "PBO") return "FX_PBO";
    if (sectionHint === "PLAN_ASSETS") return "FX_ASSETS";
  }

  // ── 7. Section-scoped Beg/End shorthand (e.g. "Balance at Beginning of Year" under PBO or Plan Assets!) ──
  if (sectionHint === "PBO") {
    if (/\b(beg(?:inning)?|opening|balance\s+at\s+(?:jan|beginning|start))\b/.test(s)) return "BEG_PBO";
    if (/\b(end(?:ing)?|closing|balance\s+at\s+(?:dec|end))\b/.test(s)) return "END_PBO";
  }
  if (sectionHint === "PLAN_ASSETS") {
    if (/\b(beg(?:inning)?|opening|balance\s+at\s+(?:jan|beginning|start))\b/.test(s)) return "BEG_PLAN_ASSETS";
    if (/\b(end(?:ing)?|closing|balance\s+at\s+(?:dec|end))\b/.test(s)) return "END_PLAN_ASSETS";
  }

  // Standalone PBO / Plan Assets summary rows (e.g. under Funded Status table!)
  if (/^(?:projected\s+benefit\s+obligation|benefit\s+obligation|pbo|dbo)$/i.test(s)) return "END_PBO";
  if (/^(?:fair\s+value\s+of\s+plan\s+assets|plan\s+assets)$/i.test(s)) return "END_PLAN_ASSETS";

  return null;
}

interface ExtractedPensionPeriod {
  period: string;
  granularity: PeriodGranularity;
  isCrossSectional: boolean;
  cells: Partial<Record<PensionSeriesKey, ExtractedPensionCell>>;
  errorKeys: Set<PensionSeriesKey>;
}

interface SheetPensionExtraction {
  sheetName: string;
  currency: string;
  dollarScale: number;
  strongHint: boolean;
  evalErrors: Array<{ ref: PensionCellRef; code: string }>;
  periods: ExtractedPensionPeriod[];
  conflicts: Array<{ period: string; key: PensionSeriesKey; existing: ExtractedPensionCell; incoming: ExtractedPensionCell }>;
}

function preNormalizeRateCellValue(key: PensionSeriesKey, rawNum: number, pctFmt: boolean, bpsLbl: boolean): number {
  if (!PCT_KEYS.has(key)) return rawNum;
  if (bpsLbl) return rawNum / 10_000;
  if (pctFmt) return rawNum;
  if (key === "FUNDED_RATIO") return rawNum > 2.5 ? rawNum / 100 : rawNum;
  return rawNum > 1 && rawNum <= 100 ? rawNum / 100 : rawNum;
}

function setPensionCell(
  target: Partial<Record<PensionSeriesKey, ExtractedPensionCell>>,
  key: PensionSeriesKey,
  cell: ExtractedPensionCell,
  period: string,
  conflicts: SheetPensionExtraction["conflicts"],
): void {
  const existing = target[key];
  if (!existing) {
    target[key] = cell;
    return;
  }
  const tol = PCT_KEYS.has(key)
    ? 1e-4
    : UNITLESS_KEYS.has(key)
      ? 1e-3
      : Math.max(1e-4, Math.abs(existing.value) * 1e-4, Math.max(existing.scale, cell.scale) * 0.01);
  if (Math.abs(existing.value - cell.value) <= tol) {
    existing.extraRefs = [...(existing.extraRefs ?? []), cell.ref];
    return;
  }
  // RT32-08: When contra-negative PBO reports Service/Interest Cost negative (`-60`) and NPBC repeats positive (`+60`), accept exact sign-mirror without false conflict!
  if ((key === "SERVICE_COST" || key === "INTEREST_COST") && Math.abs(existing.value + cell.value) <= tol) {
    existing.extraRefs = [...(existing.extraRefs ?? []), cell.ref];
    return;
  }
  conflicts.push({ period, key, existing, incoming: cell });
}

function normalizePeriodRateCells(periods: ExtractedPensionPeriod[]): void {
  // RT32-03: Decouple `FUNDED_RATIO` from actuarial assumption rate keys (`DISCOUNT_RATE`, `EROA_RATE`, `COMP_GROWTH_RATE`)!
  const ACTUARIAL_RATE_KEYS: PensionSeriesKey[] = ["DISCOUNT_RATE", "EROA_RATE", "COMP_GROWTH_RATE"];
  for (const pd of periods) {
    const fr = pd.cells.FUNDED_RATIO;
    if (fr) {
      if (fr.isBpsLabel) fr.value = fr.rawNumber / 10_000;
      else if (fr.isPercentFmt) fr.value = fr.rawNumber;
      else fr.value = fr.rawNumber > 2.5 ? fr.rawNumber / 100 : fr.rawNumber;
    }

    const unformattedActuarialRates: ExtractedPensionCell[] = [];
    let anyWholePct = false;
    for (const rk of ACTUARIAL_RATE_KEYS) {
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
      unformattedActuarialRates.push(cell);
      if (cell.rawNumber > 1 && cell.rawNumber <= 100) {
        anyWholePct = true;
      }
    }
    if (anyWholePct) {
      for (const cell of unformattedActuarialRates) {
        cell.value = cell.rawNumber / 100;
      }
    }
  }
}

function extractPensionFromSheet(sheet: XlsxSheetModel): SheetPensionExtraction {
  const currency = detectCurrency(sheet);
  const dollarScale = detectDollarScale(sheet);
  const strongHint = hasStrongPensionSheetHint(sheet);
  const evalErrors: Array<{ ref: PensionCellRef; code: string }> = [];
  const horizConflicts: SheetPensionExtraction["conflicts"] = [];
  const vertConflicts: SheetPensionExtraction["conflicts"] = [];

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

  // Strategy A: Horizontal table (line items in left cols, periods across columns)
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

  const horizPeriods: ExtractedPensionPeriod[] = [];
  if (bestPeriodCols.length >= 1) {
    const firstDataCol = bestPeriodCols[0]!.col;
    const pMap = new Map<number, ExtractedPensionPeriod>();
    // RT32-05: Determine `isCrossSectional` per column! Columns with unique chronological keys like `"FY 2024 (U.S. Plan)"` vs `"FY 2025 (U.S. Plan)"` are TEMPORAL!
    const chronoKeyCounts = new Map<number, number>();
    for (const pc of bestPeriodCols) {
      if (isTotalHeader(pc.period)) continue;
      const ck = extractChronoKey(pc.period);
      if (ck !== null) chronoKeyCounts.set(ck, (chronoKeyCounts.get(ck) ?? 0) + 1);
    }
    for (const pc of bestPeriodCols) {
      const ck = extractChronoKey(pc.period);
      const isUniqueTemporal = ck !== null && (chronoKeyCounts.get(ck) ?? 0) === 1;
      const colIsCross = !isTotalHeader(pc.period) && !isUniqueTemporal && isCrossSectionalHeader(pc.period);
      const obj: ExtractedPensionPeriod = {
        period: pc.period,
        granularity: pc.granularity,
        isCrossSectional: colIsCross,
        cells: {},
        errorKeys: new Set(),
      };
      pMap.set(pc.col, obj);
      horizPeriods.push(obj);
    }

    let sectionHint: PensionSectionHint = detectSectionHint(sheet.name) ?? "DEFAULT";
    for (let r = bestPeriodRow + 1; r <= maxRow; r++) {
      const row = rowsByIdx.get(r);
      // RT32-04: Preserve `PBO` / `PLAN_ASSETS` sectionHint across blank spacer rows & unrecognized subheaders (only reset on END_PBO/END_PLAN_ASSETS or new detected section)!
      if (!row || row.length === 0) {
        if (sectionHint !== "PBO" && sectionHint !== "PLAN_ASSETS") sectionHint = "DEFAULT";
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
        if (!hasDataInPeriodCols && sectionHint !== "PBO" && sectionHint !== "PLAN_ASSETS") sectionHint = "DEFAULT";
        continue;
      }

      if (!hasDataInPeriodCols) {
        const nextHint = detectSectionHint(rawLabel);
        if (nextHint) sectionHint = nextHint;
        else if (sectionHint !== "PBO" && sectionHint !== "PLAN_ASSETS") sectionHint = "DEFAULT";
        continue;
      }

      const key = classifyPensionLabel(rawLabel, sectionHint);
      if (!key) continue;

      // Implicit section transitions so PBO & Plan Assets rollforwards work even without explicit subheader banners!
      if (key === "BEG_PBO") sectionHint = "PBO";
      else if (key === "END_PBO") sectionHint = "DEFAULT";
      else if (key === "BEG_PLAN_ASSETS") sectionHint = "PLAN_ASSETS";
      else if (key === "END_PLAN_ASSETS") sectionHint = "DEFAULT";
      else if (key === "NET_PERIODIC_COST") sectionHint = "DEFAULT";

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
        const effScale = PCT_KEYS.has(key) || UNITLESS_KEYS.has(key) ? 1 : dollarScale;
        // RT32-09: Pre-normalize rate cells before same-sheet conflict comparison (`5.00%` vs `5` -> both `0.05`!)
        const val = PCT_KEYS.has(key)
          ? preNormalizeRateCellValue(key, rawNum, pctFmt, bpsLbl)
          : UNITLESS_KEYS.has(key)
            ? rawNum
            : rawNum * effScale;
        setPensionCell(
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

  // Strategy B: Vertical table (periods down rows, pension metrics across columns)
  let bestVertRow = -1;
  let bestVertCols = new Map<number, { key: PensionSeriesKey; label: string }>();
  let vertFirstColHeader = "";
  for (let r = 1; r <= Math.min(maxRow, 12); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    const matched = new Map<number, { key: PensionSeriesKey; label: string }>();
    let firstColHdr = "";
    let vHint: PensionSectionHint = "DEFAULT";
    for (const c of row) {
      const s = getStringFromCell(c);
      if (!s) continue;
      if (c.col === 1) firstColHdr = s;
      const k = classifyPensionLabel(s, vHint);
      if (k) {
        matched.set(c.col, { key: k, label: s });
        if (k === "BEG_PBO") vHint = "PBO";
        else if (k === "END_PBO") vHint = "DEFAULT";
        else if (k === "BEG_PLAN_ASSETS") vHint = "PLAN_ASSETS";
        else if (k === "END_PLAN_ASSETS") vHint = "DEFAULT";
      }
    }
    if (matched.size >= 3 && matched.size > bestVertCols.size) {
      bestVertCols = matched;
      bestVertRow = r;
      vertFirstColHeader = firstColHdr;
    }
  }

  const vertPeriods: ExtractedPensionPeriod[] = [];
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
      const cells: Partial<Record<PensionSeriesKey, ExtractedPensionCell>> = {};
      const errorKeys = new Set<PensionSeriesKey>();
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
        const effScale = PCT_KEYS.has(meta.key) || UNITLESS_KEYS.has(meta.key) ? 1 : dollarScale;
        const val = PCT_KEYS.has(meta.key)
          ? preNormalizeRateCellValue(meta.key, rawNum, pctFmt, bpsLbl)
          : UNITLESS_KEYS.has(meta.key)
            ? rawNum
            : rawNum * effScale;
        setPensionCell(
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

  const countFilled = (ps: ExtractedPensionPeriod[]) => ps.reduce((acc, p) => acc + Object.keys(p.cells).length, 0);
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

function sheetQualifiesForPensionAudit(ex: SheetPensionExtraction): boolean {
  const presentKeys = new Set<PensionSeriesKey>();
  for (const p of ex.periods) {
    for (const k of Object.keys(p.cells) as PensionSeriesKey[]) presentKeys.add(k);
  }
  if (presentKeys.size === 0) return ex.strongHint && ex.evalErrors.length > 0;
  let dedicatedCount = 0;
  for (const k of presentKeys) {
    if (DEDICATED_PENSION_KEYS.has(k)) dedicatedCount++;
  }
  if (dedicatedCount >= 2) return true;
  if (ex.strongHint && presentKeys.size >= 2) return true;
  return false;
}

/**
 * Execute Institutional ASC 715 / IAS 19 Defined Benefit Pension & OPEB Plan Audit.
 */
export function runPensionAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: PensionAuditOptions,
): PensionAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "pension_model";
  const warnings: string[] = [];
  const checks: PensionAuditCheck[] = [];

  const pushCheck = (c: Omit<PensionAuditCheck, "id">) => {
    checks.push({ id: `PEN-${checks.length + 1}`, ...c });
  };

  const emptyReport = (status: PensionAuditReport["overallStatus"] = "INCOMPLETE"): PensionAuditReport => ({
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: "USD",
    overallStatus: status,
    metrics: { standardLabel: "ASC 715 / IAS 19", periodCount: 0 },
    schedule: [],
    checks,
    passCount: checks.filter((c) => c.status === "PASS").length,
    warningCount: checks.filter((c) => c.status === "WARNING").length,
    failCount: checks.filter((c) => c.status === "FAIL").length,
    warnings,
  });

  if (!input.xlsxModel) {
    warnings.push("Pension / OPEB ASC 715 audit requires an Excel (.xlsx/.csv) workpaper.");
    return emptyReport("INCOMPLETE");
  }

  const extractions = input.xlsxModel.sheets.map(extractPensionFromSheet);
  const qualified = extractions.filter(sheetQualifiesForPensionAudit);
  if (qualified.length === 0) return emptyReport("INCOMPLETE");

  const primaryCurrency = qualified[0]!.currency;
  const compatibleSheets: SheetPensionExtraction[] = [];
  for (const s of qualified) {
    if (s.currency !== primaryCurrency) {
      warnings.push(
        `Excluded sheet "${s.sheetName}" (${s.currency}) from cross-sheet Pension consolidation to prevent mixing currencies with primary currency ${primaryCurrency}.`,
      );
      continue;
    }
    compatibleSheets.push(s);
  }

  for (const s of compatibleSheets) {
    for (const err of s.evalErrors) {
      pushCheck({
        kind: "PENSION_EVAL_ERROR",
        sheet: s.sheetName,
        title: `Formula Error on ${s.sheetName}!${err.ref.address}`,
        status: "FAIL",
        severity: "RED",
        detail: `Excel formula error "${err.code}" detected on ASC 715 Pension/OPEB workpaper cell ${s.sheetName}!${err.ref.address}. Resolve before sign-off.`,
        refs: [err.ref],
      });
    }
  }

  const mergedPeriods: ExtractedPensionPeriod[] = [];
  const periodByKey = new Map<string, ExtractedPensionPeriod>();
  const allConflicts: SheetPensionExtraction["conflicts"] = [];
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
      for (const [k, cell] of Object.entries(p.cells) as Array<[PensionSeriesKey, ExtractedPensionCell]>) {
        setPensionCell(dest.cells, k, cell, dest.period, allConflicts);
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

  const seriesKeyToCheckKind = (key: PensionSeriesKey): PensionCheckKind => {
    if (key.includes("PBO") || key === "PLAN_AMENDMENTS" || key === "ACTUARIAL_LOSS_GAIN") return "PENSION_PBO_ROLLFORWARD_PROOF";
    if (key.includes("ASSETS") || key === "EMPLOYER_CONTRIB") return "PENSION_PLAN_ASSETS_ROLLFORWARD_PROOF";
    if (key === "FUNDED_STATUS" || key === "FUNDED_RATIO" || key === "NET_PENSION_LIABILITY") return "PENSION_FUNDED_STATUS_PROOF";
    if (key === "NET_PERIODIC_COST" || key.startsWith("AMORT_") || key === "SETTLEMENT_CURTAILMENT_COST" || key === "SERVICE_COST" || key === "INTEREST_COST") {
      return "PENSION_NPBC_PROOF";
    }
    return "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF";
  };

  for (const conf of allConflicts) {
    const fmt = (v: number) =>
      PCT_KEYS.has(conf.key) ? formatPct(v) : UNITLESS_KEYS.has(conf.key) ? `${v.toFixed(2)} yrs` : formatMoney(v, primaryCurrency);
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

  const moneyTol = (mag: number, cells: Array<ExtractedPensionCell | undefined>): number => {
    if (userMat !== undefined) return Math.max(userMat, 1e-9, Math.abs(mag) * 1e-12);
    let maxScale = 1;
    for (const c of cells) {
      if (c && c.scale > maxScale) maxScale = c.scale;
    }
    return Math.max(0.5, maxScale * 0.01, Math.abs(mag) * 1e-4);
  };

  const collectRefs = (...cells: Array<ExtractedPensionCell | undefined>): PensionCellRef[] => {
    const out: PensionCellRef[] = [];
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
  const isSummaryRollup = (p: ExtractedPensionPeriod): boolean => {
    if (isTotalHeader(p.period)) return true;
    if (hasSubAnnual && p.granularity === "YEAR") return true;
    return false;
  };
  const periodYearFraction = (g: PeriodGranularity): number =>
    g === "MONTH" ? 1 / 12 : g === "QUARTER" ? 0.25 : g === "HALF" ? 0.5 : 1;

  const hasAnyErrorKey = (pd: ExtractedPensionPeriod, keys: PensionSeriesKey[]) => keys.some((k) => pd.errorKeys.has(k));

  const schedule: PensionPeriodSnapshot[] = [];
  let prevNonSummaryTemporal: ExtractedPensionPeriod | null = null;

  for (let idx = 0; idx < mergedPeriods.length; idx++) {
    const pd = mergedPeriods[idx]!;
    const c = pd.cells;
    const isTotalCol = isSummaryRollup(pd);
    const yrFrac = periodYearFraction(pd.granularity);
    const snapRefs = collectRefs(...Object.values(c));

    schedule.push({
      period: pd.period,
      periodIndex: idx,
      begPbo: c.BEG_PBO?.value,
      serviceCost: c.SERVICE_COST?.value,
      interestCost: c.INTEREST_COST?.value,
      planAmendments: c.PLAN_AMENDMENTS?.value,
      actuarialLossGain: c.ACTUARIAL_LOSS_GAIN?.value,
      participantContribPbo: c.PARTICIPANT_CONTRIB_PBO?.value,
      acqSettPbo: c.ACQ_SETT_PBO?.value,
      fxPbo: c.FX_PBO?.value,
      benefitsPaidPbo: c.BENEFITS_PAID_PBO?.value,
      endPbo: c.END_PBO?.value,
      begPlanAssets: c.BEG_PLAN_ASSETS?.value,
      actualReturnAssets: c.ACTUAL_RETURN_ASSETS?.value,
      employerContrib: c.EMPLOYER_CONTRIB?.value,
      participantContribAssets: c.PARTICIPANT_CONTRIB_ASSETS?.value,
      acqSettAssets: c.ACQ_SETT_ASSETS?.value,
      fxAssets: c.FX_ASSETS?.value,
      benefitsPaidAssets: c.BENEFITS_PAID_ASSETS?.value,
      endPlanAssets: c.END_PLAN_ASSETS?.value,
      fundedStatus: c.FUNDED_STATUS?.value,
      fundedRatio: c.FUNDED_RATIO?.value,
      netPensionLiability: c.NET_PENSION_LIABILITY?.value,
      expectedReturnAssets: c.EXPECTED_RETURN_ASSETS?.value,
      amortPriorServiceCost: c.AMORT_PRIOR_SERVICE?.value,
      amortActuarialLoss: c.AMORT_ACTUARIAL_LOSS?.value,
      settlementCurtailmentCost: c.SETTLEMENT_CURTAILMENT_COST?.value,
      netPeriodicBenefitCost: c.NET_PERIODIC_COST?.value,
      discountRate: c.DISCOUNT_RATE?.value,
      eroaRate: c.EROA_RATE?.value,
      compGrowthRate: c.COMP_GROWTH_RATE?.value,
      unrecognizedActuarialLoss: c.UNRECOGNIZED_ACTUARIAL_LOSS?.value,
      corridorThreshold: c.CORRIDOR_THRESHOLD?.value,
      corridorExcess: c.CORRIDOR_EXCESS?.value,
      avgRemainingServiceLife: c.ARSL_YEARS?.value,
      refs: snapRefs,
    });

    // ── 1. Projected Benefit Obligation (PBO) Rollforward Proof (ASC 715-30-50-1(a)) ──
    const pboKeys: PensionSeriesKey[] = [
      "BEG_PBO",
      "SERVICE_COST",
      "INTEREST_COST",
      "PLAN_AMENDMENTS",
      "ACTUARIAL_LOSS_GAIN",
      "PARTICIPANT_CONTRIB_PBO",
      "ACQ_SETT_PBO",
      "FX_PBO",
      "BENEFITS_PAID_PBO",
      "END_PBO",
    ];
    if (!hasAnyErrorKey(pd, pboKeys)) {
      if (c.BEG_PBO && c.END_PBO) {
        const isContraNeg =
          c.BEG_PBO.value <= 0 && c.END_PBO.value <= 0 && (c.BEG_PBO.value < 0 || c.END_PBO.value < 0);
        const signFlip =
          (c.BEG_PBO.value > 0 && c.END_PBO.value < 0) || (c.BEG_PBO.value < 0 && c.END_PBO.value > 0);
        const begMag = Math.abs(c.BEG_PBO.value);
        const endMag = Math.abs(c.END_PBO.value);
        const sc = c.SERVICE_COST ? (isContraNeg ? -c.SERVICE_COST.value : c.SERVICE_COST.value) : 0;
        const ic = c.INTEREST_COST ? (isContraNeg ? -c.INTEREST_COST.value : c.INTEREST_COST.value) : 0;
        const amend = c.PLAN_AMENDMENTS ? (isContraNeg ? -c.PLAN_AMENDMENTS.value : c.PLAN_AMENDMENTS.value) : 0;
        const act = c.ACTUARIAL_LOSS_GAIN ? (isContraNeg ? -c.ACTUARIAL_LOSS_GAIN.value : c.ACTUARIAL_LOSS_GAIN.value) : 0;
        const part = c.PARTICIPANT_CONTRIB_PBO ? Math.abs(c.PARTICIPANT_CONTRIB_PBO.value) : 0;
        const acq = c.ACQ_SETT_PBO ? (isContraNeg ? -c.ACQ_SETT_PBO.value : c.ACQ_SETT_PBO.value) : 0;
        const fx = c.FX_PBO ? (isContraNeg ? -c.FX_PBO.value : c.FX_PBO.value) : 0;
        const ben = c.BENEFITS_PAID_PBO ? Math.abs(c.BENEFITS_PAID_PBO.value) : 0;
        const expectedEndMag = begMag + sc + ic + amend + act + part + acq + fx - ben;
        const expectedEndSigned = isContraNeg ? -expectedEndMag : expectedEndMag;
        const tol = moneyTol(Math.max(Math.abs(expectedEndMag), endMag), [
          c.BEG_PBO,
          c.SERVICE_COST,
          c.INTEREST_COST,
          c.PLAN_AMENDMENTS,
          c.ACTUARIAL_LOSS_GAIN,
          c.PARTICIPANT_CONTRIB_PBO,
          c.ACQ_SETT_PBO,
          c.FX_PBO,
          c.BENEFITS_PAID_PBO,
          c.END_PBO,
        ]);
        const diff = c.END_PBO.value - expectedEndSigned;
        const ok = !signFlip && Math.abs(diff) <= tol && expectedEndMag >= -tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedEndSigned, c.END_PBO.value, primaryCurrency, !ok);
        pushCheck({
          kind: "PENSION_PBO_ROLLFORWARD_PROOF",
          sheet: c.END_PBO.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Projected Benefit Obligation (PBO) Rollforward`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedEndSigned,
          actualValue: c.END_PBO.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: signFlip
            ? `PBO flipped sign mid-period (Beg ${formatMoney(c.BEG_PBO.value, primaryCurrency)} -> End ${formatMoney(c.END_PBO.value, primaryCurrency)}).`
            : ok
              ? `Ending PBO (${fmtAct}) reconciles exactly: Beg ${formatMoney(begMag, primaryCurrency)} + Service ${formatMoney(sc, primaryCurrency)} + Interest ${formatMoney(ic, primaryCurrency)}${Math.abs(act) > 0 ? ` + Actuarial ${formatMoney(act, primaryCurrency)}` : ""}${Math.abs(amend) > 0 ? ` + Amendments ${formatMoney(amend, primaryCurrency)}` : ""}${Math.abs(acq) > 0 ? ` + Acq/Sett ${formatMoney(acq, primaryCurrency)}` : ""}${Math.abs(fx) > 0 ? ` + FX ${formatMoney(fx, primaryCurrency)}` : ""} - Benefits ${formatMoney(ben, primaryCurrency)}.`
              : `PBO rollforward break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(
            c.BEG_PBO,
            c.SERVICE_COST,
            c.INTEREST_COST,
            c.PLAN_AMENDMENTS,
            c.ACTUARIAL_LOSS_GAIN,
            c.PARTICIPANT_CONTRIB_PBO,
            c.ACQ_SETT_PBO,
            c.FX_PBO,
            c.BENEFITS_PAID_PBO,
            c.END_PBO,
          ),
        });
      }

      if (!pd.isCrossSectional && !isTotalCol && prevNonSummaryTemporal?.cells.END_PBO && c.BEG_PBO) {
        const prevEnd = prevNonSummaryTemporal.cells.END_PBO;
        const tol = moneyTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_PBO.value)), [prevEnd, c.BEG_PBO]);
        const diff = c.BEG_PBO.value - prevEnd.value;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(prevEnd.value, c.BEG_PBO.value, primaryCurrency, !ok);
        pushCheck({
          kind: "PENSION_PBO_ROLLFORWARD_PROOF",
          sheet: c.BEG_PBO.ref.sheet,
          period: pd.period,
          title: `${pd.period}: PBO Opening Carryforward`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevEnd.value,
          actualValue: c.BEG_PBO.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Beginning PBO (${fmtAct}) ties to prior ${prevNonSummaryTemporal.period} Ending PBO.`
            : `PBO opening carryforward break of ${formatMoneyExact(diff, primaryCurrency)} (${pd.period} Beg ${fmtAct} != ${prevNonSummaryTemporal.period} End ${fmtExp}).`,
          refs: collectRefs(prevEnd, c.BEG_PBO),
        });
      }

      // Implied Interest Cost sanity check (`Beg PBO × Discount Rate × periodFraction`)
      if (c.BEG_PBO && c.INTEREST_COST && c.DISCOUNT_RATE && !pd.errorKeys.has("DISCOUNT_RATE")) {
        const begMag = Math.abs(c.BEG_PBO.value);
        const r = c.DISCOUNT_RATE.value;
        const isContra = c.BEG_PBO.value < 0 && (!c.END_PBO || c.END_PBO.value <= 0);
        const icMag = isContra ? -c.INTEREST_COST.value : c.INTEREST_COST.value;
        if (begMag > 0 && r > 0 && r <= 0.25) {
          const expectedIc = begMag * r * yrFrac;
          const midYrAllowance = 0.5 * (Math.abs(c.SERVICE_COST?.value ?? 0) + Math.abs(c.BENEFITS_PAID_PBO?.value ?? 0)) * r * yrFrac;
          const band = Math.max(moneyTol(expectedIc, [c.BEG_PBO, c.INTEREST_COST]), expectedIc * 0.15 + midYrAllowance);
          if (icMag < -moneyTol(expectedIc, [c.INTEREST_COST])) {
            pushCheck({
              kind: "PENSION_PBO_ROLLFORWARD_PROOF",
              sheet: c.INTEREST_COST.ref.sheet,
              period: pd.period,
              title: `${pd.period}: Negative Interest Cost on Positive PBO`,
              status: "FAIL",
              severity: "RED",
              expectedValue: expectedIc,
              actualValue: icMag,
              formattedExpected: formatMoney(expectedIc, primaryCurrency),
              formattedActual: formatMoneyExact(icMag, primaryCurrency),
              detail: `Interest Cost (${formatMoneyExact(icMag, primaryCurrency)}) is negative despite positive Beginning PBO (${formatMoney(begMag, primaryCurrency)}) and Discount Rate (${formatPct(r)}).`,
              refs: collectRefs(c.BEG_PBO, c.DISCOUNT_RATE, c.INTEREST_COST),
            });
          } else if (Math.abs(icMag - expectedIc) > band) {
            pushCheck({
              kind: "PENSION_PBO_ROLLFORWARD_PROOF",
              sheet: c.INTEREST_COST.ref.sheet,
              period: pd.period,
              title: `${pd.period}: Implied Interest Cost Divergence vs Discount Rate`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: expectedIc,
              actualValue: icMag,
              formattedExpected: formatMoney(expectedIc, primaryCurrency),
              formattedActual: formatMoney(icMag, primaryCurrency),
              detail: `Reported Interest Cost (${formatMoney(icMag, primaryCurrency)}) diverges materially from Beg PBO × Discount Rate (${formatMoney(expectedIc, primaryCurrency)} at ${formatPct(r)}). Verify spot-rate yield curve or mid-year cash flow timing.`,
              refs: collectRefs(c.BEG_PBO, c.DISCOUNT_RATE, c.INTEREST_COST),
            });
          }
        }
      }
    }

    // ── 2. Fair Value of Plan Assets Rollforward Proof (ASC 715-30-50-1(b)) ──
    const assetKeys: PensionSeriesKey[] = [
      "BEG_PLAN_ASSETS",
      "ACTUAL_RETURN_ASSETS",
      "EMPLOYER_CONTRIB",
      "PARTICIPANT_CONTRIB_ASSETS",
      "ACQ_SETT_ASSETS",
      "FX_ASSETS",
      "BENEFITS_PAID_ASSETS",
      "END_PLAN_ASSETS",
    ];
    if (!hasAnyErrorKey(pd, assetKeys)) {
      if (c.END_PLAN_ASSETS && c.END_PLAN_ASSETS.value < -moneyTol(Math.abs(c.END_PLAN_ASSETS.value), [c.END_PLAN_ASSETS])) {
        pushCheck({
          kind: "PENSION_PLAN_ASSETS_ROLLFORWARD_PROOF",
          sheet: c.END_PLAN_ASSETS.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Negative Ending Fair Value of Plan Assets`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: c.END_PLAN_ASSETS.value,
          formattedExpected: `>= ${formatMoney(0, primaryCurrency)}`,
          formattedActual: formatMoneyExact(c.END_PLAN_ASSETS.value, primaryCurrency),
          detail: `Ending Fair Value of Plan Assets (${formatMoneyExact(c.END_PLAN_ASSETS.value, primaryCurrency)}) cannot be negative.`,
          refs: collectRefs(c.END_PLAN_ASSETS),
        });
      }

      if (c.BEG_PLAN_ASSETS && c.END_PLAN_ASSETS) {
        const begA = c.BEG_PLAN_ASSETS.value;
        const ret = c.ACTUAL_RETURN_ASSETS?.value ?? 0;
        const emp = c.EMPLOYER_CONTRIB?.value ?? 0;
        const part = c.PARTICIPANT_CONTRIB_ASSETS ? Math.abs(c.PARTICIPANT_CONTRIB_ASSETS.value) : 0;
        const acq = c.ACQ_SETT_ASSETS?.value ?? 0;
        const fx = c.FX_ASSETS?.value ?? 0;
        const benCell = c.BENEFITS_PAID_ASSETS ?? (c.BENEFITS_PAID_PBO && !c.BENEFITS_PAID_ASSETS ? c.BENEFITS_PAID_PBO : undefined);
        const ben = benCell ? Math.abs(benCell.value) : 0;
        const expectedEndA = begA + ret + emp + part + acq + fx - ben;
        const tol = moneyTol(Math.max(Math.abs(expectedEndA), Math.abs(c.END_PLAN_ASSETS.value)), [
          c.BEG_PLAN_ASSETS,
          c.ACTUAL_RETURN_ASSETS,
          c.EMPLOYER_CONTRIB,
          c.PARTICIPANT_CONTRIB_ASSETS,
          c.ACQ_SETT_ASSETS,
          c.FX_ASSETS,
          benCell,
          c.END_PLAN_ASSETS,
        ]);
        const diff = c.END_PLAN_ASSETS.value - expectedEndA;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedEndA, c.END_PLAN_ASSETS.value, primaryCurrency, !ok);
        pushCheck({
          kind: "PENSION_PLAN_ASSETS_ROLLFORWARD_PROOF",
          sheet: c.END_PLAN_ASSETS.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Fair Value of Plan Assets Rollforward`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedEndA,
          actualValue: c.END_PLAN_ASSETS.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Ending Plan Assets (${fmtAct}) reconcile exactly: Beg ${formatMoney(begA, primaryCurrency)} + Actual Return ${formatMoney(ret, primaryCurrency)} + Employer Contrib ${formatMoney(emp, primaryCurrency)}${part > 0 ? ` + Participant Contrib ${formatMoney(part, primaryCurrency)}` : ""}${Math.abs(acq) > 0 ? ` + Acq/Sett ${formatMoney(acq, primaryCurrency)}` : ""}${Math.abs(fx) > 0 ? ` + FX ${formatMoney(fx, primaryCurrency)}` : ""} - Benefits ${formatMoney(ben, primaryCurrency)}.`
            : `Plan Assets rollforward break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(
            c.BEG_PLAN_ASSETS,
            c.ACTUAL_RETURN_ASSETS,
            c.EMPLOYER_CONTRIB,
            c.PARTICIPANT_CONTRIB_ASSETS,
            c.ACQ_SETT_ASSETS,
            c.FX_ASSETS,
            benCell,
            c.END_PLAN_ASSETS,
          ),
        });
      }

      if (!pd.isCrossSectional && !isTotalCol && prevNonSummaryTemporal?.cells.END_PLAN_ASSETS && c.BEG_PLAN_ASSETS) {
        const prevEnd = prevNonSummaryTemporal.cells.END_PLAN_ASSETS;
        const tol = moneyTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_PLAN_ASSETS.value)), [prevEnd, c.BEG_PLAN_ASSETS]);
        const diff = c.BEG_PLAN_ASSETS.value - prevEnd.value;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(prevEnd.value, c.BEG_PLAN_ASSETS.value, primaryCurrency, !ok);
        pushCheck({
          kind: "PENSION_PLAN_ASSETS_ROLLFORWARD_PROOF",
          sheet: c.BEG_PLAN_ASSETS.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Plan Assets Opening Carryforward`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevEnd.value,
          actualValue: c.BEG_PLAN_ASSETS.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Beginning Plan Assets (${fmtAct}) tie to prior ${prevNonSummaryTemporal.period} Ending Plan Assets.`
            : `Plan Assets opening carryforward break of ${formatMoneyExact(diff, primaryCurrency)} (${pd.period} Beg ${fmtAct} != ${prevNonSummaryTemporal.period} End ${fmtExp}).`,
          refs: collectRefs(prevEnd, c.BEG_PLAN_ASSETS),
        });
      }

      // Benefits paid from Plan Assets cannot exceed Benefits paid reducing PBO
      if (c.BENEFITS_PAID_PBO && c.BENEFITS_PAID_ASSETS) {
        const bpPbo = Math.abs(c.BENEFITS_PAID_PBO.value);
        const bpAssets = Math.abs(c.BENEFITS_PAID_ASSETS.value);
        const tol = moneyTol(Math.max(bpPbo, bpAssets), [c.BENEFITS_PAID_PBO, c.BENEFITS_PAID_ASSETS]);
        if (bpAssets > bpPbo + tol) {
          pushCheck({
            kind: "PENSION_PLAN_ASSETS_ROLLFORWARD_PROOF",
            sheet: c.BENEFITS_PAID_ASSETS.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Plan Asset Benefit Disbursements Exceed PBO Benefits Paid`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: bpPbo,
            actualValue: bpAssets,
            formattedExpected: `<= ${formatMoney(bpPbo, primaryCurrency)}`,
            formattedActual: formatMoney(bpAssets, primaryCurrency),
            detail: `Benefits paid from Plan Assets (${formatMoney(bpAssets, primaryCurrency)}) exceed Benefits Paid reducing PBO (${formatMoney(bpPbo, primaryCurrency)}). Verify direct employer benefit payments vs trust disbursements.`,
            refs: collectRefs(c.BENEFITS_PAID_PBO, c.BENEFITS_PAID_ASSETS),
          });
        }
      }
    }

    // ── 3. Funded Status, Funded Ratio & Net Pension Liability Proof (ASC 715-20-50-1(c)) ──
    if (!hasAnyErrorKey(pd, ["END_PBO", "END_PLAN_ASSETS", "FUNDED_STATUS", "FUNDED_RATIO", "NET_PENSION_LIABILITY"])) {
      if (c.END_PBO && c.END_PLAN_ASSETS) {
        const pboMag = Math.abs(c.END_PBO.value);
        const assetsVal = c.END_PLAN_ASSETS.value;
        const expectedFunded = assetsVal - pboMag;

        if (c.FUNDED_STATUS) {
          const tol = moneyTol(Math.max(Math.abs(expectedFunded), Math.abs(c.FUNDED_STATUS.value)), [
            c.END_PLAN_ASSETS,
            c.END_PBO,
            c.FUNDED_STATUS,
          ]);
          const diff = c.FUNDED_STATUS.value - expectedFunded;
          const ok = Math.abs(diff) <= tol;
          const [fmtExp, fmtAct] = formatMoneyPair(expectedFunded, c.FUNDED_STATUS.value, primaryCurrency, !ok);
          pushCheck({
            kind: "PENSION_FUNDED_STATUS_PROOF",
            sheet: c.FUNDED_STATUS.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Funded Status = Plan Assets - PBO`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedFunded,
            actualValue: c.FUNDED_STATUS.value,
            formattedExpected: fmtExp,
            formattedActual: fmtAct,
            detail: ok
              ? `Funded Status (${fmtAct}) ties exactly to Fair Value of Plan Assets (${formatMoney(assetsVal, primaryCurrency)}) minus Ending PBO (${formatMoney(pboMag, primaryCurrency)}).`
              : `Funded Status break of ${formatMoneyExact(diff, primaryCurrency)} (Plan Assets ${formatMoney(assetsVal, primaryCurrency)} - PBO ${formatMoney(pboMag, primaryCurrency)} = ${fmtExp}, reported ${fmtAct}).`,
            refs: collectRefs(c.END_PLAN_ASSETS, c.END_PBO, c.FUNDED_STATUS),
          });
        }

        if (c.NET_PENSION_LIABILITY) {
          const expectedLiab = pboMag - assetsVal;
          const tol = moneyTol(Math.max(Math.abs(expectedLiab), Math.abs(c.NET_PENSION_LIABILITY.value)), [
            c.END_PBO,
            c.END_PLAN_ASSETS,
            c.NET_PENSION_LIABILITY,
          ]);
          const diff = c.NET_PENSION_LIABILITY.value - expectedLiab;
          const ok = Math.abs(diff) <= tol;
          const [fmtExp, fmtAct] = formatMoneyPair(expectedLiab, c.NET_PENSION_LIABILITY.value, primaryCurrency, !ok);
          pushCheck({
            kind: "PENSION_FUNDED_STATUS_PROOF",
            sheet: c.NET_PENSION_LIABILITY.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Net Pension Liability = PBO - Plan Assets`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedLiab,
            actualValue: c.NET_PENSION_LIABILITY.value,
            formattedExpected: fmtExp,
            formattedActual: fmtAct,
            detail: ok
              ? `Net Pension Liability (${fmtAct}) reconciles exactly to PBO (${formatMoney(pboMag, primaryCurrency)}) minus Plan Assets (${formatMoney(assetsVal, primaryCurrency)}).`
              : `Net Pension Liability break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
            refs: collectRefs(c.END_PBO, c.END_PLAN_ASSETS, c.NET_PENSION_LIABILITY),
          });
        }

        if (c.FUNDED_RATIO && pboMag > 0) {
          const expectedRatio = assetsVal / pboMag;
          const tol = 0.0025; // 25 bps rounding tolerance on reported funded ratio %
          const diff = c.FUNDED_RATIO.value - expectedRatio;
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "PENSION_FUNDED_STATUS_PROOF",
            sheet: c.FUNDED_RATIO.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Funded Ratio = Plan Assets / PBO`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedRatio,
            actualValue: c.FUNDED_RATIO.value,
            formattedExpected: formatPct(expectedRatio),
            formattedActual: formatPct(c.FUNDED_RATIO.value),
            detail: ok
              ? `Funded Ratio (${formatPct(c.FUNDED_RATIO.value)}) ties to Plan Assets / PBO (${formatPct(expectedRatio)}).`
              : `Funded Ratio break: Plan Assets / PBO = ${formatPct(expectedRatio)}, reported ${formatPct(c.FUNDED_RATIO.value)}.`,
            refs: collectRefs(c.END_PLAN_ASSETS, c.END_PBO, c.FUNDED_RATIO),
          });
        }
      }
    }

    // ── 4. Net Periodic Benefit Cost (NPBC) Proof (ASC 715-30-35-4) ──
    const npbcKeys: PensionSeriesKey[] = [
      "SERVICE_COST",
      "INTEREST_COST",
      "EXPECTED_RETURN_ASSETS",
      "AMORT_PRIOR_SERVICE",
      "AMORT_ACTUARIAL_LOSS",
      "SETTLEMENT_CURTAILMENT_COST",
      "NET_PERIODIC_COST",
    ];
    if (!hasAnyErrorKey(pd, npbcKeys)) {
      if (c.NET_PERIODIC_COST && (c.SERVICE_COST || c.INTEREST_COST || c.EXPECTED_RETURN_ASSETS)) {
        // RT32-08: Consistent `isContraPbo` handling (including Beg PBO = 0, End PBO < 0) & negative EROA_RATE sign!
        const isContraPbo = Boolean(
          (c.BEG_PBO?.value ?? 0) <= 0 &&
            (c.END_PBO?.value ?? 0) <= 0 &&
            ((c.BEG_PBO?.value ?? 0) < 0 || (c.END_PBO?.value ?? 0) < 0),
        );
        const sc = c.SERVICE_COST ? (isContraPbo ? -c.SERVICE_COST.value : c.SERVICE_COST.value) : 0;
        const ic = c.INTEREST_COST ? (isContraPbo ? -c.INTEREST_COST.value : c.INTEREST_COST.value) : 0;
        // Expected Return on Plan Assets reduces pension expense when EROA >= 0; if EROA Rate < 0 (negative expected return), it increases NPBC!
        const eroaCredit = c.EXPECTED_RETURN_ASSETS
          ? c.EROA_RATE && c.EROA_RATE.value < 0
            ? Math.abs(c.EXPECTED_RETURN_ASSETS.value)
            : -Math.abs(c.EXPECTED_RETURN_ASSETS.value)
          : 0;
        const amortPsc = c.AMORT_PRIOR_SERVICE?.value ?? 0;
        const amortAct = c.AMORT_ACTUARIAL_LOSS?.value ?? 0;
        const sett = c.SETTLEMENT_CURTAILMENT_COST?.value ?? 0;
        const expectedNpbc = sc + ic + eroaCredit + amortPsc + amortAct + sett;
        const tol = moneyTol(Math.max(Math.abs(expectedNpbc), Math.abs(c.NET_PERIODIC_COST.value)), [
          c.SERVICE_COST,
          c.INTEREST_COST,
          c.EXPECTED_RETURN_ASSETS,
          c.AMORT_PRIOR_SERVICE,
          c.AMORT_ACTUARIAL_LOSS,
          c.SETTLEMENT_CURTAILMENT_COST,
          c.NET_PERIODIC_COST,
        ]);
        const diff = c.NET_PERIODIC_COST.value - expectedNpbc;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedNpbc, c.NET_PERIODIC_COST.value, primaryCurrency, !ok);
        pushCheck({
          kind: "PENSION_NPBC_PROOF",
          sheet: c.NET_PERIODIC_COST.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Net Periodic Benefit Cost (NPBC) Formula Proof`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedNpbc,
          actualValue: c.NET_PERIODIC_COST.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Net Periodic Benefit Cost (${fmtAct}) reconciles exactly: Service ${formatMoney(sc, primaryCurrency)} + Interest ${formatMoney(ic, primaryCurrency)} - Expected Return ${formatMoney(Math.abs(eroaCredit), primaryCurrency)}${Math.abs(amortPsc) > 0 ? ` + Prior Service Amort ${formatMoney(amortPsc, primaryCurrency)}` : ""}${Math.abs(amortAct) > 0 ? ` + Actuarial Amort ${formatMoney(amortAct, primaryCurrency)}` : ""}${Math.abs(sett) > 0 ? ` + Settlement/Curtailment ${formatMoney(sett, primaryCurrency)}` : ""}.`
            : `Net Periodic Benefit Cost break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(
            c.SERVICE_COST,
            c.INTEREST_COST,
            c.EXPECTED_RETURN_ASSETS,
            c.AMORT_PRIOR_SERVICE,
            c.AMORT_ACTUARIAL_LOSS,
            c.SETTLEMENT_CURTAILMENT_COST,
            c.NET_PERIODIC_COST,
          ),
        });
      }

      // Implied Expected Return on Plan Assets check (`Beg Plan Assets × EROA Rate`)
      if (c.BEG_PLAN_ASSETS && c.EXPECTED_RETURN_ASSETS && c.EROA_RATE && !pd.errorKeys.has("EROA_RATE")) {
        const begA = c.BEG_PLAN_ASSETS.value;
        const eroaR = c.EROA_RATE.value;
        const reportedEroa = Math.abs(c.EXPECTED_RETURN_ASSETS.value);
        if (begA > 0 && eroaR > 0 && eroaR <= 0.25) {
          const expectedEroa = begA * eroaR * yrFrac;
          const midYrAllowance =
            0.5 * (Math.abs(c.EMPLOYER_CONTRIB?.value ?? 0) + Math.abs(c.BENEFITS_PAID_ASSETS?.value ?? c.BENEFITS_PAID_PBO?.value ?? 0)) * eroaR * yrFrac;
          const band = Math.max(moneyTol(expectedEroa, [c.BEG_PLAN_ASSETS, c.EXPECTED_RETURN_ASSETS]), expectedEroa * 0.15 + midYrAllowance);
          if (Math.abs(reportedEroa - expectedEroa) > band) {
            pushCheck({
              kind: "PENSION_NPBC_PROOF",
              sheet: c.EXPECTED_RETURN_ASSETS.ref.sheet,
              period: pd.period,
              title: `${pd.period}: Expected Return on Plan Assets Divergence vs EROA Rate`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: expectedEroa,
              actualValue: reportedEroa,
              formattedExpected: formatMoney(expectedEroa, primaryCurrency),
              formattedActual: formatMoney(reportedEroa, primaryCurrency),
              detail: `Reported Expected Return on Plan Assets (${formatMoney(reportedEroa, primaryCurrency)}) diverges materially from Beg Plan Assets × EROA Rate (${formatMoney(expectedEroa, primaryCurrency)} at ${formatPct(eroaR)}). Verify Market-Related Value of Assets (MRVA) smoothing.`,
              refs: collectRefs(c.BEG_PLAN_ASSETS, c.EROA_RATE, c.EXPECTED_RETURN_ASSETS),
            });
          }
        }
      }
    }

    // ── 5. 10% Corridor & Actuarial Assumptions Proof (ASC 715-30-35-24) ──
    const corrKeys: PensionSeriesKey[] = [
      "DISCOUNT_RATE",
      "EROA_RATE",
      "COMP_GROWTH_RATE",
      "UNRECOGNIZED_ACTUARIAL_LOSS",
      "CORRIDOR_THRESHOLD",
      "CORRIDOR_EXCESS",
      "ARSL_YEARS",
    ];
    if (!hasAnyErrorKey(pd, corrKeys)) {
      if (c.DISCOUNT_RATE) {
        const dr = c.DISCOUNT_RATE.value;
        if (dr <= 0 || dr > 0.25) {
          pushCheck({
            kind: "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF",
            sheet: c.DISCOUNT_RATE.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Out-of-Range Pension Discount Rate`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0.05,
            actualValue: dr,
            formattedExpected: "0.01% – 25.00%",
            formattedActual: formatPct(dr),
            detail: `ASC 715 Discount Rate (${formatPct(dr)}) is outside valid institutional AA corporate bond bounds (0%..25%).`,
            refs: collectRefs(c.DISCOUNT_RATE),
          });
        }
      }
      if (c.EROA_RATE) {
        const er = c.EROA_RATE.value;
        if (er < -0.05 || er > 0.15) {
          pushCheck({
            kind: "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF",
            sheet: c.EROA_RATE.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Aggressive / Out-of-Range Expected Return on Plan Assets (EROA)`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.07,
            actualValue: er,
            formattedExpected: "-5.00% – 15.00%",
            formattedActual: formatPct(er),
            detail: `Expected Return on Plan Assets (${formatPct(er)}) exceeds typical SEC staff scrutiny range (-5%..15%). Verify asset allocation basis.`,
            refs: collectRefs(c.EROA_RATE),
          });
        }
      }
      if (c.COMP_GROWTH_RATE) {
        const cg = c.COMP_GROWTH_RATE.value;
        if (cg < 0 || cg > 0.20) {
          pushCheck({
            kind: "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF",
            sheet: c.COMP_GROWTH_RATE.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Out-of-Range Rate of Compensation Increase`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.03,
            actualValue: cg,
            formattedExpected: "0.00% – 20.00%",
            formattedActual: formatPct(cg),
            detail: `Compensation growth rate assumption (${formatPct(cg)}) is outside standard 0%..20% bounds.`,
            refs: collectRefs(c.COMP_GROWTH_RATE),
          });
        }
      }

      const basePbo = c.BEG_PBO ? Math.abs(c.BEG_PBO.value) : undefined;
      const baseAssets = c.BEG_PLAN_ASSETS ? Math.abs(c.BEG_PLAN_ASSETS.value) : undefined;
      const corridorBase =
        basePbo !== undefined || baseAssets !== undefined ? Math.max(basePbo ?? 0, baseAssets ?? 0) : undefined;

      if (corridorBase !== undefined) {
        const expectedCorridor = 0.1 * corridorBase;
        if (c.CORRIDOR_THRESHOLD) {
          const tol = moneyTol(Math.max(expectedCorridor, Math.abs(c.CORRIDOR_THRESHOLD.value)), [
            c.BEG_PBO,
            c.BEG_PLAN_ASSETS,
            c.CORRIDOR_THRESHOLD,
          ]);
          const diff = c.CORRIDOR_THRESHOLD.value - expectedCorridor;
          const ok = Math.abs(diff) <= tol;
          const [fmtExp, fmtAct] = formatMoneyPair(expectedCorridor, c.CORRIDOR_THRESHOLD.value, primaryCurrency, !ok);
          pushCheck({
            kind: "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF",
            sheet: c.CORRIDOR_THRESHOLD.ref.sheet,
            period: pd.period,
            title: `${pd.period}: ASC 715 10% Corridor Threshold Proof`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedCorridor,
            actualValue: c.CORRIDOR_THRESHOLD.value,
            formattedExpected: fmtExp,
            formattedActual: fmtAct,
            detail: ok
              ? `10% Corridor (${fmtAct}) equals 10% × max(Beg PBO, Beg Plan Assets) = ${fmtExp}.`
              : `10% Corridor break of ${formatMoneyExact(diff, primaryCurrency)} (expected 10% × ${formatMoney(corridorBase, primaryCurrency)} = ${fmtExp}, reported ${fmtAct}).`,
            refs: collectRefs(c.BEG_PBO, c.BEG_PLAN_ASSETS, c.CORRIDOR_THRESHOLD),
          });
        }

        if (c.UNRECOGNIZED_ACTUARIAL_LOSS) {
          const expectedExcess = Math.max(0, Math.abs(c.UNRECOGNIZED_ACTUARIAL_LOSS.value) - expectedCorridor);
          if (c.CORRIDOR_EXCESS) {
            const tol = moneyTol(Math.max(expectedExcess, Math.abs(c.CORRIDOR_EXCESS.value)), [
              c.UNRECOGNIZED_ACTUARIAL_LOSS,
              c.CORRIDOR_EXCESS,
            ]);
            const diff = Math.abs(c.CORRIDOR_EXCESS.value) - expectedExcess;
            const ok = Math.abs(diff) <= tol;
            const [fmtExp, fmtAct] = formatMoneyPair(expectedExcess, Math.abs(c.CORRIDOR_EXCESS.value), primaryCurrency, !ok);
            pushCheck({
              kind: "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF",
              sheet: c.CORRIDOR_EXCESS.ref.sheet,
              period: pd.period,
              title: `${pd.period}: Excess Unrecognized Actuarial Gain/(Loss) Over 10% Corridor`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: expectedExcess,
              actualValue: Math.abs(c.CORRIDOR_EXCESS.value),
              formattedExpected: fmtExp,
              formattedActual: fmtAct,
              detail: ok
                ? `Excess over 10% Corridor (${fmtAct}) equals max(0, |Unrecognized ${formatMoney(c.UNRECOGNIZED_ACTUARIAL_LOSS.value, primaryCurrency)}| - ${formatMoney(expectedCorridor, primaryCurrency)}).`
                : `Corridor excess break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
              refs: collectRefs(c.BEG_PBO, c.BEG_PLAN_ASSETS, c.UNRECOGNIZED_ACTUARIAL_LOSS, c.CORRIDOR_EXCESS),
            });
          }

          if (c.ARSL_YEARS && c.ARSL_YEARS.value > 0 && c.AMORT_ACTUARIAL_LOSS && expectedExcess > 0) {
            const minAmort = (expectedExcess / c.ARSL_YEARS.value) * yrFrac;
            const actualAmort = Math.abs(c.AMORT_ACTUARIAL_LOSS.value);
            const tol = moneyTol(Math.max(minAmort, actualAmort), [c.AMORT_ACTUARIAL_LOSS, c.UNRECOGNIZED_ACTUARIAL_LOSS]);
            if (actualAmort + tol < minAmort) {
              pushCheck({
                kind: "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF",
                sheet: c.AMORT_ACTUARIAL_LOSS.ref.sheet,
                period: pd.period,
                title: `${pd.period}: Actuarial Amortization Below ASC 715 Minimum Corridor Floor`,
                status: "WARNING",
                severity: "AMBER",
                expectedValue: minAmort,
                actualValue: actualAmort,
                formattedExpected: `>= ${formatMoney(minAmort, primaryCurrency)}`,
                formattedActual: formatMoney(actualAmort, primaryCurrency),
                detail: `Reported actuarial amortization (${formatMoney(actualAmort, primaryCurrency)}) is below ASC 715-30-35-24 minimum floor Excess / ARSL (${formatMoney(expectedExcess, primaryCurrency)} / ${c.ARSL_YEARS.value.toFixed(1)} yrs = ${formatMoney(minAmort, primaryCurrency)}).`,
                refs: collectRefs(c.UNRECOGNIZED_ACTUARIAL_LOSS, c.ARSL_YEARS, c.AMORT_ACTUARIAL_LOSS),
              });
            }
          }
        }
      }
    }

    if (!pd.isCrossSectional && !isTotalCol) {
      prevNonSummaryTemporal = pd;
    }
  }

  const nonSummarySnaps = schedule.filter((s, i) => !isSummaryRollup(mergedPeriods[i]!));
  const latestSnap = nonSummarySnaps[nonSummarySnaps.length - 1] ?? schedule[schedule.length - 1];
  const latestEndPbo = latestSnap?.endPbo !== undefined ? Math.abs(latestSnap.endPbo) : undefined;
  const latestEndPlanAssets = latestSnap?.endPlanAssets;
  const latestFundedStatus =
    latestSnap?.fundedStatus ??
    (latestEndPlanAssets !== undefined && latestEndPbo !== undefined ? latestEndPlanAssets - latestEndPbo : undefined);
  const latestFundedRatioPct =
    latestSnap?.fundedRatio ??
    (latestEndPlanAssets !== undefined && latestEndPbo !== undefined && latestEndPbo > 0
      ? latestEndPlanAssets / latestEndPbo
      : undefined);

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: PensionAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency,
    overallStatus,
    metrics: {
      standardLabel: "ASC 715 / IAS 19",
      periodCount: schedule.length,
      latestEndPbo,
      latestEndPlanAssets,
      latestFundedStatus,
      latestFundedRatioPct,
      latestNetPeriodicBenefitCost: latestSnap?.netPeriodicBenefitCost,
      latestDiscountRatePct: latestSnap?.discountRate,
      latestEroaRatePct: latestSnap?.eroaRate,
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
  // RT32-15: Strip CR/LF before escaping Markdown metacharacters to prevent Markdown table/line injection!
  return s.replace(/[\r\n]+/g, " ").replace(/([|\\`*_~<>])/g, "\\$1").trim();
}

export function buildPensionAuditMemoMarkdown(
  report: PensionAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const lines: string[] = [
    `# Crossfoot ASC 715 / IAS 19 Defined Benefit Pension & OPEB Audit Memo`,
    ``,
    `- **Workbook:** \`${escapeMd(report.sourceName)}\``,
    ...(engagement?.clientName ? [`- **Client:** ${escapeMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Engagement Period:** ${escapeMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escapeMd(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escapeMd(engagement.reviewer)}`] : []),
    `- **Standard:** ${m.standardLabel} · **Currency:** ${report.currency} · **Status:** **${report.overallStatus}**`,
    `- **Summary:** ${report.passCount} Pass · ${report.warningCount} Warning · ${report.failCount} Fail (${m.periodCount} periods)`,
  ];
  if (m.latestEndPbo !== undefined || m.latestEndPlanAssets !== undefined || m.latestFundedStatus !== undefined) {
    const parts: string[] = [];
    if (m.latestEndPbo !== undefined) parts.push(`End PBO: ${formatMoney(m.latestEndPbo, report.currency)}`);
    if (m.latestEndPlanAssets !== undefined) parts.push(`Plan Assets: ${formatMoney(m.latestEndPlanAssets, report.currency)}`);
    if (m.latestFundedStatus !== undefined) parts.push(`Funded Status: ${formatMoney(m.latestFundedStatus, report.currency)}`);
    if (m.latestFundedRatioPct !== undefined) parts.push(`Funded Ratio: ${formatPct(m.latestFundedRatioPct)}`);
    if (m.latestNetPeriodicBenefitCost !== undefined) parts.push(`NPBC: ${formatMoney(m.latestNetPeriodicBenefitCost, report.currency)}`);
    lines.push(`- **Latest Metrics:** ${parts.join(" · ")}`);
  }
  lines.push(``, `## Verification Checks`, ``, `| ID | Period | Check | Expected | Actual | Status |`, `| --- | --- | --- | --- | --- | --- |`);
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

/**
 * Crossfoot v7.6.0 — Commercial Engine #54:
 * Institutional Healthcare Systems, Hospitals, Managed Care & Payer Economics Audit Engine.
 *
 * Audits UnitedHealth Group/Optum, Elevance Health, CVS/Aetna, Cigna, Humana, Centene, Molina,
 * HCA Healthcare, Tenet Healthcare, Universal Health Services & Community Health Systems:
 *  1. Managed Care Medical Loss Ratio (MLR / MCR): Medical Claims & Care Costs / Premium Revenue = MLR %
 *  2. PMPM Premium Revenue Proof: Medical Members × PMPM Premium × Months = Premium Revenue
 *  3. PMPM Medical Cost Proof: Medical Members × PMPM Medical Cost × Months = Medical Claims & Care Costs
 *  4. PMPM Medical Margin Proof: PMPM Premium − PMPM Medical Cost = PMPM Medical Margin
 *  5. Operating Cost Ratio & Combined Ratio: OpEx / Total Rev = OCR %; MLR + OCR = Combined Ratio %
 *  6. Days Claims Payable (DCP / IBNR): Medical Claims Payable / (Medical Claims / Days) = DCP (days)
 *  7. Medical Member Rollforward & Contiguous Series Carryforward: Beg + Enrolled − Disenrolled = End; End[t-1] = Beg[t]
 *  8. Hospital Bed Occupancy Rate: Inpatient Patient Days / (Staffed Beds × Days) = Occupancy %
 *  9. Hospital Average Length of Stay (ALOS): Inpatient Patient Days / Admissions = ALOS (days)
 * 10. Net Patient Revenue per Adjusted Admission: Net Patient Service Revenue / Adjusted Admissions = Rev/Adj Admission
 * 11. Hospital Days in Accounts Receivable (DAR): Net Patient AR / (Net Patient Revenue / Days) = Days in AR
 * 12. Hospital Labor % of Revenue & Uncompensated Care / Bad Debt % Proofs
 * + 5 Independent AMBER Institutional Healthcare Risk Watches (ACA MLR Floor/Spike, Thin IBNR DCP,
 *   Low Hospital Bed Occupancy, Labor Cost Pressure, High Days in AR).
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type HealthcareCheckUnit = "CURRENCY" | "PERCENT" | "COUNT" | "DAYS" | "RATE_UNIT";
export type HealthcareCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface HealthcareCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface HealthcareAuditCheck {
  id: string;
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  accountKey: string;
  label: string;
  expected: number | string;
  actual: number | string;
  variance?: number;
  unit: HealthcareCheckUnit;
  status: HealthcareCheckStatus;
  detail: string;
  refs: HealthcareCellRef[];
}

export interface HealthcarePeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  daysInPeriod: number;
  // Managed Care / Payer
  begMembers?: number;
  enrolledMembers?: number;
  disenrolledMembers?: number;
  endMembers?: number;
  pmpmPremium?: number;
  pmpmMedicalCost?: number;
  pmpmMargin?: number;
  premiumRevenue?: number;
  medicalClaims?: number;
  mlrPct?: number;
  operatingCost?: number;
  operatingCostRatioPct?: number;
  combinedRatioPct?: number;
  ibnrPayable?: number;
  dcpDays?: number;
  // Hospital / Provider
  staffedBeds?: number;
  patientDays?: number;
  occupancyPct?: number;
  admissions?: number;
  alosDays?: number;
  adjAdmissions?: number;
  netPatientRev?: number;
  revPerAdjAdm?: number;
  netPatientAr?: number;
  daysInAr?: number;
  salariesBenefits?: number;
  laborPct?: number;
  uncompCare?: number;
  uncompCarePct?: number;
  totalRevenue?: number;
  moneyTol: number;
  begMembersRefAddr?: string;
  endMembersRefAddr?: string;
  premiumRevRefAddr?: string;
  medicalClaimsRefAddr?: string;
  netPatientRevRefAddr?: string;
}

export interface HealthcareAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestMlrPct?: number;
  latestDcpDays?: number;
  latestPmpmPremium?: number;
  latestPmpmCurrency?: string;
  latestEndMembers?: number;
  latestOccupancyPct?: number;
  latestAlosDays?: number;
  latestRevPerAdjAdm?: number;
  latestRevAdmCurrency?: string;
  latestDaysInAr?: number;
  latestLaborPct?: number;
}

export interface HealthcareAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: HealthcareAuditMetrics;
  schedule: HealthcarePeriodSchedule[];
  checks: HealthcareAuditCheck[];
  warnings: string[];
}

export interface HealthcareAuditOptions {
  materiality?: number;
  currency?: string;
}

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  CHF: "CHF ",
  JPY: "¥",
  KRW: "₩",
  CNY: "CN¥",
  HKD: "HK$",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  SGD: "S$",
  BRL: "R$",
  MXN: "MX$",
  INR: "₹",
  DKK: "DKK ",
  SEK: "SEK ",
  NOK: "NOK ",
};

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

export function formatHealthcareMoney(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  if (ccy === "JPY" || ccy === "KRW") return `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function formatCount(val: number): string {
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${Math.round(abs).toLocaleString("en-US")}`;
}

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out || "A";
}

function cellEffectiveValue(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.formula !== undefined && cell.evaluatedValue !== undefined) return cell.evaluatedValue;
  if (cell.cachedValue !== undefined) return cell.cachedValue;
  return cell.evaluatedValue;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  if (cell.formula !== undefined && cell.evaluatedValue !== undefined) {
    if (typeof cell.evaluatedValue === "string" && /^#[A-Z0-9_/!?]+$/.test(cell.evaluatedValue.trim())) {
      return cell.evaluatedValue.trim();
    }
    if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
    return null;
  }
  if (typeof cell.evaluatedValue === "string" && /^#[A-Z0-9_/!?]+$/.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim();
  }
  if (typeof cell.cachedValue === "string" && /^#[A-Z0-9_/!?]+$/.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function inferCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const iso = text.match(/\b(USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/i);
  if (iso) {
    const code = iso[1]!.toUpperCase();
    return code === "RMB" ? "CNY" : code;
  }
  if (/CN¥/i.test(text)) return "CNY";
  if (/(?<![A-Za-z])HK\$/i.test(text)) return "HKD";
  if (/(?<![A-Za-z])NZ\$/i.test(text)) return "NZD";
  if (/(?<![A-Za-z])MX\$/i.test(text)) return "MXN";
  if (/(?<![A-Za-z])C\$/i.test(text)) return "CAD";
  if (/(?<![A-Za-z])A\$/i.test(text)) return "AUD";
  if (/(?<![A-Za-z])R\$/i.test(text)) return "BRL";
  if (/(?<![A-Za-z])S\$/i.test(text)) return "SGD";
  if (/(?<![A-Za-z])US\$/i.test(text)) return "USD";
  if (text.includes("€")) return "EUR";
  if (text.includes("£")) return "GBP";
  if (text.includes("¥")) return "JPY";
  if (text.includes("₩")) return "KRW";
  if (text.includes("₹")) return "INR";
  if (text.includes("$")) return "USD";
  return undefined;
}

function inferCurrencyFromNumFmt(nf: string | undefined): string | undefined {
  if (!nf) return undefined;
  const m = nf.match(/\[\$([^-\]]+)/);
  if (m) return inferCurrencyFromText(m[1]!);
  if (nf.includes("€")) return "EUR";
  if (nf.includes("£")) return "GBP";
  if (nf.includes("¥")) return "JPY";
  if (nf.includes("₩")) return "KRW";
  if (nf.includes("₹")) return "INR";
  if (nf.includes("$")) return "USD";
  return undefined;
}

function parseUnitToken(u: string): number {
  const s = u.toLowerCase();
  if (s === "t" || s.startsWith("tril")) return 1e12;
  if (s === "b" || s.startsWith("bil")) return 1e9;
  if (s === "m" || s === "mm" || s.startsWith("mil")) return 1e6;
  if (s === "k" || s.startsWith("th") || s.includes("000")) return 1e3;
  return 1;
}

function inferMoneyScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const cleaned = text
    .replace(/\b(?:(?:medical\s+|plan\s+|covered\s+)?(?:members?|membership|member\s+months?)|enrollees?|lives|(?:adjusted\s+)?(?:inpatient\s+)?(?:admissions?|discharges?)|(?:adjusted\s+|inpatient\s+)?(?:patient\s+days?|days?)|bed\s+days?|beds?|visits?|encounters?|claims?\s+count)\s*\(?\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\s*\)?/gi, " ")
    .replace(/\(\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:(?:medical\s+)?(?:members?|membership|member\s+months?)|enrollees?|lives|(?:adjusted\s+)?(?:admissions?|discharges?)|(?:inpatient\s+)?patient\s+days?|inpatient\s+days?|beds?|visits?)\s*\)/gi, " ")
    .replace(/\b(?:in\s+)?(?:trillions?|billions?|millions?|thousands?)\s+(?:of\s+)?(?:(?:medical\s+)?(?:members?|membership|member\s+months?)|enrollees?|lives|(?:adjusted\s+)?(?:admissions?|discharges?)|(?:inpatient\s+)?patient\s+days?|inpatient\s+days?|beds?|visits?)\b/gi, " ");

  const ccyFirst = new RegExp(`${CCY_TOK}\\s*(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\\b`, "i").exec(cleaned);
  if (ccyFirst) return parseUnitToken(ccyFirst[1]!);

  const ccyParen = new RegExp(`\\(\\s*(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled)\\s*(?:of\\s+)?${CCY_TOK}`, "i").exec(cleaned);
  if (ccyParen) return parseUnitToken(ccyParen[1]!);

  if (/\b(?:in\s+)?trillions?\b/i.test(cleaned)) return 1e12;
  if (/\b(?:in\s+)?billions?\b|(?:[$€£¥₹₩]|\b(?:usd|eur|gbp|chf|cad|aud|sek|nok|dkk|hkd|sgd|nzd|brl|mxn|inr|cny|rmb|krw|jpy))\s*b\b/i.test(cleaned)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|(?:[$€£¥₹₩]|\b(?:usd|eur|gbp|chf|cad|aud|sek|nok|dkk|hkd|sgd|nzd|brl|mxn|inr|cny|rmb|krw|jpy))\s*mm?\b/i.test(cleaned)) return 1e6;
  if (/\b(?:in\s+)?(?:thousands?|'?000s?)\b/i.test(cleaned)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actual|exact|ones|unscaled)\s*\)/i.test(cleaned)) return 1;
  return undefined;
}

function inferMemberScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:(?:medical\s+|plan\s+|covered\s+)?(?:members?|membership)|enrollees?|lives)\s*\(?\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[bmk])\b/i) ??
    text.match(/\(\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:(?:medical\s+)?(?:members?|membership)|enrollees?|lives)\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferAdmissionScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:(?:adjusted\s+)?(?:inpatient\s+)?admissions?|(?:adjusted\s+)?discharges?)\s*\(?\s*(?:in\s+)?(millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[mk])\b/i) ??
    text.match(/\(\s*(?:in\s+)?(millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:(?:adjusted\s+)?admissions?|discharges?)\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferPatientDayScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:(?:inpatient\s+)?patient\s+days?|inpatient\s+days?|bed\s+days?)\s*\(?\s*(?:in\s+)?(millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[mk])\b/i) ??
    text.match(/\(\s*(?:in\s+)?(millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:patient\s+days?|inpatient\s+days?|bed\s+days?)\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferBedScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:(?:staffed|licensed|operating|available|hospital)\s+)?beds?\s*\(?\s*(?:in\s+)?(millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[mk])\b/i) ??
    text.match(/\(\s*(?:in\s+)?(millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:(?:staffed|licensed|hospital)\s+)?beds?\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferRowCountScale(label: string): number | undefined {
  if (!label) return undefined;
  const m = label.match(/\(\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[bmk])\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferRowMoneyScale(label: string): number | undefined {
  if (!label) return undefined;
  const m = new RegExp(`\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[TBMK])\\s*\\)`, "i").exec(label);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function stripNumFmtLiterals(nf: string): string {
  return nf.replace(/"[^"]*"/g, "").replace(/\\./g, "");
}

function cellHasRealPercentFmt(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.numFmt) return stripNumFmtLiterals(cell.numFmt).includes("%");
  return Boolean(cell.isPercentFmt);
}

function parseNumericWithCurrency(
  cell: XlsxCellModel | undefined,
): {
  value: number | undefined;
  explicitCcy?: string;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  hasInlineSuffix?: boolean;
} {
  if (!cell) return { value: undefined };
  if (cell.isZeroDash) return { value: undefined };
  if (cellErrorCode(cell) !== null) return { value: undefined };
  const eff = cellEffectiveValue(cell);
  const nfBps = Boolean(cell.isBpsFmt) || (typeof cell.numFmt === "string" && /\bbps\b/i.test(cell.numFmt));
  if (typeof eff === "number" && Number.isFinite(eff)) {
    return { value: eff, hadBps: nfBps || undefined, hasInlineSuffix: cell.inlineSuffixScaled || undefined };
  }
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^[-–—\u2212]+$/.test(s) || /^(?:n\/?a|nm|n\/?m|nil|none)$/i.test(s)) return { value: undefined };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    const hadBps = nfBps || /\bbps\b/i.test(s);
    s = s
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/CN(?=¥)/gi, "")
      .replace(/(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%]/g, "")
      .replace(/\bbps\b/gi, "")
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\/\s*(?:pmpm|member|mo|month|adm|admission|discharge|day|bed)\b/gi, "")
      .replace(/\s+\b(?:pmpm|days?|beds?|x)\b/gi, "")
      .replace(/(?<=\d)(?:d|days?)\b/gi, "")
      .trim();

    let neg = false;
    if (/^\(.*\)$/.test(s)) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    s = s.replace(/^[\u2212\u2013]/, "-").replace(/,/g, "").trim();
    let mult = 1;
    let hasInlineSuffix = false;
    const sufM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(MM|[TBMK])$/i);
    if (sufM) {
      s = sufM[1]!;
      const u = sufM[2]!.toUpperCase();
      mult = u === "T" ? 1e12 : u === "B" ? 1e9 : u === "M" || u === "MM" ? 1e6 : 1e3;
      hasInlineSuffix = true;
    }
    if (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return { value: undefined };
    let v = Number(s) * mult;
    if (neg) v = -Math.abs(v);
    if (!Number.isFinite(v)) return { value: undefined };
    return { value: v, explicitCcy, hadPercentSign, hadBps: hadBps || undefined, hasInlineSuffix };
  }
  return { value: undefined };
}

function isLeapYear(y: number): boolean {
  return y > 0 && ((y % 4 === 0 && y % 100 !== 0) || y % 400 === 0);
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 42) return false;
  if (/^(?:fy\s*)?(?:19|20)\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)'?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:q[1-4]|[1-4]q)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?'?(?:19|20)?\d{2}\s*(?:q[1-4]|[1-4]q)(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?(?:19|20)?\d{2}\s*(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:ltm|ttm)$/i.test(t)) return true;
  if (/^(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2}|\d{4}-\d{2}-\d{2})$/i.test(t)) {
    return true;
  }
  return false;
}

function parseDateMonthDay(period: string): { year: number; month: number; day: number } | null {
  const iso = period.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) return { year: Number(iso[1]), month: Number(iso[2]), day: Number(iso[3]) };
  const mMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mon = period.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const mm = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (mm > 0) return { year: Number(mon[3]), month: mm, day: Number(mon[2]) };
  }
  return null;
}

interface PeriodKindInfo {
  kind: "FY" | "Q" | "H" | "M3" | "M6" | "M9" | "YTD" | "LTM" | "OTHER";
  year: number;
  sub: number;
  months: number;
  days: number;
}

function parsePeriodInfo(period: string): PeriodKindInfo {
  const p = period.trim();
  const dt = parseDateMonthDay(p);
  if (dt) {
    const leap = isLeapYear(dt.year);
    return { kind: "OTHER", year: dt.year, sub: dt.month * 100 + dt.day, months: 12, days: leap ? 366 : 365 };
  }
  const yrM =
    p.match(/(?:19|20)\d{2}/) ??
    p.match(/(?:fy|q[1-4]|[1-4]q|h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*'?(\d{2})(?=\b|[eapf]\b|\s*\([eapf]\))/i);
  let year = 0;
  if (yrM) {
    const raw = yrM[1] ?? yrM[0];
    const n = Number(raw);
    year = n < 100 ? 2000 + n : n;
  }
  const leap = isLeapYear(year);
  if (/\b9m\b/i.test(p)) return { kind: "M9", year, sub: 3, months: 9, days: leap ? 274 : 273 };
  if (/\b6m\b/i.test(p)) return { kind: "M6", year, sub: 2, months: 6, days: leap ? 182 : 181 };
  if (/\b3m\b/i.test(p)) return { kind: "M3", year, sub: 1, months: 3, days: leap ? 91 : 90 };
  if (/\bytd\b/i.test(p)) {
    const qYtd = p.match(/(?:^|\b)(?:q([1-4])|([1-4])q)(?:\b|(?=\d))/i);
    if (qYtd) {
      const qn = Number(qYtd[1] ?? qYtd[2]);
      const ytdDays = qn === 1 ? (leap ? 91 : 90) : qn === 2 ? (leap ? 182 : 181) : qn === 3 ? (leap ? 274 : 273) : leap ? 366 : 365;
      return { kind: "YTD", year, sub: qn, months: qn * 3, days: ytdDays };
    }
    return { kind: "YTD", year, sub: 0, months: 12, days: leap ? 366 : 365 };
  }
  if (/\b(?:ltm|ttm)\b/i.test(p)) return { kind: "LTM", year, sub: 0, months: 12, days: leap ? 366 : 365 };
  const qM = p.match(/(?:^|\b)(?:q([1-4])|([1-4])q)(?:\b|(?=\d))/i);
  if (qM) {
    const qn = Number(qM[1] ?? qM[2]);
    const qDays = qn === 1 ? (leap ? 91 : 90) : qn === 2 ? 91 : 92;
    return { kind: "Q", year, sub: qn, months: 3, days: qDays };
  }
  const hM = p.match(/(?:^|\b)(?:h([12])|([12])h)(?:\b|(?=\d))/i);
  if (hM) {
    const hn = Number(hM[1] ?? hM[2]);
    const hDays = hn === 1 ? (leap ? 182 : 181) : 184;
    return { kind: "H", year, sub: hn, months: 6, days: hDays };
  }
  if (year > 0) return { kind: "FY", year, sub: 0, months: 12, days: leap ? 366 : 365 };
  return { kind: "OTHER", year: 0, sub: 0, months: 12, days: 365 };
}

function periodChronoKey(period: string, idx: number): number {
  const dt = parseDateMonthDay(period.trim());
  if (dt) return dt.year * 10000 + dt.month * 100 + dt.day + idx * 0.0001;
  const info = parsePeriodInfo(period);
  if (info.year === 0) return 99990000 + idx;
  let sub = 1200;
  if (info.kind === "Q") sub = info.sub * 300;
  else if (info.kind === "H") sub = info.sub === 1 ? 600 : 1200;
  else if (info.kind === "M3") sub = 301;
  else if (info.kind === "M6") sub = 601;
  else if (info.kind === "M9") sub = 901;
  else if (info.kind === "YTD") sub = info.sub > 0 ? info.sub * 300 + 2 : 1202;
  else if (info.kind === "LTM") sub = 1250;
  return info.year * 10000 + sub + idx * 0.0001;
}

function areContiguousPeriods(prevPeriod: string, nextPeriod: string, dateCadenceMonths?: number): boolean {
  const dA = parseDateMonthDay(prevPeriod.trim());
  const dB = parseDateMonthDay(nextPeriod.trim());
  if (dA && dB) {
    const monthsDiff = (dB.year - dA.year) * 12 + (dB.month - dA.month);
    if (dateCadenceMonths !== undefined) return monthsDiff === dateCadenceMonths;
    return monthsDiff === 3 || monthsDiff === 6 || monthsDiff === 12;
  }
  const a = parsePeriodInfo(prevPeriod);
  const b = parsePeriodInfo(nextPeriod);
  if (a.year === 0 || b.year === 0) return false;
  if (a.kind === "FY" && b.kind === "FY") return b.year === a.year + 1;
  if (a.kind === "Q" && b.kind === "Q") {
    return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 4 && b.sub === 1);
  }
  if (a.kind === "H" && b.kind === "H") {
    return (b.year === a.year && b.sub === 2 && a.sub === 1) || (b.year === a.year + 1 && a.sub === 2 && b.sub === 1);
  }
  return false;
}

type HcKey =
  | "BEG_MEMBERS"
  | "ENROLLED_MEMBERS"
  | "DISENROLLED_MEMBERS"
  | "END_MEMBERS"
  | "PMPM_PREMIUM"
  | "PMPM_MEDICAL_COST"
  | "PMPM_MARGIN"
  | "PREMIUM_REV"
  | "MEDICAL_CLAIMS"
  | "MLR"
  | "OPERATING_COST"
  | "OPERATING_COST_RATIO"
  | "COMBINED_RATIO"
  | "IBNR_PAYABLE"
  | "DCP_DAYS"
  | "STAFFED_BEDS"
  | "PATIENT_DAYS"
  | "OCCUPANCY"
  | "ADMISSIONS"
  | "ALOS"
  | "ADJ_ADMISSIONS"
  | "NET_PATIENT_REV"
  | "REV_PER_ADJ_ADM"
  | "NET_PATIENT_AR"
  | "DAYS_IN_AR"
  | "SALARIES_BENEFITS"
  | "LABOR_PCT"
  | "UNCOMP_CARE"
  | "UNCOMP_CARE_PCT"
  | "TOTAL_REV";

interface ClassifiedHcRow {
  key: HcKey;
  priority: number;
  isGeneric?: boolean;
}

function classifyHealthcareRow(labelRaw: string): ClassifiedHcRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;

  if (
    /\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy|qoq|mom|variance|delta\s+vs|bps\s+change|change\s+in|prior\s+period\s+.*development|reserve\s+development|reserve\s+release|rebate\s+liability|minimum\s+mlr|mlr\s+(?:threshold|floor|rebate|trend)|cost\s+trend)\b/i.test(
      l,
    )
  ) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated|combined)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|normalized|pro[- ]forma)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasMoneyMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  // RT66-07: Classify explicit per-unit (PMPM & $/AdjAdm) forms BEFORE stripping parenthesized suffixes!
  if (/\bpmpm\b|per\s+member\s+per\s+month/i.test(l) && !hasPctMarker) {
    if (/\b(?:margin|spread)\b/i.test(l)) return { key: "PMPM_MARGIN", priority: prio };
    if (/\b(?:cost|claims?|expense|medical\s+care|benefit)\b/i.test(l) || /^medical\s+pmpm\b/i.test(l)) {
      return { key: "PMPM_MEDICAL_COST", priority: prio };
    }
    if (/\b(?:premium|revenue|rev)\b/i.test(l)) return { key: "PMPM_PREMIUM", priority: prio };
  }
  if (
    (/\b(?:(?:net\s+patient\s+)?(?:service\s+)?revenue\s+per\s+adjusted\s+(?:admission|discharge)|rev\s*\/\s*adj\.?\s*(?:adm|disch))\b/i.test(l) ||
      (/\b(?:net\s+patient(?:\s+service)?\s+revenue)\b/i.test(l) && /\/\s*adj\.?\s*(?:adm|admission|disch|discharge)/i.test(l))) &&
    !hasPctMarker
  ) {
    return { key: "REV_PER_ADJ_ADM", priority: prio };
  }

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actual)|mm|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actual)|'?000s?|actual|exact|unscaled|%|bps|days?|beds?|members?|admissions?|discharges?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  const hasPerSlash = /\bper\s+|\/(?!r\b)/i.test(l);

  // 1. Managed Care / Health Payer (UNH / Elevance / Humana / Centene / Molina / CVS Aetna)
  if (/\b(?:medical\s+(?:loss|care|cost|benefit)\s+ratio|health\s+benefits?\s+ratio|\bmlr\b|\bmcr\b|\bmbr\b|\bhbr\b|benefit\s+expense\s+ratio)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "MLR", priority: prio };
  }
  if (/\b(?:operating\s+cost\s+ratio|administrative\s+(?:cost|expense)\s+ratio|\bocr\b|sg&a\s+ratio)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "OPERATING_COST_RATIO", priority: prio };
  }
  if (/\b(?:(?:managed\s+care\s+|healthcare\s+)?combined\s+(?:operating\s+)?ratio)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "COMBINED_RATIO", priority: prio, isGeneric: !/\b(?:managed\s+care|healthcare|medical)\b/i.test(l) };
  }
  if (/\b(?:days?\s+(?:in\s+)?claims?\s+payable|\bdcp\b|ibnr\s+days)\b/i.test(lClean) && !hasMoneyMarker && !hasPctMarker) {
    return { key: "DCP_DAYS", priority: prio };
  }
  if (/\b(?:medical\s+(?:claims?|costs?)\s+payable|benefit\s+claims?\s+payable|ibnr\s+(?:reserve|claims?\s+payable|liability)|unpaid\s+medical\s+claims?)\b/i.test(lClean) && !hasPctMarker && !/\bdays?\b/i.test(l) && !hasPerSlash) {
    const isMedicalSpecific = /\b(?:medical|health\s+care|healthcare)\b/i.test(l);
    return { key: "IBNR_PAYABLE", priority: prio, isGeneric: !isMedicalSpecific };
  }
  if (/\b(?:medical\s+(?:claims?|care\s+costs?|costs?|benefits?\s+expense)|health\s+care\s+costs?|benefit\s+expenses?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:ratio|payable|pmpm|days?|ibnr|margin)\b/i.test(l) && !hasPerSlash) {
    const isGenericBenefit = !/\b(?:medical|health\s*care)\b/i.test(l);
    return { key: "MEDICAL_CLAIMS", priority: prio, isGeneric: isGenericBenefit };
  }
  if (
    (/\b(?:(?:health\s+plan\s+|managed\s+care\s+|medical\s+)?premium\s+revenues?|net\s+premiums?\s+earned|health\s+plan\s+premiums?)\b/i.test(lClean) || /^premiums?$/i.test(lClean)) &&
    !hasPctMarker &&
    !/\b(?:pmpm|ratio|cost(?:\s+of)?)\b/i.test(l) &&
    !hasPerSlash
  ) {
    return { key: "PREMIUM_REV", priority: /^premiums?$/i.test(lClean) ? 1 : prio };
  }
  if (/\b(?:beginning\s+(?:medical\s+|plan\s+|covered\s+)?(?:members?|enrollees?|lives)|medical\s+members?,?\s+beginning)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "BEG_MEMBERS", priority: prio };
  }
  if (/\b(?:(?:gross\s+|new\s+)?(?:member\s+|plan\s+)?enrollments?|(?:new\s+)?(?:medical\s+|plan\s+)?members?\s+(?:added|enrolled))\b/i.test(lClean) && !hasPctMarker && !/\bdisenroll/i.test(l)) {
    return { key: "ENROLLED_MEMBERS", priority: prio };
  }
  if (/\b(?:(?:member\s+)?disenrollments?|disenrolled\s+(?:medical\s+|plan\s+)?(?:members?|enrollees?|lives)|churned\s+(?:medical\s+)?members?|terminated\s+members?)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "DISENROLLED_MEMBERS", priority: prio };
  }
  if (/\b(?:ending\s+(?:medical\s+|plan\s+|covered\s+)?(?:members?|enrollees?|lives)|total\s+(?:medical\s+|plan\s+|covered\s+)?(?:members?|enrollees?|lives)|medical\s+members?(?:,?\s+ending)?|covered\s+lives)\b/i.test(lClean) && !hasPctMarker && !/\b(?:beginning|opening|average|avg|pmpm|enroll|disenroll|added)\b/i.test(l)) {
    return { key: "END_MEMBERS", priority: /\b(?:ending|closing)\b/i.test(l) ? prio + 1 : prio };
  }
  if (/\b(?:operating\s+(?:costs?|expenses?)|sg&a\s+expenses?|administrative\s+expenses?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:ratio|margin|medical|claims?)\b/i.test(l) && !hasPerSlash) {
    return { key: "OPERATING_COST", priority: prio, isGeneric: true };
  }

  // 2. Hospital & Health System Provider (HCA / Tenet / UHS / CHS)
  if (/\b(?:(?:hospital\s+|inpatient\s+|bed\s+)?occupancy(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyMarker && !/\b(?:cost|expense|rent|lease)\b/i.test(l)) {
    return { key: "OCCUPANCY", priority: prio, isGeneric: !/\b(?:hospital|inpatient|bed)\b/i.test(l) };
  }
  if (/\b(?:average\s+length\s+of\s+stay|\balos\b|length\s+of\s+stay)\b/i.test(lClean) && !hasMoneyMarker && !hasPctMarker) {
    return { key: "ALOS", priority: prio };
  }
  if (/\b(?:adjusted\s+(?:inpatient\s+|equivalent\s+)?(?:admissions?|discharges?))\b/i.test(lClean) && !hasPctMarker && !/\b(?:revenue\s+per|per\s+adjusted)\b/i.test(l) && !hasPerSlash) {
    return { key: "ADJ_ADMISSIONS", priority: prio };
  }
  if (/\b(?:(?:inpatient\s+|total\s+)?admissions?|(?:inpatient\s+|total\s+)?discharges?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:adjusted|revenue\s+per|per\s+)\b/i.test(l) && !hasPerSlash) {
    const isHospSpecific = /\b(?:inpatient|hospital|acute|discharges?)\b/i.test(l);
    return { key: "ADMISSIONS", priority: prio, isGeneric: !isHospSpecific };
  }
  if (/\b(?:(?:inpatient\s+)?patient\s+days?|inpatient\s+days?|occupied\s+bed\s+days?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:per\s+|revenue|cost)\b/i.test(l) && !hasPerSlash) {
    return { key: "PATIENT_DAYS", priority: prio };
  }
  if (/\b(?:(?:licensed|staffed|available|operating)\s+(?:hospital\s+)?beds?|total\s+beds?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:days?|occupancy|utilization)\b/i.test(l) && !hasPerSlash) {
    const isStaffed = /\b(?:staffed|operating)\b/i.test(l);
    const isHospBed = /\b(?:staffed|licensed|hospital)\b/i.test(l);
    return { key: "STAFFED_BEDS", priority: isStaffed ? prio + 1 : prio, isGeneric: !isHospBed };
  }
  if (/\b(?:days?\s+in\s+(?:patient\s+)?(?:accounts?\s+receivable|ar|a\/r)|patient\s+ar\s+days?|\bdar\b)\b/i.test(lClean) && !hasMoneyMarker && !hasPctMarker) {
    const isBareDar = /^\bdar\b$/i.test(lClean);
    return { key: "DAYS_IN_AR", priority: prio, isGeneric: isBareDar };
  }
  if (/\b(?:net\s+patient\s+(?:accounts?\s+receivables?|ar|a\/r)|patient\s+(?:accounts?\s+receivables?|ar|a\/r))\b/i.test(lClean) && !hasPctMarker && !/\bdays?\b/i.test(l) && !hasPerSlash) {
    return { key: "NET_PATIENT_AR", priority: prio };
  }
  if (/\b(?:net\s+patient\s+(?:service\s+)?revenues?|patient\s+service\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:gross\s+patient|per\s+|cost(?:\s+of)?|receivable)\b/i.test(l) && !hasPerSlash) {
    return { key: "NET_PATIENT_REV", priority: /\bnet\s+patient\b/i.test(l) ? prio + 1 : prio };
  }
  if (
    (/\b(?:salaries?\s+(?:and|&)\s+benefits?|hospital\s+labor|clinical\s+labor|staffing\s+costs?|labor\s+costs?)\b/i.test(lClean) && (hasPctMarker || /\b(?:pct|ratio|as\s+%|share|%\s+of)\b/i.test(lClean))) ||
    /\blabor\s+(?:cost\s+)?%\s+of\s+(?:net\s+)?(?:patient\s+)?revenue\b/i.test(lClean)
  ) {
    if (!hasMoneyMarker) return { key: "LABOR_PCT", priority: prio };
  }
  if (/\b(?:salaries?\s+(?:and|&)\s+benefits?|salaries?,?\s+wages?\s+(?:and|&)\s+benefits?|clinical\s+labor\s+(?:costs?|expenses?))\b/i.test(lClean) && !hasPctMarker && !/\b(?:ratio|share)\b/i.test(l) && !hasPerSlash) {
    return { key: "SALARIES_BENEFITS", priority: prio };
  }
  if (/\b(?:(?:uncompensated\s+care|charity\s+care|bad\s+debt)\s*(?:%|as\s+%\s+of|pct|ratio))\b/i.test(lClean) || (/\b(?:uncompensated\s+care|charity\s+care|bad\s+debt)\b/i.test(lClean) && hasPctMarker)) {
    if (!hasMoneyMarker) return { key: "UNCOMP_CARE_PCT", priority: prio };
  }
  if (/\b(?:uncompensated\s+care|charity\s+care(?:\s+and\s+uninsured\s+discounts?)?|provision\s+for\s+doubtful\s+(?:patient\s+)?accounts?|bad\s+debt(?:\s+expense)?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:ratio|pct)\b/i.test(l) && !hasPerSlash) {
    return { key: "UNCOMP_CARE", priority: prio, isGeneric: !/\b(?:uncompensated|charity|patient)\b/i.test(l) };
  }

  // 3. Total Revenue fallback
  if (
    (/\b(?:(?:total|consolidated|healthcare|health\s+plan)\s+(?:operating\s+|net\s+)?revenues?)\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !/\b(?:cost(?:\s+of)?|premium|patient|per\s+|margin|ratio)\b/i.test(l) &&
    !hasPerSlash
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : prio, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<HcKey>([
  "MLR",
  "OPERATING_COST_RATIO",
  "COMBINED_RATIO",
  "OCCUPANCY",
  "LABOR_PCT",
  "UNCOMP_CARE_PCT",
]);

const MONEY_KEYS = new Set<HcKey>([
  "PREMIUM_REV",
  "MEDICAL_CLAIMS",
  "OPERATING_COST",
  "IBNR_PAYABLE",
  "NET_PATIENT_REV",
  "NET_PATIENT_AR",
  "SALARIES_BENEFITS",
  "UNCOMP_CARE",
  "TOTAL_REV",
]);

const MEMBER_KEYS = new Set<HcKey>(["BEG_MEMBERS", "ENROLLED_MEMBERS", "DISENROLLED_MEMBERS", "END_MEMBERS"]);
const ADMISSION_KEYS = new Set<HcKey>(["ADMISSIONS", "ADJ_ADMISSIONS"]);
const PATIENT_DAY_KEYS = new Set<HcKey>(["PATIENT_DAYS"]);
const BED_KEYS = new Set<HcKey>(["STAFFED_BEDS"]);
const RATE_KEYS = new Set<HcKey>(["PMPM_PREMIUM", "PMPM_MEDICAL_COST", "PMPM_MARGIN", "REV_PER_ADJ_ADM"]);
const DAYS_KEYS = new Set<HcKey>(["DCP_DAYS", "ALOS", "DAYS_IN_AR"]);

const CORE_HC_KEYS = new Set<HcKey>([
  "MLR",
  "PMPM_PREMIUM",
  "PMPM_MEDICAL_COST",
  "PMPM_MARGIN",
  "MEDICAL_CLAIMS",
  "IBNR_PAYABLE",
  "DCP_DAYS",
  "BEG_MEMBERS",
  "ENROLLED_MEMBERS",
  "DISENROLLED_MEMBERS",
  "END_MEMBERS",
  "STAFFED_BEDS",
  "PATIENT_DAYS",
  "ADMISSIONS",
  "ALOS",
  "ADJ_ADMISSIONS",
  "NET_PATIENT_REV",
  "REV_PER_ADJ_ADM",
  "NET_PATIENT_AR",
  "DAYS_IN_AR",
  "UNCOMP_CARE",
  "UNCOMP_CARE_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedHcRow;
  sectionMoneyScale?: number;
  sectionMemberScale?: number;
  sectionAdmScale?: number;
  sectionPatDayScale?: number;
  sectionBedScale?: number;
  sectionCcy?: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonHealthcareSheet(sheetName: string, bannerText: string, rows: ExtractedRow[]): boolean {
  const coreRows = rows.filter((r) => CORE_HC_KEYS.has(r.classified.key) && !r.classified.isGeneric);
  if (coreRows.length === 0) return true;

  const combined = `${sheetName} ${bannerText}`;
  // RT66-05: Reject P&C/Reinsurance/Life Insurance, Hotels, Theme Parks & other sectors unless a strictly non-generic healthcare anchor exists!
  const isOtherSectorBanner =
    /\b(?:p&c\s+insurance|property\s+&\s+casualty|reinsurance|life\s+insurance|hotel|hospitality|theme\s+park|amusement|usali|revpar|adr\b|streaming|netflix|telecom|wireless|bank(?:ing)?|reit|airline|pharma\s+pipeline|rnpv|semiconductor|defense|maritime|payments)\b/i.test(
      combined,
    );
  const unmistakableHcAnchor = rows.some(
    (r) =>
      !r.classified.isGeneric &&
      [
        "MLR",
        "PMPM_PREMIUM",
        "PMPM_MEDICAL_COST",
        "PMPM_MARGIN",
        "MEDICAL_CLAIMS",
        "IBNR_PAYABLE",
        "DCP_DAYS",
        "STAFFED_BEDS",
        "PATIENT_DAYS",
        "ADMISSIONS",
        "ALOS",
        "ADJ_ADMISSIONS",
        "NET_PATIENT_REV",
        "REV_PER_ADJ_ADM",
        "NET_PATIENT_AR",
        "DAYS_IN_AR",
        "UNCOMP_CARE",
      ].includes(r.classified.key),
  );
  if (isOtherSectorBanner && !unmistakableHcAnchor) return true;
  if (!unmistakableHcAnchor) return true;
  return false;
}

export function runHealthcareHospitalAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: HealthcareAuditOptions,
): HealthcareAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: HealthcareAuditCheck[] = [];
  const schedule: HealthcarePeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "ACA / CMS / ASC 954 Healthcare Systems, Hospitals & Managed Care Economics",
        periodCount: 0,
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const currencyOverride = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;
  let workbookCurrency = currencyOverride ?? "USD";
  let currencyDetected = Boolean(currencyOverride);
  const userMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;

  for (const sheet of input.xlsxModel.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    let bannerText = sheet.name;
    let sheetCcy: string | undefined = currencyOverride;
    let sheetMoneyScale: number | undefined;
    let sheetMemberScale: number | undefined;
    let sheetAdmScale: number | undefined;
    let sheetPatDayScale: number | undefined;
    let sheetBedScale: number | undefined;

    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];

    const maxScanRow = Math.min(sheet.rowCount, 18);
    const maxScanCol = Math.min(sheet.colCount, 24);

    for (let r = 1; r <= maxScanRow; r++) {
      const rowPeriodCols: Array<{ col: number; label: string }> = [];
      let rowText = "";
      for (let c = 1; c <= maxScanCol; c++) {
        const s = getRowString(sheet, r, c);
        if (!s) continue;
        rowText += " " + s;
        if (isPeriodHeader(s)) rowPeriodCols.push({ col: c, label: s });
      }
      if (r <= 6 && headerRow === -1 && rowPeriodCols.length === 0) {
        bannerText += " " + rowText;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(rowText);
        if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(rowText);
        if (sheetMemberScale === undefined) sheetMemberScale = inferMemberScaleFromText(rowText);
        if (sheetAdmScale === undefined) sheetAdmScale = inferAdmissionScaleFromText(rowText);
        if (sheetPatDayScale === undefined) sheetPatDayScale = inferPatientDayScaleFromText(rowText);
        if (sheetBedScale === undefined) sheetBedScale = inferBedScaleFromText(rowText);
      }
      if (rowPeriodCols.length >= 1 && headerRow === -1) {
        headerRow = r;
        periodCols = rowPeriodCols;
        const firstPCol = rowPeriodCols[0]!.col;
        labelCol = Math.max(1, firstPCol - 1);
        let headerLabelText = "";
        for (let c = 1; c < firstPCol; c++) {
          const s = getRowString(sheet, r, c);
          if (s) {
            if (!headerLabelText) labelCol = c;
            headerLabelText += " " + s;
          }
        }
        if (headerLabelText) {
          bannerText += " " + headerLabelText;
          if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
          if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(headerLabelText);
          if (sheetMemberScale === undefined) sheetMemberScale = inferMemberScaleFromText(headerLabelText);
          if (sheetAdmScale === undefined) sheetAdmScale = inferAdmissionScaleFromText(headerLabelText);
          if (sheetPatDayScale === undefined) sheetPatDayScale = inferPatientDayScaleFromText(headerLabelText);
          if (sheetBedScale === undefined) sheetBedScale = inferBedScaleFromText(headerLabelText);
        }
        break;
      }
    }

    if (headerRow === -1 || periodCols.length === 0) continue;

    if (!sheetCcy) {
      for (let r = headerRow + 1; r <= Math.min(sheet.rowCount, headerRow + 45) && !sheetCcy; r++) {
        for (const pc of periodCols) {
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
          const nfCcy = inferCurrencyFromNumFmt(cell?.numFmt);
          if (nfCcy) {
            sheetCcy = nfCcy;
            break;
          }
        }
      }
    }
    const resolvedSheetCcy = sheetCcy ?? "USD";
    const baseMoneyScale = sheetMoneyScale ?? 1;
    const baseMemberScale = sheetMemberScale ?? 1;
    const baseAdmScale = sheetAdmScale ?? 1;
    const basePatDayScale = sheetPatDayScale ?? 1;
    const baseBedScale = sheetBedScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    let curMoneyScale = baseMoneyScale;
    let curMemberScale = baseMemberScale;
    let curAdmScale = baseAdmScale;
    let curPatDayScale = basePatDayScale;
    let curBedScale = baseBedScale;
    let curSectionCcy = resolvedSheetCcy;

    for (let r = headerRow + 1; r <= sheet.rowCount; r++) {
      let label = getRowString(sheet, r, labelCol);
      if (!label && labelCol > 1) label = getRowString(sheet, r, 1);
      if (!label) continue;

      let hasAnyNumeric = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (cellErrorCode(cell) !== null || parseNumericWithCurrency(cell).value !== undefined) {
          hasAnyNumeric = true;
          break;
        }
      }

      if (!hasAnyNumeric) {
        const subMoney = inferMoneyScaleFromText(label);
        const subMem = inferMemberScaleFromText(label);
        const subAdm = inferAdmissionScaleFromText(label);
        const subPd = inferPatientDayScaleFromText(label);
        const subBed = inferBedScaleFromText(label);
        // RT66-12: Only reset section currency on structural banner lines (parenthesized or explicit `in <CCY>`), never prose notes!
        const isStructuralCcyBanner = /\([^)]*(?:[$€£¥₹₩]|USD|EUR|GBP|CHF|JPY|CAD|AUD|INR|CNY|RMB)[^)]*\)|\bin\s+(?:USD|EUR|GBP|CHF|JPY|CAD|AUD|INR|CNY|RMB)\b/i.test(label);
        const subCcy = isStructuralCcyBanner ? inferCurrencyFromText(label) : undefined;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (subMem !== undefined) curMemberScale = subMem;
        if (subAdm !== undefined) curAdmScale = subAdm;
        if (subPd !== undefined) curPatDayScale = subPd;
        if (subBed !== undefined) curBedScale = subBed;
        if (subCcy) curSectionCcy = subCcy;
        continue;
      }

      const classified = classifyHealthcareRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionMemberScale: curMemberScale,
        sectionAdmScale: curAdmScale,
        sectionPatDayScale: curPatDayScale,
        sectionBedScale: curBedScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonHealthcareSheet(sheet.name, bannerText, extractedRows)) continue;

    let finalSheetCcy = resolvedSheetCcy;
    if (!sheetCcy) {
      const ccyCounts = new Map<string, number>();
      for (const er of extractedRows) {
        if (!MONEY_KEYS.has(er.classified.key) && !RATE_KEYS.has(er.classified.key)) continue;
        const lc = inferCurrencyFromText(er.label);
        if (lc) ccyCounts.set(lc, (ccyCounts.get(lc) ?? 0) + 1);
        for (const pc of periodCols) {
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          const p = parseNumericWithCurrency(cell);
          if (p.explicitCcy) ccyCounts.set(p.explicitCcy, (ccyCounts.get(p.explicitCcy) ?? 0) + 1);
        }
      }
      if (ccyCounts.size === 1) {
        const onlyCcy = [...ccyCounts.keys()][0]!;
        sheetCcy = onlyCcy;
        finalSheetCcy = onlyCcy;
        for (const er of extractedRows) {
          if (er.sectionCcy === "USD") er.sectionCcy = onlyCcy;
        }
      }
    }

    if (!currencyDetected && sheetCcy) {
      workbookCurrency = sheetCcy;
      currencyDetected = true;
    }

    // Majority-vote whole-percent detection (RT66-10: require > 2.5 so decimal MLR=1.80 / Combined=1.94 isn't rewritten to 1.80%!)
    let sheetWholePctVotes = 0;
    let sheetDecPctVotes = 0;
    const colWholePctVotes = new Map<number, number>();
    const colDecPctVotes = new Map<number, number>();
    for (const pc of periodCols) {
      let cw = 0;
      let cd = 0;
      for (const er of extractedRows) {
        if (!PCT_KEYS.has(er.classified.key)) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.hadPercentSign || parsed.hadBps || /\bbps\b/i.test(er.label)) continue;
        const av = Math.abs(parsed.value);
        if (av > 2.5 && av <= 150) {
          cw += 3;
          sheetWholePctVotes += 3;
        } else if (av > 0 && av <= 1) {
          cd += 1;
          sheetDecPctVotes += 1;
        }
      }
      colWholePctVotes.set(pc.col, cw);
      colDecPctVotes.set(pc.col, cd);
    }

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );

    // RT66-06 & RT66-11: Infer dominant cadence for consecutive date-header columns (e.g. Mar 31, Jun 30, Sep 30 -> 3m!)
    let inferredDateCadenceMonths: number | undefined;
    {
      const dateHeaders = sortedPeriodCols.map((pc) => parseDateMonthDay(pc.label.trim())).filter((d): d is NonNullable<typeof d> => d !== null);
      const diffs: number[] = [];
      for (let i = 1; i < dateHeaders.length; i++) {
        const dA = dateHeaders[i - 1]!;
        const dB = dateHeaders[i]!;
        const md = (dB.year - dA.year) * 12 + (dB.month - dA.month);
        if (md === 3 || md === 6 || md === 12) diffs.push(md);
      }
      if (diffs.length > 0) inferredDateCadenceMonths = Math.min(...diffs);
    }

    const sheetSchedules: HealthcarePeriodSchedule[] = [];

    for (let pIdx = 0; pIdx < sortedPeriodCols.length; pIdx++) {
      const pc = sortedPeriodCols[pIdx]!;
      const cw = colWholePctVotes.get(pc.col) ?? 0;
      const cd = colDecPctVotes.get(pc.col) ?? 0;
      const colUsesWholePct = cw + cd > 0 ? cw > cd : sheetWholePctVotes > sheetDecPctVotes;
      const pInfo = parsePeriodInfo(pc.label);
      const dtHdr = parseDateMonthDay(pc.label.trim());
      if (dtHdr && inferredDateCadenceMonths !== undefined && inferredDateCadenceMonths !== 12) {
        pInfo.months = inferredDateCadenceMonths;
        const leap = isLeapYear(dtHdr.year);
        if (inferredDateCadenceMonths === 3) {
          pInfo.days = dtHdr.month <= 3 ? (leap ? 91 : 90) : dtHdr.month <= 6 ? 91 : 92;
        } else if (inferredDateCadenceMonths === 6) {
          pInfo.days = dtHdr.month <= 6 ? (leap ? 182 : 181) : 184;
        }
      }

      interface ValEntry {
        value: number;
        ref: HealthcareCellRef;
        priority: number;
        localScale: number;
        rowCcy: string;
        crossCcyBlocked?: boolean;
      }

      const vals = new Map<HcKey, ValEntry>();
      const erroredKeys = new Map<HcKey, { code: string; ref: HealthcareCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        const ref: HealthcareCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const errCode = cellErrorCode(cell);
        if (errCode) {
          if (!erroredKeys.has(er.classified.key)) erroredKeys.set(er.classified.key, { code: errCode, ref });
          continue;
        }
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        const key = er.classified.key;
        const rowCcy = parsed.explicitCcy ?? inferCurrencyFromText(er.label) ?? inferCurrencyFromNumFmt(cell?.numFmt) ?? er.sectionCcy ?? finalSheetCcy;
        let crossCcyBlocked = false;
        if ((MONEY_KEYS.has(key) || RATE_KEYS.has(key)) && rowCcy !== finalSheetCcy) {
          crossCcyBlocked = true;
          addWarning(`${sheet.name}!${addr} (${er.label}) specifies currency ${rowCcy} vs sheet currency ${finalSheetCcy}; cross-currency proof halted.`);
        }

        let value = parsed.value;
        let localScale = er.sectionMoneyScale ?? baseMoneyScale;

        if (PCT_KEYS.has(key)) {
          const hasFmtPct = cellHasRealPercentFmt(cell);
          const isBpsLevel = Boolean(parsed.hadBps) || /\bbps\b/i.test(er.label);
          if (isBpsLevel) value = parsed.value / 10000;
          else if (parsed.hadPercentSign) value = parsed.value / 100;
          else if (hasFmtPct) value = parsed.value;
          else if (colUsesWholePct) value = parsed.value / 100;
          localScale = 1;
        } else if (MONEY_KEYS.has(key)) {
          const rowSc = inferRowMoneyScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionMoneyScale ?? baseMoneyScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (MEMBER_KEYS.has(key)) {
          const rowSc = inferRowCountScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionMemberScale ?? baseMemberScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (ADMISSION_KEYS.has(key)) {
          const rowSc = inferRowCountScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionAdmScale ?? baseAdmScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (PATIENT_DAY_KEYS.has(key)) {
          const rowSc = inferRowCountScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionPatDayScale ?? basePatDayScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (BED_KEYS.has(key)) {
          const rowSc = inferRowCountScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionBedScale ?? baseBedScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (RATE_KEYS.has(key) || DAYS_KEYS.has(key)) {
          value = parsed.value;
          localScale = 1;
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, { value, ref, priority: er.classified.priority, localScale, rowCcy, crossCcyBlocked });
        }
      }

      const unitForHcKey = (k: HcKey): HealthcareCheckUnit => {
        if (PCT_KEYS.has(k)) return "PERCENT";
        if (MEMBER_KEYS.has(k) || ADMISSION_KEYS.has(k) || PATIENT_DAY_KEYS.has(k) || BED_KEYS.has(k)) return "COUNT";
        if (DAYS_KEYS.has(k)) return "DAYS";
        if (RATE_KEYS.has(k)) return "RATE_UNIT";
        return "CURRENCY";
      };

      for (const [ek, info] of erroredKeys.entries()) {
        checkSeq++;
        checks.push({
          id: `HC-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: finalSheetCcy,
          accountKey: `HC_ERR_${ek}`,
          label: `Formula Error in ${info.ref.label ?? ek} (${pc.label})`,
          expected: "Finite Value",
          actual: info.code,
          unit: unitForHcKey(ek),
          status: "FAIL",
          detail: `${info.ref.sheet}!${info.ref.address} (${info.ref.label ?? ek}) evaluated to Excel error ${info.code}.`,
          refs: [info.ref],
        });
      }

      const localMoneyTol = (...entries: Array<ValEntry | undefined>): number => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        let maxSc = 1;
        for (const e of entries) if (e && e.localScale > maxSc) maxSc = e.localScale;
        return Math.max(0.015 * maxSc, 1e-2);
      };
      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(0.015 * baseMoneyScale, 1e-2);
      const pctTol = userMat === 0 ? 1e-4 : 0.0025;
      const daysTol = userMat === 0 ? 0.01 : 0.25;
      const countTol = userMat === 0 ? 0.5 : Math.max(1, 0.005 * baseMemberScale);

      const getVal = (k: HcKey): ValEntry | undefined => {
        if (erroredKeys.has(k)) return undefined;
        const v = vals.get(k);
        if (!v || v.crossCcyBlocked) return undefined;
        return v;
      };

      const begMemE = getVal("BEG_MEMBERS");
      const enrMemE = getVal("ENROLLED_MEMBERS");
      const disMemE = getVal("DISENROLLED_MEMBERS");
      const endMemE = getVal("END_MEMBERS");
      const pmpmPremE = getVal("PMPM_PREMIUM");
      const pmpmCostE = getVal("PMPM_MEDICAL_COST");
      const pmpmMgnE = getVal("PMPM_MARGIN");
      const premRevE = getVal("PREMIUM_REV");
      const claimsE = getVal("MEDICAL_CLAIMS");
      const mlrE = getVal("MLR");
      const opCostE = getVal("OPERATING_COST");
      const ocrE = getVal("OPERATING_COST_RATIO");
      const combE = getVal("COMBINED_RATIO");
      const ibnrE = getVal("IBNR_PAYABLE");
      const dcpE = getVal("DCP_DAYS");
      const bedsE = getVal("STAFFED_BEDS");
      const patDaysE = getVal("PATIENT_DAYS");
      const occE = getVal("OCCUPANCY");
      const admE = getVal("ADMISSIONS");
      const alosE = getVal("ALOS");
      const adjAdmE = getVal("ADJ_ADMISSIONS");
      const netPatRevE = getVal("NET_PATIENT_REV");
      const revAdjAdmE = getVal("REV_PER_ADJ_ADM");
      const patArE = getVal("NET_PATIENT_AR");
      const darE = getVal("DAYS_IN_AR");
      const laborE = getVal("SALARIES_BENEFITS");
      const laborPctE = getVal("LABOR_PCT");
      const uncompE = getVal("UNCOMP_CARE");
      const uncompPctE = getVal("UNCOMP_CARE_PCT");
      const totRevE = getVal("TOTAL_REV");

      const sched: HealthcarePeriodSchedule = {
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: finalSheetCcy,
        monthsInPeriod: pInfo.months,
        daysInPeriod: pInfo.days,
        begMembers: begMemE?.value,
        enrolledMembers: enrMemE?.value,
        disenrolledMembers: disMemE?.value,
        endMembers: endMemE?.value,
        pmpmPremium: pmpmPremE?.value,
        pmpmMedicalCost: pmpmCostE?.value,
        pmpmMargin: pmpmMgnE?.value,
        premiumRevenue: premRevE?.value,
        medicalClaims: claimsE?.value,
        mlrPct: mlrE?.value,
        operatingCost: opCostE?.value,
        operatingCostRatioPct: ocrE?.value,
        combinedRatioPct: combE?.value,
        ibnrPayable: ibnrE?.value,
        dcpDays: dcpE?.value,
        staffedBeds: bedsE?.value,
        patientDays: patDaysE?.value,
        occupancyPct: occE?.value,
        admissions: admE?.value,
        alosDays: alosE?.value,
        adjAdmissions: adjAdmE?.value,
        netPatientRev: netPatRevE?.value,
        revPerAdjAdm: revAdjAdmE?.value,
        netPatientAr: patArE?.value,
        daysInAr: darE?.value,
        salariesBenefits: laborE?.value,
        laborPct: laborPctE?.value,
        uncompCare: uncompE?.value,
        uncompCarePct: uncompPctE?.value,
        totalRevenue: totRevE?.value,
        moneyTol,
        begMembersRefAddr: begMemE?.ref.address,
        endMembersRefAddr: endMemE?.ref.address,
        premiumRevRefAddr: premRevE?.ref.address,
        medicalClaimsRefAddr: claimsE?.ref.address,
        netPatientRevRefAddr: netPatRevE?.ref.address,
      };

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: HealthcareCheckUnit,
        status: HealthcareCheckStatus,
        detail: string,
        refs: HealthcareCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `HC-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: finalSheetCcy,
          accountKey,
          label,
          expected,
          actual,
          variance,
          unit,
          status,
          detail,
          refs,
        });
      };

      // Domain guards (RT66-10: complete non-negativity & ratio bounds across all payer & hospital inputs)
      let begMemInvalid = false;
      let enrMemInvalid = false;
      let endMemInvalid = false;
      let mlrInvalid = false;
      let ocrInvalid = false;
      let combInvalid = false;
      let ibnrInvalid = false;
      let premInvalid = false;
      let bedsInvalid = false;
      let patDaysInvalid = false;
      let admInvalid = false;
      let adjAdmInvalid = false;
      let netPatRevInvalid = false;
      let patArInvalid = false;
      let laborPctInvalid = false;
      let uncompPctInvalid = false;

      if (begMemE && begMemE.value < 0) {
        begMemInvalid = true;
        pushCheck("HC_BEG_MEMBERS_DOMAIN_ERR", `Negative Beginning Medical Members (${pc.label})`, ">= 0", begMemE.value, "COUNT", "FAIL", `Beginning Members (${formatCount(begMemE.value)}) cannot be negative.`, [begMemE.ref]);
      }
      if (enrMemE && enrMemE.value < 0) {
        enrMemInvalid = true;
        pushCheck("HC_ENROLLED_DOMAIN_ERR", `Negative Member Enrollments (${pc.label})`, ">= 0", enrMemE.value, "COUNT", "FAIL", `Enrollments (${formatCount(enrMemE.value)}) cannot be negative.`, [enrMemE.ref]);
      }
      if (endMemE && endMemE.value < 0) {
        endMemInvalid = true;
        pushCheck("HC_END_MEMBERS_DOMAIN_ERR", `Negative Ending Medical Members (${pc.label})`, ">= 0", endMemE.value, "COUNT", "FAIL", `Ending Members (${formatCount(endMemE.value)}) cannot be negative.`, [endMemE.ref]);
      }
      if (premRevE && premRevE.value < 0) {
        premInvalid = true;
        pushCheck("HC_PREMIUM_REV_DOMAIN_ERR", `Negative Premium Revenue (${pc.label})`, ">= 0", premRevE.value, "CURRENCY", "FAIL", `Premium Revenue (${formatHealthcareMoney(premRevE.value, finalSheetCcy)}) cannot be negative.`, [premRevE.ref]);
      }
      if (mlrE && (mlrE.value < 0 || mlrE.value > 1.5)) {
        mlrInvalid = true;
        pushCheck("HC_MLR_DOMAIN_ERR", `Medical Loss Ratio Out of Bounds (${pc.label})`, "0.00% .. 150.00%", mlrE.value, "PERCENT", "FAIL", `MLR (${(mlrE.value * 100).toFixed(2)}%) is outside institutional bounds.`, [mlrE.ref]);
      }
      if (ocrE && (ocrE.value < 0 || ocrE.value > 1.5)) {
        ocrInvalid = true;
        pushCheck("HC_OCR_DOMAIN_ERR", `Operating Cost Ratio Out of Bounds (${pc.label})`, "0.00% .. 150.00%", ocrE.value, "PERCENT", "FAIL", `Operating Cost Ratio (${(ocrE.value * 100).toFixed(2)}%) is outside institutional bounds.`, [ocrE.ref]);
      }
      if (combE && (combE.value < 0 || combE.value > 2.5)) {
        combInvalid = true;
        pushCheck("HC_COMBINED_RATIO_DOMAIN_ERR", `Combined Ratio Out of Bounds (${pc.label})`, "0.00% .. 250.00%", combE.value, "PERCENT", "FAIL", `Combined Ratio (${(combE.value * 100).toFixed(2)}%) is outside institutional bounds.`, [combE.ref]);
      }
      if (ibnrE && ibnrE.value < 0) {
        ibnrInvalid = true;
        pushCheck("HC_IBNR_DOMAIN_ERR", `Negative Medical Claims Payable / IBNR (${pc.label})`, ">= 0", ibnrE.value, "CURRENCY", "FAIL", `Medical Claims Payable (${formatHealthcareMoney(ibnrE.value, finalSheetCcy)}) cannot be negative.`, [ibnrE.ref]);
      }
      if (dcpE && dcpE.value < 0) {
        pushCheck("HC_DCP_DOMAIN_ERR", `Negative Days Claims Payable (${pc.label})`, ">= 0d", dcpE.value, "DAYS", "FAIL", `Days Claims Payable (${dcpE.value.toFixed(1)}d) cannot be negative.`, [dcpE.ref]);
      }
      if (bedsE && bedsE.value < 0) {
        bedsInvalid = true;
        pushCheck("HC_STAFFED_BEDS_DOMAIN_ERR", `Negative Staffed Beds (${pc.label})`, ">= 0", bedsE.value, "COUNT", "FAIL", `Staffed Beds (${formatCount(bedsE.value)}) cannot be negative.`, [bedsE.ref]);
      }
      if (patDaysE && patDaysE.value < 0) {
        patDaysInvalid = true;
        pushCheck("HC_PATIENT_DAYS_DOMAIN_ERR", `Negative Patient Days (${pc.label})`, ">= 0", patDaysE.value, "COUNT", "FAIL", `Patient Days (${formatCount(patDaysE.value)}) cannot be negative.`, [patDaysE.ref]);
      }
      if (admE && admE.value < 0) {
        admInvalid = true;
        pushCheck("HC_ADMISSIONS_DOMAIN_ERR", `Negative Admissions (${pc.label})`, ">= 0", admE.value, "COUNT", "FAIL", `Admissions (${formatCount(admE.value)}) cannot be negative.`, [admE.ref]);
      }
      if (adjAdmE && adjAdmE.value < 0) {
        adjAdmInvalid = true;
        pushCheck("HC_ADJ_ADMISSIONS_DOMAIN_ERR", `Negative Adjusted Admissions (${pc.label})`, ">= 0", adjAdmE.value, "COUNT", "FAIL", `Adjusted Admissions (${formatCount(adjAdmE.value)}) cannot be negative.`, [adjAdmE.ref]);
      }
      if (netPatRevE && netPatRevE.value < 0) {
        netPatRevInvalid = true;
        pushCheck("HC_NET_PATIENT_REV_DOMAIN_ERR", `Negative Net Patient Revenue (${pc.label})`, ">= 0", netPatRevE.value, "CURRENCY", "FAIL", `Net Patient Revenue (${formatHealthcareMoney(netPatRevE.value, finalSheetCcy)}) cannot be negative.`, [netPatRevE.ref]);
      }
      if (patArE && patArE.value < 0) {
        patArInvalid = true;
        pushCheck("HC_NET_PATIENT_AR_DOMAIN_ERR", `Negative Net Patient AR (${pc.label})`, ">= 0", patArE.value, "CURRENCY", "FAIL", `Net Patient AR (${formatHealthcareMoney(patArE.value, finalSheetCcy)}) cannot be negative.`, [patArE.ref]);
      }
      if (occE && (occE.value < 0 || occE.value > 1.15)) {
        pushCheck("HC_OCCUPANCY_DOMAIN_ERR", `Hospital Occupancy Rate Out of Bounds (${pc.label})`, "0.00% .. 115.00%", occE.value, "PERCENT", "FAIL", `Occupancy Rate (${(occE.value * 100).toFixed(2)}%) is outside bounds.`, [occE.ref]);
      }
      if (alosE && alosE.value < 0) {
        pushCheck("HC_ALOS_DOMAIN_ERR", `Negative Average Length of Stay (${pc.label})`, ">= 0d", alosE.value, "DAYS", "FAIL", `ALOS (${alosE.value.toFixed(2)}d) cannot be negative.`, [alosE.ref]);
      }
      if (darE && darE.value < 0) {
        pushCheck("HC_DAR_DOMAIN_ERR", `Negative Days in AR (${pc.label})`, ">= 0d", darE.value, "DAYS", "FAIL", `Days in AR (${darE.value.toFixed(1)}d) cannot be negative.`, [darE.ref]);
      }
      if (laborPctE && (laborPctE.value < 0 || laborPctE.value > 1.5)) {
        laborPctInvalid = true;
        pushCheck("HC_LABOR_PCT_DOMAIN_ERR", `Hospital Labor % Out of Bounds (${pc.label})`, "0.00% .. 150.00%", laborPctE.value, "PERCENT", "FAIL", `Labor % of Revenue (${(laborPctE.value * 100).toFixed(2)}%) is outside institutional bounds.`, [laborPctE.ref]);
      }
      if (uncompPctE && (uncompPctE.value < 0 || uncompPctE.value > 1.0)) {
        uncompPctInvalid = true;
        pushCheck("HC_UNCOMP_CARE_PCT_DOMAIN_ERR", `Uncompensated Care % Out of Bounds (${pc.label})`, "0.00% .. 100.00%", uncompPctE.value, "PERCENT", "FAIL", `Uncompensated Care % (${(uncompPctE.value * 100).toFixed(2)}%) is outside institutional bounds.`, [uncompPctE.ref]);
      }

      // ── Managed Care / Payer Proofs ──
      // 1. Medical Member Rollforward
      if (begMemE && !begMemInvalid && enrMemE && !enrMemInvalid && disMemE && endMemE && !endMemInvalid) {
        const expEnd = begMemE.value + enrMemE.value - Math.abs(disMemE.value);
        const diff = endMemE.value - expEnd;
        const tol = Math.max(countTol, userMat === 0 ? 0.5 : 0.001 * Math.max(Math.abs(expEnd), Math.abs(endMemE.value)));
        pushCheck(
          "HC_MEMBER_ROLLFORWARD_PROOF",
          `Medical Member Rollforward Proof (${pc.label})`,
          expEnd,
          endMemE.value,
          "COUNT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Beg (${formatCount(begMemE.value)}) + Enrolled (${formatCount(enrMemE.value)}) − Disenrolled (${formatCount(Math.abs(disMemE.value))}) = ${formatCount(expEnd)} vs Ending ${formatCount(endMemE.value)} (var ${diff >= 0 ? "+" : ""}${Math.round(diff).toLocaleString("en-US")}).`,
          [begMemE.ref, enrMemE.ref, disMemE.ref, endMemE.ref],
          diff,
        );
      }

      // 2. PMPM Premium Revenue Proof (RT66-10: only use non-negative valid member counts!)
      const validBegMem = begMemE && !begMemInvalid ? begMemE.value : undefined;
      const validEndMem = endMemE && !endMemInvalid ? endMemE.value : undefined;
      const avgMem =
        validBegMem !== undefined && validEndMem !== undefined && validBegMem + validEndMem > 0
          ? (validBegMem + validEndMem) / 2
          : undefined;
      const endMem = validEndMem !== undefined && validEndMem > 0 ? validEndMem : undefined;
      const primaryMem = avgMem ?? endMem ?? (validBegMem !== undefined && validBegMem > 0 ? validBegMem : undefined);

      if (pmpmPremE && premRevE && !premInvalid && primaryMem !== undefined) {
        let usedM = primaryMem;
        let expPrem = primaryMem * pmpmPremE.value * pInfo.months;
        let mLabel = avgMem ? "Avg Members" : endMem ? "Ending Members" : "Beginning Members";
        const tol = Math.max(localMoneyTol(premRevE), userMat === 0 ? 1e-4 : 0.0015 * Math.max(Math.abs(expPrem), Math.abs(premRevE.value)));
        if (endMem && avgMem && Math.abs(premRevE.value - expPrem) > tol) {
          const endExp = endMem * pmpmPremE.value * pInfo.months;
          if (Math.abs(premRevE.value - endExp) <= tol) {
            usedM = endMem;
            expPrem = endExp;
            mLabel = "Ending Members";
          }
        }
        const refs: HealthcareCellRef[] = [pmpmPremE.ref];
        if (begMemE && !begMemInvalid && mLabel !== "Ending Members") refs.push(begMemE.ref);
        if (endMemE && !endMemInvalid) refs.push(endMemE.ref);
        refs.push(premRevE.ref);
        const diff = premRevE.value - expPrem;
        pushCheck(
          "HC_PMPM_REV_PROOF",
          `PMPM Premium Revenue Proof (${pc.label})`,
          expPrem,
          premRevE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `${mLabel} (${formatCount(usedM)}) × PMPM Premium (${formatHealthcareMoney(pmpmPremE.value, finalSheetCcy)}) × ${pInfo.months} mo = ${formatHealthcareMoney(expPrem, finalSheetCcy)} vs Premium Revenue ${formatHealthcareMoney(premRevE.value, finalSheetCcy)}.`,
          refs,
          diff,
        );
      }

      // 3. PMPM Medical Cost Proof
      if (pmpmCostE && claimsE && primaryMem !== undefined) {
        let usedM = primaryMem;
        const absClaims = Math.abs(claimsE.value);
        let expCost = primaryMem * Math.abs(pmpmCostE.value) * pInfo.months;
        let mLabel = avgMem ? "Avg Members" : endMem ? "Ending Members" : "Beginning Members";
        const tol = Math.max(localMoneyTol(claimsE), userMat === 0 ? 1e-4 : 0.0015 * Math.max(Math.abs(expCost), absClaims));
        if (endMem && avgMem && Math.abs(absClaims - expCost) > tol) {
          const endExp = endMem * Math.abs(pmpmCostE.value) * pInfo.months;
          if (Math.abs(absClaims - endExp) <= tol) {
            usedM = endMem;
            expCost = endExp;
            mLabel = "Ending Members";
          }
        }
        const refs: HealthcareCellRef[] = [pmpmCostE.ref];
        if (begMemE && !begMemInvalid && mLabel !== "Ending Members") refs.push(begMemE.ref);
        if (endMemE && !endMemInvalid) refs.push(endMemE.ref);
        refs.push(claimsE.ref);
        const diff = absClaims - expCost;
        pushCheck(
          "HC_PMPM_COST_PROOF",
          `PMPM Medical Claims Cost Proof (${pc.label})`,
          expCost,
          absClaims,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `${mLabel} (${formatCount(usedM)}) × PMPM Medical Cost (${formatHealthcareMoney(Math.abs(pmpmCostE.value), finalSheetCcy)}) × ${pInfo.months} mo = ${formatHealthcareMoney(expCost, finalSheetCcy)} vs Medical Claims ${formatHealthcareMoney(absClaims, finalSheetCcy)}.`,
          refs,
          diff,
        );
      }

      // 4. PMPM Medical Margin Proof
      if (pmpmPremE && pmpmCostE && pmpmMgnE) {
        const expMgn = pmpmPremE.value - Math.abs(pmpmCostE.value);
        const diff = pmpmMgnE.value - expMgn;
        const tol = userMat === 0 ? 0.01 : Math.max(0.05, 0.002 * Math.max(Math.abs(expMgn), Math.abs(pmpmMgnE.value)));
        pushCheck(
          "HC_PMPM_MARGIN_PROOF",
          `PMPM Medical Margin Proof (${pc.label})`,
          expMgn,
          pmpmMgnE.value,
          "RATE_UNIT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `PMPM Premium (${formatHealthcareMoney(pmpmPremE.value, finalSheetCcy)}) − PMPM Medical Cost (${formatHealthcareMoney(Math.abs(pmpmCostE.value), finalSheetCcy)}) = ${formatHealthcareMoney(expMgn, finalSheetCcy)} vs reported ${formatHealthcareMoney(pmpmMgnE.value, finalSheetCcy)}.`,
          [pmpmPremE.ref, pmpmCostE.ref, pmpmMgnE.ref],
          diff,
        );
      }

      // 5. Medical Loss Ratio (MLR) Proof
      if (mlrE && !mlrInvalid) {
        if (claimsE && premRevE && !premInvalid && premRevE.value > 0) {
          const expMlr = Math.abs(claimsE.value) / premRevE.value;
          const diff = mlrE.value - expMlr;
          pushCheck(
            "HC_MLR_PROOF",
            `Medical Loss Ratio (MLR / MCR) Proof (${pc.label})`,
            expMlr,
            mlrE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Medical Claims (${formatHealthcareMoney(Math.abs(claimsE.value), finalSheetCcy)}) / Premium Revenue (${formatHealthcareMoney(premRevE.value, finalSheetCcy)}) = ${(expMlr * 100).toFixed(2)}% vs reported MLR ${(mlrE.value * 100).toFixed(2)}%.`,
            [claimsE.ref, premRevE.ref, mlrE.ref],
            diff,
          );
        } else if (pmpmCostE && pmpmPremE && pmpmPremE.value > 0) {
          const expMlr = Math.abs(pmpmCostE.value) / pmpmPremE.value;
          const diff = mlrE.value - expMlr;
          pushCheck(
            "HC_MLR_PROOF",
            `Medical Loss Ratio (PMPM Basis) Proof (${pc.label})`,
            expMlr,
            mlrE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `PMPM Medical Cost (${formatHealthcareMoney(Math.abs(pmpmCostE.value), finalSheetCcy)}) / PMPM Premium (${formatHealthcareMoney(pmpmPremE.value, finalSheetCcy)}) = ${(expMlr * 100).toFixed(2)}% vs reported MLR ${(mlrE.value * 100).toFixed(2)}%.`,
            [pmpmCostE.ref, pmpmPremE.ref, mlrE.ref],
            diff,
          );
        }
      }

      // 6. Operating Cost Ratio & Combined Ratio Proofs
      const revForOcr = totRevE ?? (!premInvalid ? premRevE : undefined);
      if (opCostE && revForOcr && revForOcr.value > 0 && ocrE && !ocrInvalid) {
        let chosenRev = revForOcr;
        if (totRevE && premRevE && !premInvalid && premRevE.value > 0) {
          const dTot = Math.abs(ocrE.value - Math.abs(opCostE.value) / totRevE.value);
          const dPrem = Math.abs(ocrE.value - Math.abs(opCostE.value) / premRevE.value);
          if (dTot > pctTol && dPrem <= pctTol) chosenRev = premRevE;
        }
        const expOcr = Math.abs(opCostE.value) / chosenRev.value;
        const diff = ocrE.value - expOcr;
        pushCheck(
          "HC_OCR_PROOF",
          `Operating Cost Ratio Proof (${pc.label})`,
          expOcr,
          ocrE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Operating Costs (${formatHealthcareMoney(Math.abs(opCostE.value), finalSheetCcy)}) / ${chosenRev.ref.label ?? "Revenue"} (${formatHealthcareMoney(chosenRev.value, finalSheetCcy)}) = ${(expOcr * 100).toFixed(2)}% vs reported ${(ocrE.value * 100).toFixed(2)}%.`,
          [opCostE.ref, chosenRev.ref, ocrE.ref],
          diff,
        );
      }
      if (mlrE && !mlrInvalid && ocrE && !ocrInvalid && combE && !combInvalid) {
        const expComb = mlrE.value + ocrE.value;
        const diff = combE.value - expComb;
        pushCheck(
          "HC_COMBINED_RATIO_PROOF",
          `Managed Care Combined Ratio Proof (${pc.label})`,
          expComb,
          combE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `MLR (${(mlrE.value * 100).toFixed(2)}%) + Operating Cost Ratio (${(ocrE.value * 100).toFixed(2)}%) = ${(expComb * 100).toFixed(2)}% vs Combined Ratio ${(combE.value * 100).toFixed(2)}%.`,
          [mlrE.ref, ocrE.ref, combE.ref],
          diff,
        );
      }

      // RT66-06: Candidate day-count conventions (exact Gregorian, standard 365/91.25/182.5/273.75, 360/30*m, leap 366)
      const candidateDays: number[] = [pInfo.days];
      const pushDayCand = (d: number) => {
        if (d > 0 && !candidateDays.some((x) => Math.abs(x - d) < 1e-6)) candidateDays.push(d);
      };
      pushDayCand(pInfo.months === 12 ? 365 : pInfo.months * (365 / 12));
      pushDayCand(pInfo.months * 30);
      if (pInfo.months === 12) pushDayCand(366);
      if (pInfo.months === 3) {
        pushDayCand(90);
        pushDayCand(91);
        pushDayCand(91.25);
        pushDayCand(92);
      }

      // 7. Days Claims Payable (DCP / IBNR) Proof
      if (ibnrE && !ibnrInvalid && claimsE && Math.abs(claimsE.value) > 0 && dcpE && dcpE.value >= 0) {
        let expDcp = ibnrE.value / (Math.abs(claimsE.value) / pInfo.days);
        if (Math.abs(dcpE.value - expDcp) > daysTol) {
          for (const dc of candidateDays) {
            const cand = ibnrE.value / (Math.abs(claimsE.value) / dc);
            if (Math.abs(dcpE.value - cand) <= daysTol) {
              expDcp = cand;
              break;
            }
          }
        }
        const diff = dcpE.value - expDcp;
        pushCheck(
          "HC_DCP_PROOF",
          `Days Claims Payable (IBNR) Proof (${pc.label})`,
          expDcp,
          dcpE.value,
          "DAYS",
          Math.abs(diff) <= daysTol ? "PASS" : "FAIL",
          `Medical Claims Payable (${formatHealthcareMoney(ibnrE.value, finalSheetCcy)}) / Daily Medical Claims = ${expDcp.toFixed(1)}d vs reported ${dcpE.value.toFixed(1)}d.`,
          [ibnrE.ref, claimsE.ref, dcpE.ref],
          diff,
        );
      }

      // ── Hospital & Health System Provider Proofs ──
      // 8. Hospital Bed Occupancy Rate Proof
      if (patDaysE && !patDaysInvalid && bedsE && !bedsInvalid && bedsE.value > 0 && occE && occE.value >= 0 && occE.value <= 1.15) {
        let usedDays = pInfo.days;
        let expOcc = patDaysE.value / (bedsE.value * usedDays);
        if (Math.abs(occE.value - expOcc) > pctTol) {
          for (const dc of candidateDays) {
            const cand = patDaysE.value / (bedsE.value * dc);
            if (Math.abs(occE.value - cand) <= pctTol) {
              usedDays = dc;
              expOcc = cand;
              break;
            }
          }
        }
        const diff = occE.value - expOcc;
        pushCheck(
          "HC_OCCUPANCY_PROOF",
          `Hospital Bed Occupancy Rate Proof (${pc.label})`,
          expOcc,
          occE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Patient Days (${formatCount(patDaysE.value)}) / (${formatCount(bedsE.value)} Beds × ${usedDays}d) = ${(expOcc * 100).toFixed(2)}% vs reported ${(occE.value * 100).toFixed(2)}%.`,
          [patDaysE.ref, bedsE.ref, occE.ref],
          diff,
        );
      }

      // 9. Hospital Average Length of Stay (ALOS) Proof
      if (patDaysE && !patDaysInvalid && admE && !admInvalid && admE.value > 0 && alosE && alosE.value >= 0) {
        const expAlos = patDaysE.value / admE.value;
        const diff = alosE.value - expAlos;
        const alosTol = userMat === 0 ? 0.005 : 0.05;
        pushCheck(
          "HC_ALOS_PROOF",
          `Hospital Average Length of Stay (ALOS) Proof (${pc.label})`,
          expAlos,
          alosE.value,
          "DAYS",
          Math.abs(diff) <= alosTol ? "PASS" : "FAIL",
          `Patient Days (${formatCount(patDaysE.value)}) / Admissions (${formatCount(admE.value)}) = ${expAlos.toFixed(2)}d vs reported ALOS ${alosE.value.toFixed(2)}d (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)}d).`,
          [patDaysE.ref, admE.ref, alosE.ref],
          diff,
        );
      }

      // 10. Net Patient Service Revenue per Adjusted Admission Proof
      if (netPatRevE && !netPatRevInvalid && adjAdmE && !adjAdmInvalid && adjAdmE.value > 0 && revAdjAdmE) {
        const expRpa = netPatRevE.value / adjAdmE.value;
        const diff = revAdjAdmE.value - expRpa;
        const tol = Math.max(userMat === 0 ? 0.01 : 1, 0.005 * Math.max(Math.abs(expRpa), Math.abs(revAdjAdmE.value)));
        pushCheck(
          "HC_REV_PER_ADJ_ADM_PROOF",
          `Net Patient Revenue per Adjusted Admission Proof (${pc.label})`,
          expRpa,
          revAdjAdmE.value,
          "RATE_UNIT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Net Patient Revenue (${formatHealthcareMoney(netPatRevE.value, finalSheetCcy)}) / Adjusted Admissions (${formatCount(adjAdmE.value)}) = ${formatHealthcareMoney(expRpa, finalSheetCcy)} vs reported ${formatHealthcareMoney(revAdjAdmE.value, finalSheetCcy)}.`,
          [netPatRevE.ref, adjAdmE.ref, revAdjAdmE.ref],
          diff,
        );
      }

      // 11. Hospital Days in Accounts Receivable (DAR) Proof (RT66-13: dual-denominator Net Patient Rev / Total Rev fallback!)
      const validNetPatRev = netPatRevE && !netPatRevInvalid && netPatRevE.value > 0 ? netPatRevE : undefined;
      const validTotRev = totRevE && totRevE.value > 0 ? totRevE : undefined;
      const revForDar = validNetPatRev ?? validTotRev;
      if (patArE && !patArInvalid && revForDar && darE && darE.value >= 0) {
        const revCands = validNetPatRev && validTotRev ? [validNetPatRev, validTotRev] : [revForDar];
        let chosenRev = revCands[0]!;
        let expDar = patArE.value / (chosenRev.value / pInfo.days);
        if (Math.abs(darE.value - expDar) > daysTol) {
          outerDar: for (const rc of revCands) {
            for (const dc of candidateDays) {
              const cand = patArE.value / (rc.value / dc);
              if (Math.abs(darE.value - cand) <= daysTol) {
                chosenRev = rc;
                expDar = cand;
                break outerDar;
              }
            }
          }
        }
        const diff = darE.value - expDar;
        pushCheck(
          "HC_DAYS_IN_AR_PROOF",
          `Hospital Days in Accounts Receivable (DAR) Proof (${pc.label})`,
          expDar,
          darE.value,
          "DAYS",
          Math.abs(diff) <= daysTol ? "PASS" : "FAIL",
          `Net Patient AR (${formatHealthcareMoney(patArE.value, finalSheetCcy)}) / Daily ${chosenRev.ref.label ?? "Net Patient Revenue"} = ${expDar.toFixed(1)}d vs reported ${darE.value.toFixed(1)}d.`,
          [patArE.ref, chosenRev.ref, darE.ref],
          diff,
        );
      }

      // 12. Hospital Labor % of Revenue & Uncompensated Care % Proofs (RT66-13: dual-denominator Net Patient Rev / Total Rev fallback!)
      if (laborE && revForDar && laborPctE && !laborPctInvalid) {
        let chosenRev = revForDar;
        if (validNetPatRev && validTotRev) {
          const dNet = Math.abs(laborPctE.value - Math.abs(laborE.value) / validNetPatRev.value);
          const dTot = Math.abs(laborPctE.value - Math.abs(laborE.value) / validTotRev.value);
          if (dNet > pctTol && dTot <= pctTol) chosenRev = validTotRev;
        }
        const expLab = Math.abs(laborE.value) / chosenRev.value;
        const diff = laborPctE.value - expLab;
        pushCheck(
          "HC_LABOR_PCT_PROOF",
          `Hospital Salaries & Benefits % of Revenue Proof (${pc.label})`,
          expLab,
          laborPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Salaries & Benefits (${formatHealthcareMoney(Math.abs(laborE.value), finalSheetCcy)}) / ${chosenRev.ref.label ?? "Revenue"} (${formatHealthcareMoney(chosenRev.value, finalSheetCcy)}) = ${(expLab * 100).toFixed(2)}% vs reported ${(laborPctE.value * 100).toFixed(2)}%.`,
          [laborE.ref, chosenRev.ref, laborPctE.ref],
          diff,
        );
      }
      if (uncompE && revForDar && uncompPctE && !uncompPctInvalid) {
        let chosenRev = revForDar;
        if (validNetPatRev && validTotRev) {
          const dNet = Math.abs(uncompPctE.value - Math.abs(uncompE.value) / validNetPatRev.value);
          const dTot = Math.abs(uncompPctE.value - Math.abs(uncompE.value) / validTotRev.value);
          if (dNet > pctTol && dTot <= pctTol) chosenRev = validTotRev;
        }
        const expUc = Math.abs(uncompE.value) / chosenRev.value;
        const diff = uncompPctE.value - expUc;
        pushCheck(
          "HC_UNCOMP_CARE_PROOF",
          `Uncompensated Care % of Revenue Proof (${pc.label})`,
          expUc,
          uncompPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Uncompensated Care (${formatHealthcareMoney(Math.abs(uncompE.value), finalSheetCcy)}) / ${chosenRev.ref.label ?? "Revenue"} (${formatHealthcareMoney(chosenRev.value, finalSheetCcy)}) = ${(expUc * 100).toFixed(2)}% vs reported ${(uncompPctE.value * 100).toFixed(2)}%.`,
          [uncompE.ref, chosenRev.ref, uncompPctE.ref],
          diff,
        );
      }

      // ── 5 Independent AMBER Institutional Healthcare Risk Watches ──
      // Watch 1: ACA MLR Floor (< 80% rebate risk) or Medical Cost Spike (> 88%)
      const effMlr =
        mlrE && !mlrInvalid
          ? mlrE.value
          : claimsE && premRevE && !premInvalid && premRevE.value > 0
            ? Math.abs(claimsE.value) / premRevE.value
            : undefined;
      if (effMlr !== undefined && (effMlr > 0.88 || effMlr < 0.8)) {
        const isHigh = effMlr > 0.88;
        const refs = [mlrE?.ref, claimsE?.ref, premRevE?.ref].filter((x): x is HealthcareCellRef => Boolean(x));
        pushCheck(
          "HC_WATCH_MLR_BAND",
          isHigh ? `Elevated Medical Loss Ratio > 88% (${pc.label})` : `ACA Minimum MLR Floor Breach < 80% (${pc.label})`,
          "80.00% .. 88.00%",
          effMlr,
          "PERCENT",
          "WARNING",
          isHigh
            ? `Medical Loss Ratio (${(effMlr * 100).toFixed(2)}%) exceeds 88% — elevated medical cost trend / Medicare Advantage margin compression.`
            : `Medical Loss Ratio (${(effMlr * 100).toFixed(2)}%) falls below the 80% ACA statutory minimum MLR floor, exposing the payer to mandatory policyholder rebates.`,
          refs,
        );
      }

      // Watch 2: Thin Days Claims Payable (< 35 days IBNR adequacy risk; RT66-10: suppress when IBNR/DCP fails domain check!)
      const effDcp =
        dcpE && dcpE.value >= 0
          ? dcpE.value
          : !dcpE && ibnrE && !ibnrInvalid && claimsE && Math.abs(claimsE.value) > 0
            ? ibnrE.value / (Math.abs(claimsE.value) / pInfo.days)
            : undefined;
      if (effDcp !== undefined && effDcp < 35) {
        const refs = [dcpE?.ref, ibnrE?.ref, claimsE?.ref].filter((x): x is HealthcareCellRef => Boolean(x));
        pushCheck(
          "HC_WATCH_DCP_THIN",
          `Thin Days Claims Payable < 35d (${pc.label})`,
          ">= 35.0d",
          effDcp,
          "DAYS",
          "WARNING",
          `Days Claims Payable (${effDcp.toFixed(1)}d) is below 35 days — inspect IBNR medical claims reserve adequacy for potential adverse prior-period development.`,
          refs,
        );
      }

      // Watch 3: Low Hospital Bed Occupancy (< 55%; suppress when inputs fail domain check!)
      const effOcc =
        occE && occE.value >= 0 && occE.value <= 1.15
          ? occE.value
          : !occE && patDaysE && !patDaysInvalid && bedsE && !bedsInvalid && bedsE.value > 0
            ? patDaysE.value / (bedsE.value * pInfo.days)
            : undefined;
      if (effOcc !== undefined && effOcc < 0.55) {
        const refs = [occE?.ref, patDaysE?.ref, bedsE?.ref].filter((x): x is HealthcareCellRef => Boolean(x));
        pushCheck(
          "HC_WATCH_LOW_OCCUPANCY",
          `Low Hospital Bed Occupancy < 55% (${pc.label})`,
          ">= 55.00%",
          effOcc,
          "PERCENT",
          "WARNING",
          `Hospital Bed Occupancy (${(effOcc * 100).toFixed(2)}%) is below 55%, signaling fixed-facility operating deleverage.`,
          refs,
        );
      }

      // Watch 4: Hospital Labor Cost Pressure (> 52% of Net Patient Revenue)
      const effLabor =
        laborPctE && !laborPctInvalid
          ? laborPctE.value
          : !laborPctE && laborE && revForDar
            ? Math.abs(laborE.value) / revForDar.value
            : undefined;
      if (effLabor !== undefined && effLabor > 0.52) {
        const refs = [laborPctE?.ref, laborE?.ref, revForDar?.ref].filter((x): x is HealthcareCellRef => Boolean(x));
        pushCheck(
          "HC_WATCH_LABOR_PRESSURE",
          `Elevated Hospital Labor Cost > 52% of Revenue (${pc.label})`,
          "<= 52.00%",
          effLabor,
          "PERCENT",
          "WARNING",
          `Salaries & Benefits (${(effLabor * 100).toFixed(2)}% of revenue) exceeds 52% — watch clinical staffing & contract nurse agency inflation.`,
          refs,
        );
      }

      // Watch 5: High Hospital Days in AR (> 65 days)
      const effDar =
        darE && darE.value >= 0
          ? darE.value
          : !darE && patArE && !patArInvalid && revForDar
            ? patArE.value / (revForDar.value / pInfo.days)
            : undefined;
      if (effDar !== undefined && effDar > 65) {
        const refs = [darE?.ref, patArE?.ref, revForDar?.ref].filter((x): x is HealthcareCellRef => Boolean(x));
        pushCheck(
          "HC_WATCH_HIGH_DAR",
          `Elevated Hospital Days in AR > 65d (${pc.label})`,
          "<= 65.0d",
          effDar,
          "DAYS",
          "WARNING",
          `Days in Accounts Receivable (${effDar.toFixed(1)}d) exceeds 65 days — watch payer claim denials and revenue-cycle collection lag.`,
          refs,
        );
      }

      const hasAnyVal =
        sched.mlrPct !== undefined ||
        sched.premiumRevenue !== undefined ||
        sched.medicalClaims !== undefined ||
        sched.operatingCost !== undefined ||
        sched.operatingCostRatioPct !== undefined ||
        sched.combinedRatioPct !== undefined ||
        sched.ibnrPayable !== undefined ||
        sched.endMembers !== undefined ||
        sched.begMembers !== undefined ||
        sched.pmpmPremium !== undefined ||
        sched.dcpDays !== undefined ||
        sched.staffedBeds !== undefined ||
        sched.patientDays !== undefined ||
        sched.occupancyPct !== undefined ||
        sched.admissions !== undefined ||
        sched.alosDays !== undefined ||
        sched.adjAdmissions !== undefined ||
        sched.netPatientRev !== undefined ||
        sched.netPatientAr !== undefined ||
        sched.daysInAr !== undefined ||
        sched.salariesBenefits !== undefined ||
        sched.laborPct !== undefined ||
        sched.uncompCare !== undefined ||
        sched.uncompCarePct !== undefined;
      if (hasAnyVal) {
        sheetSchedules.push(sched);
        schedule.push(sched);
      }
    }

    // Series-grouped Contiguous Medical Member Carryforward (Q4 | FY | Q1 safe! RT66-10/11: guard valid >= 0 members & date cadence!)
    const seriesBuckets = new Map<string, HealthcarePeriodSchedule[]>();
    for (const s of sheetSchedules) {
      const pInfo = parsePeriodInfo(s.period);
      const bKey = parseDateMonthDay(s.period.trim()) ? "DATE" : pInfo.kind;
      const arr = seriesBuckets.get(bKey) ?? [];
      arr.push(s);
      seriesBuckets.set(bKey, arr);
    }
    for (const bucket of seriesBuckets.values()) {
      for (let i = 1; i < bucket.length; i++) {
        const prev = bucket[i - 1]!;
        const curr = bucket[i]!;
        if (!areContiguousPeriods(prev.period, curr.period, inferredDateCadenceMonths)) continue;
        if (prev.endMembers === undefined || curr.begMembers === undefined) continue;
        if (prev.endMembers < 0 || curr.begMembers < 0) continue;
        const diff = curr.begMembers - prev.endMembers;
        const tol = userMat === 0 ? 0.5 : Math.max(1, 0.001 * Math.max(Math.abs(prev.endMembers), Math.abs(curr.begMembers)));
        const cfRefs: HealthcareCellRef[] = [];
        if (prev.endMembersRefAddr) cfRefs.push({ sheet: sheet.name, address: prev.endMembersRefAddr, label: `${prev.period} Ending Members` });
        if (curr.begMembersRefAddr) cfRefs.push({ sheet: sheet.name, address: curr.begMembersRefAddr, label: `${curr.period} Beginning Members` });
        checkSeq++;
        checks.push({
          id: `HC-${checkSeq}`,
          sheet: sheet.name,
          period: curr.period,
          periodColIdx: curr.periodColIdx,
          currency: finalSheetCcy,
          accountKey: "HC_MEMBER_CARRYFORWARD_PROOF",
          label: `Medical Member Carryforward (${prev.period} → ${curr.period})`,
          expected: prev.endMembers,
          actual: curr.begMembers,
          variance: diff,
          unit: "COUNT",
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `${prev.period} Ending Members (${formatCount(prev.endMembers)}) vs ${curr.period} Beginning Members (${formatCount(curr.begMembers)}).`,
          refs: cfRefs,
        });
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: HealthcareAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedAll = [...schedule].sort(
    (a, b) => periodChronoKey(a.period, a.periodColIdx) - periodChronoKey(b.period, b.periodColIdx),
  );
  const latest = sortedAll[sortedAll.length - 1];
  const findLatest = <T,>(fn: (s: HealthcarePeriodSchedule) => T | undefined): T | undefined => {
    for (let i = sortedAll.length - 1; i >= 0; i--) {
      const v = fn(sortedAll[i]!);
      if (v !== undefined) return v;
    }
    return undefined;
  };
  const latestPmpmSched = [...sortedAll].reverse().find((s) => s.pmpmPremium !== undefined);
  const latestRevAdmSched = [...sortedAll].reverse().find((s) => s.revPerAdjAdm !== undefined);

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "ACA / CMS / ASC 954 Healthcare Systems, Hospitals & Managed Care Economics",
      periodCount: schedule.length,
      latestPeriod: latest?.period,
      latestMlrPct: findLatest((s) => s.mlrPct),
      latestDcpDays: findLatest((s) => s.dcpDays),
      latestPmpmPremium: latestPmpmSched?.pmpmPremium,
      latestPmpmCurrency: latestPmpmSched?.currency,
      latestEndMembers: findLatest((s) => s.endMembers),
      latestOccupancyPct: findLatest((s) => s.occupancyPct),
      latestAlosDays: findLatest((s) => s.alosDays),
      latestRevPerAdjAdm: latestRevAdmSched?.revPerAdjAdm,
      latestRevAdmCurrency: latestRevAdmSched?.currency,
      latestDaysInAr: findLatest((s) => s.daysInAr),
      latestLaborPct: findLatest((s) => s.laborPct),
    },
    schedule,
    checks,
    warnings,
  };
}

function mdEsc(s: string): string {
  return s
    .replace(/\x1b\[[0-9;]*[A-Za-z]/g, "")
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f]/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`")
    .trim();
}

export function buildHealthcareHospitalAuditMemoMarkdown(
  report: HealthcareAuditReport,
  engagement?: EngagementMetadata,
): string {
  const fmtVal = (v: number | string, u: HealthcareCheckUnit, ccy: string, accountKey?: string): string => {
    if (typeof v === "string") return mdEsc(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return formatCount(v);
    if (u === "DAYS") return accountKey === "HC_ALOS_PROOF" ? `${v.toFixed(2)}d` : `${v.toFixed(1)}d`;
    return formatHealthcareMoney(v, ccy);
  };

  const lines: string[] = [
    `# Crossfoot Healthcare Systems, Hospitals & Managed Care Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Client / Source:** ${mdEsc(engagement?.clientName ?? report.sourceName)}`,
    ...(engagement?.engagementPeriod ? [`- **Period:** ${mdEsc(engagement.engagementPeriod)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdEsc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestMlrPct !== undefined) {
    lines.push(`- **Latest Medical Loss Ratio (MLR):** ${(report.metrics.latestMlrPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestDcpDays !== undefined) {
    lines.push(`- **Latest Days Claims Payable (IBNR):** ${report.metrics.latestDcpDays.toFixed(1)}d`);
  }
  if (report.metrics.latestPmpmPremium !== undefined) {
    lines.push(`- **Latest PMPM Premium:** ${formatHealthcareMoney(report.metrics.latestPmpmPremium, report.metrics.latestPmpmCurrency ?? report.currency)}/mo`);
  }
  if (report.metrics.latestEndMembers !== undefined) {
    lines.push(`- **Latest Medical Members:** ${formatCount(report.metrics.latestEndMembers)}`);
  }
  if (report.metrics.latestOccupancyPct !== undefined) {
    lines.push(`- **Latest Hospital Bed Occupancy:** ${(report.metrics.latestOccupancyPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestAlosDays !== undefined) {
    lines.push(`- **Latest Average Length of Stay (ALOS):** ${report.metrics.latestAlosDays.toFixed(2)}d`);
  }
  if (report.metrics.latestRevPerAdjAdm !== undefined) {
    lines.push(`- **Latest Net Patient Rev / Adj. Admission:** ${formatHealthcareMoney(report.metrics.latestRevPerAdjAdm, report.metrics.latestRevAdmCurrency ?? report.currency)}`);
  }
  if (report.metrics.latestDaysInAr !== undefined) {
    lines.push(`- **Latest Days in AR:** ${report.metrics.latestDaysInAr.toFixed(1)}d`);
  }
  if (report.metrics.latestLaborPct !== undefined) {
    lines.push(`- **Latest Hospital Labor % of Revenue:** ${(report.metrics.latestLaborPct * 100).toFixed(2)}%`);
  }
  lines.push(``);

  if (report.checks.length > 0) {
    lines.push(
      `## Audit Checks`,
      ``,
      `| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`,
      `| --- | --- | --- | ---: | ---: | --- | :---: | --- |`,
    );
    for (const c of report.checks) {
      const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
      lines.push(
        `| ${c.id} | ${mdEsc(c.period)} | ${mdEsc(c.label)} | ${fmtVal(c.expected, c.unit, c.currency, c.accountKey)} | ${fmtVal(c.actual, c.unit, c.currency, c.accountKey)} | ${mdEsc(cells)} | **${c.status}** | ${mdEsc(c.detail)} |`,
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

/**
 * Crossfoot v8.5.0 — Commercial Engine #63:
 * Institutional EdTech, Higher Education, For-Profit Schools & Online Learning Platforms Economics Audit Engine.
 *
 * Audits Duolingo (DUOL), Coursera (COUR), Stride / K12 (LRN), Adtalem Global Education (ATGE), Grand Canyon Education (LOPE), Laureate Education (LAUR), Chegg, Udemy (UDMY) & Pearson:
 *  1. DAU / MAU Engagement Stickiness Proof: DAU / MAU = Stickiness (%) (`EDU_DAU_MAU_PROOF`)
 *  2. Paid Subscriber Conversion Proof: Paid Subscribers / MAUs = Paid Conversion Rate (%) (`EDU_PAID_CONV_PROOF`)
 *  3. Subscription / Consumer Learning Revenue Proof: Paid Subscribers × ARPU = Subscription Revenue (`EDU_SUB_REV_PROOF`)
 *  4. Student Enrollment Rollforward Proof: Beg Enrollments + New Starts − Graduates − Drops = Ending Enrollments (`EDU_ENROLL_ROLLFORWARD_PROOF`)
 *  5. Series-Grouped Enrollment Carryforward Proof: Prior Ending Enrollments = Current Beginning Enrollments (`EDU_ENROLL_CARRYFORWARD_PROOF`)
 *  6. Student Persistence / Retention Rate Proof: (Beg − Drops) / Beg (or Retained / Beg) = Retention Rate (%) (`EDU_RETENTION_PROOF`)
 *  7. Tuition / Revenue per Enrolled Student Proof: Education Revenue / Enrolled Students = Revenue per Student (`EDU_REV_PER_STUDENT_PROOF`)
 *  8. Total Revenue Mix Bridge Proof: Consumer/Tuition + Enterprise/B2B + Degrees/Credentials (+ Advertising/Other) = Total Revenue (`EDU_REV_MIX_PROOF`)
 *  9. Instructor / Content Partner Revenue Share Proof: Instructor/Content Payouts / Revenue = Content Rev Share (%) (`EDU_REV_SHARE_PROOF`)
 * 10. Title IV Federal Financial Aid (90/10 Rule) Proof: Title IV Revenue / Total Eligible Tuition Revenue = Title IV % (`EDU_TITLE_IV_PCT_PROOF`)
 * 11. S&M / Student Acquisition Intensity Proof: S&M Spend / Total Revenue = S&M % of Revenue (`EDU_SM_INTENSITY_PROOF`)
 * 12. Gross Profit, Gross Margin & Adjusted EBITDA Margin Proofs (`EDU_GROSS_PROFIT_PROOF`, `EDU_GROSS_MARGIN_PROOF`, `EDU_EBITDA_MARGIN_PROOF`)
 * + 5 Independent AMBER Institutional Risk Watches:
 *   - Low Learner Habit Stickiness (DAU / MAU < 20%) (`EDU_WATCH_LOW_STICKINESS`)
 *   - Weak Student Persistence / Retention (< 75%) (`EDU_WATCH_LOW_RETENTION`)
 *   - US DoE 90/10 Rule Title IV Ceiling Proximity (> 85%) (`EDU_WATCH_HIGH_TITLE_IV`)
 *   - Elevated Student Acquisition / S&M Spend (> 35% of Revenue) (`EDU_WATCH_HIGH_SM_INTENSITY`)
 *   - Thin EdTech / Higher-Ed Margin (GM < 50% EdTech / < 35% Higher-Ed or EBITDA Margin < 12%) (`EDU_WATCH_THIN_MARGIN`)
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type EduCheckUnit = "CURRENCY" | "PERCENT" | "UNIT_MONEY" | "COUNT";
export type EduCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface EduCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface EduAuditCheck {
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
  unit: EduCheckUnit;
  status: EduCheckStatus;
  detail: string;
  refs: EduCellRef[];
}

export interface EduPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // EdTech Engagement & Subscribers
  dau?: number;
  mau?: number;
  dauMauPct?: number;
  paidSubscribers?: number;
  paidConversionPct?: number;
  arpu?: number;
  subscriptionRevenue?: number;
  // Higher-Ed Enrollments & Retention
  begEnrollments?: number;
  newStarts?: number;
  graduates?: number;
  drops?: number;
  endEnrollments?: number;
  retentionRatePct?: number;
  revPerStudent?: number;
  // Revenue Mix & Regulatory (Title IV 90/10)
  enterpriseRevenue?: number;
  degreesRevenue?: number;
  otherEduRevenue?: number;
  totalRevenue?: number;
  titleIvRevenue?: number;
  titleIvPct?: number;
  // Content Rev Share & P&L
  instructorPayouts?: number;
  revSharePct?: number;
  costOfRevenue?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  salesMarketing?: number;
  smIntensityPct?: number;
  adjEbitda?: number;
  ebitdaMarginPct?: number;
  moneyTol: number;
}

export interface EduAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestDauMauPct?: number;
  latestPaidConversionPct?: number;
  latestEnrollments?: number;
  latestRetentionPct?: number;
  latestRevPerStudent?: number;
  latestRevPerStudentCurrency?: string;
  latestTitleIvPct?: number;
  latestGrossMarginPct?: number;
  latestEbitdaMarginPct?: number;
  latestCurrency?: string;
}

export interface EduAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: EduAuditMetrics;
  schedule: EduPeriodSchedule[];
  checks: EduAuditCheck[];
  warnings: string[];
}

export interface EduAuditOptions {
  materiality?: number;
  currency?: string;
}

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  CHF: "CHF ",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  JPY: "¥",
  KRW: "₩",
  CNY: "CN¥",
  SGD: "S$",
  HKD: "HK$",
  BRL: "R$",
  MXN: "MX$",
  INR: "₹",
  DKK: "DKK ",
  SEK: "SEK ",
  NOK: "NOK ",
};

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

export function formatEduMoney(val: number, ccy = "USD"): string {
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

export function formatEduUnitMoney(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (ccy === "JPY" || ccy === "KRW") return `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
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
  let s = "";
  let c = col;
  while (c > 0) {
    const r = (c - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

function inferCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/\bEUR\b|€/i.test(t)) return "EUR";
  if (/\bGBP\b|£/i.test(t)) return "GBP";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\bDKK\b/i.test(t)) return "DKK";
  if (/\bSEK\b/i.test(t)) return "SEK";
  if (/\bNOK\b/i.test(t)) return "NOK";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bJPY\b|¥/i.test(t)) return "JPY";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\b(?:CNY|RMB)\b|CN¥/i.test(t)) return "CNY";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(t)) return "AUD";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(t)) return "SGD";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(t)) return "HKD";
  if (/\bNZD\b|(?<![A-Za-z])NZ\$/i.test(t)) return "NZD";
  if (/\bMXN\b|(?<![A-Za-z])MX\$/i.test(t)) return "MXN";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(t)) return "BRL";
  if (/\bUSD\b|(?<![A-Za-z])US\$|\$/i.test(t)) return "USD";
  return undefined;
}

function inferCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const nf = numFmt.replace(/"[^"]*"/g, "");
  const br = nf.match(/\[\$([^-\]]+)/);
  if (br) {
    const tok = br[1]!;
    if (tok.includes("€")) return "EUR";
    if (tok.includes("£")) return "GBP";
    if (tok.includes("₹")) return "INR";
    if (/CNY|RMB|CN¥/i.test(tok)) return "CNY";
    if (tok.includes("¥")) return "JPY";
    if (tok.includes("₩")) return "KRW";
    if (/CHF/i.test(tok)) return "CHF";
    if (/SGD|S\$/i.test(tok)) return "SGD";
    if (/HKD|HK\$/i.test(tok)) return "HKD";
    if (/NZD|NZ\$/i.test(tok)) return "NZD";
    if (/MXN|MX\$/i.test(tok)) return "MXN";
    if (/BRL|R\$/i.test(tok)) return "BRL";
    if (/CAD|C\$/i.test(tok)) return "CAD";
    if (/AUD|A\$/i.test(tok)) return "AUD";
    if (tok.includes("$")) return "USD";
  }
  if (nf.includes("€")) return "EUR";
  if (nf.includes("£")) return "GBP";
  if (nf.includes("₹")) return "INR";
  if (nf.includes("¥")) return "JPY";
  if (nf.includes("₩")) return "KRW";
  if (nf.includes("$")) return "USD";
  return undefined;
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  const nf = cell?.numFmt;
  if (!nf) return false;
  return nf.replace(/"[^"]*"/g, "").replace(/\\./g, "").includes("%");
}

function cellEffectiveValue(cell?: XlsxCellModel): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function cellErrorCode(cell?: XlsxCellModel): string | null {
  if (!cell) return null;
  if (cell.staleCheckStatus === "EVAL_ERROR") return String(cell.evaluatedValue ?? cell.cachedValue ?? "#ERROR!");
  if (cell.rawType === "error") return String(cell.evaluatedValue ?? cell.cachedValue ?? "#ERR");
  const v = cellEffectiveValue(cell);
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return null;
}

interface ParsedCellNum {
  value?: number;
  isZeroDash?: boolean;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  inlineScale?: number;
  currency?: string;
}

function parseNumericWithCurrency(cell?: XlsxCellModel): ParsedCellNum {
  if (!cell) return {};
  const v = cellEffectiveValue(cell);
  const nfCcy = inferCurrencyFromNumFmt(cell.numFmt);
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, currency: nfCcy };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return {};
    if (/^[-–—]$/.test(trimmed)) return { value: 0, isZeroDash: true, currency: nfCcy };
    const hadPercentSign = trimmed.includes("%");
    const hadBps = /\bbps\b/i.test(trimmed);
    const strCcy = inferCurrencyFromText(trimmed) ?? nfCcy;
    let s = trimmed
      .replace(/^\((.+)\)$/, "-$1")
      .replace(/CN¥/g, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/g, "")
      .replace(/\/\s*(?:student|learner|user|sub|subscriber|mo|month|yr|year)\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|bps|students?|learners?|subs?)\b/gi, "")
      .replace(/[$€£¥₹₩,%\s]/g, "");
    let inlineScale: number | undefined;
    if (/trillions?$|tn$|t$/i.test(s)) {
      inlineScale = 1e12;
      s = s.replace(/(?:trillions?|tn|t)$/i, "");
    } else if (/billions?$|bn$|b$/i.test(s)) {
      inlineScale = 1e9;
      s = s.replace(/(?:billions?|bn|b)$/i, "");
    } else if (/millions?$|mm$|mn$|m$/i.test(s)) {
      inlineScale = 1e6;
      s = s.replace(/(?:millions?|mm|mn|m)$/i, "");
    } else if (/thousands?$|k$/i.test(s)) {
      inlineScale = 1e3;
      s = s.replace(/(?:thousands?|k)$/i, "");
    }
    if (/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) {
      const n = Number(s);
      if (Number.isFinite(n)) {
        return {
          value: inlineScale !== undefined ? n * inlineScale : n,
          hadPercentSign,
          hadBps,
          inlineScale,
          currency: strCcy,
        };
      }
    }
  }
  return {};
}

function stripNonMoneyScaleClauses(text: string): string {
  return text
    .replace(
      /\b(?:users?|learners?|students?|enrollments?|subscribers?|dau|mau)\s*(?:\(\s*)?(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)(?:\s*\))?/gi,
      " ",
    )
    .replace(/,?\s*\bexcept\s+[^,)]+/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s+in\\s+(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|T)\\b|\\bin\\s+trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|B)\\b|\\bin\\s+billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\b|\\bin\\s+millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\b|\\bin\\s+thousands?\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferUserScaleFromText(text: string): number | undefined {
  const m1 = text.match(/\b(?:users?|learners?|students?|enrollments?|subscribers?|dau|mau)\s*(?:\(\s*)?(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled|bn|mm|mn|[BMK])\b/i);
  if (m1) {
    const raw = m1[1]!;
    const u = raw.toLowerCase();
    if (u === "b" || u === "bn" || u.startsWith("bill")) return 1e9;
    if (u === "m" || u === "mm" || u === "mn" || u.startsWith("mill")) return 1e6;
    if (u === "k" || u.startsWith("thou") || u.includes("000")) return 1e3;
    return 1;
  }
  const m2 = text.match(/\b(billions?|millions?|thousands?)\s+(?:of\s+)?(?:users?|learners?|students?|enrollments?|subscribers?)\b/i);
  if (m2) {
    const u = m2[1]!.toLowerCase();
    if (u.startsWith("b")) return 1e9;
    if (u.startsWith("m")) return 1e6;
    return 1e3;
  }
  return undefined;
}

function inferRowCountScale(label: string): number | undefined {
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)/i.test(label)) return 1;
  if (/\(\s*(?:in\s+)?billions?\s*(?:users?|learners?|students?)?\s*\)|\(\s*B\s*\)/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?millions?\s*(?:users?|learners?|students?)?\s*\)|\(\s*(?:M|MM|Mn)\s*\)/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|'?000s?)\s*(?:users?|learners?|students?)?\s*\)|\(\s*K\s*\)/i.test(label)) return 1e3;
  return undefined;
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 56) return false;
  if (/^(?:fy\s*)?(?:19|20)\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)'?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:q[1-4]|[1-4]q)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?'?(?:19|20)?\d{2}[\s-]*(?:q[1-4]|[1-4]q)(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?(?:19|20)?\d{2}[\s-]*(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:ltm|ttm)$/i.test(t)) return true;
  if (
    /^(?:(?:(?:fiscal\s+)?year|twelve\s+months|three\s+months|six\s+months|nine\s+months|quarter)\s+ended\s+)?(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2}|\d{4}-\d{2}-\d{2})$/i.test(
      t,
    )
  ) {
    return true;
  }
  return false;
}

function parseExplicitDateParts(period: string): { y: number; m: number; d: number; ms: number } | null {
  const p = period
    .trim()
    .replace(/^(?:(?:fiscal\s+)?year|twelve\s+months|three\s+months|six\s+months|nine\s+months|quarter)\s+ended\s+/i, "")
    .trim();
  const iso = p.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) return { y: Number(iso[1]), m: Number(iso[2]), d: Number(iso[3]), ms: Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3])) };
  const mMap: Record<string, number> = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12 };
  const mon = p.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const m = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (m > 0) return { y: Number(mon[3]), m, d: Number(mon[2]), ms: Date.UTC(Number(mon[3]), m - 1, Number(mon[2])) };
  }
  return null;
}

interface PeriodKindInfo {
  kind: "FY" | "Q" | "H" | "M3" | "M6" | "M9" | "YTD" | "LTM" | "OTHER";
  year: number;
  sub: number;
  months: number;
}

function parsePeriodInfo(period: string): PeriodKindInfo {
  const p = period.trim();
  const yrM =
    p.match(/(?:19|20)\d{2}/) ??
    p.match(/(?:fy|q[1-4]|[1-4]q|h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*'?(\d{2})(?=$|\b|q[1-4]|[1-4]q|h[12]|[12]h|[eapf]\b|\s*\([eapf]\))/i);
  const rawY = yrM ? Number(yrM[1] ?? yrM[0]) : 0;
  const year = rawY > 0 && rawY < 100 ? 2000 + rawY : rawY;
  const dp = parseExplicitDateParts(p);
  if (/^three\s+months\s+ended\b|^quarter\s+ended\b/i.test(p)) {
    return { kind: "Q", year, sub: dp ? Math.ceil(dp.m / 3) : 1, months: 3 };
  }
  if (/^six\s+months\s+ended\b/i.test(p)) return { kind: "M6", year, sub: 2, months: 6 };
  if (/^nine\s+months\s+ended\b/i.test(p)) return { kind: "M9", year, sub: 3, months: 9 };
  if (/^(?:(?:fiscal\s+)?year|twelve\s+months)\s+ended\b/i.test(p)) return { kind: "FY", year, sub: 0, months: 12 };
  if (/(?:^|[\s\-_/]|(?<=\d))9m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M9", year, sub: 3, months: 9 };
  if (/(?:^|[\s\-_/]|(?<=\d))6m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M6", year, sub: 2, months: 6 };
  if (/(?:^|[\s\-_/]|(?<=\d))3m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M3", year, sub: 1, months: 3 };
  if (/(?:^|[\s\-_/]|(?<=\d))ytd(?:$|[\s\-_/']|(?=\d))/i.test(p)) {
    const qYtd = p.match(/(?:q([1-4])|([1-4])q)/i);
    if (qYtd) return { kind: "YTD", year, sub: Number(qYtd[1] ?? qYtd[2]), months: Number(qYtd[1] ?? qYtd[2]) * 3 };
    return { kind: "YTD", year, sub: 0, months: 12 };
  }
  if (/(?:^|[\s\-_/]|(?<=\d))(?:ltm|ttm)(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "LTM", year, sub: 0, months: 12 };
  const qM = p.match(/(?:^|\b|(?<=\d))(?:q([1-4])|([1-4])q)(?:\b|(?=\d)|(?=\s|$))/i);
  if (qM) return { kind: "Q", year, sub: Number(qM[1] ?? qM[2]), months: 3 };
  const hM = p.match(/(?:^|\b|(?<=\d))(?:h([12])|([12])h)(?:\b|(?=\d)|(?=\s|$))/i);
  if (hM) return { kind: "H", year, sub: Number(hM[1] ?? hM[2]), months: 6 };
  if (year > 0) return { kind: "FY", year, sub: 0, months: 12 };
  return { kind: "OTHER", year: 0, sub: 0, months: 12 };
}

function periodChronoKey(period: string, idx: number): number {
  const dp = parseExplicitDateParts(period);
  if (dp) return dp.y * 10000 + dp.m * 100 + dp.d + idx * 0.0001;
  const info = parsePeriodInfo(period);
  if (info.year === 0) return 99990000 + idx;
  let sub = 1200;
  if (info.kind === "Q") sub = info.sub * 300;
  else if (info.kind === "H") sub = info.sub === 1 ? 600 : 1200;
  else if (info.kind === "M3") sub = 301;
  else if (info.kind === "M6") sub = 601;
  else if (info.kind === "M9") sub = 901;
  else if (info.kind === "YTD") sub = info.sub > 0 ? info.sub * 300 + 2 : 1190;
  return info.year * 10000 + sub + idx * 0.0001;
}

function areConsecutivePeriods(a: PeriodKindInfo, b: PeriodKindInfo): boolean {
  if (a.year === 0 || b.year === 0) return false;
  if (a.kind === "FY" && b.kind === "FY") return b.year === a.year + 1;
  if (a.kind === "Q" && b.kind === "Q") {
    return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 4 && b.sub === 1);
  }
  if (a.kind === "H" && b.kind === "H") {
    return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 2 && b.sub === 1);
  }
  return false;
}

type EduKey =
  | "DAU"
  | "MAU"
  | "DAU_MAU_PCT"
  | "PAID_SUBS"
  | "PAID_CONV_PCT"
  | "ARPU"
  | "SUB_REV"
  | "TUITION_REV"
  | "BEG_ENROLL"
  | "NEW_STARTS"
  | "GRADUATES"
  | "DROPS"
  | "END_ENROLL"
  | "RETENTION_PCT"
  | "REV_PER_STUDENT"
  | "ENTERPRISE_REV"
  | "DEGREES_REV"
  | "OTHER_EDU_REV"
  | "TOTAL_REV"
  | "TITLE_IV_REV"
  | "TITLE_IV_PCT"
  | "INSTRUCTOR_PAYOUTS"
  | "REV_SHARE_PCT"
  | "COST_OF_REV"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN"
  | "SALES_MARKETING"
  | "SM_INTENSITY_PCT"
  | "ADJ_EBITDA"
  | "EBITDA_MARGIN";

interface ClassifiedEduRow {
  key: EduKey;
  priority: number;
  isGeneric?: boolean;
}

function classifyEduRow(rawLabel: string): ClassifiedEduRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 135) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy|qoq|mom|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasPerStudent = /(?:\/|\bper\s+)(?:student|learner|enrollment|sub|subscriber|user)\b/i.test(l);
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:\/(?:student|learner|sub|user|mo|month|yr)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+(?:users?|learners?|students?))?|'?000s?|actuals?|exact|unscaled|%|bps|M|MM|Mn|B|K|users?|learners?|students?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. DAU / MAU & Paid Subscribers
  if (/\b(?:dau\s*\/\s*mau|engagement\s+stickiness|learner\s+stickiness|dau[- ]to[- ]mau)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "DAU_MAU_PCT", priority: prio };
  }
  if (/\b(?:daily\s+active\s+(?:users?|learners?)|\bdau\b)\b/i.test(lClean) && !hasPctMarker && !/\bmau\b|ratio|stickiness/i.test(l)) {
    return { key: "DAU", priority: prio };
  }
  if (/\b(?:monthly\s+active\s+(?:users?|learners?)|\bmau\b)\b/i.test(lClean) && !hasPctMarker && !/\bdau\b|ratio|stickiness/i.test(l)) {
    return { key: "MAU", priority: prio };
  }
  if (/\b(?:paid\s+(?:subscriber\s+)?conversion(?:\s+rate)?|payer\s+penetration|subscriber\s+conversion)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "PAID_CONV_PCT", priority: prio };
  }
  if (/\b(?:(?:average\s+|ending\s+|total\s+)?paid\s+(?:subscribers?|learners?|members?))\b/i.test(lClean) && !hasPctMarker && !hasPerStudent && !/\b(?:revenue|conversion|rate|cost|arpu)\b/i.test(l)) {
    return { key: "PAID_SUBS", priority: prio };
  }
  if (/\b(?:arpu|average\s+revenue\s+per\s+(?:paid\s+)?(?:subscriber|user|learner)|monthly\s+arpu|annual\s+arpu)\b/i.test(lClean) && !hasPctMarker) {
    const isExplicitCadence = /\b(?:monthly|annual|annualized|yearly)\b|\/\s*(?:mo|month|yr|year)\b/i.test(l);
    return { key: "ARPU", priority: isExplicitCadence ? 3 : prio };
  }

  // 2. Higher-Ed Student Enrollment Rollforward, Retention & Revenue per Student
  if (/\b(?:(?:student|learner|course|cohort)\s+(?:retention|persistence)(?:\s+rate)?|persistence\s+rate)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "RETENTION_PCT", priority: prio };
  }
  const enrollNoun = "(?:enrollments?|enrolled\\s+(?:students?|learners?)|students?|learners?)";
  if (new RegExp(`\\b(?:beginning|opening|starting)\\s+${enrollNoun}\\b`, "i").test(lClean) && !hasPctMarker) {
    return { key: "BEG_ENROLL", priority: prio };
  }
  if (/\b(?:new\s+(?:student\s+)?(?:starts?|enrollments?)|student\s+starts?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:cost|revenue|rate)\b/i.test(l)) {
    return { key: "NEW_STARTS", priority: prio };
  }
  if (/\b(?:graduates?|graduations?|completions?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:rate|%|cost|revenue)\b/i.test(l)) {
    return { key: "GRADUATES", priority: prio };
  }
  if (/\b(?:(?:student\s+)?(?:drops?|withdrawals?|attrition|dropouts?))\b/i.test(lClean) && !hasPctMarker && !/\b(?:rate|%|cost|revenue)\b/i.test(l)) {
    return { key: "DROPS", priority: prio };
  }
  if (
    new RegExp(`\\b(?:(?:ending|closing|total|average)?\\s*${enrollNoun})\\b`, "i").test(lClean) &&
    !hasPctMarker &&
    !hasPerStudent &&
    !/\b(?:beginning|opening|starting|new|starts?|graduates?|drops?|withdrawals?|retention|persistence|revenue|cost|tuition|per\s+|acquisition|aid)\b/i.test(lClean)
  ) {
    return { key: "END_ENROLL", priority: /\b(?:ending|closing)\b/i.test(lClean) ? 3 : prio };
  }
  if (/\b(?:(?:annual\s+|annualized\s+|tuition\s+|education\s+)?revenue\s+per\s+(?:enrolled\s+)?(?:student|enrollment|learner)|rev\s*\/\s*student)\b/i.test(l) && !hasPctMarker) {
    return { key: "REV_PER_STUDENT", priority: prio };
  }

  // 3. Title IV 90/10 Rule & Instructor / Content Revenue Share
  if (
    (/\b(?:title\s*iv\s*(?:federal\s+)?(?:aid\s*)?(?:%|pct\b|share\b|ratio\b|percentage\b)|90\s*\/\s*10\s*(?:ratio\b|percentage\b|%))/i.test(l) ||
      (/\b(?:title\s*iv|90\s*\/\s*10)\b/i.test(l) && hasPctMarker)) &&
    !hasMoneyScaleMarker &&
    !/\brevenues?\b/i.test(l)
  ) {
    return { key: "TITLE_IV_PCT", priority: prio };
  }
  if (/\b(?:title\s*iv\s+(?:federal\s+)?(?:aid\s+)?revenues?|federal\s+student\s+aid\s+revenues?)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "TITLE_IV_REV", priority: prio };
  }
  if (
    /\b(?:(?:instructor|content\s+partner|educator|university\s+partner)\s+(?:rev(?:enue)?\s+)?share(?:\s+rate|\s*%)?|content\s+rev(?:enue)?\s+share)\b/i.test(lClean) &&
    (hasPctMarker || /\b(?:rate|share)\b/i.test(lClean)) &&
    !hasMoneyScaleMarker &&
    !/\b(?:payouts?|fees?|expense|cost)\b/i.test(l)
  ) {
    return { key: "REV_SHARE_PCT", priority: prio };
  }
  if (/\b(?:(?:instructor|content\s+partner|educator|university\s+partner)\s+(?:payouts?|fees?|royalties?|rev(?:enue)?\s+share\s+(?:cost|expense)))\b/i.test(lClean) && !hasPctMarker) {
    return { key: "INSTRUCTOR_PAYOUTS", priority: prio };
  }

  // 4. Revenue Streams (Tuition, Subscription/Consumer, Enterprise/B2B, Degrees/Credentials, Other)
  if (/\b(?:tuition(?:\s+and\s+fees?)?\s+revenues?|net\s+tuition(?:\s+and\s+fees?)?)\b/i.test(lClean) && !hasPctMarker && !hasPerStudent && !/\b(?:title\s*iv|cost|deferred)\b/i.test(l)) {
    return { key: "TUITION_REV", priority: prio };
  }
  if (/\b(?:(?:consumer|subscription|learning\s+subscription)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerStudent && !/\b(?:title\s*iv|cost|deferred)\b/i.test(l)) {
    return { key: "SUB_REV", priority: prio };
  }
  if (/\b(?:(?:enterprise|b2b|coursera\s+for\s+business|udemy\s+business|campus\s+services)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerStudent) {
    return { key: "ENTERPRISE_REV", priority: prio };
  }
  if (/\b(?:(?:degrees?|credentials?|online\s+degrees?|assessment)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerStudent) {
    return { key: "DEGREES_REV", priority: prio };
  }
  if (/\b(?:(?:advertising|in[- ]app|other\s+education|other)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerStudent) {
    return { key: "OTHER_EDU_REV", priority: prio, isGeneric: true };
  }

  // 5. P&L & Student Acquisition Cost (S&M)
  if (
    /\b(?:sales\s*(?:&|and)\s*marketing|s&m|student\s+acquisition)\b/i.test(l) &&
    (hasPctMarker || /\b(?:intensity|ratio)\b|%\s*of\s*rev(?:enues?)?/i.test(l)) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "SM_INTENSITY_PCT", priority: prio, isGeneric: true };
  }
  if (/\b(?:sales\s*(?:&|and)\s*marketing(?:\s+expense)?|student\s+acquisition\s+(?:cost|spend|expense))\b/i.test(lClean) && !hasPctMarker && !hasPerStudent) {
    return { key: "SALES_MARKETING", priority: prio, isGeneric: true };
  }
  if (/\b(?:cost\s+of\s+(?:revenues?|services|instruction|education))\b/i.test(lClean) && !hasPctMarker && !hasPerStudent) {
    return { key: "COST_OF_REV", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "GROSS_MARGIN", priority: prio, isGeneric: true };
  }
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !/\bmargin\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+|operating\s+)?ebitda\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "EBITDA_MARGIN", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+|operating\s+)?ebitda)\b/i.test(lClean) && !hasPctMarker && !/\bmargin\b/i.test(l)) {
    return { key: "ADJ_EBITDA", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:total|consolidated)\s+(?:education\s+|tuition\s+|edtech\s+|net\s+)?revenues?|net\s+revenues?|total\s+revenues?)\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasPerStudent &&
    !/\b(?:cost(?:\s+of)?|margin|ratio|growth|per\s+(?:student|learner|user)|share|title\s*iv|consumer|enterprise|degrees?|subscription|tuition\s+and)\b/i.test(l)
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : isTotal ? 3 : 2, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<EduKey>([
  "DAU_MAU_PCT",
  "PAID_CONV_PCT",
  "RETENTION_PCT",
  "TITLE_IV_PCT",
  "REV_SHARE_PCT",
  "GROSS_MARGIN",
  "SM_INTENSITY_PCT",
  "EBITDA_MARGIN",
]);
const MONEY_KEYS = new Set<EduKey>([
  "SUB_REV",
  "TUITION_REV",
  "ENTERPRISE_REV",
  "DEGREES_REV",
  "OTHER_EDU_REV",
  "TOTAL_REV",
  "TITLE_IV_REV",
  "INSTRUCTOR_PAYOUTS",
  "COST_OF_REV",
  "GROSS_PROFIT",
  "SALES_MARKETING",
  "ADJ_EBITDA",
]);
const UNIT_MONEY_KEYS = new Set<EduKey>(["ARPU", "REV_PER_STUDENT"]);
const COUNT_KEYS = new Set<EduKey>(["DAU", "MAU", "PAID_SUBS", "BEG_ENROLL", "NEW_STARTS", "GRADUATES", "DROPS", "END_ENROLL"]);

const CORE_EDU_OPS_KEYS = new Set<EduKey>([
  "BEG_ENROLL",
  "NEW_STARTS",
  "GRADUATES",
  "DROPS",
  "END_ENROLL",
  "RETENTION_PCT",
  "REV_PER_STUDENT",
  "TUITION_REV",
  "DEGREES_REV",
  "TITLE_IV_REV",
  "TITLE_IV_PCT",
  "INSTRUCTOR_PAYOUTS",
  "REV_SHARE_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedEduRow;
  sectionMoneyScale: number;
  sectionUserScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonEduSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const hasCoreEdu = rows.some((r) => !r.classified.isGeneric && CORE_EDU_OPS_KEYS.has(r.classified.key));
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitEduBanner =
    /\b(?:edtech|higher\s+education|university|online\s+learning|duolingo|coursera|stride\b|k12\b|adtalem|grand\s+canyon\s+edu|laureate\s+edu|chegg|udemy|pearson|tuition|school|enrollment|courses?)\b/i.test(
      combined,
    );
  // Strictly reject unrelated industrial/financial/media sectors even if generic rows overlap!
  const isStrictOtherSector =
    /\b(?:ecpm\b|cpc\b|asc\s*926|gaming\s+bookings?|content\s+amort|tower\s+tenancy|wireless\s+churn|gmv\b|mapcs?\b|take\s+rate|tpv\b|interchange\s+fees?|tipping\s+fee|landfill|airspace|billable\s+hours?|consultant\s+utilization|crack\s+spread|mbpd\b|cet1\b|basel\s*iii|net\s+interest\s+margin|reit\b|ffo\b|asm\b|prasm\b|casm\b|medical\s+loss\s+ratio|aum\b|darts\b|revpar\b|table\s+games?\s+drop|albd\b|wafer\s+asp|fleet\s+oec|funded\s+backlog|trade\s+promotions?)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector) return true;
  // RT75-04: Soft other-sector markers (consumer streaming/gaming/audio/dating/SaaS ARR/clinical beds) reject ONLY when not unmistakably EdTech/Higher-Ed!
  const isSoftOtherSector =
    /\b(?:spotify|netflix|roblox|streaming|video\s+game|gaming\s+platform|audio\s+subscription|podcast|dating|arr\b|mrr\b|ndr\b|licensed\s+beds?)\b/i.test(
      allDataText,
    );
  if (isSoftOtherSector && !hasCoreEdu && !hasExplicitEduBanner) return true;
  // Require either unmistakable education/enrollment/Title IV/instructor keys OR explicit EdTech/higher-ed banner + DAU/MAU/Paid Subs!
  const hasEdTechSubKeys = rows.some((r) => ["DAU", "MAU", "PAID_SUBS", "DAU_MAU_PCT", "PAID_CONV_PCT", "ARPU", "SUB_REV"].includes(r.classified.key));
  if (!hasCoreEdu && !(hasExplicitEduBanner && hasEdTechSubKeys)) return true;
  return false;
}

export function runEdtechEduAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: EduAuditOptions,
): EduAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: EduAuditCheck[] = [];
  const schedule: EduPeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    addWarning("EdTech, Higher Education & Online Learning audit requires an .xlsx, .csv, or .tsv workbook.");
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional EdTech, Higher Education & Online Learning Economics",
        periodCount: 0,
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? opts.materiality
      : undefined;
  const userCcy = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;

  let workbookCurrency = userCcy ?? "USD";
  let currencyDetected = Boolean(userCcy);

  for (const sheet of input.xlsxModel.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];
    let headerLabelText = "";

    for (let r = 1; r <= Math.min(sheet.rowCount, 18); r++) {
      const found: Array<{ col: number; label: string }> = [];
      for (let c = 1; c <= Math.min(sheet.colCount, 28); c++) {
        const txt = getRowString(sheet, r, c);
        if (isPeriodHeader(txt)) found.push({ col: c, label: txt });
      }
      if (found.length >= 1) {
        headerRow = r;
        periodCols = found;
        const firstPCol = found[0]!.col;
        for (let c = 1; c < firstPCol; c++) {
          const t = getRowString(sheet, r, c);
          if (t) {
            labelCol = c;
            headerLabelText += " " + t;
            break;
          }
        }
        break;
      }
    }

    if (headerRow === -1 || periodCols.length === 0) continue;

    let bannerText = sheet.name;
    let sheetCcy: string | undefined = userCcy;
    let sheetMoneyScale: number | undefined;
    let sheetUserScale: number | undefined;

    for (let r = 1; r < headerRow; r++) {
      for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
        const txt = getRowString(sheet, r, c);
        if (!txt) continue;
        bannerText += " " + txt;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(txt);
        if (sheetUserScale === undefined) sheetUserScale = inferUserScaleFromText(txt);
        if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(txt));
      }
    }
    if (headerLabelText) {
      bannerText += " " + headerLabelText;
      if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
      if (sheetUserScale === undefined) sheetUserScale = inferUserScaleFromText(headerLabelText);
      if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(headerLabelText));
    }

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
    const baseUserScale = sheetUserScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabels: string[] = [];
    let curMoneyScale = baseMoneyScale;
    let curUserScale = baseUserScale;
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
        if (/^\s*(?:note|footnote|source)\b/i.test(label)) continue;
        const subUser = inferUserScaleFromText(label);
        const hasExplicitScale =
          new RegExp(CCY_TOK, "i").test(label) ||
          /\(\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|actuals?|exact|unscaled)\s*\)/i.test(label);
        const subMoney = hasExplicitScale ? inferMoneyScaleFromText(stripNonMoneyScaleClauses(label)) : undefined;
        const isStructuralCcy = new RegExp(`\\([^)]*${CCY_TOK}[^)]*\\)|\\bin\\s+(?:USD|EUR|GBP|CHF|CAD|AUD|INR)\\b`, "i").test(label);
        const subCcy = isStructuralCcy ? inferCurrencyFromText(label) : undefined;
        if (subUser !== undefined) curUserScale = subUser;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (!userCcy && subCcy) curSectionCcy = subCcy;
        continue;
      }

      numericDataLabels.push(label);
      const classified = classifyEduRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionUserScale: curUserScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonEduSheet(sheet.name, bannerText, extractedRows, numericDataLabels.join(" "))) continue;

    const sectionCcys = new Set(extractedRows.map((er) => er.sectionCcy).filter(Boolean));
    let finalSheetCcy = sectionCcys.size === 1 ? [...sectionCcys][0]! : resolvedSheetCcy;
    if (!sheetCcy && sectionCcys.size <= 1) {
      const ccyCounts = new Map<string, number>();
      for (const er of extractedRows) {
        const rowC = inferCurrencyFromText(er.label);
        if (rowC) ccyCounts.set(rowC, (ccyCounts.get(rowC) ?? 0) + 1);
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

    if (!currencyDetected && (sheetCcy || finalSheetCcy !== "USD")) {
      workbookCurrency = finalSheetCcy;
      currencyDetected = true;
    }

    // Uniform sheet-level whole-percent voting (RT75-12: domain-aware weighting so a single 0.8% freemium rate or 3.5% row doesn't flip whole-pct sheets!)
    let sheetWholePctVotes = 0;
    let sheetDecPctVotes = 0;
    for (const pc of periodCols) {
      for (const er of extractedRows) {
        if (!PCT_KEYS.has(er.classified.key)) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || /\bbps\b/i.test(er.label)) continue;
        const av = Math.abs(parsed.value);
        if (av > 1.5 && av <= 100) sheetWholePctVotes += 4;
        else if (av > 0 && av <= 1.0) sheetDecPctVotes += 2;
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes >= sheetDecPctVotes;

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    const expDateParts = sortedPeriodCols.map((c) => parseExplicitDateParts(c.label));
    const nonNullDates = expDateParts.filter((x): x is NonNullable<typeof x> => Boolean(x));
    const dateDeltas: number[] = [];
    for (let i = 1; i < expDateParts.length; i++) {
      const a = expDateParts[i - 1];
      const b = expDateParts[i];
      if (a && b) {
        const dd = Math.round((b.ms - a.ms) / 86_400_000);
        if (dd > 20 && dd < 400) dateDeltas.push(dd);
      }
    }
    const minExpDateDelta = dateDeltas.length > 0 ? Math.min(...dateDeltas) : undefined;
    const allSameMonthAnnual =
      dateDeltas.length > 0 &&
      dateDeltas.every((d) => d >= 350 && d <= 380) &&
      new Set(nonNullDates.map((x) => x.m)).size === 1;

    const priorEndEnrollBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: EduCellRef; scale: number }>();

    for (let pcIdx = 0; pcIdx < sortedPeriodCols.length; pcIdx++) {
      const pc = sortedPeriodCols[pcIdx]!;
      const rawPInfo = parsePeriodInfo(pc.label);
      const dp = expDateParts[pcIdx];
      let pInfo: PeriodKindInfo = rawPInfo;
      const hasExplicitPeriodPrefix = /^(?:(?:fiscal\s+)?year|twelve\s+months|three\s+months|six\s+months|nine\s+months|quarter)\s+ended\b/i.test(pc.label.trim());
      if (dp && !hasExplicitPeriodPrefix) {
        const isQuarterlyDate =
          !allSameMonthAnnual && minExpDateDelta !== undefined && minExpDateDelta >= 75 && minExpDateDelta <= 105;
        const isHalfDate =
          !allSameMonthAnnual && !isQuarterlyDate && minExpDateDelta !== undefined && minExpDateDelta >= 165 && minExpDateDelta <= 200;
        if (isQuarterlyDate) pInfo = { kind: "Q", year: dp.y, sub: Math.ceil(dp.m / 3), months: 3 };
        else if (isHalfDate) pInfo = { kind: "H", year: dp.y, sub: dp.m <= 6 ? 1 : 2, months: 6 };
      }

      interface ValEntry {
        value: number;
        ref: EduCellRef;
        priority: number;
        scale: number;
        sectionMoneyScale: number;
        ccy: string;
      }

      const vals = new Map<EduKey, ValEntry>();
      const errKeys = new Map<EduKey, { code: string; ref: EduCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: EduCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          if (!errKeys.has(er.classified.key)) errKeys.set(er.classified.key, { code: ec, ref });
          continue;
        }
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;
        const key = er.classified.key;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) {
            v = v / 10000;
          } else if (parsed.hadPercentSign) {
            v = v / 100;
          } else if (!cellHasRealPercentFmt(cell) && sheetUsesWholePct) {
            v = v / 100;
          }
        } else if (MONEY_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(er.label));
            usedScale = rowScale ?? er.sectionMoneyScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (COUNT_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferRowCountScale(er.label) ?? inferUserScaleFromText(er.label);
            usedScale = rowScale ?? er.sectionUserScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (UNIT_MONEY_KEYS.has(key)) {
          if (key === "REV_PER_STUDENT" && parsed.inlineScale === undefined) {
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? 1;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale ?? 1;
          }
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          const rowLabelCcy = inferCurrencyFromText(er.label);
          vals.set(key, {
            value: v,
            ref,
            priority: er.classified.priority,
            scale: usedScale,
            sectionMoneyScale: er.sectionMoneyScale,
            ccy: userCcy ?? parsed.currency ?? rowLabelCcy ?? er.sectionCcy,
          });
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set([...vals.values()].map((ve) => ve.ccy).filter(Boolean));
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: EduCheckUnit,
        status: EduCheckStatus,
        detail: string,
        refs: EduCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `EDU-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: periodCcy,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: EduCheckUnit, entries: ValEntry[]): boolean => {
        if (userCcy) return false;
        const ccys = [...new Set(entries.map((e) => e.ccy).filter(Boolean))];
        if (ccys.length > 1) {
          pushCheck(
            "EDU_CURRENCY_MISMATCH",
            `Cross-Currency Mismatch in ${contextLabel} (${pc.label})`,
            ccys[0]!,
            ccys.join(" vs "),
            unit,
            "FAIL",
            `${contextLabel} mixes incompatible currencies (${ccys.join(", ")}).`,
            entries.map((e) => e.ref),
          );
          return true;
        }
        return false;
      };

      for (const [k, ek] of errKeys) {
        pushCheck(
          `EDU_ERR_${k}`,
          `Formula Error in ${k} (${pc.label})`,
          "Finite numeric value",
          ek.code,
          "CURRENCY",
          "FAIL",
          `Cell ${ek.ref.sheet}!${ek.ref.address} (${ek.ref.label ?? k}) evaluated to spreadsheet error ${ek.code}.`,
          [ek.ref],
        );
      }

      const dauE = vals.get("DAU");
      const mauE = vals.get("MAU");
      const dauMauE = vals.get("DAU_MAU_PCT");
      const paidSubsE = vals.get("PAID_SUBS");
      const paidConvE = vals.get("PAID_CONV_PCT");
      const arpuE = vals.get("ARPU");
      const subRevE = vals.get("SUB_REV");
      const tuitRevE = vals.get("TUITION_REV");
      const begEnrE = vals.get("BEG_ENROLL");
      const startsE = vals.get("NEW_STARTS");
      const gradsE = vals.get("GRADUATES");
      const dropsE = vals.get("DROPS");
      const endEnrE = vals.get("END_ENROLL");
      const retPctE = vals.get("RETENTION_PCT");
      const revStuE = vals.get("REV_PER_STUDENT");
      const entRevE = vals.get("ENTERPRISE_REV");
      const degRevE = vals.get("DEGREES_REV");
      const othRevE = vals.get("OTHER_EDU_REV");
      const totRevE = vals.get("TOTAL_REV");
      const tivRevE = vals.get("TITLE_IV_REV");
      const tivPctE = vals.get("TITLE_IV_PCT");
      const instPayE = vals.get("INSTRUCTOR_PAYOUTS");
      const revShrE = vals.get("REV_SHARE_PCT");
      const corE = vals.get("COST_OF_REV");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN");
      const smE = vals.get("SALES_MARKETING");
      const smPctE = vals.get("SM_INTENSITY_PCT");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebitdaMgnE = vals.get("EBITDA_MARGIN");

      const periodMaxMoneyScale = Math.max(
        baseMoneyScale,
        ...[...vals.entries()].filter(([k]) => MONEY_KEYS.has(k)).map(([, ve]) => ve.scale),
      );
      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, periodMaxMoneyScale * 0.015);
      const localMoneyTol = (...entries: Array<ValEntry | undefined>) => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        const maxS = Math.max(baseMoneyScale, ...entries.map((e) => e?.scale ?? 1));
        return Math.max(100, maxS * 0.015);
      };
      const pctTol = 0.0025;

      // Domain guards
      let dauInv = false;
      let mauInv = false;
      let dauMauInv = false;
      let paidSubsInv = false;
      let paidConvInv = false;
      let arpuInv = false;
      let subRevInv = false;
      let tuitRevInv = false;
      let begEnrInv = false;
      let startsInv = false;
      let gradsInv = false;
      let dropsInv = false;
      let endEnrInv = false;
      let retInv = false;
      let tivRevInv = false;
      let tivPctInv = false;
      let revShrInv = false;
      let totRevInv = false;
      let gmInv = false;
      let ebitdaMgnInv = false;

      if (dauE && dauE.value < 0) {
        dauInv = true;
        pushCheck("EDU_DAU_DOMAIN_ERR", `Negative DAU (${pc.label})`, ">= 0", dauE.value, "COUNT", "FAIL", `DAU (${formatCount(dauE.value)}) cannot be negative.`, [dauE.ref]);
      }
      if (mauE && mauE.value <= 0) {
        mauInv = true;
        pushCheck("EDU_MAU_DOMAIN_ERR", `Non-Positive MAU (${pc.label})`, "> 0", mauE.value, "COUNT", "FAIL", `MAU (${formatCount(mauE.value)}) must be positive.`, [mauE.ref]);
      }
      if (dauE && !dauInv && mauE && !mauInv && dauE.value > mauE.value) {
        dauInv = true;
        pushCheck("EDU_DAU_EXCEEDS_MAU_ERR", `DAU Exceeds MAU (${pc.label})`, `<= ${formatCount(mauE.value)}`, dauE.value, "COUNT", "FAIL", `DAU (${formatCount(dauE.value)}) cannot exceed MAU (${formatCount(mauE.value)}).`, [dauE.ref, mauE.ref]);
      }
      if (dauMauE && (dauMauE.value < 0 || dauMauE.value > 1.0)) {
        dauMauInv = true;
        pushCheck("EDU_DAU_MAU_DOMAIN_ERR", `DAU/MAU Stickiness Out of Bounds (${pc.label})`, "0.00% .. 100.00%", dauMauE.value, "PERCENT", "FAIL", `DAU/MAU (${(dauMauE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [dauMauE.ref]);
      }
      if (paidSubsE && paidSubsE.value < 0) {
        paidSubsInv = true;
        pushCheck("EDU_PAID_SUBS_DOMAIN_ERR", `Negative Paid Subscribers (${pc.label})`, ">= 0", paidSubsE.value, "COUNT", "FAIL", `Paid Subscribers (${formatCount(paidSubsE.value)}) cannot be negative.`, [paidSubsE.ref]);
      }
      if (paidSubsE && !paidSubsInv && mauE && !mauInv && paidSubsE.value > mauE.value) {
        paidSubsInv = true;
        pushCheck("EDU_PAID_SUBS_EXCEEDS_MAU_ERR", `Paid Subscribers Exceed MAU (${pc.label})`, `<= ${formatCount(mauE.value)}`, paidSubsE.value, "COUNT", "FAIL", `Paid Subscribers (${formatCount(paidSubsE.value)}) cannot exceed MAU (${formatCount(mauE.value)}).`, [paidSubsE.ref, mauE.ref]);
      }
      if (paidConvE && (paidConvE.value < 0 || paidConvE.value > 1.0)) {
        paidConvInv = true;
        pushCheck("EDU_PAID_CONV_DOMAIN_ERR", `Paid Conversion Out of Bounds (${pc.label})`, "0.00% .. 100.00%", paidConvE.value, "PERCENT", "FAIL", `Paid Conversion (${(paidConvE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [paidConvE.ref]);
      }
      if (arpuE && arpuE.value < 0) {
        arpuInv = true;
        pushCheck("EDU_ARPU_DOMAIN_ERR", `Negative ARPU (${pc.label})`, ">= 0", arpuE.value, "UNIT_MONEY", "FAIL", `ARPU (${formatEduUnitMoney(arpuE.value, arpuE.ccy)}) cannot be negative.`, [arpuE.ref]);
      }
      if (subRevE && subRevE.value < 0) {
        subRevInv = true;
        pushCheck("EDU_SUB_REV_DOMAIN_ERR", `Negative Subscription Revenue (${pc.label})`, ">= 0", subRevE.value, "CURRENCY", "FAIL", `Subscription Revenue (${formatEduMoney(subRevE.value, subRevE.ccy)}) cannot be negative.`, [subRevE.ref]);
      }
      if (tuitRevE && tuitRevE.value < 0) {
        tuitRevInv = true;
        pushCheck("EDU_SUB_REV_DOMAIN_ERR", `Negative Tuition Revenue (${pc.label})`, ">= 0", tuitRevE.value, "CURRENCY", "FAIL", `Tuition Revenue (${formatEduMoney(tuitRevE.value, tuitRevE.ccy)}) cannot be negative.`, [tuitRevE.ref]);
      }
      if (begEnrE && begEnrE.value < 0) {
        begEnrInv = true;
        pushCheck("EDU_BEG_ENR_DOMAIN_ERR", `Negative Beginning Enrollments (${pc.label})`, ">= 0", begEnrE.value, "COUNT", "FAIL", `Beginning Enrollments (${formatCount(begEnrE.value)}) cannot be negative.`, [begEnrE.ref]);
      }
      if (startsE && startsE.value < 0) {
        startsInv = true;
        pushCheck("EDU_STARTS_DOMAIN_ERR", `Negative New Student Starts (${pc.label})`, ">= 0", startsE.value, "COUNT", "FAIL", `New Starts (${formatCount(startsE.value)}) cannot be negative.`, [startsE.ref]);
      }
      if (gradsE && gradsE.value < 0) {
        gradsInv = true;
        pushCheck("EDU_GRADS_DOMAIN_ERR", `Negative Graduates (${pc.label})`, ">= 0", gradsE.value, "COUNT", "FAIL", `Graduates (${formatCount(gradsE.value)}) must be reported as a non-negative count.`, [gradsE.ref]);
      }
      if (dropsE && dropsE.value < 0) {
        dropsInv = true;
        pushCheck("EDU_DROPS_DOMAIN_ERR", `Negative Student Drops (${pc.label})`, ">= 0", dropsE.value, "COUNT", "FAIL", `Student Drops (${formatCount(dropsE.value)}) must be reported as a non-negative count.`, [dropsE.ref]);
      }
      if (endEnrE && endEnrE.value < 0) {
        endEnrInv = true;
        pushCheck("EDU_END_ENR_DOMAIN_ERR", `Negative Ending Enrollments (${pc.label})`, ">= 0", endEnrE.value, "COUNT", "FAIL", `Ending Enrollments (${formatCount(endEnrE.value)}) cannot be negative.`, [endEnrE.ref]);
      }
      if (begEnrE && !begEnrInv && !gradsInv && !dropsInv && (gradsE || dropsE)) {
        const poolTotal = begEnrE.value + (startsE && !startsInv ? startsE.value : 0);
        const totalOutflow = (gradsE?.value ?? 0) + (dropsE?.value ?? 0);
        if (totalOutflow > poolTotal) {
          const outRefs: EduCellRef[] = [begEnrE.ref];
          if (startsE && !startsInv) outRefs.push(startsE.ref);
          if (gradsE) outRefs.push(gradsE.ref);
          if (dropsE) outRefs.push(dropsE.ref);
          pushCheck("EDU_OUTFLOW_EXCEEDS_POOL_ERR", `Student Outflows Exceed Available Pool (${pc.label})`, `<= ${formatCount(poolTotal)}`, totalOutflow, "COUNT", "FAIL", `Graduates + Drops (${formatCount(totalOutflow)}) exceed Beginning + Starts pool (${formatCount(poolTotal)}).`, outRefs);
        }
      }
      if (retPctE && (retPctE.value < 0 || retPctE.value > 1.0)) {
        retInv = true;
        pushCheck("EDU_RETENTION_DOMAIN_ERR", `Student Retention Out of Bounds (${pc.label})`, "0.00% .. 100.00%", retPctE.value, "PERCENT", "FAIL", `Retention Rate (${(retPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [retPctE.ref]);
      }
      if (tivRevE && tivRevE.value < 0) {
        tivRevInv = true;
        pushCheck("EDU_TITLE_IV_REV_DOMAIN_ERR", `Negative Title IV Revenue (${pc.label})`, ">= 0", tivRevE.value, "CURRENCY", "FAIL", `Title IV Federal Aid Revenue (${formatEduMoney(tivRevE.value, tivRevE.ccy)}) cannot be negative.`, [tivRevE.ref]);
      }
      if (tivPctE && (tivPctE.value < 0 || tivPctE.value > 1.0)) {
        tivPctInv = true;
        pushCheck("EDU_TITLE_IV_DOMAIN_ERR", `Title IV Share Out of Bounds (${pc.label})`, "0.00% .. 100.00%", tivPctE.value, "PERCENT", "FAIL", `Title IV Share (${(tivPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [tivPctE.ref]);
      }
      if (revShrE && (revShrE.value < 0 || revShrE.value > 1.0)) {
        revShrInv = true;
        pushCheck("EDU_REV_SHARE_DOMAIN_ERR", `Instructor Rev Share Out of Bounds (${pc.label})`, "0.00% .. 100.00%", revShrE.value, "PERCENT", "FAIL", `Instructor Rev Share (${(revShrE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [revShrE.ref]);
      }
      if (totRevE && totRevE.value < 0) {
        totRevInv = true;
        pushCheck("EDU_REV_DOMAIN_ERR", `Negative Total Revenue (${pc.label})`, ">= 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatEduMoney(totRevE.value, totRevE.ccy)}) cannot be negative.`, [totRevE.ref]);
      }
      const maxTivDenom =
        totRevE && !totRevInv && totRevE.value > 0
          ? totRevE
          : tuitRevE && !tuitRevInv && tuitRevE.value > 0
            ? tuitRevE
            : subRevE && !subRevInv && subRevE.value > 0
              ? subRevE
              : undefined;
      if (tivRevE && !tivRevInv && maxTivDenom && tivRevE.ccy === maxTivDenom.ccy && tivRevE.value > maxTivDenom.value * 1.0001) {
        tivRevInv = true;
        pushCheck("EDU_TITLE_IV_EXCEEDS_REV_ERR", `Title IV Aid Exceeds Eligible Revenue (${pc.label})`, `<= ${formatEduMoney(maxTivDenom.value, maxTivDenom.ccy)}`, tivRevE.value, "CURRENCY", "FAIL", `Title IV Aid (${formatEduMoney(tivRevE.value, tivRevE.ccy)}) cannot exceed Revenue (${formatEduMoney(maxTivDenom.value, maxTivDenom.ccy)}).`, [tivRevE.ref, maxTivDenom.ref]);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("EDU_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [gmE.ref]);
      }
      if (ebitdaMgnE && ebitdaMgnE.value > 1.0) {
        ebitdaMgnInv = true;
        pushCheck("EDU_EBITDA_MGN_DOMAIN_ERR", `Adjusted EBITDA Margin Exceeds 100% (${pc.label})`, "<= 100.00%", ebitdaMgnE.value, "PERCENT", "FAIL", `EBITDA Margin (${(ebitdaMgnE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [ebitdaMgnE.ref]);
      }

      // 1. DAU / MAU Engagement Stickiness Proof
      if (dauE && !dauInv && mauE && !mauInv && dauMauE && !dauMauInv) {
        const expStick = dauE.value / mauE.value;
        const diff = dauMauE.value - expStick;
        pushCheck(
          "EDU_DAU_MAU_PROOF",
          `Learner Engagement Stickiness (DAU / MAU) Proof (${pc.label})`,
          expStick,
          dauMauE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `DAU (${formatCount(dauE.value)}) / MAU (${formatCount(mauE.value)}) = ${(expStick * 100).toFixed(2)}% vs reported ${(dauMauE.value * 100).toFixed(2)}%.`,
          [dauE.ref, mauE.ref, dauMauE.ref],
          diff,
        );
      }

      // 2. Paid Subscriber Conversion Proof
      if (paidSubsE && !paidSubsInv && mauE && !mauInv && paidConvE && !paidConvInv) {
        const expConv = paidSubsE.value / mauE.value;
        const diff = paidConvE.value - expConv;
        pushCheck(
          "EDU_PAID_CONV_PROOF",
          `Paid Subscriber Conversion (Paid Subs / MAU) Proof (${pc.label})`,
          expConv,
          paidConvE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Paid Subscribers (${formatCount(paidSubsE.value)}) / MAU (${formatCount(mauE.value)}) = ${(expConv * 100).toFixed(2)}% vs reported ${(paidConvE.value * 100).toFixed(2)}%.`,
          [paidSubsE.ref, mauE.ref, paidConvE.ref],
          diff,
        );
      }

      // 3. Subscription Revenue Proof: Paid Subs × ARPU (RT75-05, RT75-09, RT75-14, RT75-18!)
      const subTargetE = subRevE && !subRevInv ? subRevE : tuitRevE && !tuitRevInv ? tuitRevE : undefined;
      if (paidSubsE && !paidSubsInv && arpuE && !arpuInv && subTargetE) {
        if (!hasCurrencyMismatch("Subscription Revenue", "CURRENCY", [arpuE, subTargetE])) {
          const isExplicitMonthly = /\bmonthly\b|\/\s*(?:mo|month)\b/i.test(arpuE.ref.label ?? "");
          const isExplicitAnnual = !isExplicitMonthly && /\b(?:annual|annualized|yearly)\b|\/\s*(?:yr|year)\b/i.test(arpuE.ref.label ?? "");
          const isSingleQuarterEndDate =
            Boolean(dp) && !hasExplicitPeriodPrefix && dateDeltas.length === 0 && (dp!.m === 3 || dp!.m === 6 || dp!.m === 9);
          let effMonths = pInfo.months;
          const monthlyExpFull = paidSubsE.value * arpuE.value * pInfo.months;
          const monthlyExpQ = paidSubsE.value * arpuE.value * 3;
          const annualExp = paidSubsE.value * arpuE.value * (pInfo.months / 12);
          const periodExp = paidSubsE.value * arpuE.value;

          let expSub: number;
          let usedMonthlyMult = false;
          let usedAnnualFrac = false;
          if (isExplicitMonthly) {
            if (
              isSingleQuarterEndDate &&
              Math.abs(subTargetE.value - monthlyExpQ) < Math.abs(subTargetE.value - monthlyExpFull) &&
              Math.abs(subTargetE.value - monthlyExpQ) <= Math.max(localMoneyTol(subTargetE), 0.005 * Math.abs(monthlyExpQ))
            ) {
              effMonths = 3;
              expSub = monthlyExpQ;
            } else {
              expSub = monthlyExpFull;
            }
            usedMonthlyMult = true;
          } else if (isExplicitAnnual) {
            expSub = annualExp;
            usedAnnualFrac = pInfo.months !== 12;
          } else if (Math.abs(subTargetE.value - monthlyExpFull) < Math.abs(subTargetE.value - periodExp)) {
            expSub = monthlyExpFull;
            usedMonthlyMult = true;
          } else {
            expSub = periodExp;
          }

          const diff = subTargetE.value - expSub;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(subTargetE), 0.005 * Math.max(Math.abs(expSub), Math.abs(subTargetE.value)));
          // RT75-09: Detect unlabeled user-count scale mismatch matching baseMoneyScale (e.g. Paid Subs = 9.5 on "$ in millions" sheet)!
          const hasExplicitUserUnit = /\(\s*(?:in\s+)?(?:actuals?|exact|unscaled|billions?|millions?|thousands?|'?000s?|bn|mm|mn|[BMK])\s*\)/i.test(paidSubsE.ref.label ?? "");
          if (
            Math.abs(diff) > tol &&
            paidSubsE.scale === 1 &&
            !hasExplicitUserUnit &&
            baseMoneyScale > 1 &&
            expSub > 0 &&
            Math.abs(subTargetE.value - expSub * baseMoneyScale) <= Math.max(tol, 0.005 * Math.abs(subTargetE.value))
          ) {
            pushCheck(
              "EDU_USER_SCALE_AMBIGUITY",
              `Unlabeled Subscriber Count Scale Ambiguity (${pc.label})`,
              `Explicit user unit (e.g. "(millions)" or "(actuals)")`,
              paidSubsE.value,
              "COUNT",
              "WARNING",
              `Paid Subscribers (${paidSubsE.value}) appears to use the sheet's ${baseMoneyScale.toLocaleString("en-US")}× scale without an explicit user-scale header; add "(millions)" / "(thousands)" or "(actuals)" to verify Subscription Revenue (${formatEduMoney(subTargetE.value, subTargetE.ccy)}).`,
              [paidSubsE.ref, arpuE.ref, subTargetE.ref],
            );
          } else {
            const multTag = usedMonthlyMult ? ` × ${effMonths}m` : usedAnnualFrac ? ` × ${pInfo.months}/12` : "";
            pushCheck(
              "EDU_SUB_REV_PROOF",
              `Subscription Revenue (Paid Subs × ARPU) Proof (${pc.label})`,
              expSub,
              subTargetE.value,
              "CURRENCY",
              Math.abs(diff) <= tol ? "PASS" : "FAIL",
              `Paid Subs (${formatCount(paidSubsE.value)}) × ARPU (${formatEduUnitMoney(arpuE.value, subTargetE.ccy)})${multTag} = ${formatEduMoney(expSub, subTargetE.ccy)} vs reported ${formatEduMoney(subTargetE.value, subTargetE.ccy)}.`,
              [paidSubsE.ref, arpuE.ref, subTargetE.ref],
              diff,
            );
          }
        }
      }

      // 4. Student Enrollment Rollforward Proof: Beg + Starts − Graduates − Drops = Ending
      if (begEnrE && !begEnrInv && startsE && !startsInv && (gradsE || dropsE) && !gradsInv && !dropsInv && endEnrE && !endEnrInv) {
        const gMag = gradsE ? gradsE.value : 0;
        const dMag = dropsE ? dropsE.value : 0;
        const expEnd = begEnrE.value + startsE.value - gMag - dMag;
        const diff = endEnrE.value - expEnd;
        const maxScale = Math.max(begEnrE.scale, startsE.scale, endEnrE.scale);
        const tol = maxScale === 1 ? (userMat !== undefined ? Math.min(userMat, 1) : 1) : Math.max(5, maxScale * 0.015);
        const refs: EduCellRef[] = [begEnrE.ref, startsE.ref];
        if (gradsE) refs.push(gradsE.ref);
        if (dropsE) refs.push(dropsE.ref);
        refs.push(endEnrE.ref);
        pushCheck(
          "EDU_ENROLL_ROLLFORWARD_PROOF",
          `Student Enrollment Rollforward Proof (${pc.label})`,
          expEnd,
          endEnrE.value,
          "COUNT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Beg (${formatCount(begEnrE.value)}) + Starts (${formatCount(startsE.value)})${gradsE ? ` − Grads (${formatCount(gMag)})` : ""}${dropsE ? ` − Drops (${formatCount(dMag)})` : ""} = ${formatCount(expEnd)} vs Ending ${formatCount(endEnrE.value)}.`,
          refs,
          diff,
        );
      }

      // 5. Series-Grouped Enrollment Carryforward Proof
      const seriesKey = pInfo.kind;
      const priorEnr = priorEndEnrollBySeries.get(seriesKey);
      if (begEnrE && !begEnrInv && priorEnr && areConsecutivePeriods(priorEnr.pInfo, pInfo)) {
        const diff = begEnrE.value - priorEnr.val;
        const maxScale = Math.max(priorEnr.scale, begEnrE.scale);
        const tol = maxScale === 1 ? (userMat !== undefined ? Math.min(userMat, 1) : 1) : Math.max(5, maxScale * 0.015);
        pushCheck(
          "EDU_ENROLL_CARRYFORWARD_PROOF",
          `Enrollment Carryforward (${priorEnr.period} -> ${pc.label})`,
          priorEnr.val,
          begEnrE.value,
          "COUNT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `${priorEnr.period} Ending Enrollments (${formatCount(priorEnr.val)}) vs ${pc.label} Beginning (${formatCount(begEnrE.value)}).`,
          [priorEnr.ref, begEnrE.ref],
          diff,
        );
      }
      if (endEnrE && !endEnrInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndEnrollBySeries.set(seriesKey, { period: pc.label, pInfo, val: endEnrE.value, ref: endEnrE.ref, scale: endEnrE.scale });
      }

      // 6. Student Persistence / Retention Rate Proof (RT75-06: no 0-clamp hiding >100% drops, supports IPEDS grad-excluded cohort, exact refs!)
      if (begEnrE && !begEnrInv && begEnrE.value > 0 && dropsE && !dropsInv && retPctE && !retInv) {
        const dMag = dropsE.value;
        const retCands: Array<{ val: number; refs: EduCellRef[]; basis: string }> = [
          { val: 1 - dMag / begEnrE.value, refs: [begEnrE.ref, dropsE.ref, retPctE.ref], basis: "Beginning Base" },
        ];
        if (startsE && !startsInv && begEnrE.value + startsE.value > 0) {
          retCands.push({
            val: 1 - dMag / (begEnrE.value + startsE.value),
            refs: [begEnrE.ref, startsE.ref, dropsE.ref, retPctE.ref],
            basis: "Beg + Starts Pool",
          });
        }
        if (gradsE && !gradsInv && begEnrE.value > gradsE.value) {
          retCands.push({
            val: (begEnrE.value - dMag - gradsE.value) / (begEnrE.value - gradsE.value),
            refs: [begEnrE.ref, gradsE.ref, dropsE.ref, retPctE.ref],
            basis: "IPEDS Non-Grad Cohort",
          });
        }
        let bestRet = retCands[0]!;
        for (const c of retCands) {
          if (Math.abs(retPctE.value - c.val) < Math.abs(retPctE.value - bestRet.val)) bestRet = c;
        }
        const diff = retPctE.value - bestRet.val;
        pushCheck(
          "EDU_RETENTION_PROOF",
          `Student Persistence / Retention Rate Proof (${pc.label})`,
          bestRet.val,
          retPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `1 − Drops (${formatCount(dMag)}) / ${bestRet.basis} = ${(bestRet.val * 100).toFixed(2)}% vs reported ${(retPctE.value * 100).toFixed(2)}%.`,
          bestRet.refs,
          diff,
        );
      }

      // 7. Revenue per Enrolled Student Proof (RT75-08: do NOT rescale explicit unit-money labels!)
      const enrCands: Array<{ denom: number; refs: EduCellRef[] }> = [];
      if (begEnrE && !begEnrInv && endEnrE && !endEnrInv && begEnrE.value + endEnrE.value > 0) {
        enrCands.push({ denom: (begEnrE.value + endEnrE.value) / 2, refs: [begEnrE.ref, endEnrE.ref] });
      }
      if (endEnrE && !endEnrInv && endEnrE.value > 0) {
        enrCands.push({ denom: endEnrE.value, refs: [endEnrE.ref] });
      }
      const revForStu = totRevE && !totRevInv ? totRevE : tuitRevE && !tuitRevInv ? tuitRevE : subRevE && !subRevInv ? subRevE : undefined;
      let effRevPerStudent = revStuE?.value;
      if (revForStu && enrCands.length > 0 && revStuE) {
        if (!hasCurrencyMismatch("Revenue per Student", "UNIT_MONEY", [revForStu, revStuE])) {
          let actRps = revStuE.value;
          const findBest = (target: number) => {
            let bExp = 0;
            let bDen = enrCands[0]!.denom;
            let bRefs = enrCands[0]!.refs;
            let bDiff = Infinity;
            for (const c of enrCands) {
              const raw = revForStu.value / c.denom;
              const ann = pInfo.months < 12 ? raw * (12 / pInfo.months) : raw;
              for (const exp of pInfo.months < 12 ? [ann, raw] : [raw]) {
                const d = Math.abs(target - exp);
                if (d < bDiff) {
                  bDiff = d;
                  bExp = exp;
                  bDen = c.denom;
                  bRefs = c.refs;
                }
              }
            }
            return { bExp, bDen, bRefs, bDiff };
          };
          let best = findBest(actRps);
          const hasExplicitUnitMarker = /\(\s*[$€£¥₹₩]|\/\s*(?:student|learner|enrollment)|actuals?|exact|unscaled/i.test(revStuE.ref.label ?? "");
          if (revStuE.scale === 1 && !hasExplicitUnitMarker && best.bDiff > Math.max(50, 0.01 * best.bExp)) {
            for (const s of [...new Set([revStuE.sectionMoneyScale, baseMoneyScale, periodMaxMoneyScale].filter((x) => x > 1))]) {
              const sBest = findBest(actRps * s);
              if (sBest.bDiff <= Math.max(50, 0.01 * sBest.bExp)) {
                actRps = actRps * s;
                effRevPerStudent = actRps;
                best = sBest;
                break;
              }
            }
          }
          const diff = actRps - best.bExp;
          const tol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(50, 0.01 * Math.max(Math.abs(best.bExp), Math.abs(actRps)));
          pushCheck(
            "EDU_REV_PER_STUDENT_PROOF",
            `Revenue per Enrolled Student Proof (${pc.label})`,
            best.bExp,
            actRps,
            "UNIT_MONEY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Revenue (${formatEduMoney(revForStu.value, revForStu.ccy)}) / Students (${formatCount(best.bDen)}) = ${formatEduUnitMoney(best.bExp, revForStu.ccy)} vs reported ${formatEduUnitMoney(actRps, revForStu.ccy)}.`,
            [revForStu.ref, ...best.bRefs, revStuE.ref],
            diff,
          );
        }
      }

      // 8. Total Revenue Mix Bridge Proof (RT75-10: supports BOTH Tuition & Subscription streams without collision!)
      const mixStreams = [tuitRevE, subRevE, entRevE, degRevE, othRevE].filter((x): x is ValEntry => Boolean(x));
      if (mixStreams.length >= 2 && totRevE && !totRevInv) {
        if (!hasCurrencyMismatch("Education Revenue Mix Bridge", "CURRENCY", [...mixStreams, totRevE])) {
          const sumMix = mixStreams.reduce((acc, x) => acc + x.value, 0);
          const diff = totRevE.value - sumMix;
          const tol = localMoneyTol(...mixStreams, totRevE);
          pushCheck(
            "EDU_REV_MIX_PROOF",
            `Education Revenue Mix Bridge Proof (${pc.label})`,
            sumMix,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of ${mixStreams.length} Education Revenue Streams = ${formatEduMoney(sumMix, totRevE.ccy)} vs Total Revenue ${formatEduMoney(totRevE.value, totRevE.ccy)}.`,
            [...mixStreams.map((x) => x.ref), totRevE.ref],
            diff,
          );
        }
      }

      // 9. Instructor / Content Partner Revenue Share Proof
      if (instPayE && totRevE && !totRevInv && totRevE.value > 0 && revShrE && !revShrInv) {
        if (!hasCurrencyMismatch("Instructor Revenue Share", "PERCENT", [instPayE, totRevE])) {
          const expShr = Math.abs(instPayE.value) / totRevE.value;
          const diff = revShrE.value - expShr;
          pushCheck(
            "EDU_REV_SHARE_PROOF",
            `Instructor / Content Partner Revenue Share Proof (${pc.label})`,
            expShr,
            revShrE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Instructor Payouts (${formatEduMoney(Math.abs(instPayE.value), totRevE.ccy)}) / Revenue (${formatEduMoney(totRevE.value, totRevE.ccy)}) = ${(expShr * 100).toFixed(2)}% vs reported ${(revShrE.value * 100).toFixed(2)}%.`,
            [instPayE.ref, totRevE.ref, revShrE.ref],
            diff,
          );
        }
      }

      // 10. Title IV Federal Aid Share Proof (90/10 Rule — RT75-07: accepts statutory Tuition basis per 34 CFR § 668.28 OR Total Revenue!)
      const tivDenomCands: ValEntry[] = [];
      if (tuitRevE && !tuitRevInv && tuitRevE.value > 0) tivDenomCands.push(tuitRevE);
      if (totRevE && !totRevInv && totRevE.value > 0) tivDenomCands.push(totRevE);
      if (tivDenomCands.length === 0 && subRevE && !subRevInv && subRevE.value > 0) tivDenomCands.push(subRevE);
      let tivDenom = tivDenomCands[0];
      if (tivRevE && !tivRevInv && tivDenomCands.length > 0 && tivPctE && !tivPctInv) {
        // Pick matching denominator (statutory Tuition basis vs Total Revenue)
        let bestDenom = tivDenomCands[0]!;
        let bestDiff = Infinity;
        for (const d of tivDenomCands) {
          if (d.ccy !== tivRevE.ccy) continue;
          const candPct = tivRevE.value / d.value;
          const dd = Math.abs(tivPctE.value - candPct);
          if (dd < bestDiff) {
            bestDiff = dd;
            bestDenom = d;
          }
        }
        tivDenom = bestDenom;
        if (!hasCurrencyMismatch("Title IV 90/10 Share", "PERCENT", [tivRevE, tivDenom])) {
          const expTiv = tivRevE.value / tivDenom.value;
          const diff = tivPctE.value - expTiv;
          const basisLabel = tivDenom === tuitRevE ? "Eligible Tuition Revenue" : "Total Revenue";
          pushCheck(
            "EDU_TITLE_IV_PCT_PROOF",
            `US DoE 90/10 Rule Title IV Aid Share Proof (${pc.label})`,
            expTiv,
            tivPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Title IV Aid (${formatEduMoney(tivRevE.value, tivDenom.ccy)}) / ${basisLabel} (${formatEduMoney(tivDenom.value, tivDenom.ccy)}) = ${(expTiv * 100).toFixed(2)}% vs reported ${(tivPctE.value * 100).toFixed(2)}%.`,
            [tivRevE.ref, tivDenom.ref, tivPctE.ref],
            diff,
          );
        }
      }

      // 11. S&M / Student Acquisition Intensity Proof
      if (smE && totRevE && !totRevInv && totRevE.value > 0 && smPctE) {
        if (!hasCurrencyMismatch("S&M Student Acquisition Intensity", "PERCENT", [smE, totRevE])) {
          const expSm = Math.abs(smE.value) / totRevE.value;
          const diff = smPctE.value - expSm;
          pushCheck(
            "EDU_SM_INTENSITY_PROOF",
            `S&M / Student Acquisition Intensity Proof (${pc.label})`,
            expSm,
            smPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `S&M (${formatEduMoney(Math.abs(smE.value), totRevE.ccy)}) / Revenue (${formatEduMoney(totRevE.value, totRevE.ccy)}) = ${(expSm * 100).toFixed(2)}% vs reported ${(smPctE.value * 100).toFixed(2)}%.`,
            [smE.ref, totRevE.ref, smPctE.ref],
            diff,
          );
        }
      }

      // 12. Gross Profit, Gross Margin & Adjusted EBITDA Margin Proofs
      if (totRevE && !totRevInv && corE && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, corE, gpE])) {
          const expGp = totRevE.value - Math.abs(corE.value);
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, corE, gpE);
          pushCheck(
            "EDU_GROSS_PROFIT_PROOF",
            `Gross Profit Bridge Proof (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatEduMoney(totRevE.value, totRevE.ccy)}) − Cost of Revenue (${formatEduMoney(Math.abs(corE.value), totRevE.ccy)}) = ${formatEduMoney(expGp, totRevE.ccy)} vs reported ${formatEduMoney(gpE.value, totRevE.ccy)}.`,
            [totRevE.ref, corE.ref, gpE.ref],
            diff,
          );
        }
      }
      if (gpE && totRevE && !totRevInv && totRevE.value > 0 && gmE && !gmInv) {
        if (!hasCurrencyMismatch("Gross Margin", "PERCENT", [gpE, totRevE])) {
          const expGm = gpE.value / totRevE.value;
          const diff = gmE.value - expGm;
          pushCheck(
            "EDU_GROSS_MARGIN_PROOF",
            `Gross Margin (%) Proof (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatEduMoney(gpE.value, totRevE.ccy)}) / Revenue (${formatEduMoney(totRevE.value, totRevE.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            [gpE.ref, totRevE.ref, gmE.ref],
            diff,
          );
        }
      }
      if (ebitdaE && totRevE && !totRevInv && totRevE.value > 0 && ebitdaMgnE && !ebitdaMgnInv) {
        if (!hasCurrencyMismatch("Adjusted EBITDA Margin", "PERCENT", [ebitdaE, totRevE])) {
          const expEm = ebitdaE.value / totRevE.value;
          const diff = ebitdaMgnE.value - expEm;
          pushCheck(
            "EDU_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin (%) Proof (${pc.label})`,
            expEm,
            ebitdaMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Adjusted EBITDA (${formatEduMoney(ebitdaE.value, totRevE.ccy)}) / Revenue (${formatEduMoney(totRevE.value, totRevE.ccy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
            diff,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      const effDauMau =
        mauE && mauInv
          ? undefined
          : dauMauE && !dauMauInv
            ? dauMauE.value
            : dauE && !dauInv && mauE && !mauInv
              ? dauE.value / mauE.value
              : undefined;
      if (effDauMau !== undefined && effDauMau < 0.20) {
        const refs = dauMauE && !dauMauInv ? [dauMauE.ref] : [dauE!.ref, mauE!.ref];
        pushCheck(
          "EDU_WATCH_LOW_STICKINESS",
          `Low Learner Habit Stickiness Watch (DAU/MAU < 20%) (${pc.label})`,
          ">= 20.00%",
          effDauMau,
          "PERCENT",
          "WARNING",
          `DAU/MAU (${(effDauMau * 100).toFixed(2)}%) is below 20.0% — weak daily learning engagement.`,
          refs,
        );
      }

      const effRet =
        retPctE && !retInv
          ? retPctE.value
          : begEnrE && !begEnrInv && begEnrE.value > 0 && dropsE && !dropsInv
            ? startsE && !startsInv && begEnrE.value + startsE.value > 0
              ? 1 - dropsE.value / (begEnrE.value + startsE.value)
              : 1 - dropsE.value / begEnrE.value
            : undefined;
      if (effRet !== undefined && effRet >= 0 && effRet < 0.75) {
        const refs =
          retPctE && !retInv
            ? [retPctE.ref]
            : startsE && !startsInv
              ? [begEnrE!.ref, startsE.ref, dropsE!.ref]
              : [begEnrE!.ref, dropsE!.ref];
        pushCheck(
          "EDU_WATCH_LOW_RETENTION",
          `Low Student Persistence / Retention Watch (< 75%) (${pc.label})`,
          ">= 75.00%",
          effRet,
          "PERCENT",
          "WARNING",
          `Student Retention (${(effRet * 100).toFixed(2)}%) is below 75.0% — elevated student withdrawal churn.`,
          refs,
        );
      }

      const effTiv =
        tivPctE && !tivPctInv
          ? tivPctE.value
          : tivRevE && !tivRevInv && tivDenom && tivRevE.ccy === tivDenom.ccy
            ? tivRevE.value / tivDenom.value
            : undefined;
      if (effTiv !== undefined && effTiv > 0.85 && effTiv <= 1.0) {
        const refs = tivPctE && !tivPctInv ? [tivPctE.ref] : [tivRevE!.ref, tivDenom!.ref];
        pushCheck(
          "EDU_WATCH_HIGH_TITLE_IV",
          `US DoE 90/10 Rule Title IV Ceiling Proximity Watch (> 85%) (${pc.label})`,
          "<= 85.00%",
          effTiv,
          "PERCENT",
          "WARNING",
          `Title IV Federal Aid (${(effTiv * 100).toFixed(2)}%) exceeds 85.0% — approaching statutory 90% eligibility cap.`,
          refs,
        );
      }

      const effSm = smPctE ? smPctE.value : smE && totRevE && !totRevInv && totRevE.value > 0 ? Math.abs(smE.value) / totRevE.value : undefined;
      if (effSm !== undefined && effSm > 0.35) {
        const refs = smPctE ? [smPctE.ref] : [smE!.ref, totRevE!.ref];
        pushCheck(
          "EDU_WATCH_HIGH_SM_INTENSITY",
          `Elevated Student Acquisition / S&M Intensity Watch (> 35%) (${pc.label})`,
          "<= 35.00%",
          effSm,
          "PERCENT",
          "WARNING",
          `S&M Intensity (${(effSm * 100).toFixed(2)}%) exceeds 35.0% of Revenue — monitor CAC payback.`,
          refs,
        );
      }

      const effGm = gmE && !gmInv ? gmE.value : gpE && totRevE && !totRevInv && totRevE.value > 0 ? gpE.value / totRevE.value : undefined;
      const effEm = ebitdaMgnE && !ebitdaMgnInv ? ebitdaMgnE.value : ebitdaE && totRevE && !totRevInv && totRevE.value > 0 ? ebitdaE.value / totRevE.value : undefined;
      const isHigherEdCampus = Boolean(begEnrE || endEnrE || tivRevE || tivPctE);
      const gmFloor = isHigherEdCampus ? 0.35 : 0.50;
      const gmTrig = effGm !== undefined && effGm < gmFloor;
      const emTrig = effEm !== undefined && effEm < 0.12;
      if (gmTrig || emTrig) {
        const refs: EduCellRef[] = [];
        const addR = (r: EduCellRef) => {
          if (!refs.some((x) => x.sheet === r.sheet && x.address === r.address)) refs.push(r);
        };
        if (gmTrig) {
          if (gmE) addR(gmE.ref);
          else {
            addR(gpE!.ref);
            addR(totRevE!.ref);
          }
        }
        if (emTrig) {
          if (ebitdaMgnE) addR(ebitdaMgnE.ref);
          else {
            addR(ebitdaE!.ref);
            addR(totRevE!.ref);
          }
        }
        const parts: string[] = [];
        if (gmTrig) parts.push(`Gross Margin (${(effGm! * 100).toFixed(2)}%) < ${(gmFloor * 100).toFixed(0)}% ${isHigherEdCampus ? "higher-ed" : "EdTech"} floor`);
        if (emTrig) parts.push(`Adjusted EBITDA Margin (${(effEm! * 100).toFixed(2)}%) < 12.0% floor`);
        pushCheck(
          "EDU_WATCH_THIN_MARGIN",
          `Thin EdTech / Higher-Ed Margin Watch (${pc.label})`,
          gmTrig && emTrig ? `>= ${(gmFloor * 100).toFixed(0)}% GM & >= 12% EBITDA` : gmTrig ? `>= ${(gmFloor * 100).toFixed(0)}% GM` : ">= 12.00% EBITDA",
          gmTrig ? effGm! : effEm!,
          "PERCENT",
          "WARNING",
          `${parts.join("; ")}.`,
          refs,
        );
      }

      const effPaidConv = paidConvE && !paidConvInv ? paidConvE.value : paidSubsE && !paidSubsInv && mauE && !mauInv ? paidSubsE.value / mauE.value : undefined;
      const effRevShr = revShrE && !revShrInv ? revShrE.value : instPayE && totRevE && !totRevInv && totRevE.value > 0 ? Math.abs(instPayE.value) / totRevE.value : undefined;

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        dau: dauE?.value,
        mau: mauE?.value,
        dauMauPct: effDauMau,
        paidSubscribers: paidSubsE?.value,
        paidConversionPct: effPaidConv,
        arpu: arpuE?.value,
        subscriptionRevenue: subRevE?.value ?? tuitRevE?.value,
        begEnrollments: begEnrE?.value,
        newStarts: startsE?.value,
        graduates: gradsE?.value,
        drops: dropsE?.value,
        endEnrollments: endEnrE?.value,
        retentionRatePct: effRet,
        revPerStudent: effRevPerStudent,
        enterpriseRevenue: entRevE?.value,
        degreesRevenue: degRevE?.value,
        otherEduRevenue: othRevE?.value,
        totalRevenue: totRevE?.value,
        titleIvRevenue: tivRevE?.value,
        titleIvPct: effTiv,
        instructorPayouts: instPayE?.value,
        revSharePct: effRevShr,
        costOfRevenue: corE?.value,
        grossProfit: gpE?.value,
        grossMarginPct: effGm,
        salesMarketing: smE?.value,
        smIntensityPct: effSm,
        adjEbitda: ebitdaE?.value,
        ebitdaMarginPct: effEm,
        moneyTol,
      });
    }
  }

  let passCount = 0;
  let warningCount = 0;
  let failCount = 0;
  for (const c of checks) {
    if (c.status === "PASS") passCount++;
    else if (c.status === "WARNING") warningCount++;
    else failCount++;
  }

  const overallStatus: EduAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatestRow = <K extends keyof EduPeriodSchedule>(k: K): EduPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const rpsRow = pickLatestRow("revPerStudent");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional EdTech, Higher Education & Online Learning Economics",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestDauMauPct: pickLatestRow("dauMauPct")?.dauMauPct,
      latestPaidConversionPct: pickLatestRow("paidConversionPct")?.paidConversionPct,
      latestEnrollments: pickLatestRow("endEnrollments")?.endEnrollments,
      latestRetentionPct: pickLatestRow("retentionRatePct")?.retentionRatePct,
      latestRevPerStudent: rpsRow?.revPerStudent,
      latestRevPerStudentCurrency: rpsRow?.currency,
      latestTitleIvPct: pickLatestRow("titleIvPct")?.titleIvPct,
      latestGrossMarginPct: pickLatestRow("grossMarginPct")?.grossMarginPct,
      latestEbitdaMarginPct: pickLatestRow("ebitdaMarginPct")?.ebitdaMarginPct,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildEdtechEduAuditMemoMarkdown(
  report: EduAuditReport,
  meta?: EngagementMetadata,
): string {
  const esc = (s: string) =>
    s
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/`/g, "\\`")
      .trim();
  const ccy = report.metrics.latestCurrency ?? report.currency;
  const lines: string[] = [
    `# Crossfoot Institutional EdTech, Higher Education & Online Learning Audit Memo`,
    ``,
    `- **Client / Source:** ${meta?.clientName ? esc(meta.clientName) : esc(report.sourceName)}`,
    ...(meta?.engagementPeriod ? [`- **Period:** ${esc(meta.engagementPeriod)}`] : []),
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestDauMauPct !== undefined) lines.push(`- **Latest DAU/MAU Stickiness:** ${(report.metrics.latestDauMauPct * 100).toFixed(2)}%`);
  if (report.metrics.latestPaidConversionPct !== undefined) lines.push(`- **Latest Paid Conversion:** ${(report.metrics.latestPaidConversionPct * 100).toFixed(2)}%`);
  if (report.metrics.latestEnrollments !== undefined) lines.push(`- **Latest Ending Enrollments:** ${formatCount(report.metrics.latestEnrollments)}`);
  if (report.metrics.latestRetentionPct !== undefined) lines.push(`- **Latest Student Retention:** ${(report.metrics.latestRetentionPct * 100).toFixed(2)}%`);
  if (report.metrics.latestRevPerStudent !== undefined) {
    lines.push(`- **Latest Revenue per Student:** ${formatEduUnitMoney(report.metrics.latestRevPerStudent, report.metrics.latestRevPerStudentCurrency ?? ccy)}`);
  }
  if (report.metrics.latestTitleIvPct !== undefined) lines.push(`- **Latest Title IV Aid Share (90/10):** ${(report.metrics.latestTitleIvPct * 100).toFixed(2)}%`);
  if (report.metrics.latestGrossMarginPct !== undefined) lines.push(`- **Latest Gross Margin:** ${(report.metrics.latestGrossMarginPct * 100).toFixed(2)}%`);
  if (report.metrics.latestEbitdaMarginPct !== undefined) lines.push(`- **Latest Adjusted EBITDA Margin:** ${(report.metrics.latestEbitdaMarginPct * 100).toFixed(2)}%`);
  if (report.warnings.length > 0) {
    lines.push(``, `## Audit Notices & Warnings`);
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }

  lines.push(``, `## Audit Checks`);
  if (report.checks.length === 0) {
    lines.push(`_No EdTech, higher education, or online learning schedules detected in workbook._`);
  } else {
    lines.push(`| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`);
    lines.push(`| --- | --- | --- | --- | --- | --- | --- | --- |`);
    const fmt = (v: number | string, u: EduCheckUnit, c: string) => {
      if (typeof v !== "number") return esc(String(v));
      if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
      if (u === "UNIT_MONEY") return formatEduUnitMoney(v, c);
      if (u === "COUNT") return formatCount(v);
      return formatEduMoney(v, c);
    };
    for (const c of report.checks) {
      const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
      lines.push(
        `| ${c.id} | ${esc(c.period)} | ${esc(c.label)} | ${fmt(c.expected, c.unit, c.currency)} | ${fmt(c.actual, c.unit, c.currency)} | ${esc(cells)} | **${c.status}** | ${esc(c.detail)} |`,
      );
    }
  }

  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload EdTech & higher-education economics verifier)._`);
  return lines.join("\n");
}

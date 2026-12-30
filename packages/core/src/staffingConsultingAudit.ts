/**
 * Crossfoot v8.3.0 — Commercial Engine #61:
 * Institutional Professional Services, IT Consulting, Management Advisory, Staffing & Outsourcing Economics Audit Engine.
 *
 * Audits Accenture, Cognizant, Infosys, TCS, EPAM, FTI Consulting, Huron, Robert Half, ManpowerGroup & Randstad:
 *  1. Billable Hours Proof: Billable Headcount × Available Hours/FTE × Utilization (%) = Total Billable Hours (`PRO_BILLABLE_HOURS_PROOF`)
 *  2. Time & Materials Fee Revenue Proof: Total Billable Hours × Realized Bill Rate ($/hr) = Fee / Consulting Revenue (`PRO_BILLING_REV_PROOF`)
 *  3. Revenue per Employee / FTE Proof: Total Revenue / Headcount = Annualized Revenue per FTE (`PRO_REV_PER_FTE_PROOF`)
 *  4. Staffing Hourly Bill-to-Pay Spread Proof: Bill Rate − Pay Rate = Hourly Spread ($/hr) (`PRO_HOURLY_SPREAD_PROOF`)
 *  5. Staffing Bill-to-Pay Gross Margin Proof: (Bill Rate − Pay Rate) / Bill Rate = Staffing Gross Margin (%) (`PRO_BILL_PAY_MARGIN_PROOF`)
 *  6. Consultant / Employee Headcount Rollforward Proof: Beginning + Hires − Attrition = Ending Headcount (`PRO_HEADCOUNT_ROLLFORWARD_PROOF`)
 *  7. Series-Grouped Headcount Carryforward Proof: Prior Ending Headcount = Current Beginning Headcount (`PRO_HEADCOUNT_CARRYFORWARD_PROOF`)
 *  8. Annualized Attrition Rate Proof: Attrition / Average (or Beginning) Headcount = Attrition Rate (%) (`PRO_ATTRITION_RATE_PROOF`)
 *  9. Consulting Book-to-Bill Proof: New Bookings / Revenue = Book-to-Bill Ratio (`PRO_BOOK_TO_BILL_PROOF`)
 * 10. Backlog Coverage Proof: Ending Backlog / Monthly Revenue Run-Rate = Backlog Coverage (Months) (`PRO_BACKLOG_COVERAGE_PROOF`)
 * 11. Fee Realization Rate Proof: Realized Bill Rate / Standard List Rate = Realization Rate (%) (`PRO_REALIZATION_RATE_PROOF`)
 * 12. Gross Profit & Gross Margin + Adjusted EBITDA Margin Proofs (`PRO_GROSS_PROFIT_PROOF`, `PRO_GROSS_MARGIN_PROOF`, `PRO_EBITDA_MARGIN_PROOF`)
 * + 5 Independent AMBER Institutional Risk Watches:
 *   - Low Consultant Utilization (< 72% — bench drag) (`PRO_WATCH_LOW_UTIL`)
 *   - Elevated Annualized Attrition (> 22% — talent drain) (`PRO_WATCH_HIGH_ATTRITION`)
 *   - Weak Consulting Book-to-Bill (< 1.00x — backlog contraction) (`PRO_WATCH_WEAK_BTB`)
 *   - Low Fee Realization (< 85% — write-offs / discounting) (`PRO_WATCH_LOW_REALIZATION`)
 *   - Thin Consulting/Staffing Margin (Gross Margin < 25% consulting / < 15% staffing, or EBITDA Margin < 12%) (`PRO_WATCH_THIN_MARGIN`)
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type ProCheckUnit = "CURRENCY" | "PERCENT" | "UNIT_MONEY" | "COUNT" | "RATIO" | "MONTHS";
export type ProCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface ProCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface ProAuditCheck {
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
  unit: ProCheckUnit;
  status: ProCheckStatus;
  detail: string;
  refs: ProCellRef[];
}

export interface ProPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Headcount Rollforward & Attrition
  begHeadcount?: number;
  hires?: number;
  attritionCount?: number;
  endHeadcount?: number;
  billableHeadcount?: number;
  attritionRatePct?: number;
  // Utilization, Hours & Bill/Pay Rates
  availHoursPerFte?: number;
  utilizationPct?: number;
  billableHours?: number;
  standardBillRate?: number;
  realizedBillRate?: number;
  realizationRatePct?: number;
  payRate?: number;
  hourlySpread?: number;
  billPayMarginPct?: number;
  // Bookings, Backlog & P&L
  newBookings?: number;
  bookToBill?: number;
  backlog?: number;
  backlogMonths?: number;
  totalRevenue?: number;
  revPerFte?: number;
  costOfServices?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  adjEbitda?: number;
  ebitdaMarginPct?: number;
  moneyTol: number;
}

export interface ProAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestHeadcount?: number;
  latestUtilizationPct?: number;
  latestRealizedBillRate?: number;
  latestRealizedBillRateCurrency?: string;
  latestBillPayMarginPct?: number;
  latestAttritionRatePct?: number;
  latestBookToBill?: number;
  latestRevPerFte?: number;
  latestRevPerFteCurrency?: string;
  latestGrossMarginPct?: number;
  latestEbitdaMarginPct?: number;
  latestCurrency?: string;
}

export interface ProAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: ProAuditMetrics;
  schedule: ProPeriodSchedule[];
  checks: ProAuditCheck[];
  warnings: string[];
}

export interface ProAuditOptions {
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
  CAD: "C$",
  AUD: "A$",
  HKD: "HK$",
  NZD: "NZ$",
  MXN: "MX$",
  SGD: "S$",
  BRL: "R$",
  INR: "₹",
  DKK: "DKK ",
  SEK: "SEK ",
  NOK: "NOK ",
};

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

export function formatProMoney(val: number, ccy = "USD"): string {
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

export function formatProUnitMoney(val: number, ccy = "USD"): string {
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
    if (/DKK/i.test(tok)) return "DKK";
    if (/SEK/i.test(tok)) return "SEK";
    if (/NOK/i.test(tok)) return "NOK";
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
  if (/(?<![A-Za-z])S\$/i.test(nf)) return "SGD";
  if (/(?<![A-Za-z])HK\$/i.test(nf)) return "HKD";
  if (/(?<![A-Za-z])NZ\$/i.test(nf)) return "NZD";
  if (/(?<![A-Za-z])MX\$/i.test(nf)) return "MXN";
  if (/(?<![A-Za-z])R\$/i.test(nf)) return "BRL";
  if (/(?<![A-Za-z])C\$/i.test(nf)) return "CAD";
  if (/(?<![A-Za-z])A\$/i.test(nf)) return "AUD";
  if (nf.includes("$")) return "USD";
  return undefined;
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  const nf = cell?.numFmt;
  if (!nf) return false;
  const stripped = nf.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return stripped.includes("%");
}

function cellEffectiveValue(cell?: XlsxCellModel): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function cellErrorCode(cell?: XlsxCellModel): string | null {
  if (!cell) return null;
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
      .replace(/\/\s*(?:hr|hour|fte|employee|consultant|head|mo|month)\b/gi, "")
      .replace(/[$€£¥₹₩,%\s]/g, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|bps|hrs?|hours?|ftes?|mos?|months?)\b/gi, "")
      .replace(/(?<=\d)x$/i, "");
    let inlineScale: number | undefined;
    if (/trillions?$|tn$|t$/i.test(s)) {
      inlineScale = 1e12;
      s = s.replace(/(?:trillions?|tn|t)$/i, "");
    } else if (/billions?$|bn$|b$/i.test(s)) {
      inlineScale = 1e9;
      s = s.replace(/(?:billions?|bn|b)$/i, "");
    } else if (/crores?$|cr\.?$/i.test(s)) {
      inlineScale = 1e7;
      s = s.replace(/(?:crores?|cr\.?)$/i, "");
    } else if (/millions?$|mm$|mn$|m$/i.test(s)) {
      inlineScale = 1e6;
      s = s.replace(/(?:millions?|mm|mn|m)$/i, "");
    } else if (/lakhs?$/i.test(s)) {
      inlineScale = 1e5;
      s = s.replace(/lakhs?$/i, "");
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
      /\b(?:headcount|employees?|consultants?|professionals?|ftes?|billable\s+hours?|hours?)\s*(?:\(\s*)?(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)(?:\s*\))?/gi,
      " ",
    )
    .replace(
      /,?\s*\bexcept\s+(?:per[- ](?:hour|hr|fte|employee|consultant|share)(?:\s+(?:rates?|amounts?|data))?|rates?|headcount|ftes?|billable\s+hours?)(?:\s+(?:in\s+)?(?:actuals?|exact|unscaled))?\b/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  // RT73-06: Check currency-anchored explicit scales BEFORE bare `in actuals` so `(in millions, except ...)` never collapses to 1!
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s+in\\s+(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|T)\\b|\\bin\\s+trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|B)\\b|\\bin\\s+billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD|DKK|SEK|NOK)\\s*(?:bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:crores?|cr\\.?)\\b|\\bin\\s+crores?\\b|\\b(?:INR|₹)\\s*(?:crores?|cr\\.?)\\b`, "i").test(t)) return 1e7;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\b|\\bin\\s+millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD|DKK|SEK|NOK)\\s*(?:mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?lakhs?\\b|\\bin\\s+lakhs?\\b|\\b(?:INR|₹)\\s*lakhs?\\b`, "i").test(t)) return 1e5;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\b|\\bin\\s+thousands?\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD|DKK|SEK|NOK)\\s*(?:K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferHeadcountScaleFromText(text: string): number | undefined {
  const m = text.match(/\b(?:headcount|employees?|consultants?|professionals?|ftes?)\s*(?:\(\s*)?(?:in\s+)?(millions?|thousands?|'?000s?|actuals?|exact|unscaled)\b/i);
  if (m) {
    const u = m[1]!.toLowerCase();
    if (u.startsWith("m")) return 1e6;
    if (u.startsWith("t") || u.includes("000")) return 1e3;
    return 1;
  }
  return undefined;
}

function inferHoursScaleFromText(text: string): number | undefined {
  const m = text.match(/\b(?:billable\s+hours?|total\s+hours?|hours?)\s*(?:\(\s*)?(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)\b/i);
  if (m) {
    const u = m[1]!.toLowerCase();
    if (u.startsWith("b")) return 1e9;
    if (u.startsWith("m")) return 1e6;
    if (u.startsWith("t") || u.includes("000")) return 1e3;
    return 1;
  }
  return undefined;
}

function inferRowCountScale(label: string): number | undefined {
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)/i.test(label)) return 1;
  if (/\(\s*(?:in\s+)?billions?\s*\)|\(\s*B\s*\)/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?millions?\s*\)|\(\s*(?:M|MM|Mn)\s*\)/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|'?000s?)\s*\)|\(\s*K\s*\)/i.test(label)) return 1e3;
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
  // RT73-12: Support standard SEC 10-K/20-F "Year Ended Aug 31, 2025", "Three Months Ended Mar 31, 2025", etc.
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
  // RT73-12: Explicit SEC duration prefixes ("Three/Six/Nine Months Ended", "Year Ended")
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

type ProKey =
  | "BEG_HC"
  | "HIRES"
  | "ATTRITION_COUNT"
  | "END_HC"
  | "BILLABLE_HC"
  | "ATTRITION_RATE"
  | "AVAIL_HOURS_PER_FTE"
  | "UTILIZATION_PCT"
  | "BILLABLE_HOURS"
  | "STD_BILL_RATE"
  | "REALIZED_BILL_RATE"
  | "REALIZATION_RATE"
  | "PAY_RATE"
  | "HOURLY_SPREAD"
  | "BILL_PAY_MARGIN"
  | "NEW_BOOKINGS"
  | "BOOK_TO_BILL"
  | "BACKLOG"
  | "BACKLOG_MONTHS"
  | "TOTAL_REV"
  | "REV_PER_FTE"
  | "COST_OF_SERVICES"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN"
  | "ADJ_EBITDA"
  | "EBITDA_MARGIN";

interface ClassifiedProRow {
  key: ProKey;
  priority: number;
  isGeneric?: boolean;
}

function classifyProRow(rawLabel: string): ClassifiedProRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 130) return null;

  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy|qoq|mom|bps\s+ch(?:g|ange)|delta\s+vs|variance|growth\s+rate|%\s+growth)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|core)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasPerHour = /(?:\/|\bper\s+)(?:hr|hour)\b/i.test(l);
  const hasPerFte = /(?:\/|\bper\s+)(?:fte|employee|consultant|professional|head|billable\s+head)\b/i.test(l);
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:\/(?:hr|hour|fte|employee|consultant)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|M|MM|Mn|B|K|hrs?|hours?|ftes?|mos?|months?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Utilization, Billable Hours, Available Hours per FTE
  if (
    (/\b(?:(?:consultant|billable|staff|employee|professional|workforce|delivery)\s+utilization(?:\s+rate)?|utilization\s+rate)\b/i.test(lClean) || /^utilization$/i.test(lClean)) &&
    !hasMoneyScaleMarker &&
    !/\b(?:plant|refinery|fab|fleet|venue|park|bed|capacity)\b/i.test(l)
  ) {
    return { key: "UTILIZATION_PCT", priority: /^utilization$/i.test(lClean) ? 1 : prio, isGeneric: /^utilization$/i.test(lClean) ? true : undefined };
  }
  if (/\b(?:available\s+(?:billable\s+)?hours?\s+per\s+(?:fte|consultant|employee)|standard\s+hours?\s+per\s+(?:fte|consultant))\b/i.test(l) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "AVAIL_HOURS_PER_FTE", priority: prio };
  }
  if (/\b(?:(?:total\s+)?billable\s+hours?|client\s+hours?\s+billed)\b/i.test(lClean) && !hasPctMarker && !hasPerHour && !hasPerFte && !/\bper\s+(?:fte|consultant|employee)\b/i.test(l)) {
    return { key: "BILLABLE_HOURS", priority: prio };
  }

  // 2. Bill Rate, Standard Rate, Realization Rate, Pay Rate, Hourly Spread & Bill-to-Pay Gross Margin
  if (/\b(?:(?:fee\s+|billing\s+)?realization(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "REALIZATION_RATE", priority: prio };
  }
  if (/\b(?:standard\s+(?:list\s+|rack\s+)?bill(?:ing)?\s+rate|list\s+bill\s+rate)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "STD_BILL_RATE", priority: prio };
  }
  if (
    (/\b(?:(?:average\s+|avg\.?\s+|realized\s+|effective\s+|blended\s+)?(?:hourly\s+)?bill(?:ing)?\s+rate|(?:realized|effective|blended|average|avg\.?)\s+hourly\s+rate)\b/i.test(lClean)) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker &&
    !/\bstandard|list|rack|pay\b/i.test(lClean)
  ) {
    return { key: "REALIZED_BILL_RATE", priority: /\brealized|average|avg\b/i.test(lClean) ? 3 : prio };
  }
  if (/\b(?:(?:average\s+|avg\.?\s+|contractor\s+|consultant\s+)?(?:hourly\s+)?pay\s+rate)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "PAY_RATE", priority: prio };
  }
  if (/\b(?:bill[- ]to[- ]pay\s+(?:gross\s+)?margin|staffing\s+gross\s+margin|bill[- ]pay\s+spread\s*%)\b/i.test(l) && !hasMoneyScaleMarker) {
    return { key: "BILL_PAY_MARGIN", priority: prio };
  }
  if (/\b(?:(?:hourly\s+|bill[- ]to[- ]pay\s+|bill[- ]pay\s+)spread)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "HOURLY_SPREAD", priority: prio };
  }

  // 3. Headcount Rollforward & Attrition
  if (/\b(?:(?:annualized\s+|voluntary\s+|total\s+)?(?:employee|consultant|staff|workforce)?\s*attrition(?:\s+rate)?)\b/i.test(l) && (hasPctMarker || /\brate\b/i.test(lClean)) && !hasMoneyScaleMarker) {
    return { key: "ATTRITION_RATE", priority: /\bvoluntary\b/i.test(lClean) ? 1 : prio };
  }
  const hcNoun = "(?:headcount|consultants?|employees?|professionals?|ftes?|staff|billable\\s+professionals?)";
  if (new RegExp(`\\b(?:beginning|opening|starting)\\s+${hcNoun}\\b`, "i").test(lClean) && !hasPctMarker) {
    return { key: "BEG_HC", priority: prio };
  }
  if (
    new RegExp(`\\b(?:(?:gross\\s+)?(?:new\\s+)?(?:hires?|recruits?|hired\\s+${hcNoun})|(?:new|gross|headcount|employee|consultant|staff)\\s+additions?)\\b`, "i").test(lClean) &&
    !hasPctMarker &&
    !/\b(?:capital|capex|ppe|property|equipment|software|lease|intangible|goodwill|backlog|cost|expense|rate|margin|revenue|depreciation|amortization)\b/i.test(l)
  ) {
    return { key: "HIRES", priority: prio };
  }
  if (
    new RegExp(`\\b(?:attrition|departures?|separations?|exits?|churned\\s+${hcNoun})\\b`, "i").test(lClean) &&
    !hasPctMarker &&
    !/\b(?:rate|%|cost|expense|restructuring|severance|charge|exit\\s+activit|provision|reserve)\b/i.test(l)
  ) {
    return { key: "ATTRITION_COUNT", priority: prio };
  }
  if (/\b(?:(?:average\s+|total\s+)?billable\s+(?:headcount|consultants?|professionals?|ftes?|staff))\b/i.test(lClean) && !hasPctMarker && !hasPerHour && !hasPerFte && !/\b(?:beginning|opening|starting|hires?|attrition|departures?|hours?|rate|revenue|cost|expense|benefits?|compensation|payroll)\b/i.test(l)) {
    return { key: "BILLABLE_HC", priority: prio };
  }
  if (
    new RegExp(`\\b(?:(?:ending|closing|total)?\\s*${hcNoun})\\b`, "i").test(lClean) &&
    !hasPctMarker &&
    !hasPerHour &&
    !hasPerFte &&
    !/\b(?:beginning|opening|starting|hires?|attrition|departures?|billable|per\s+|revenue|cost|costs|expense|expenses|benefits?|compensation|wages?|salaries|salary|bonus|payroll|travel|stock|share|option|sbc|tax|average|avg|hours?|utilization)\b/i.test(lClean)
  ) {
    return { key: "END_HC", priority: /\b(?:ending|closing)\b/i.test(lClean) ? 3 : prio };
  }

  // 4. Consulting Bookings, Book-to-Bill, Backlog & Revenue per FTE
  if (/\b(?:book[- ]to[- ]bill(?:\s+ratio)?)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "BOOK_TO_BILL", priority: prio };
  }
  if (/\b(?:(?:new\s+)?(?:consulting\s+|services\s+|managed\s+services\s+)?bookings?|new\s+contract\s+awards?)\b/i.test(lClean) && !hasPctMarker && !hasPerHour && !/\b(?:gross\s+bookings?|ratio|book[- ]to[- ]bill)\b/i.test(l)) {
    return { key: "NEW_BOOKINGS", priority: prio };
  }
  if (/\b(?:backlog\s+(?:coverage|months|runway)|months?\s+of\s+backlog)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "BACKLOG_MONTHS", priority: prio };
  }
  if (/\b(?:(?:ending\s+|total\s+)?(?:consulting\s+|services\s+|contract\s+)?backlog|order\s+book)\b/i.test(lClean) && !hasPctMarker && !hasPerHour && !/\b(?:months|coverage|runway)\b/i.test(l)) {
    return { key: "BACKLOG", priority: prio };
  }
  if (/\b(?:(?:annualized\s+)?(?:net\s+)?revenue\s+per\s+(?:fte|employee|consultant|professional|billable\s+head)|rev\s*\/\s*(?:fte|employee|consultant))\b/i.test(l) && !hasPctMarker) {
    return { key: "REV_PER_FTE", priority: prio };
  }

  // 5. P&L (Cost of Services, Gross Profit/Margin, Adjusted EBITDA Margin, Total Revenue)
  if (/\b(?:cost\s+of\s+(?:(?:it\s+|staffing\s+|professional\s+)?services|revenues?|consulting|delivery|goods\s+and\s+services)|direct\s+consultant\s+(?:costs?|compensation))\b/i.test(lClean) && !hasPctMarker && !hasPerHour && !hasPerFte) {
    return { key: "COST_OF_SERVICES", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:bill[- ]to[- ]pay|staffing)\b/i.test(l)) {
    return { key: "GROSS_MARGIN", priority: prio, isGeneric: true };
  }
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !hasPerHour && !hasPerFte && !/\bmargin\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+|operating\s+)?ebitda\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "EBITDA_MARGIN", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+|operating\s+)?ebitda)\b/i.test(lClean) && !hasPctMarker && !hasPerHour && !hasPerFte && !/\bmargin\b/i.test(l)) {
    return { key: "ADJ_EBITDA", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:total|consolidated)\s+(?:(?:it\s+|professional\s+|managed\s+)?services\s+|consulting\s+|staffing\s+|advisory\s+|outsourcing\s+|net\s+)?revenues?|(?:(?:it\s+|professional\s+|managed\s+)?services|consulting|staffing|advisory|outsourcing|fee|net)\s+revenues?|total\s+revenues?)\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasPerHour &&
    !hasPerFte &&
    !/\b(?:cost(?:\s+of)?|margin|ratio|growth|per\s+(?:fte|employee|consultant))\b/i.test(l)
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : prio, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<ProKey>(["UTILIZATION_PCT", "REALIZATION_RATE", "BILL_PAY_MARGIN", "ATTRITION_RATE", "GROSS_MARGIN", "EBITDA_MARGIN"]);
const MONEY_KEYS = new Set<ProKey>(["NEW_BOOKINGS", "BACKLOG", "TOTAL_REV", "COST_OF_SERVICES", "GROSS_PROFIT", "ADJ_EBITDA"]);
const UNIT_MONEY_KEYS = new Set<ProKey>(["STD_BILL_RATE", "REALIZED_BILL_RATE", "PAY_RATE", "HOURLY_SPREAD", "REV_PER_FTE"]);
const HC_KEYS = new Set<ProKey>(["BEG_HC", "HIRES", "ATTRITION_COUNT", "END_HC", "BILLABLE_HC"]);
const HOURS_KEYS = new Set<ProKey>(["BILLABLE_HOURS"]);
const SCALAR_KEYS = new Set<ProKey>(["AVAIL_HOURS_PER_FTE", "BOOK_TO_BILL", "BACKLOG_MONTHS"]);

// RT73-05: Core consulting/staffing delivery metrics (excludes generic corporate employee rollforward keys alone!)
const UNMISTAKABLE_PRO_KEYS = new Set<ProKey>([
  "UTILIZATION_PCT",
  "AVAIL_HOURS_PER_FTE",
  "BILLABLE_HOURS",
  "STD_BILL_RATE",
  "REALIZED_BILL_RATE",
  "REALIZATION_RATE",
  "PAY_RATE",
  "HOURLY_SPREAD",
  "BILL_PAY_MARGIN",
  "BILLABLE_HC",
  "REV_PER_FTE",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedProRow;
  sectionMoneyScale: number;
  sectionHcScale: number;
  sectionHoursScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonProSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const hasCoreProDeliveryMetric = rows.some((r) => !r.classified.isGeneric && UNMISTAKABLE_PRO_KEYS.has(r.classified.key));
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitBanner =
    /\b(?:consulting|professional\s+services|it\s+services|staffing|outsourcing|advisory\s+firm|accenture|cognizant|infosys|tcs\b|epam\b|fti\s+consulting|huron\b|robert\s+half|manpowergroup|randstad|deloitte|mckinsey|capgemini|wipr?o|netcompany)\b/i.test(
      combined,
    );
  // RT73-05: Unconditional non-consulting sector markers (hospitals, hotels, mining, manufacturing, banking, REIT, refining, etc.)
  const isStrictOtherSector =
    /\b(?:defense\s+contractor|aerospace|wafer\s+asp|fab\s+utilization|fleet\s+oec|time\s+utilization|dollar\s+utilization|percentage[- ]of[- ]completion|gmv\b|mapcs?\b|take\s+rate|tpv\b|interchange\s+fees?|ecpm\b|asc\s*926|crack\s+spread|mbpd\b|cet1\b|basel\s*iii|ffo\b|reit\b|asc\s*932|smog\b|pv[- ]?10|asm\b|prasm\b|rate\s+base|medical\s+loss\s+ratio|aum\b|net\s+new\s+assets|darts\b|crop\s+yield|same[- ]store\s+sales|table\s+games?\s+drop|slot\s+handle|albd\b|licensed\s+beds?|inpatient\s+admissions?|patient\s+days?|revpar\b|adr\b|tonnes?\s+milled|aisc\b|units?\s+produced|factory\s+output)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector) return true;
  // RT73-05: Soft overlap terms (`funded backlog` in Accenture Federal, `saas`/`arr` in EPAM SaaS Advisory) only reject when NOT explicitly consulting/delivery!
  const isSoftOverlapOtherSector = /\b(?:funded\s+backlog|unfunded\s+backlog|arr\b|mrr\b|ndr\b|saas\b)\b/i.test(allDataText);
  if (isSoftOverlapOtherSector && !hasExplicitBanner && !hasCoreProDeliveryMetric) return true;
  if (!hasCoreProDeliveryMetric && !hasExplicitBanner) return true;
  return false;
}

export function runStaffingConsultingAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: ProAuditOptions,
): ProAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: ProAuditCheck[] = [];
  const schedule: ProPeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    addWarning("Professional Services, IT Consulting & Staffing audit requires an .xlsx, .csv, or .tsv workbook.");
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional Professional Services, IT Consulting, Advisory & Staffing Economics",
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
    let sheetHcScale: number | undefined;
    let sheetHoursScale: number | undefined;

    for (let r = 1; r < headerRow; r++) {
      for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
        const txt = getRowString(sheet, r, c);
        if (!txt) continue;
        bannerText += " " + txt;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(txt);
        if (sheetHcScale === undefined) sheetHcScale = inferHeadcountScaleFromText(txt);
        if (sheetHoursScale === undefined) sheetHoursScale = inferHoursScaleFromText(txt);
        if (sheetMoneyScale === undefined) {
          sheetMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(txt));
        }
      }
    }
    if (headerLabelText) {
      bannerText += " " + headerLabelText;
      if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
      if (sheetHcScale === undefined) sheetHcScale = inferHeadcountScaleFromText(headerLabelText);
      if (sheetHoursScale === undefined) sheetHoursScale = inferHoursScaleFromText(headerLabelText);
      if (sheetMoneyScale === undefined) {
        sheetMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(headerLabelText));
      }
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
    const baseHcScale = sheetHcScale ?? 1;
    const baseHoursScale = sheetHoursScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabels: string[] = [];
    let curMoneyScale = baseMoneyScale;
    let curHcScale = baseHcScale;
    let curHoursScale = baseHoursScale;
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
        const subHc = inferHeadcountScaleFromText(label);
        const subHr = inferHoursScaleFromText(label);
        const hasExplicitMoneyCcy = new RegExp(CCY_TOK, "i").test(label);
        const subMoney = hasExplicitMoneyCcy ? inferMoneyScaleFromText(stripNonMoneyScaleClauses(label)) : undefined;
        const isStructuralCcy = new RegExp(`\\([^)]*${CCY_TOK}[^)]*\\)|\\bin\\s+(?:USD|EUR|GBP|CHF|INR|JPY|CAD|AUD|SGD)\\b`, "i").test(label);
        const subCcy = isStructuralCcy ? inferCurrencyFromText(label) : undefined;
        if (subHc !== undefined) curHcScale = subHc;
        if (subHr !== undefined) curHoursScale = subHr;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (!userCcy && subCcy) curSectionCcy = subCcy;
        continue;
      }

      numericDataLabels.push(label);
      const classified = classifyProRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionHcScale: curHcScale,
        sectionHoursScale: curHoursScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonProSheet(sheet.name, bannerText, extractedRows, numericDataLabels.join(" "))) continue;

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

    // RT73-03: Strict whole-percent voting — require >= 5.0 to cast a whole-percent vote and require > 2x decimal votes
    // so mixed/decimal sheets NEVER divide valid `0.80` (80%) or mask out-of-bounds `3.5` (350%)!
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
        const maxWhole = er.classified.key === "UTILIZATION_PCT" || er.classified.key === "REALIZATION_RATE" ? 120 : 100;
        if (av >= 5.0 && av <= maxWhole) sheetWholePctVotes += 2;
        else if (av > 0 && av <= 1.2) sheetDecPctVotes += 2;
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes > sheetDecPctVotes * 2;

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

    const priorEndHcBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: ProCellRef; scale: number }>();

    for (let pcIdx = 0; pcIdx < sortedPeriodCols.length; pcIdx++) {
      const pc = sortedPeriodCols[pcIdx]!;
      const rawPInfo = parsePeriodInfo(pc.label);
      const dp = expDateParts[pcIdx];
      let pInfo: PeriodKindInfo = rawPInfo;
      // RT73-02 & RT73-12: Do NOT misclassify single-column Mar 31 / Jun 30 / Sep 30 fiscal year-end dates as 3M quarters!
      const hasExplicitPeriodPrefix = /^(?:(?:fiscal\s+)?year|twelve\s+months|three\s+months|six\s+months|nine\s+months|quarter)\s+ended\b/i.test(pc.label.trim());
      if (dp && !hasExplicitPeriodPrefix) {
        const isQuarterlyDate =
          !allSameMonthAnnual &&
          minExpDateDelta !== undefined &&
          minExpDateDelta >= 75 &&
          minExpDateDelta <= 105;
        const isHalfDate =
          !allSameMonthAnnual &&
          !isQuarterlyDate &&
          minExpDateDelta !== undefined &&
          minExpDateDelta >= 165 &&
          minExpDateDelta <= 200;
        if (isQuarterlyDate) pInfo = { kind: "Q", year: dp.y, sub: Math.ceil(dp.m / 3), months: 3 };
        else if (isHalfDate) pInfo = { kind: "H", year: dp.y, sub: dp.m <= 6 ? 1 : 2, months: 6 };
      }

      interface ValEntry {
        value: number;
        ref: ProCellRef;
        priority: number;
        scale: number;
        ccy: string;
      }

      const vals = new Map<ProKey, ValEntry>();
      const errKeys = new Map<ProKey, { code: string; ref: ProCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: ProCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
          const maxWhole = key === "UTILIZATION_PCT" || key === "REALIZATION_RATE" ? 120 : 100;
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) {
            v = v / 10000;
          } else if (parsed.hadPercentSign) {
            v = v / 100;
          } else if (
            !cellHasRealPercentFmt(cell) &&
            (sheetUsesWholePct || (sheetDecPctVotes === 0 && Math.abs(v) >= 2.5 && Math.abs(v) <= maxWhole))
          ) {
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
        } else if (HC_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferRowCountScale(er.label);
            usedScale = rowScale ?? er.sectionHcScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (HOURS_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferRowCountScale(er.label);
            usedScale = rowScale ?? er.sectionHoursScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (UNIT_MONEY_KEYS.has(key)) {
          if (key === "REV_PER_FTE" && parsed.inlineScale === undefined) {
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? 1;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale ?? 1;
          }
        } else if (SCALAR_KEYS.has(key)) {
          usedScale = 1;
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          const rowLabelCcy = inferCurrencyFromText(er.label);
          vals.set(key, {
            value: v,
            ref,
            priority: er.classified.priority,
            scale: usedScale,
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
        unit: ProCheckUnit,
        status: ProCheckStatus,
        detail: string,
        refs: ProCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `PRO-${checkSeq}`,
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

      for (const [k, ek] of errKeys) {
        pushCheck(
          `PRO_ERR_${k}`,
          `Formula Error in ${k} (${pc.label})`,
          "Finite numeric value",
          ek.code,
          "CURRENCY",
          "FAIL",
          `Cell ${ek.ref.sheet}!${ek.ref.address} (${ek.ref.label ?? k}) evaluated to spreadsheet error ${ek.code}.`,
          [ek.ref],
        );
      }

      const begHcE = vals.get("BEG_HC");
      const hiresE = vals.get("HIRES");
      const attrCntE = vals.get("ATTRITION_COUNT");
      const endHcE = vals.get("END_HC");
      const billHcE = vals.get("BILLABLE_HC");
      const attrRateE = vals.get("ATTRITION_RATE");
      const availHrsE = vals.get("AVAIL_HOURS_PER_FTE");
      const utilE = vals.get("UTILIZATION_PCT");
      const billHrsE = vals.get("BILLABLE_HOURS");
      const stdRateE = vals.get("STD_BILL_RATE");
      const billRateE = vals.get("REALIZED_BILL_RATE");
      const realRateE = vals.get("REALIZATION_RATE");
      const payRateE = vals.get("PAY_RATE");
      const spreadE = vals.get("HOURLY_SPREAD");
      const bpMarginE = vals.get("BILL_PAY_MARGIN");
      const bookingsE = vals.get("NEW_BOOKINGS");
      const btbE = vals.get("BOOK_TO_BILL");
      const backlogE = vals.get("BACKLOG");
      const backlogMosE = vals.get("BACKLOG_MONTHS");
      const totRevE = vals.get("TOTAL_REV");
      const revPerFteE = vals.get("REV_PER_FTE");
      const cosE = vals.get("COST_OF_SERVICES");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebitdaMgnE = vals.get("EBITDA_MARGIN");

      // RT73-15: Derive period moneyTol from max observed section/money scale in this period (never stale at 100!)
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
      const unitMoneyTol = 0.05;

      // Domain guards (RT73-08 complete!)
      let begHcInvalid = false;
      let hiresInvalid = false;
      let endHcInvalid = false;
      let billHcInvalid = false;
      let availHrsInvalid = false;
      let utilInvalid = false;
      let billHrsInvalid = false;
      let stdRateInvalid = false;
      let billRateInvalid = false;
      let payRateInvalid = false;
      let bpMarginInvalid = false;
      let realRateInvalid = false;
      let attrRateInvalid = false;
      let bookingsInvalid = false;
      let btbInvalid = false;
      let backlogInvalid = false;
      let backlogMosInvalid = false;
      let totRevInvalid = false;
      let revPerFteInvalid = false;
      let gmInvalid = false;
      let ebitdaMgnInvalid = false;

      if (begHcE && begHcE.value < 0) {
        begHcInvalid = true;
        pushCheck("PRO_BEG_HC_DOMAIN_ERR", `Negative Beginning Headcount (${pc.label})`, ">= 0", begHcE.value, "COUNT", "FAIL", `Beginning Headcount (${formatCount(begHcE.value)}) cannot be negative.`, [begHcE.ref]);
      }
      if (hiresE && hiresE.value < 0) {
        hiresInvalid = true;
        pushCheck("PRO_HIRES_DOMAIN_ERR", `Negative Gross Hires (${pc.label})`, ">= 0", hiresE.value, "COUNT", "FAIL", `Gross Hires (${formatCount(hiresE.value)}) cannot be negative.`, [hiresE.ref]);
      }
      if (endHcE && endHcE.value < 0) {
        endHcInvalid = true;
        pushCheck("PRO_END_HC_DOMAIN_ERR", `Negative Ending Headcount (${pc.label})`, ">= 0", endHcE.value, "COUNT", "FAIL", `Ending Headcount (${formatCount(endHcE.value)}) cannot be negative.`, [endHcE.ref]);
      }
      if (billHcE && billHcE.value < 0) {
        billHcInvalid = true;
        pushCheck("PRO_BILL_HC_DOMAIN_ERR", `Negative Billable Headcount (${pc.label})`, ">= 0", billHcE.value, "COUNT", "FAIL", `Billable Headcount (${formatCount(billHcE.value)}) cannot be negative.`, [billHcE.ref]);
      }
      if (availHrsE && availHrsE.value <= 0) {
        availHrsInvalid = true;
        pushCheck("PRO_AVAIL_HRS_DOMAIN_ERR", `Non-Positive Available Hours/FTE (${pc.label})`, "> 0", availHrsE.value, "COUNT", "FAIL", `Available Hours per FTE (${availHrsE.value}) must be positive.`, [availHrsE.ref]);
      }
      if (utilE && (utilE.value < 0 || utilE.value > 1.2)) {
        utilInvalid = true;
        pushCheck("PRO_UTIL_DOMAIN_ERR", `Consultant Utilization Out of Bounds (${pc.label})`, "0.00% .. 120.00%", utilE.value, "PERCENT", "FAIL", `Utilization (${(utilE.value * 100).toFixed(2)}%) is outside [0%, 120%].`, [utilE.ref]);
      }
      if (billHrsE && billHrsE.value < 0) {
        billHrsInvalid = true;
        pushCheck("PRO_HOURS_DOMAIN_ERR", `Negative Billable Hours (${pc.label})`, ">= 0", billHrsE.value, "COUNT", "FAIL", `Billable Hours (${formatCount(billHrsE.value)}) cannot be negative.`, [billHrsE.ref]);
      }
      if (stdRateE && stdRateE.value <= 0) {
        stdRateInvalid = true;
        pushCheck("PRO_STD_RATE_DOMAIN_ERR", `Non-Positive Standard List Bill Rate (${pc.label})`, "> 0", stdRateE.value, "UNIT_MONEY", "FAIL", `Standard Bill Rate (${formatProUnitMoney(stdRateE.value, stdRateE.ccy)}/hr) must be positive.`, [stdRateE.ref]);
      }
      if (billRateE && billRateE.value <= 0) {
        billRateInvalid = true;
        pushCheck("PRO_BILL_RATE_DOMAIN_ERR", `Non-Positive Realized Bill Rate (${pc.label})`, "> 0", billRateE.value, "UNIT_MONEY", "FAIL", `Realized Bill Rate (${formatProUnitMoney(billRateE.value, billRateE.ccy)}/hr) must be positive.`, [billRateE.ref]);
      }
      if (payRateE && payRateE.value < 0) {
        payRateInvalid = true;
        pushCheck("PRO_PAY_RATE_DOMAIN_ERR", `Negative Hourly Pay Rate (${pc.label})`, ">= 0", payRateE.value, "UNIT_MONEY", "FAIL", `Hourly Pay Rate (${formatProUnitMoney(payRateE.value, payRateE.ccy)}/hr) cannot be negative.`, [payRateE.ref]);
      }
      if (bpMarginE && bpMarginE.value > 1.0) {
        bpMarginInvalid = true;
        pushCheck("PRO_BP_MARGIN_DOMAIN_ERR", `Bill-to-Pay Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", bpMarginE.value, "PERCENT", "FAIL", `Bill-to-Pay Gross Margin (${(bpMarginE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [bpMarginE.ref]);
      }
      if (realRateE && (realRateE.value < 0 || realRateE.value > 1.2)) {
        realRateInvalid = true;
        pushCheck("PRO_REALIZATION_DOMAIN_ERR", `Fee Realization Rate Out of Bounds (${pc.label})`, "0.00% .. 120.00%", realRateE.value, "PERCENT", "FAIL", `Realization Rate (${(realRateE.value * 100).toFixed(2)}%) is outside [0%, 120%].`, [realRateE.ref]);
      }
      if (attrRateE && (attrRateE.value < 0 || attrRateE.value > 1.0)) {
        attrRateInvalid = true;
        pushCheck("PRO_ATTRITION_DOMAIN_ERR", `Attrition Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", attrRateE.value, "PERCENT", "FAIL", `Attrition Rate (${(attrRateE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [attrRateE.ref]);
      }
      if (bookingsE && bookingsE.value < 0) {
        bookingsInvalid = true;
        pushCheck("PRO_BOOKINGS_DOMAIN_ERR", `Negative New Bookings (${pc.label})`, ">= 0", bookingsE.value, "CURRENCY", "FAIL", `New Bookings (${formatProMoney(bookingsE.value, bookingsE.ccy)}) cannot be negative.`, [bookingsE.ref]);
      }
      if (btbE && btbE.value < 0) {
        btbInvalid = true;
        pushCheck("PRO_BTB_DOMAIN_ERR", `Negative Book-to-Bill Ratio (${pc.label})`, ">= 0", btbE.value, "RATIO", "FAIL", `Book-to-Bill (${btbE.value.toFixed(2)}x) cannot be negative.`, [btbE.ref]);
      }
      if (backlogE && backlogE.value < 0) {
        backlogInvalid = true;
        pushCheck("PRO_BACKLOG_DOMAIN_ERR", `Negative Ending Backlog (${pc.label})`, ">= 0", backlogE.value, "CURRENCY", "FAIL", `Ending Backlog (${formatProMoney(backlogE.value, backlogE.ccy)}) cannot be negative.`, [backlogE.ref]);
      }
      if (backlogMosE && backlogMosE.value < 0) {
        backlogMosInvalid = true;
        pushCheck("PRO_BACKLOG_MOS_DOMAIN_ERR", `Negative Backlog Coverage Months (${pc.label})`, ">= 0", backlogMosE.value, "MONTHS", "FAIL", `Backlog Coverage (${backlogMosE.value.toFixed(1)} mos) cannot be negative.`, [backlogMosE.ref]);
      }
      if (totRevE && totRevE.value < 0) {
        totRevInvalid = true;
        pushCheck("PRO_REV_DOMAIN_ERR", `Negative Total Revenue (${pc.label})`, ">= 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatProMoney(totRevE.value, totRevE.ccy)}) cannot be negative.`, [totRevE.ref]);
      }
      if (revPerFteE && revPerFteE.value < 0) {
        revPerFteInvalid = true;
        pushCheck("PRO_REV_PER_FTE_DOMAIN_ERR", `Negative Revenue per FTE (${pc.label})`, ">= 0", revPerFteE.value, "UNIT_MONEY", "FAIL", `Revenue per FTE (${formatProUnitMoney(revPerFteE.value, revPerFteE.ccy)}) cannot be negative.`, [revPerFteE.ref]);
      }
      if (gmE && gmE.value > 1.0) {
        gmInvalid = true;
        pushCheck("PRO_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [gmE.ref]);
      }
      if (ebitdaMgnE && ebitdaMgnE.value > 1.0) {
        ebitdaMgnInvalid = true;
        pushCheck("PRO_EBITDA_MGN_DOMAIN_ERR", `Adjusted EBITDA Margin Exceeds 100% (${pc.label})`, "<= 100.00%", ebitdaMgnE.value, "PERCENT", "FAIL", `EBITDA Margin (${(ebitdaMgnE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [ebitdaMgnE.ref]);
      }

      const effBillHcE = billHcE && !billHcInvalid ? billHcE : endHcE && !endHcInvalid ? endHcE : undefined;

      // 1. Billable Hours Proof: Billable Headcount × Available Hours/FTE × Utilization % = Billable Hours
      if (effBillHcE && availHrsE && !availHrsInvalid && utilE && !utilInvalid && billHrsE && !billHrsInvalid) {
        const expHrs = effBillHcE.value * availHrsE.value * utilE.value;
        const diff = billHrsE.value - expHrs;
        const tol = Math.max(100, 0.005 * Math.max(Math.abs(expHrs), Math.abs(billHrsE.value)));
        pushCheck(
          "PRO_BILLABLE_HOURS_PROOF",
          `Billable Hours (Headcount × Avail Hrs × Utilization) Proof (${pc.label})`,
          expHrs,
          billHrsE.value,
          "COUNT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Billable FTEs (${formatCount(effBillHcE.value)}) × ${availHrsE.value} hrs × ${(utilE.value * 100).toFixed(2)}% = ${formatCount(expHrs)} hrs vs reported ${formatCount(billHrsE.value)} hrs.`,
          [effBillHcE.ref, availHrsE.ref, utilE.ref, billHrsE.ref],
          diff,
        );
      }

      // 2. Time & Materials Fee Revenue Proof: Billable Hours × Realized Bill Rate = Revenue
      if (billHrsE && !billHrsInvalid && billRateE && !billRateInvalid && totRevE && !totRevInvalid) {
        if (billRateE.ccy !== totRevE.ccy) {
          pushCheck(
            "PRO_CURRENCY_MISMATCH",
            `Cross-Currency Bill Rate vs Revenue Mismatch (${pc.label})`,
            totRevE.ccy,
            billRateE.ccy,
            "CURRENCY",
            "FAIL",
            `Realized Bill Rate is denominated in ${billRateE.ccy} while Total Revenue is in ${totRevE.ccy}; convert to a common currency before reconciling.`,
            [billRateE.ref, totRevE.ref],
          );
        } else {
          const expRev = billHrsE.value * billRateE.value;
          const diff = totRevE.value - expRev;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(totRevE), 0.005 * Math.max(Math.abs(expRev), Math.abs(totRevE.value)));
          pushCheck(
            "PRO_BILLING_REV_PROOF",
            `T&M Fee Revenue (Billable Hours × Realized Bill Rate) Proof (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Billable Hours (${formatCount(billHrsE.value)}) × Bill Rate (${formatProUnitMoney(billRateE.value, totRevE.ccy)}/hr) = ${formatProMoney(expRev, totRevE.ccy)} vs reported ${formatProMoney(totRevE.value, totRevE.ccy)}.`,
            [billHrsE.ref, billRateE.ref, totRevE.ref],
            diff,
          );
        }
      }

      // 3. Revenue per FTE Proof: Total Revenue / Headcount (supports Avg/End/Billable HC, annualized if interim, RT73-13/14 userMat & unlabeled scaled sheets!)
      const hcCandidates: Array<{ denom: number; refs: ProCellRef[]; label: string }> = [];
      if (begHcE && !begHcInvalid && endHcE && !endHcInvalid && begHcE.value + endHcE.value > 0) {
        hcCandidates.push({ denom: (begHcE.value + endHcE.value) / 2, refs: [begHcE.ref, endHcE.ref], label: "Avg HC" });
      }
      if (endHcE && !endHcInvalid && endHcE.value > 0) {
        hcCandidates.push({ denom: endHcE.value, refs: [endHcE.ref], label: "End HC" });
      }
      if (billHcE && !billHcInvalid && billHcE.value > 0) {
        hcCandidates.push({ denom: billHcE.value, refs: [billHcE.ref], label: "Billable HC" });
      }
      let effectiveRevPerFte = revPerFteE?.value;
      if (totRevE && !totRevInvalid && hcCandidates.length > 0 && revPerFteE && !revPerFteInvalid) {
        if (totRevE.ccy !== revPerFteE.ccy) {
          pushCheck(
            "PRO_CURRENCY_MISMATCH",
            `Cross-Currency Revenue vs Rev/FTE Mismatch (${pc.label})`,
            totRevE.ccy,
            revPerFteE.ccy,
            "UNIT_MONEY",
            "FAIL",
            `Total Revenue is in ${totRevE.ccy} while Revenue per FTE is in ${revPerFteE.ccy}.`,
            [totRevE.ref, revPerFteE.ref],
          );
        } else {
          // RT73-14: If Rev/FTE had no explicit row scale (`scale === 1`) inside a scaled sheet (`periodMaxMoneyScale > 1`) and `actual * periodMaxMoneyScale` aligns cleanly, infer sheet money scale!
          let actRpf = revPerFteE.value;
          const findBestExp = (target: number) => {
            let bExp = 0;
            let bDenom = hcCandidates[0]!.denom;
            let bRefs = hcCandidates[0]!.refs;
            let bDiff = Infinity;
            for (const cand of hcCandidates) {
              const rawRpf = totRevE.value / cand.denom;
              const annRpf = pInfo.months < 12 ? rawRpf * (12 / pInfo.months) : rawRpf;
              for (const exp of pInfo.months < 12 ? [annRpf, rawRpf] : [rawRpf]) {
                const d = Math.abs(target - exp);
                if (d < bDiff) {
                  bDiff = d;
                  bExp = exp;
                  bDenom = cand.denom;
                  bRefs = cand.refs;
                }
              }
            }
            return { bExp, bDenom, bRefs, bDiff };
          };
          let best = findBestExp(actRpf);
          if (revPerFteE.scale === 1 && periodMaxMoneyScale > 1 && best.bDiff > Math.max(500, 0.01 * best.bExp)) {
            const scaledAct = actRpf * periodMaxMoneyScale;
            const scaledBest = findBestExp(scaledAct);
            if (scaledBest.bDiff <= Math.max(500, 0.01 * scaledBest.bExp)) {
              actRpf = scaledAct;
              effectiveRevPerFte = scaledAct;
              best = scaledBest;
            }
          }
          const diff = actRpf - best.bExp;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(500, 0.01 * Math.max(Math.abs(best.bExp), Math.abs(actRpf)));
          pushCheck(
            "PRO_REV_PER_FTE_PROOF",
            `Revenue per Employee / FTE Proof (${pc.label})`,
            best.bExp,
            actRpf,
            "UNIT_MONEY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatProMoney(totRevE.value, totRevE.ccy)}) / Headcount (${formatCount(best.bDenom)}) = ${formatProUnitMoney(best.bExp, totRevE.ccy)}/FTE vs reported ${formatProUnitMoney(actRpf, totRevE.ccy)}/FTE.`,
            [totRevE.ref, ...best.bRefs, revPerFteE.ref],
            diff,
          );
        }
      }

      // 4. Staffing Hourly Bill-to-Pay Spread Proof: Bill Rate − Pay Rate = Spread
      if (billRateE && !billRateInvalid && payRateE && !payRateInvalid && spreadE) {
        if (billRateE.ccy !== payRateE.ccy) {
          pushCheck(
            "PRO_CURRENCY_MISMATCH",
            `Cross-Currency Bill Rate vs Pay Rate Mismatch (${pc.label})`,
            billRateE.ccy,
            payRateE.ccy,
            "UNIT_MONEY",
            "FAIL",
            `Realized Bill Rate (${billRateE.ccy}) and Hourly Pay Rate (${payRateE.ccy}) are denominated in different currencies.`,
            [billRateE.ref, payRateE.ref],
          );
        } else {
          const expSp = billRateE.value - payRateE.value;
          const diff = spreadE.value - expSp;
          pushCheck(
            "PRO_HOURLY_SPREAD_PROOF",
            `Staffing Hourly Bill-to-Pay Spread Proof (${pc.label})`,
            expSp,
            spreadE.value,
            "UNIT_MONEY",
            Math.abs(diff) <= unitMoneyTol ? "PASS" : "FAIL",
            `Bill Rate (${formatProUnitMoney(billRateE.value, billRateE.ccy)}/hr) − Pay Rate (${formatProUnitMoney(payRateE.value, billRateE.ccy)}/hr) = ${formatProUnitMoney(expSp, billRateE.ccy)}/hr vs reported ${formatProUnitMoney(spreadE.value, billRateE.ccy)}/hr.`,
            [billRateE.ref, payRateE.ref, spreadE.ref],
            diff,
          );
        }
      }

      // 5. Staffing Bill-to-Pay Gross Margin Proof: (Bill Rate − Pay Rate) / Bill Rate
      if (billRateE && !billRateInvalid && payRateE && !payRateInvalid && bpMarginE && !bpMarginInvalid && billRateE.ccy === payRateE.ccy) {
        const expBp = (billRateE.value - payRateE.value) / billRateE.value;
        const diff = bpMarginE.value - expBp;
        pushCheck(
          "PRO_BILL_PAY_MARGIN_PROOF",
          `Staffing Bill-to-Pay Gross Margin Proof (${pc.label})`,
          expBp,
          bpMarginE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `(Bill Rate ${formatProUnitMoney(billRateE.value, billRateE.ccy)} − Pay Rate ${formatProUnitMoney(payRateE.value, billRateE.ccy)}) / Bill Rate = ${(expBp * 100).toFixed(2)}% vs reported ${(bpMarginE.value * 100).toFixed(2)}%.`,
          [billRateE.ref, payRateE.ref, bpMarginE.ref],
          diff,
        );
      }

      // 6. Headcount Rollforward Proof: Beginning + Hires − Attrition = Ending (RT73-13: tight actuals tolerance!)
      if (begHcE && !begHcInvalid && hiresE && !hiresInvalid && attrCntE && endHcE && !endHcInvalid) {
        const attrMag = Math.abs(attrCntE.value);
        const expEnd = begHcE.value + hiresE.value - attrMag;
        const diff = endHcE.value - expEnd;
        const maxHcScale = Math.max(begHcE.scale, hiresE.scale, attrCntE.scale, endHcE.scale);
        const tol = maxHcScale === 1 ? (userMat !== undefined ? Math.min(userMat, 1) : 1) : Math.max(5, maxHcScale * 0.015);
        pushCheck(
          "PRO_HEADCOUNT_ROLLFORWARD_PROOF",
          `Consultant / Employee Headcount Rollforward Proof (${pc.label})`,
          expEnd,
          endHcE.value,
          "COUNT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Beginning (${formatCount(begHcE.value)}) + Hires (${formatCount(hiresE.value)}) − Attrition (${formatCount(attrMag)}) = ${formatCount(expEnd)} vs Ending ${formatCount(endHcE.value)}.`,
          [begHcE.ref, hiresE.ref, attrCntE.ref, endHcE.ref],
          diff,
        );
      }

      // 7. Series-Grouped Headcount Carryforward Proof
      const seriesKey = pInfo.kind;
      const priorEnd = priorEndHcBySeries.get(seriesKey);
      if (begHcE && !begHcInvalid && priorEnd && areConsecutivePeriods(priorEnd.pInfo, pInfo)) {
        const diff = begHcE.value - priorEnd.val;
        const maxCfScale = Math.max(priorEnd.scale, begHcE.scale);
        const tol = maxCfScale === 1 ? (userMat !== undefined ? Math.min(userMat, 1) : 1) : Math.max(5, maxCfScale * 0.015);
        pushCheck(
          "PRO_HEADCOUNT_CARRYFORWARD_PROOF",
          `Headcount Carryforward (${priorEnd.period} -> ${pc.label})`,
          priorEnd.val,
          begHcE.value,
          "COUNT",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `${priorEnd.period} Ending Headcount (${formatCount(priorEnd.val)}) vs ${pc.label} Beginning (${formatCount(begHcE.value)}).`,
          [priorEnd.ref, begHcE.ref],
          diff,
        );
      }
      if (endHcE && !endHcInvalid && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndHcBySeries.set(seriesKey, { period: pc.label, pInfo, val: endHcE.value, ref: endHcE.ref, scale: endHcE.scale });
      }

      // 8. Annualized Attrition Rate Proof: Attrition / Avg (or Beg) Headcount
      if (attrCntE && begHcE && !begHcInvalid && begHcE.value > 0 && attrRateE && !attrRateInvalid) {
        const attrMag = Math.abs(attrCntE.value);
        const avgHc = endHcE && !endHcInvalid && endHcE.value > 0 ? (begHcE.value + endHcE.value) / 2 : begHcE.value;
        const mult = pInfo.months < 12 ? 12 / pInfo.months : 1;
        const expAvg = (attrMag / avgHc) * mult;
        const expBeg = (attrMag / begHcE.value) * mult;
        const expAttr = Math.abs(attrRateE.value - expAvg) <= Math.abs(attrRateE.value - expBeg) ? expAvg : expBeg;
        const diff = attrRateE.value - expAttr;
        const refs: ProCellRef[] = [attrCntE.ref, begHcE.ref];
        if (endHcE && !endHcInvalid) refs.push(endHcE.ref);
        refs.push(attrRateE.ref);
        pushCheck(
          "PRO_ATTRITION_RATE_PROOF",
          `Annualized Attrition Rate Proof (${pc.label})`,
          expAttr,
          attrRateE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Attrition (${formatCount(attrMag)}) / Headcount (${formatCount(avgHc)})${mult > 1 ? ` × ${mult.toFixed(1)}` : ""} = ${(expAttr * 100).toFixed(2)}% vs reported ${(attrRateE.value * 100).toFixed(2)}%.`,
          refs,
          diff,
        );
      }

      // 9. Consulting Book-to-Bill Proof: New Bookings / Revenue
      if (bookingsE && !bookingsInvalid && totRevE && !totRevInvalid && totRevE.value > 0 && btbE && !btbInvalid) {
        const expBtb = bookingsE.value / totRevE.value;
        const diff = btbE.value - expBtb;
        pushCheck(
          "PRO_BOOK_TO_BILL_PROOF",
          `Consulting Book-to-Bill Ratio Proof (${pc.label})`,
          expBtb,
          btbE.value,
          "RATIO",
          Math.abs(diff) <= 0.02 ? "PASS" : "FAIL",
          `New Bookings (${formatProMoney(bookingsE.value, periodCcy)}) / Revenue (${formatProMoney(totRevE.value, periodCcy)}) = ${expBtb.toFixed(2)}x vs reported ${btbE.value.toFixed(2)}x.`,
          [bookingsE.ref, totRevE.ref, btbE.ref],
          diff,
        );
      }

      // 10. Backlog Coverage Proof: Backlog / Monthly Revenue Run-Rate
      if (backlogE && !backlogInvalid && totRevE && !totRevInvalid && totRevE.value > 0 && backlogMosE && !backlogMosInvalid) {
        const monthlyRev = totRevE.value / Math.max(1, pInfo.months);
        const expMos = backlogE.value / monthlyRev;
        const diff = backlogMosE.value - expMos;
        pushCheck(
          "PRO_BACKLOG_COVERAGE_PROOF",
          `Consulting Backlog Coverage (Months) Proof (${pc.label})`,
          expMos,
          backlogMosE.value,
          "MONTHS",
          Math.abs(diff) <= 0.15 ? "PASS" : "FAIL",
          `Ending Backlog (${formatProMoney(backlogE.value, periodCcy)}) / Monthly Rev (${formatProMoney(monthlyRev, periodCcy)}/mo) = ${expMos.toFixed(1)} mos vs reported ${backlogMosE.value.toFixed(1)} mos.`,
          [backlogE.ref, totRevE.ref, backlogMosE.ref],
          diff,
        );
      }

      // 11. Fee Realization Rate Proof: Realized Bill Rate / Standard Bill Rate
      if (billRateE && !billRateInvalid && stdRateE && !stdRateInvalid && realRateE && !realRateInvalid) {
        const expReal = billRateE.value / stdRateE.value;
        const diff = realRateE.value - expReal;
        pushCheck(
          "PRO_REALIZATION_RATE_PROOF",
          `Fee Realization Rate (Realized / Standard Rate) Proof (${pc.label})`,
          expReal,
          realRateE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Realized Bill Rate (${formatProUnitMoney(billRateE.value, periodCcy)}) / Standard Rate (${formatProUnitMoney(stdRateE.value, periodCcy)}) = ${(expReal * 100).toFixed(2)}% vs reported ${(realRateE.value * 100).toFixed(2)}%.`,
          [billRateE.ref, stdRateE.ref, realRateE.ref],
          diff,
        );
      }

      // 12. Gross Profit, Gross Margin & Adjusted EBITDA Margin Proofs
      if (totRevE && !totRevInvalid && cosE && gpE) {
        const expGp = totRevE.value - Math.abs(cosE.value);
        const diff = gpE.value - expGp;
        const tol = localMoneyTol(totRevE, cosE, gpE);
        pushCheck(
          "PRO_GROSS_PROFIT_PROOF",
          `Gross Profit Bridge Proof (${pc.label})`,
          expGp,
          gpE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Total Revenue (${formatProMoney(totRevE.value, periodCcy)}) − Cost of Services (${formatProMoney(Math.abs(cosE.value), periodCcy)}) = ${formatProMoney(expGp, periodCcy)} vs reported ${formatProMoney(gpE.value, periodCcy)}.`,
          [totRevE.ref, cosE.ref, gpE.ref],
          diff,
        );
      }
      if (gpE && totRevE && !totRevInvalid && totRevE.value > 0 && gmE && !gmInvalid) {
        const expGm = gpE.value / totRevE.value;
        const diff = gmE.value - expGm;
        pushCheck(
          "PRO_GROSS_MARGIN_PROOF",
          `Gross Margin (%) Proof (${pc.label})`,
          expGm,
          gmE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Gross Profit (${formatProMoney(gpE.value, periodCcy)}) / Revenue (${formatProMoney(totRevE.value, periodCcy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
          [gpE.ref, totRevE.ref, gmE.ref],
          diff,
        );
      }
      if (ebitdaE && totRevE && !totRevInvalid && totRevE.value > 0 && ebitdaMgnE && !ebitdaMgnInvalid) {
        const expEm = ebitdaE.value / totRevE.value;
        const diff = ebitdaMgnE.value - expEm;
        pushCheck(
          "PRO_EBITDA_MARGIN_PROOF",
          `Adjusted EBITDA Margin (%) Proof (${pc.label})`,
          expEm,
          ebitdaMgnE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Adjusted EBITDA (${formatProMoney(ebitdaE.value, periodCcy)}) / Revenue (${formatProMoney(totRevE.value, periodCcy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
          [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
          diff,
        );
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      if (utilE && !utilInvalid && utilE.value < 0.72) {
        pushCheck(
          "PRO_WATCH_LOW_UTIL",
          `Low Consultant Utilization Watch (< 72% Bench Drag) (${pc.label})`,
          ">= 72.00%",
          utilE.value,
          "PERCENT",
          "WARNING",
          `Consultant Utilization (${(utilE.value * 100).toFixed(2)}%) is below 72.0% — monitor unbilled bench drag.`,
          [utilE.ref],
        );
      }

      // RT73-16: Use average headcount (when both beg & end valid) for fallback attrition watch!
      const avgHcForWatch =
        begHcE && !begHcInvalid && endHcE && !endHcInvalid && begHcE.value + endHcE.value > 0
          ? (begHcE.value + endHcE.value) / 2
          : begHcE && !begHcInvalid && begHcE.value > 0
            ? begHcE.value
            : undefined;
      const effAttrRate =
        attrRateE && !attrRateInvalid
          ? attrRateE.value
          : attrCntE && avgHcForWatch !== undefined
            ? (Math.abs(attrCntE.value) / avgHcForWatch) * (pInfo.months < 12 ? 12 / pInfo.months : 1)
            : undefined;
      if (effAttrRate !== undefined && effAttrRate > 0.22) {
        const refs = attrRateE
          ? [attrRateE.ref]
          : endHcE && !endHcInvalid
            ? [attrCntE!.ref, begHcE!.ref, endHcE.ref]
            : [attrCntE!.ref, begHcE!.ref];
        pushCheck(
          "PRO_WATCH_HIGH_ATTRITION",
          `Elevated Annualized Attrition Watch (> 22%) (${pc.label})`,
          "<= 22.00%",
          effAttrRate,
          "PERCENT",
          "WARNING",
          `Annualized Attrition (${(effAttrRate * 100).toFixed(2)}%) exceeds 22.0% — watch delivery disruption and wage inflation.`,
          refs,
        );
      }

      const effBtb =
        btbE && !btbInvalid
          ? btbE.value
          : bookingsE && !bookingsInvalid && totRevE && !totRevInvalid && totRevE.value > 0
            ? bookingsE.value / totRevE.value
            : undefined;
      if (effBtb !== undefined && effBtb < 1.0) {
        const refs = btbE && !btbInvalid ? [btbE.ref] : [bookingsE!.ref, totRevE!.ref];
        pushCheck(
          "PRO_WATCH_WEAK_BTB",
          `Weak Consulting Book-to-Bill Watch (< 1.00x) (${pc.label})`,
          ">= 1.00x",
          effBtb,
          "RATIO",
          "WARNING",
          `Book-to-Bill (${effBtb.toFixed(2)}x) is below 1.00x — backlog is shrinking faster than new contract signings.`,
          refs,
        );
      }

      const effReal =
        realRateE && !realRateInvalid
          ? realRateE.value
          : billRateE && !billRateInvalid && stdRateE && !stdRateInvalid
            ? billRateE.value / stdRateE.value
            : undefined;
      if (effReal !== undefined && effReal < 0.85) {
        const refs = realRateE ? [realRateE.ref] : [billRateE!.ref, stdRateE!.ref];
        pushCheck(
          "PRO_WATCH_LOW_REALIZATION",
          `Low Fee Realization Watch (< 85%) (${pc.label})`,
          ">= 85.00%",
          effReal,
          "PERCENT",
          "WARNING",
          `Fee Realization (${(effReal * 100).toFixed(2)}%) is below 85.0% — indicates fee write-offs or heavy rate discounting.`,
          refs,
        );
      }

      // RT73-11: Include BOTH Gross Margin & EBITDA Margin details and refs when both breach!
      const effGm = gmE && !gmInvalid ? gmE.value : gpE && totRevE && !totRevInvalid && totRevE.value > 0 ? gpE.value / totRevE.value : undefined;
      const effEm = ebitdaMgnE && !ebitdaMgnInvalid ? ebitdaMgnE.value : ebitdaE && totRevE && !totRevInvalid && totRevE.value > 0 ? ebitdaE.value / totRevE.value : undefined;
      const isStaffingContext = Boolean(payRateE || bpMarginE || spreadE);
      const gmFloor = isStaffingContext ? 0.15 : 0.25;
      const gmTrig = effGm !== undefined && effGm < gmFloor;
      const emTrig = effEm !== undefined && effEm < 0.12;
      if (gmTrig || emTrig) {
        const refs: ProCellRef[] = [];
        const addRef = (r: ProCellRef) => {
          if (!refs.some((x) => x.sheet === r.sheet && x.address === r.address)) refs.push(r);
        };
        if (gmTrig) {
          if (gmE) addRef(gmE.ref);
          else {
            addRef(gpE!.ref);
            addRef(totRevE!.ref);
          }
        }
        if (emTrig) {
          if (ebitdaMgnE) addRef(ebitdaMgnE.ref);
          else {
            addRef(ebitdaE!.ref);
            addRef(totRevE!.ref);
          }
        }
        const parts: string[] = [];
        if (gmTrig) parts.push(`Gross Margin (${(effGm! * 100).toFixed(2)}%) is below ${(gmFloor * 100).toFixed(0)}% ${isStaffingContext ? "staffing" : "consulting"} benchmark`);
        if (emTrig) parts.push(`Adjusted EBITDA Margin (${(effEm! * 100).toFixed(2)}%) is below 12.0% benchmark`);
        pushCheck(
          "PRO_WATCH_THIN_MARGIN",
          `Thin Consulting / Staffing Margin Watch (${pc.label})`,
          gmTrig && emTrig
            ? `>= ${(gmFloor * 100).toFixed(0)}% GM & >= 12% EBITDA`
            : gmTrig
              ? `>= ${(gmFloor * 100).toFixed(0)}% Gross Margin`
              : ">= 12.00% EBITDA Margin",
          gmTrig ? effGm! : effEm!,
          "PERCENT",
          "WARNING",
          `${parts.join("; ")}.`,
          refs,
        );
      }

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        begHeadcount: begHcE?.value,
        hires: hiresE?.value,
        attritionCount: attrCntE?.value,
        endHeadcount: endHcE?.value,
        billableHeadcount: billHcE?.value,
        attritionRatePct: effAttrRate,
        availHoursPerFte: availHrsE?.value,
        utilizationPct: utilE?.value,
        billableHours: billHrsE?.value,
        standardBillRate: stdRateE?.value,
        realizedBillRate: billRateE?.value,
        realizationRatePct: effReal,
        payRate: payRateE?.value,
        hourlySpread: spreadE?.value,
        billPayMarginPct: bpMarginE?.value,
        newBookings: bookingsE?.value,
        bookToBill: effBtb,
        backlog: backlogE?.value,
        backlogMonths: backlogMosE?.value,
        totalRevenue: totRevE?.value,
        revPerFte: effectiveRevPerFte,
        costOfServices: cosE?.value,
        grossProfit: gpE?.value,
        grossMarginPct: effGm,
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

  const overallStatus: ProAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT73-17: Pick latest rows chronologically across sheets by periodChronoKey (not raw sheet order!)
  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatestRow = <K extends keyof ProPeriodSchedule>(k: K): ProPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const brRow = pickLatestRow("realizedBillRate");
  const rpfRow = pickLatestRow("revPerFte");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Professional Services, IT Consulting, Advisory & Staffing Economics",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestHeadcount: pickLatestRow("endHeadcount")?.endHeadcount ?? pickLatestRow("billableHeadcount")?.billableHeadcount,
      latestUtilizationPct: pickLatestRow("utilizationPct")?.utilizationPct,
      latestRealizedBillRate: brRow?.realizedBillRate,
      latestRealizedBillRateCurrency: brRow?.currency,
      latestBillPayMarginPct: pickLatestRow("billPayMarginPct")?.billPayMarginPct,
      latestAttritionRatePct: pickLatestRow("attritionRatePct")?.attritionRatePct,
      latestBookToBill: pickLatestRow("bookToBill")?.bookToBill,
      latestRevPerFte: rpfRow?.revPerFte,
      latestRevPerFteCurrency: rpfRow?.currency,
      latestGrossMarginPct: pickLatestRow("grossMarginPct")?.grossMarginPct,
      latestEbitdaMarginPct: pickLatestRow("ebitdaMarginPct")?.ebitdaMarginPct,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildStaffingConsultingAuditMemoMarkdown(
  report: ProAuditReport,
  meta?: EngagementMetadata,
): string {
  // RT73-19: Full Markdown/HTML escaping matching dealRoom.ts mdCell() + consistent .toFixed(1) months!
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
    `# Crossfoot Institutional Professional Services, IT Consulting & Staffing Audit Memo`,
    ``,
    `- **Client / Source:** ${meta?.clientName ? esc(meta.clientName) : esc(report.sourceName)}`,
    ...(meta?.engagementPeriod ? [`- **Period:** ${esc(meta.engagementPeriod)}`] : []),
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestHeadcount !== undefined) {
    lines.push(`- **Latest Headcount:** ${formatCount(report.metrics.latestHeadcount)} FTEs`);
  }
  if (report.metrics.latestUtilizationPct !== undefined) {
    lines.push(`- **Latest Consultant Utilization:** ${(report.metrics.latestUtilizationPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestRealizedBillRate !== undefined) {
    lines.push(`- **Latest Realized Bill Rate:** ${formatProUnitMoney(report.metrics.latestRealizedBillRate, report.metrics.latestRealizedBillRateCurrency ?? ccy)}/hr`);
  }
  if (report.metrics.latestAttritionRatePct !== undefined) {
    lines.push(`- **Latest Annualized Attrition:** ${(report.metrics.latestAttritionRatePct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestBookToBill !== undefined) {
    lines.push(`- **Latest Book-to-Bill:** ${report.metrics.latestBookToBill.toFixed(2)}x`);
  }
  if (report.metrics.latestGrossMarginPct !== undefined) {
    lines.push(`- **Latest Gross Margin:** ${(report.metrics.latestGrossMarginPct * 100).toFixed(2)}%`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Audit Notices & Warnings`);
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }

  lines.push(``, `## Audit Checks`);
  if (report.checks.length === 0) {
    lines.push(`_No professional services, IT consulting, or staffing schedules detected in workbook._`);
  } else {
    lines.push(`| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`);
    lines.push(`| --- | --- | --- | --- | --- | --- | --- | --- |`);
    const fmt = (v: number | string, u: ProCheckUnit, c: string) => {
      if (typeof v !== "number") return esc(String(v));
      if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
      if (u === "UNIT_MONEY") return formatProUnitMoney(v, c);
      if (u === "COUNT") return formatCount(v);
      if (u === "RATIO") return `${v.toFixed(2)}x`;
      if (u === "MONTHS") return `${v.toFixed(1)} mos`;
      return formatProMoney(v, c);
    };
    for (const c of report.checks) {
      const refStr = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ");
      lines.push(
        `| ${c.id} | ${esc(c.period)} | ${esc(c.label)} | ${fmt(c.expected, c.unit, c.currency)} | ${fmt(c.actual, c.unit, c.currency)} | ${esc(refStr)} | **${c.status}** | ${esc(c.detail)} |`,
      );
    }
  }

  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic institutional consulting & staffing audit)._`);
  return lines.join("\n");
}

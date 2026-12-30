/**
 * Crossfoot v8.2.0 — HISTORIC Commercial Engine #60:
 * Institutional Live Entertainment, Sports Franchises, Theme Parks, Cruises & Casinos Venue Economics Audit Engine.
 *
 * Audits Live Nation, Disney Parks & Experiences, Six Flags, Carnival, Royal Caribbean, Norwegian Cruise Line,
 * Las Vegas Sands, MGM Resorts, Wynn Resorts, Madison Square Garden Sports & Formula 1 / Liberty Media:
 *  1. Attendance × Per-Capita Spend = Total Venue / Park / Cruise Revenue (`ENT_ATTEND_PERCAP_REV_PROOF`)
 *  2. Ticket Admissions Revenue Proof: Attendance (or Tickets Sold) × Average Ticket Price (ATP) = Admissions Revenue (`ENT_TICKET_REV_PROOF`)
 *  3. In-Park / Onboard / Concessions Revenue Proof: Attendance × Per-Capita In-Park/Onboard Spend = In-Park / Onboard Revenue (`ENT_INPARK_REV_PROOF`)
 *  4. Venue Capacity Utilization / Cruise Occupancy Proof: Attendance (or PCDs) / Capacity (or ALBDs) = Utilization / Occupancy % (`ENT_CAPACITY_UTIL_PROOF`, allowing Cruise occupancy up to 130%!)
 *  5. Cruise Net Yield Proof: Net Ticket & Onboard Revenue / ALBD = Net Yield ($/ALBD) (`ENT_CRUISE_NET_YIELD_PROOF`)
 *  6. Cruise Net Cruise Cost (NCC ex-Fuel) Proof: Net Cruise Costs ex-Fuel / ALBD = NCC ex-Fuel ($/ALBD) (`ENT_CRUISE_NCC_PROOF`)
 *  7. Casino Table Games Win Proof: Table Drop × Table Hold (%) = Table Games Win (`ENT_TABLE_HOLD_PROOF`)
 *  8. Casino Slot Win Proof: Slot Handle (Coin-In) × Slot Win/Hold (%) = Slot Win (`ENT_SLOT_HOLD_PROOF`)
 *  9. Total Gross Gaming Revenue (GGR) Bridge Proof: Table Win + Slot Win (+ Other Gaming) = Gross Gaming Revenue (`ENT_GGR_BRIDGE_PROOF`)
 * 10. Sports Franchise Revenue Bridge Proof: Media/Broadcast Rights + Gate/Matchday + Sponsorship/Commercial = Total Franchise Revenue (`ENT_SPORTS_REV_BRIDGE_PROOF`)
 * 11. Sports Player Payroll % of Revenue Proof: Player Payroll / Total Revenue = Player Payroll % (`ENT_PAYROLL_PCT_PROOF`)
 * 12. Adjusted EBITDA / Property EBITDAR Margin Proof: Adjusted EBITDA (or Property EBITDAR) / Total Revenue = Margin % (`ENT_EBITDA_MARGIN_PROOF`)
 * + 5 Independent AMBER Institutional Risk Watches:
 *   - Low Venue Util (< 70%) / Cruise Occupancy (< 85%) (`ENT_WATCH_LOW_UTIL`)
 *   - High Sports Player Payroll (> 65% of Franchise Revenue) (`ENT_WATCH_HIGH_PAYROLL`)
 *   - Casino Hold Variance (Table Hold < 12% or > 30%, or Slot Hold < 5%) (`ENT_WATCH_HOLD_VARIANCE`)
 *   - Cruise Cost Squeeze (NCC ex-Fuel > 75% of Net Yield) (`ENT_WATCH_CRUISE_COST_SQUEEZE`)
 *   - Weak Adjusted EBITDA / Property EBITDAR Margin (< 15%) (`ENT_WATCH_WEAK_EBITDA`)
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type EntCheckUnit = "CURRENCY" | "PERCENT" | "UNIT_MONEY" | "COUNT";
export type EntCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface EntCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface EntAuditCheck {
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
  unit: EntCheckUnit;
  status: EntCheckStatus;
  detail: string;
  refs: EntCellRef[];
}

export interface EntPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  // Attendance, Theme Parks & Venues
  attendance?: number;
  capacity?: number;
  utilizationPct?: number;
  avgTicketPrice?: number;
  ticketRevenue?: number;
  inParkPerCap?: number;
  inParkRevenue?: number;
  totalPerCapSpend?: number;
  // Cruises (ALBD, Net Yield, NCC ex-Fuel)
  albd?: number;
  cruiseNetRevenue?: number;
  cruiseNetYield?: number;
  nccExFuelTotal?: number;
  nccExFuelPerAlbd?: number;
  // Casinos (Table Drop/Hold/Win, Slot Handle/Win, GGR)
  tableDrop?: number;
  tableHoldPct?: number;
  tableWin?: number;
  slotHandle?: number;
  slotHoldPct?: number;
  slotWin?: number;
  otherGamingWin?: number;
  ggr?: number;
  // Sports Franchises & Consolidated P&L
  mediaRightsRev?: number;
  sponsorshipRev?: number;
  totalRevenue?: number;
  playerPayroll?: number;
  payrollPct?: number;
  adjEbitda?: number;
  ebitdaMarginPct?: number;
  moneyTol: number;
}

export interface EntAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestAttendance?: number;
  latestAttendancePeriod?: string;
  latestUtilizationPct?: number;
  latestTotalPerCapSpend?: number;
  latestTotalPerCapCurrency?: string;
  latestCruiseNetYield?: number;
  latestCruiseNetYieldCurrency?: string;
  latestGgr?: number;
  latestGgrCurrency?: string;
  latestTableHoldPct?: number;
  latestPayrollPct?: number;
  latestEbitdaMarginPct?: number;
  latestCurrency?: string;
}

export interface EntAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: EntAuditMetrics;
  schedule: EntPeriodSchedule[];
  checks: EntAuditCheck[];
  warnings: string[];
}

export interface EntAuditOptions {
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
  MOP: "MOP$",
};

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|MOP|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|MOP)\\b)";

export function formatEntMoney(val: number, ccy = "USD"): string {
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

export function formatEntUnitMoney(val: number, ccy = "USD"): string {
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
  if (/\bMOP\b|MOP\$/i.test(t)) return "MOP";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(t)) return "HKD";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(t)) return "SGD";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\b(?:CNY|RMB)\b|CN¥/i.test(t)) return "CNY";
  if (/\bJPY\b|¥/i.test(t)) return "JPY";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(t)) return "AUD";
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
    if (/MOP/i.test(tok)) return "MOP";
    if (/HKD|HK\$/i.test(tok)) return "HKD";
    if (/SGD|S\$/i.test(tok)) return "SGD";
    if (/CNY|RMB|CN¥/i.test(tok)) return "CNY";
    if (tok.includes("¥")) return "JPY";
    if (tok.includes("₩")) return "KRW";
    if (tok.includes("₹")) return "INR";
    if (/CHF/i.test(tok)) return "CHF";
    if (/BRL|R\$/i.test(tok)) return "BRL";
    if (/CAD|C\$/i.test(tok)) return "CAD";
    if (/AUD|A\$/i.test(tok)) return "AUD";
    if (tok.includes("$")) return "USD";
  }
  if (nf.includes("€")) return "EUR";
  if (nf.includes("£")) return "GBP";
  if (nf.includes("¥")) return "JPY";
  if (nf.includes("₩")) return "KRW";
  if (nf.includes("₹")) return "INR";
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
      .replace(/CN¥|MOP\$/g, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/g, "")
      .replace(/\/\s*(?:guest|fan|attendee|visitor|ticket|albd|pcd|cap|person)\b/gi, "")
      .replace(/[$€£¥₹₩,%\s]/g, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|MOP|bps|guests?|fans?|tickets?|albds?|pcds?)\b/gi, "");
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
      /\b(?:attendance|guests?|fans?|visitors?|tickets?(?:\s+sold)?|capacity|seats?|albds?|apcds?|pcds?|available\s+(?:lower\s+berth|passenger\s+cruise)\s+days?|passenger\s+cruise\s+days?)\s*(?:\(\s*)?(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)(?:\s*\))?/gi,
      " ",
    )
    .replace(/\bexcept\s+per[- ](?:cap(?:ita)?|guest|fan|ticket|albd|apcd|pcd|share)\b/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s+in\\s+(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|T)\\s*\\)|\\bin\\s+trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|B)\\s*\\)|\\bin\\s+billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|HKD|SGD|MOP)\\s*(?:bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\s*\\)|\\bin\\s+millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|HKD|SGD|MOP)\\s*(?:mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\s*\\)|\\bin\\s+thousands?\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|HKD|SGD|MOP)\\s*(?:K|000s?)\\b`, "i").test(t)) return 1e3;
  return undefined;
}

function inferCountScaleFromText(text: string): number | undefined {
  const m = text.match(
    /\b(?:attendance|guests?|fans?|visitors?|tickets?(?:\s+sold)?|capacity|seats?|albds?|apcds?|pcds?|available\s+(?:lower\s+berth|passenger\s+cruise)\s+days?|passenger\s+cruise\s+days?)\s*(?:\(\s*)?(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actuals?|exact|unscaled)\b/i,
  );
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

function inferNeutralTableScale(text: string): number | undefined {
  const m = text.match(/\(\s*in\s+(billions?|millions?|thousands?|'?000s?)\s*(?:,\s*except\s+per[- ](?:cap(?:ita)?|guest|fan|ticket|albd|pcd|share))?\s*\)/i);
  if (m && !new RegExp(CCY_TOK, "i").test(m[0]!)) {
    const u = m[1]!.toLowerCase();
    if (u.startsWith("b")) return 1e9;
    if (u.startsWith("m")) return 1e6;
    return 1e3;
  }
  return undefined;
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 42) return false;
  if (/^(?:fy\s*)?(?:19|20)\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)'?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:q[1-4]|[1-4]q)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?'?(?:19|20)?\d{2}[\s-]*(?:q[1-4]|[1-4]q)(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?(?:19|20)?\d{2}[\s-]*(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:ltm|ttm)$/i.test(t)) return true;
  if (/^(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2}|\d{4}-\d{2}-\d{2})$/i.test(t)) {
    return true;
  }
  return false;
}

function periodChronoKey(period: string, idx: number): number {
  const p = period.trim();
  const iso = p.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) return Number(iso[1]) * 10000 + Number(iso[2]) * 100 + Number(iso[3]) + idx * 0.0001;
  const mMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mon = p.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const mm = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (mm > 0) return Number(mon[3]) * 10000 + mm * 100 + Number(mon[2]) + idx * 0.0001;
  }
  const yrM =
    p.match(/(?:19|20)\d{2}/) ??
    p.match(/(?:fy|q[1-4]|[1-4]q|h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*'?(\d{2})(?=$|\b|q[1-4]|[1-4]q|h[12]|[12]h|[eapf]\b|\s*\([eapf]\))/i);
  const rawY = yrM ? Number(yrM[1] ?? yrM[0]) : 0;
  const year = rawY > 0 && rawY < 100 ? 2000 + rawY : rawY;
  if (year === 0) return 99990000 + idx;
  if (/(?:^|[\s\-_/]|(?<=\d))9m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return year * 10000 + 901 + idx * 0.0001;
  if (/(?:^|[\s\-_/]|(?<=\d))6m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return year * 10000 + 601 + idx * 0.0001;
  if (/(?:^|[\s\-_/]|(?<=\d))3m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return year * 10000 + 301 + idx * 0.0001;
  if (/(?:^|[\s\-_/]|(?<=\d))ytd(?:$|[\s\-_/']|(?=\d))/i.test(p)) {
    const qYtd = p.match(/(?:q([1-4])|([1-4])q)/i);
    return year * 10000 + (qYtd ? Number(qYtd[1] ?? qYtd[2]) * 300 + 2 : 1190) + idx * 0.0001;
  }
  const qM = p.match(/(?:q([1-4])|([1-4])q)/i);
  if (qM) return year * 10000 + Number(qM[1] ?? qM[2]) * 300 + idx * 0.0001;
  const hM = p.match(/(?:^|\b|(?<=\d))(?:h([12])|([12])h)(?:\b|(?=\d)|(?=\s|$))/i);
  if (hM) return year * 10000 + (Number(hM[1] ?? hM[2]) === 1 ? 600 : 1200) + idx * 0.0001;
  return year * 10000 + 1200 + idx * 0.0001;
}

type EntKey =
  | "ATTENDANCE"
  | "CAPACITY"
  | "UTILIZATION_PCT"
  | "AVG_TICKET_PRICE"
  | "TICKET_REV"
  | "INPARK_PER_CAP"
  | "INPARK_REV"
  | "TOTAL_PER_CAP"
  | "ALBD"
  | "CRUISE_NET_REV"
  | "CRUISE_NET_YIELD"
  | "NCC_EX_FUEL_TOTAL"
  | "NCC_EX_FUEL_PER_ALBD"
  | "TABLE_DROP"
  | "TABLE_HOLD_PCT"
  | "TABLE_WIN"
  | "SLOT_HANDLE"
  | "SLOT_HOLD_PCT"
  | "SLOT_WIN"
  | "OTHER_GAMING_WIN"
  | "GGR"
  | "MEDIA_RIGHTS_REV"
  | "SPONSORSHIP_REV"
  | "TOTAL_REV"
  | "PLAYER_PAYROLL"
  | "PAYROLL_PCT"
  | "ADJ_EBITDA"
  | "EBITDA_MARGIN";

interface ClassifiedEntRow {
  key: EntKey;
  priority: number;
  isGeneric?: boolean;
  isCruiseOcc?: boolean;
}

function classifyEntRow(rawLabel: string): ClassifiedEntRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 130) return null;

  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy|qoq|mom|bps\s+ch(?:g|ange)|delta\s+vs|variance|growth\s+rate|%\s+growth)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|property|non[- ]gaap|core)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasPerUnit = /(?:\/|\bper\s+)(?:guest|fan|attendee|visitor|ticket|albd|apcd|pcd|cap|capita|person)\b/i.test(l);
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|MOP|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|MOP)\s*(?:\/(?:guest|fan|attendee|ticket|albd|apcd|pcd|cap)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Cruises (ALBD / APCD, PCD, Occupancy, Net Yields, NCC ex-Fuel)
  if (/\b(?:available\s+(?:lower\s+berth|passenger\s+cruise)\s+days?|\balbds?\b|\bapcds?\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:yields?|cost|revenue|margin|per\s+(?:albd|apcd))\b/i.test(l)) {
    return { key: "ALBD", priority: prio };
  }
  if (/\b(?:passenger\s+cruise\s+days?|\bpcds?\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:spend|revenue|per\s+pcd)\b/i.test(l)) {
    return { key: "ATTENDANCE", priority: prio };
  }
  if (/\b(?:net\s+(?:cruise\s+)?yields?(?:\s+per\s+(?:albd|apcd))?)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "CRUISE_NET_YIELD", priority: prio };
  }
  if (/\b(?:net\s+cruise\s+costs?\s+(?:ex(?:cluding)?[- ]?fuel|ex\.?\s*fuel)|ncc\s+ex[- ]?fuel)\b/i.test(lClean) && !hasPctMarker) {
    if (hasPerUnit || /\bper\s+(?:albd|apcd)\b|\/\s*(?:albd|apcd)\b/i.test(l)) {
      return { key: "NCC_EX_FUEL_PER_ALBD", priority: prio };
    }
    return { key: "NCC_EX_FUEL_TOTAL", priority: prio };
  }
  if (/\b(?:net\s+(?:ticket\s+and\s+onboard|cruise)\s+revenues?|net\s+cruise\s+revenue)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit) {
    return { key: "CRUISE_NET_REV", priority: prio };
  }
  if (/\b(?:cruise\s+occupancy(?:\s+rate)?|occupancy\s+%\s*\(cruise\)|berth\s+occupancy)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "UTILIZATION_PCT", priority: prio, isCruiseOcc: true };
  }
  if (/^occupancy(?:\s+rate)?$/i.test(lClean) && hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "UTILIZATION_PCT", priority: 1, isGeneric: true, isCruiseOcc: true };
  }

  // 2. Casinos (Table Drop / Rolling Chip Volume, Table Hold %, Table Win, Slot Handle, Slot Hold %, Slot Win, GGR / Casino Rev)
  const isSubTable = /\b(?:vip|mass|non[- ]?rolling)\b/i.test(lClean);
  if (/\b(?:table(?:\s+games?)?\s+drop|rolling\s+chip\s+volume)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit) {
    return { key: "TABLE_DROP", priority: isSubTable ? 1 : prio };
  }
  if (/\b(?:table(?:\s+games?)?\s+(?:hold|win))\b/i.test(l) && hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "TABLE_HOLD_PCT", priority: isSubTable ? 1 : prio };
  }
  if (/\b(?:table(?:\s+games?)?\s+(?:win|revenue|gross\s+win))\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:hold|win)\s+(?:%|pct|rate|percentage)\b/i.test(l)) {
    return { key: "TABLE_WIN", priority: isSubTable ? 1 : prio };
  }
  if (/\b(?:slot(?:\s+machine)?\s+(?:handle|coin[- ]?in))\b/i.test(lClean) && !hasPctMarker && !hasPerUnit) {
    return { key: "SLOT_HANDLE", priority: prio };
  }
  if (/\b(?:slot(?:\s+machine)?\s+(?:hold|win))\b/i.test(l) && hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "SLOT_HOLD_PCT", priority: prio };
  }
  if (/\b(?:slot(?:\s+machine)?\s+(?:win|revenue|gross\s+win))\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:hold|win)\s+(?:%|pct|rate|percentage)\b/i.test(l)) {
    return { key: "SLOT_WIN", priority: prio };
  }
  if (/\b(?:other\s+gaming\s+(?:win|revenue)|poker\s+and\s+sportsbook\s+(?:win|revenue)|sportsbook\s+(?:win|revenue))\b/i.test(lClean) && !hasPctMarker && !hasPerUnit) {
    return { key: "OTHER_GAMING_WIN", priority: prio };
  }
  if (/\b(?:gross\s+gaming\s+revenues?|\bggr\b|total\s+casino\s+win|casino\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit) {
    return { key: "GGR", priority: /\bggr\b|gross\s+gaming/i.test(lClean) ? 3 : prio };
  }

  // 3. Theme Parks, Live Concerts & Venues (Attendance/Fans, Capacity, ATP, Ticket/Gate Rev, In-Park/Onboard Spend & Rev, Total Per-Cap)
  if (/\b(?:(?:total\s+)?(?:park\s+|concert\s+|event\s+|venue\s+|stadium\s+)?attendance|tickets?\s+sold|(?:total\s+)?fans?(?:\s+attended)?|guests?\s+attended)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:revenue|spend|spending|price|capacity|per\s+fan)\b/i.test(l)) {
    return { key: "ATTENDANCE", priority: prio };
  }
  if (/\b(?:(?:venue|stadium|arena|park|concert|seating)\s+capacity|available\s+(?:seats?|tickets?|capacity))\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:utilization|rate|revenue)\b/i.test(l)) {
    return { key: "CAPACITY", priority: prio };
  }
  if (/\b(?:(?:venue|stadium|arena|park|seating)\s+(?:utilization|occupancy)|attendance\s+utilization|load\s+factor)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "UTILIZATION_PCT", priority: prio };
  }
  if (/\b(?:average\s+ticket\s+price|\batp\b|admissions?\s+per\s+(?:cap(?:ita)?|guest|fan)|ticket\s+price\s+per\s+(?:guest|fan))\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "AVG_TICKET_PRICE", priority: prio };
  }
  if (
    /\b(?:(?:in[- ]park|onboard|concessions?|f&b\s+and\s+merchandise|ancillary)\s+(?:per[- ]?cap(?:ita)?\s+spend(?:ing)?|spend(?:ing)?\s+per\s+(?:cap(?:ita)?|guest|fan|pcd)))\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "INPARK_PER_CAP", priority: prio };
  }
  if (
    /\b(?:(?:total\s+)?(?:guest|fan|venue|park)?\s*(?:per[- ]?cap(?:ita)?\s+spend(?:ing)?|spend(?:ing)?\s+per\s+(?:cap(?:ita)?|guest|fan|attendee|pcd))|total\s+per[- ]?cap(?:ita)?\s+revenue)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker &&
    !/\b(?:in[- ]park|onboard|concessions?|ancillary|admissions?|ticket)\b/i.test(lClean)
  ) {
    return { key: "TOTAL_PER_CAP", priority: prio };
  }
  if (/\b(?:(?:admissions?|ticket(?:ing)?|gate|matchday|box\s+office)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\b(?:per\s+cap|price)\b/i.test(l)) {
    return { key: "TICKET_REV", priority: prio };
  }
  if (/\b(?:(?:in[- ]park|onboard(?:\s+and\s+other)?|concessions?(?:\s+and\s+merchandise)?|f&b\s+and\s+merchandise)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\bper\s+cap\b/i.test(l)) {
    return { key: "INPARK_REV", priority: prio };
  }

  // 4. Sports Franchises (Media/Broadcasting Rights, Sponsorship & Advertising/Commercial, Player Payroll & %)
  if (/\b(?:(?:media|broadcast(?:ing)?|tv|television)\s+(?:rights?\s+)?revenues?|national\s+and\s+local\s+media\s+rights?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit) {
    return { key: "MEDIA_RIGHTS_REV", priority: prio };
  }
  if (/\b(?:(?:sponsorship|commercial|naming\s+rights?)(?:\s*(?:and|&)\s*(?:commercial|advertising|licensing))?\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit) {
    return { key: "SPONSORSHIP_REV", priority: prio };
  }
  if (
    /\b(?:player\s+(?:payroll|salaries|compensation)|team\s+payroll)\b/i.test(l) &&
    (hasPctMarker || /\b(?:ratio|as\s+a\s+%\s+of|%\s+of\s+(?:total\s+)?rev(?:enue)?)\b/i.test(l)) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "PAYROLL_PCT", priority: prio };
  }
  if (/\b(?:player\s+(?:payroll|salaries|compensation)|team\s+payroll)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit) {
    return { key: "PLAYER_PAYROLL", priority: prio };
  }

  // 5. Consolidated Revenue & Adjusted EBITDA / Property EBITDAR
  if (/\b(?:(?:adjusted\s+|property\s+)?ebitdar?\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "EBITDA_MARGIN", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+|property\s+|operating\s+)?ebitdar?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnit && !/\bmargin\b/i.test(l)) {
    return { key: "ADJ_EBITDA", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:total|consolidated)\s+(?:franchise\s+|venue\s+|park\s+|cruise\s+|casino\s+|entertainment\s+)?(?:net\s+)?revenues?|total\s+revenues?)\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasPerUnit &&
    !/\b(?:cost(?:\s+of)?|margin|ratio|growth|per\s+cap)\b/i.test(l)
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : prio, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<EntKey>(["UTILIZATION_PCT", "TABLE_HOLD_PCT", "SLOT_HOLD_PCT", "PAYROLL_PCT", "EBITDA_MARGIN"]);
const MONEY_KEYS = new Set<EntKey>([
  "TICKET_REV",
  "INPARK_REV",
  "CRUISE_NET_REV",
  "NCC_EX_FUEL_TOTAL",
  "TABLE_DROP",
  "TABLE_WIN",
  "SLOT_HANDLE",
  "SLOT_WIN",
  "OTHER_GAMING_WIN",
  "GGR",
  "MEDIA_RIGHTS_REV",
  "SPONSORSHIP_REV",
  "TOTAL_REV",
  "PLAYER_PAYROLL",
  "ADJ_EBITDA",
]);
const UNIT_MONEY_KEYS = new Set<EntKey>(["AVG_TICKET_PRICE", "INPARK_PER_CAP", "TOTAL_PER_CAP", "CRUISE_NET_YIELD", "NCC_EX_FUEL_PER_ALBD"]);
const COUNT_KEYS = new Set<EntKey>(["ATTENDANCE", "CAPACITY", "ALBD"]);

const UNMISTAKABLE_ENT_KEYS = new Set<EntKey>([
  "ATTENDANCE",
  "AVG_TICKET_PRICE",
  "TICKET_REV",
  "INPARK_PER_CAP",
  "INPARK_REV",
  "TOTAL_PER_CAP",
  "ALBD",
  "CRUISE_NET_REV",
  "CRUISE_NET_YIELD",
  "NCC_EX_FUEL_TOTAL",
  "NCC_EX_FUEL_PER_ALBD",
  "TABLE_DROP",
  "TABLE_HOLD_PCT",
  "TABLE_WIN",
  "SLOT_HANDLE",
  "SLOT_HOLD_PCT",
  "SLOT_WIN",
  "GGR",
  "MEDIA_RIGHTS_REV",
  "SPONSORSHIP_REV",
  "PLAYER_PAYROLL",
  "PAYROLL_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedEntRow;
  sectionMoneyScale: number;
  sectionCountScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonEntSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = "", hasNonZeroUnmistakable = true): boolean {
  const unmistakable = rows.some((r) => !r.classified.isGeneric && UNMISTAKABLE_ENT_KEYS.has(r.classified.key));
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitBanner =
    /\b(?:theme\s+parks?|live\s+entertainment|live\s+nation|disney\s+parks|six\s+flags|cedar\s+fair|cruise\s+line|carnival\b|royal\s+caribbean|norwegian\s+cruise|casino\b|integrated\s+resort|las\s+vegas\s+sands|mgm\s+resorts|wynn\s+resorts|sports\s+franchise|formula\s*1|madison\s+square\s+garden|manchester\s+united|stadium\b|gross\s+gaming\s+revenue)\b/i.test(
      combined,
    );
  const hasCasinoOrCruise = rows.some((r) =>
    [
      "GGR",
      "TABLE_DROP",
      "TABLE_HOLD_PCT",
      "TABLE_WIN",
      "SLOT_HANDLE",
      "SLOT_HOLD_PCT",
      "SLOT_WIN",
      "OTHER_GAMING_WIN",
      "ALBD",
      "CRUISE_NET_REV",
      "CRUISE_NET_YIELD",
      "NCC_EX_FUEL_TOTAL",
      "NCC_EX_FUEL_PER_ALBD",
    ].includes(r.classified.key),
  );
  // RT72-08: Reject Airlines (incl. regional airlines/seat capacity), Pure Hotels (RevPAR/ADR/Room Occupancy without Casino/Cruise),
  // Specialty Retail (zero-admission retail), SaaS, Banks, REITs, Refining, Pharma, Semis, Healthcare, Industrial, Wealth —
  // while NEVER falsely rejecting Live Nation ("Ticketing GMV"), MGM ("Online Sportsbook Take Rate"), or Wynn ("Hotel RevPAR" alongside Casino)!
  const isStrictOtherSector =
    /\b(?:airline|airways|aviation|seat\s+capacity|asm\b|rpk\b|rpm\b|prasm\b|casm\b|available\s+seat\s+miles?|arr\b|mrr\b|ndr\b|saas\b|mapcs?\b|tpv\b|interchange\s+fees?|ecpm\b|impressions\b|asc\s*926|paid\s+subscribers?|crack\s+spread|mbpd\b|cet1\b|basel\s*iii|ffo\b|reit\b|asc\s*932|smog\b|pv[- ]?10|rate\s+base|wafer\s+asp|funded\s+backlog|medical\s+loss\s+ratio|aum\b|net\s+new\s+assets|darts\b|fleet\s+oec|crop\s+yield|same[- ]store\s+sales|sssg\b|specialty\s+retail|store\s+count)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector) return true;
  if (/\b(?:revpar\b|hotel\s+rooms?|room\s+occupancy|\badr\b|convention\s+hotel)\b/i.test(allDataText) && !hasCasinoOrCruise) return true;
  if (/\b(?:gmv\b|gross\s+merchandise|take\s+rate)\b/i.test(allDataText) && !unmistakable && !hasExplicitBanner) return true;
  if (!hasExplicitBanner && (!unmistakable || !hasNonZeroUnmistakable)) return true;
  return false;
}

export function runSportsEntertainmentAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: EntAuditOptions,
): EntAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: EntAuditCheck[] = [];
  const schedule: EntPeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    addWarning("Live Entertainment, Sports, Theme Parks, Cruises & Casinos audit requires an .xlsx, .csv, or .tsv workbook.");
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional Live Entertainment, Sports Franchises, Theme Parks, Cruises & Casinos Economics",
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
    let sheetCountScale: number | undefined;

    for (let r = 1; r < headerRow; r++) {
      for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
        const txt = getRowString(sheet, r, c);
        if (!txt) continue;
        bannerText += " " + txt;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(txt);
        if (sheetCountScale === undefined) sheetCountScale = inferCountScaleFromText(txt);
        if (sheetMoneyScale === undefined) {
          sheetMoneyScale = inferMoneyScaleFromText(stripNonMoneyScaleClauses(txt));
        }
      }
    }
    if (headerLabelText) {
      bannerText += " " + headerLabelText;
      if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
      if (sheetCountScale === undefined) sheetCountScale = inferCountScaleFromText(headerLabelText);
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
    const neutralScale = inferNeutralTableScale(bannerText);
    const baseMoneyScale = sheetMoneyScale ?? neutralScale ?? 1;
    const baseCountScale = sheetCountScale ?? neutralScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabels: string[] = [];
    let curMoneyScale = baseMoneyScale;
    let curCountScale = baseCountScale;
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
        const subCnt = inferCountScaleFromText(label);
        const hasExplicitMoneyCcy = new RegExp(CCY_TOK, "i").test(label);
        const subMoney = hasExplicitMoneyCcy ? inferMoneyScaleFromText(stripNonMoneyScaleClauses(label)) : undefined;
        const isStructuralCcy = new RegExp(`\\([^)]*${CCY_TOK}[^)]*\\)|\\bin\\s+(?:USD|EUR|GBP|CHF|JPY|KRW|CNY|HKD|SGD|MOP|BRL|CAD|AUD|INR)\\b`, "i").test(label);
        const subCcy = isStructuralCcy ? inferCurrencyFromText(label) : undefined;
        if (subCnt !== undefined) curCountScale = subCnt;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (subCcy) curSectionCcy = subCcy;
        continue;
      }

      numericDataLabels.push(label);
      const classified = classifyEntRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionCountScale: curCountScale,
        sectionCcy: curSectionCcy,
      });
    }

    let hasNonZeroUnmistakable = false;
    for (const er of extractedRows) {
      if (er.classified.isGeneric || !UNMISTAKABLE_ENT_KEYS.has(er.classified.key)) continue;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        const pv = parseNumericWithCurrency(cell).value;
        if (cellErrorCode(cell) !== null || (pv !== undefined && pv !== 0)) {
          hasNonZeroUnmistakable = true;
          break;
        }
      }
      if (hasNonZeroUnmistakable) break;
    }

    if (isNonEntSheet(sheet.name, bannerText, extractedRows, numericDataLabels.join(" "), hasNonZeroUnmistakable)) continue;

    // RT72-04: Respect sectionCcy (e.g. Wynn Macau MOP$/HK$) when extracted rows carry a consistent non-default section currency!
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

    // RT72-05: Whole-percent voting — require >= 2.5 to cast a whole-percent vote (so out-of-bounds decimals like 1.25/1.35/1.80 are NEVER silently divided by 100!)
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
        const maxWhole = er.classified.key === "UTILIZATION_PCT" ? 130 : er.classified.key === "PAYROLL_PCT" ? 150 : 100;
        if (av >= 2.5 && av <= maxWhole) sheetWholePctVotes += 3;
        else if (av > 0 && av <= 1.3) sheetDecPctVotes += 2;
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes >= sheetDecPctVotes;

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );

    for (const pc of sortedPeriodCols) {
      interface ValEntry {
        value: number;
        ref: EntCellRef;
        priority: number;
        scale: number;
        ccy: string;
        isCruiseOcc?: boolean;
      }

      const vals = new Map<EntKey, ValEntry>();
      const errKeys = new Map<EntKey, { code: string; ref: EntCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: EntCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
          } else if (!cellHasRealPercentFmt(cell) && (sheetUsesWholePct || Math.abs(v) >= 2.5)) {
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
            const rowScale = inferRowCountScale(er.label);
            usedScale = rowScale ?? er.sectionCountScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (UNIT_MONEY_KEYS.has(key)) {
          usedScale = 1;
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, {
            value: v,
            ref,
            priority: er.classified.priority,
            scale: usedScale,
            ccy: parsed.currency ?? er.sectionCcy,
            isCruiseOcc: er.classified.isCruiseOcc,
          });
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      // RT72-04: Derive active period currency from extracted section currencies!
      const periodCcys = new Set([...vals.values()].map((ve) => ve.ccy).filter(Boolean));
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;
      if (periodCcys.size > 1) {
        addWarning(`Mixed currencies detected in ${sheet.name} (${pc.label}): ${[...periodCcys].join(" vs ")}.`);
      }

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: EntCheckUnit,
        status: EntCheckStatus,
        detail: string,
        refs: EntCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `ENT-${checkSeq}`,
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
          `ENT_ERR_${k}`,
          `Formula Error in ${k} (${pc.label})`,
          "Finite numeric value",
          ek.code,
          "CURRENCY",
          "FAIL",
          `Cell ${ek.ref.sheet}!${ek.ref.address} (${ek.ref.label ?? k}) evaluated to spreadsheet error ${ek.code}.`,
          [ek.ref],
        );
      }

      const attendE = vals.get("ATTENDANCE");
      const capE = vals.get("CAPACITY");
      const utilE = vals.get("UTILIZATION_PCT");
      const atpE = vals.get("AVG_TICKET_PRICE");
      const ticketRevE = vals.get("TICKET_REV");
      const inParkPcE = vals.get("INPARK_PER_CAP");
      const inParkRevE = vals.get("INPARK_REV");
      const totPcE = vals.get("TOTAL_PER_CAP");
      const albdE = vals.get("ALBD");
      const cruiseNetRevE = vals.get("CRUISE_NET_REV");
      const cruiseYieldE = vals.get("CRUISE_NET_YIELD");
      const nccTotE = vals.get("NCC_EX_FUEL_TOTAL");
      const nccAlbdE = vals.get("NCC_EX_FUEL_PER_ALBD");
      const tDropE = vals.get("TABLE_DROP");
      const tHoldE = vals.get("TABLE_HOLD_PCT");
      const tWinE = vals.get("TABLE_WIN");
      const sHandleE = vals.get("SLOT_HANDLE");
      const sHoldE = vals.get("SLOT_HOLD_PCT");
      const sWinE = vals.get("SLOT_WIN");
      const othGamE = vals.get("OTHER_GAMING_WIN");
      const ggrE = vals.get("GGR");
      const mediaRevE = vals.get("MEDIA_RIGHTS_REV");
      const sponsRevE = vals.get("SPONSORSHIP_REV");
      const totRevE = vals.get("TOTAL_REV");
      const payrollE = vals.get("PLAYER_PAYROLL");
      const payrollPctE = vals.get("PAYROLL_PCT");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebitdaMgnE = vals.get("EBITDA_MARGIN");

      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, baseMoneyScale * 0.015);
      const localMoneyTol = (...entries: Array<ValEntry | undefined>) => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        const maxS = Math.max(baseMoneyScale, ...entries.map((e) => e?.scale ?? 1));
        return Math.max(100, maxS * 0.015);
      };
      const pctTol = 0.0025;
      const unitMoneyTol = 0.05;

      const isCruiseContext = Boolean(albdE || cruiseYieldE || cruiseNetRevE || nccAlbdE || utilE?.isCruiseOcc);

      // RT72-07: Complete domain guards (negative prices/revs/holds, >100% holds/EBITDA margin, >150% payroll!)
      let attendInvalid = false;
      let capInvalid = false;
      let albdInvalid = false;
      let utilInvalid = false;
      let atpInvalid = false;
      let inParkPcInvalid = false;
      let totPcInvalid = false;
      let ticketRevInvalid = false;
      let inParkRevInvalid = false;
      let cruiseYieldInvalid = false;
      let tDropInvalid = false;
      let tHoldInvalid = false;
      let sHandleInvalid = false;
      let sHoldInvalid = false;
      let ggrInvalid = false;
      let totRevInvalid = false;
      let payrollInvalid = false;
      let payrollPctInvalid = false;
      let ebitdaMgnInvalid = false;

      if (attendE && attendE.value < 0) {
        attendInvalid = true;
        pushCheck("ENT_ATTEND_DOMAIN_ERR", `Negative Attendance / PCDs (${pc.label})`, ">= 0", attendE.value, "COUNT", "FAIL", `Attendance (${formatCount(attendE.value)}) cannot be negative.`, [attendE.ref]);
      }
      if (capE && capE.value <= 0) {
        capInvalid = true;
        pushCheck("ENT_CAP_DOMAIN_ERR", `Non-Positive Venue Capacity (${pc.label})`, "> 0", capE.value, "COUNT", "FAIL", `Venue Capacity (${formatCount(capE.value)}) must be positive.`, [capE.ref]);
      }
      if (albdE && albdE.value <= 0) {
        albdInvalid = true;
        pushCheck("ENT_ALBD_DOMAIN_ERR", `Non-Positive Cruise ALBDs (${pc.label})`, "> 0", albdE.value, "COUNT", "FAIL", `Available Lower Berth Days (${formatCount(albdE.value)}) must be positive.`, [albdE.ref]);
      }
      const maxUtilBound = isCruiseContext ? 1.3 : 1.05;
      if (utilE && (utilE.value < 0 || utilE.value > maxUtilBound)) {
        utilInvalid = true;
        pushCheck("ENT_UTIL_DOMAIN_ERR", `Capacity Utilization / Occupancy Out of Bounds (${pc.label})`, `0.00% .. ${(maxUtilBound * 100).toFixed(0)}%`, utilE.value, "PERCENT", "FAIL", `Utilization/Occupancy (${(utilE.value * 100).toFixed(2)}%) exceeds institutional bounds.`, [utilE.ref]);
      }
      if (atpE && atpE.value < 0) {
        atpInvalid = true;
        pushCheck("ENT_ATP_DOMAIN_ERR", `Negative Average Ticket Price (${pc.label})`, ">= 0", atpE.value, "UNIT_MONEY", "FAIL", `Average Ticket Price (${formatEntUnitMoney(atpE.value, periodCcy)}) cannot be negative.`, [atpE.ref]);
      }
      if (inParkPcE && inParkPcE.value < 0) {
        inParkPcInvalid = true;
        pushCheck("ENT_INPARK_PC_DOMAIN_ERR", `Negative In-Park Per-Capita Spend (${pc.label})`, ">= 0", inParkPcE.value, "UNIT_MONEY", "FAIL", `In-Park Per-Cap (${formatEntUnitMoney(inParkPcE.value, periodCcy)}) cannot be negative.`, [inParkPcE.ref]);
      }
      if (totPcE && totPcE.value < 0) {
        totPcInvalid = true;
        pushCheck("ENT_TOT_PC_DOMAIN_ERR", `Negative Total Per-Capita Spend (${pc.label})`, ">= 0", totPcE.value, "UNIT_MONEY", "FAIL", `Total Per-Cap (${formatEntUnitMoney(totPcE.value, periodCcy)}) cannot be negative.`, [totPcE.ref]);
      }
      if (ticketRevE && ticketRevE.value < 0) {
        ticketRevInvalid = true;
        pushCheck("ENT_TICKET_REV_DOMAIN_ERR", `Negative Admissions / Ticket Revenue (${pc.label})`, ">= 0", ticketRevE.value, "CURRENCY", "FAIL", `Ticket Revenue (${formatEntMoney(ticketRevE.value, periodCcy)}) cannot be negative.`, [ticketRevE.ref]);
      }
      if (inParkRevE && inParkRevE.value < 0) {
        inParkRevInvalid = true;
        pushCheck("ENT_INPARK_REV_DOMAIN_ERR", `Negative In-Park / Onboard Revenue (${pc.label})`, ">= 0", inParkRevE.value, "CURRENCY", "FAIL", `In-Park Revenue (${formatEntMoney(inParkRevE.value, periodCcy)}) cannot be negative.`, [inParkRevE.ref]);
      }
      if (cruiseYieldE && cruiseYieldE.value < 0) {
        cruiseYieldInvalid = true;
        pushCheck("ENT_YIELD_DOMAIN_ERR", `Negative Cruise Net Yield (${pc.label})`, ">= 0", cruiseYieldE.value, "UNIT_MONEY", "FAIL", `Cruise Net Yield (${formatEntUnitMoney(cruiseYieldE.value, periodCcy)}/ALBD) cannot be negative.`, [cruiseYieldE.ref]);
      }
      if (tDropE && tDropE.value < 0) {
        tDropInvalid = true;
        pushCheck("ENT_TDROP_DOMAIN_ERR", `Negative Casino Table Drop (${pc.label})`, ">= 0", tDropE.value, "CURRENCY", "FAIL", `Table Drop (${formatEntMoney(tDropE.value, periodCcy)}) cannot be negative.`, [tDropE.ref]);
      }
      if (tHoldE && (tHoldE.value < 0 || tHoldE.value > 1.0)) {
        tHoldInvalid = true;
        pushCheck("ENT_THOLD_DOMAIN_ERR", `Casino Table Hold % Out of Bounds (${pc.label})`, "0.00% .. 100.00%", tHoldE.value, "PERCENT", "FAIL", `Table Hold (${(tHoldE.value * 100).toFixed(2)}%) must be in [0%, 100%].`, [tHoldE.ref]);
      }
      if (sHandleE && sHandleE.value < 0) {
        sHandleInvalid = true;
        pushCheck("ENT_SHANDLE_DOMAIN_ERR", `Negative Casino Slot Handle (${pc.label})`, ">= 0", sHandleE.value, "CURRENCY", "FAIL", `Slot Handle (${formatEntMoney(sHandleE.value, periodCcy)}) cannot be negative.`, [sHandleE.ref]);
      }
      if (sHoldE && (sHoldE.value < 0 || sHoldE.value > 1.0)) {
        sHoldInvalid = true;
        pushCheck("ENT_SHOLD_DOMAIN_ERR", `Casino Slot Hold % Out of Bounds (${pc.label})`, "0.00% .. 100.00%", sHoldE.value, "PERCENT", "FAIL", `Slot Hold (${(sHoldE.value * 100).toFixed(2)}%) must be in [0%, 100%].`, [sHoldE.ref]);
      }
      if (ggrE && ggrE.value < 0) {
        ggrInvalid = true;
        pushCheck("ENT_GGR_DOMAIN_ERR", `Negative Gross Gaming Revenue (${pc.label})`, ">= 0", ggrE.value, "CURRENCY", "FAIL", `GGR (${formatEntMoney(ggrE.value, periodCcy)}) cannot be negative.`, [ggrE.ref]);
      }
      if (totRevE && totRevE.value < 0) {
        totRevInvalid = true;
        pushCheck("ENT_REV_DOMAIN_ERR", `Negative Total Revenue (${pc.label})`, ">= 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatEntMoney(totRevE.value, periodCcy)}) cannot be negative.`, [totRevE.ref]);
      }
      if (payrollE && payrollE.value < 0) {
        payrollInvalid = true;
        pushCheck("ENT_PAYROLL_DOMAIN_ERR", `Negative Player Payroll (${pc.label})`, ">= 0", payrollE.value, "CURRENCY", "FAIL", `Player Payroll (${formatEntMoney(payrollE.value, periodCcy)}) cannot be negative.`, [payrollE.ref]);
      }
      if (payrollPctE && (payrollPctE.value < 0 || payrollPctE.value > 1.5)) {
        payrollPctInvalid = true;
        pushCheck("ENT_PAYROLL_PCT_DOMAIN_ERR", `Player Payroll % Out of Bounds (${pc.label})`, "0.00% .. 150.00%", payrollPctE.value, "PERCENT", "FAIL", `Player Payroll (${(payrollPctE.value * 100).toFixed(2)}%) is outside institutional bounds [0%, 150%].`, [payrollPctE.ref]);
      }
      if (ebitdaMgnE && ebitdaMgnE.value > 1.0) {
        ebitdaMgnInvalid = true;
        pushCheck("ENT_EBITDA_MARGIN_DOMAIN_ERR", `Adjusted EBITDA / EBITDAR Margin Exceeds 100% (${pc.label})`, "<= 100.00%", ebitdaMgnE.value, "PERCENT", "FAIL", `Margin (${(ebitdaMgnE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [ebitdaMgnE.ref]);
      }

      // 1. Attendance × Total Per-Capita Spend = Total Venue / Park Revenue Proof
      if (attendE && !attendInvalid && totPcE && !totPcInvalid && totRevE && !totRevInvalid) {
        const expRev = attendE.value * totPcE.value;
        const diff = totRevE.value - expRev;
        const tol =
          userMat !== undefined
            ? Math.max(userMat, 1e-6)
            : Math.max(localMoneyTol(totRevE), 0.005 * Math.max(Math.abs(expRev), Math.abs(totRevE.value)));
        pushCheck(
          "ENT_ATTEND_PERCAP_REV_PROOF",
          `Venue Attendance × Per-Capita Spend Revenue Proof (${pc.label})`,
          expRev,
          totRevE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Attendance (${formatCount(attendE.value)}) × Total Per-Cap (${formatEntUnitMoney(totPcE.value, periodCcy)}) = ${formatEntMoney(expRev, periodCcy)} vs reported ${formatEntMoney(totRevE.value, periodCcy)}.`,
          [attendE.ref, totPcE.ref, totRevE.ref],
          diff,
        );
      }

      // 2. Ticket Admissions Revenue Proof: Attendance × ATP = Admissions / Ticket Revenue
      if (attendE && !attendInvalid && atpE && !atpInvalid && ticketRevE && !ticketRevInvalid) {
        const expTkt = attendE.value * atpE.value;
        const diff = ticketRevE.value - expTkt;
        const tol =
          userMat !== undefined
            ? Math.max(userMat, 1e-6)
            : Math.max(localMoneyTol(ticketRevE), 0.005 * Math.max(Math.abs(expTkt), Math.abs(ticketRevE.value)));
        pushCheck(
          "ENT_TICKET_REV_PROOF",
          `Admissions / Ticket Revenue (Attendance × ATP) Proof (${pc.label})`,
          expTkt,
          ticketRevE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Attendance (${formatCount(attendE.value)}) × Avg Ticket Price (${formatEntUnitMoney(atpE.value, periodCcy)}) = ${formatEntMoney(expTkt, periodCcy)} vs reported ${formatEntMoney(ticketRevE.value, periodCcy)}.`,
          [attendE.ref, atpE.ref, ticketRevE.ref],
          diff,
        );
      }

      // 3. In-Park / Onboard Spend Proof: Attendance × In-Park Per-Cap = In-Park / Onboard Revenue
      if (attendE && !attendInvalid && inParkPcE && !inParkPcInvalid && inParkRevE && !inParkRevInvalid) {
        const expIp = attendE.value * inParkPcE.value;
        const diff = inParkRevE.value - expIp;
        const tol =
          userMat !== undefined
            ? Math.max(userMat, 1e-6)
            : Math.max(localMoneyTol(inParkRevE), 0.005 * Math.max(Math.abs(expIp), Math.abs(inParkRevE.value)));
        pushCheck(
          "ENT_INPARK_REV_PROOF",
          `In-Park / Onboard Concessions Revenue Proof (${pc.label})`,
          expIp,
          inParkRevE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Attendance (${formatCount(attendE.value)}) × In-Park/Onboard Per-Cap (${formatEntUnitMoney(inParkPcE.value, periodCcy)}) = ${formatEntMoney(expIp, periodCcy)} vs reported ${formatEntMoney(inParkRevE.value, periodCcy)}.`,
          [attendE.ref, inParkPcE.ref, inParkRevE.ref],
          diff,
        );
      }

      // 4. Venue Capacity Utilization / Cruise Occupancy Proof: Attendance (or PCDs) / Capacity (or ALBDs)
      const capDenomE = albdE && !albdInvalid ? albdE : capE && !capInvalid ? capE : undefined;
      if (attendE && !attendInvalid && capDenomE && utilE && !utilInvalid) {
        const expUtil = attendE.value / capDenomE.value;
        const diff = utilE.value - expUtil;
        pushCheck(
          "ENT_CAPACITY_UTIL_PROOF",
          `${isCruiseContext ? "Cruise Occupancy (PCD / ALBD)" : "Venue Capacity Utilization"} Proof (${pc.label})`,
          expUtil,
          utilE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `${isCruiseContext ? "PCDs" : "Attendance"} (${formatCount(attendE.value)}) / ${isCruiseContext ? "ALBDs" : "Capacity"} (${formatCount(capDenomE.value)}) = ${(expUtil * 100).toFixed(2)}% vs reported ${(utilE.value * 100).toFixed(2)}%.`,
          [attendE.ref, capDenomE.ref, utilE.ref],
          diff,
        );
      }

      // 5. Cruise Net Yield Proof: Net Cruise Revenue / ALBD = Net Yield ($/ALBD)
      const effCruiseRevE = cruiseNetRevE ?? (isCruiseContext ? totRevE : undefined);
      if (effCruiseRevE && albdE && !albdInvalid && cruiseYieldE && !cruiseYieldInvalid) {
        const expYield = effCruiseRevE.value / albdE.value;
        const diff = cruiseYieldE.value - expYield;
        const tol = Math.max(unitMoneyTol, 0.005 * Math.max(Math.abs(expYield), Math.abs(cruiseYieldE.value)));
        pushCheck(
          "ENT_CRUISE_NET_YIELD_PROOF",
          `Cruise Net Yield (Net Revenue / ALBD) Proof (${pc.label})`,
          expYield,
          cruiseYieldE.value,
          "UNIT_MONEY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Net Cruise Revenue (${formatEntMoney(effCruiseRevE.value, periodCcy)}) / ALBDs (${formatCount(albdE.value)}) = ${formatEntUnitMoney(expYield, periodCcy)}/ALBD vs reported ${formatEntUnitMoney(cruiseYieldE.value, periodCcy)}/ALBD.`,
          [effCruiseRevE.ref, albdE.ref, cruiseYieldE.ref],
          diff,
        );
      }

      // 6. Cruise Net Cruise Cost ex-Fuel (NCC) Proof: Sign-consistent magnitude comparison (RT72-10!)
      if (nccTotE && albdE && !albdInvalid && nccAlbdE) {
        const bothNeg = nccTotE.value < 0 && nccAlbdE.value < 0;
        const expNcc = bothNeg ? nccTotE.value / albdE.value : Math.abs(nccTotE.value) / albdE.value;
        const actNcc = bothNeg ? nccAlbdE.value : nccAlbdE.value;
        const diff = actNcc - expNcc;
        const tol = Math.max(unitMoneyTol, 0.005 * Math.max(Math.abs(expNcc), Math.abs(actNcc)));
        pushCheck(
          "ENT_CRUISE_NCC_PROOF",
          `Cruise NCC ex-Fuel per ALBD Proof (${pc.label})`,
          expNcc,
          actNcc,
          "UNIT_MONEY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `NCC ex-Fuel (${formatEntMoney(bothNeg ? nccTotE.value : Math.abs(nccTotE.value), periodCcy)}) / ALBDs (${formatCount(albdE.value)}) = ${formatEntUnitMoney(expNcc, periodCcy)}/ALBD vs reported ${formatEntUnitMoney(actNcc, periodCcy)}/ALBD.`,
          [nccTotE.ref, albdE.ref, nccAlbdE.ref],
          diff,
        );
      }

      // 7. Casino Table Games Win Proof: Table Drop × Table Hold % = Table Win
      if (tDropE && !tDropInvalid && tHoldE && !tHoldInvalid && tWinE) {
        const expTw = tDropE.value * tHoldE.value;
        const diff = tWinE.value - expTw;
        const tol =
          userMat !== undefined
            ? Math.max(userMat, 1e-6)
            : Math.max(localMoneyTol(tWinE), 0.005 * Math.max(Math.abs(expTw), Math.abs(tWinE.value)));
        pushCheck(
          "ENT_TABLE_HOLD_PROOF",
          `Casino Table Games Win (Drop × Hold %) Proof (${pc.label})`,
          expTw,
          tWinE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Table Drop (${formatEntMoney(tDropE.value, periodCcy)}) × Table Hold (${(tHoldE.value * 100).toFixed(2)}%) = ${formatEntMoney(expTw, periodCcy)} vs reported Table Win ${formatEntMoney(tWinE.value, periodCcy)}.`,
          [tDropE.ref, tHoldE.ref, tWinE.ref],
          diff,
        );
      }

      // 8. Casino Slot Win Proof: Slot Handle × Slot Win % = Slot Win
      if (sHandleE && !sHandleInvalid && sHoldE && !sHoldInvalid && sWinE) {
        const expSw = sHandleE.value * sHoldE.value;
        const diff = sWinE.value - expSw;
        const tol =
          userMat !== undefined
            ? Math.max(userMat, 1e-6)
            : Math.max(localMoneyTol(sWinE), 0.005 * Math.max(Math.abs(expSw), Math.abs(sWinE.value)));
        pushCheck(
          "ENT_SLOT_HOLD_PROOF",
          `Casino Slot Win (Handle × Slot Hold %) Proof (${pc.label})`,
          expSw,
          sWinE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Slot Handle (${formatEntMoney(sHandleE.value, periodCcy)}) × Slot Hold (${(sHoldE.value * 100).toFixed(2)}%) = ${formatEntMoney(expSw, periodCcy)} vs reported Slot Win ${formatEntMoney(sWinE.value, periodCcy)}.`,
          [sHandleE.ref, sHoldE.ref, sWinE.ref],
          diff,
        );
      }

      // 9. Gross Gaming Revenue (GGR) Bridge Proof: Table Win + Slot Win (+ Other Gaming Win) = GGR
      if (tWinE && sWinE && ggrE && !ggrInvalid) {
        const expGgr = tWinE.value + sWinE.value + (othGamE?.value ?? 0);
        const diff = ggrE.value - expGgr;
        const tol = localMoneyTol(tWinE, sWinE, othGamE, ggrE);
        const refs: EntCellRef[] = [tWinE.ref, sWinE.ref];
        if (othGamE) refs.push(othGamE.ref);
        refs.push(ggrE.ref);
        pushCheck(
          "ENT_GGR_BRIDGE_PROOF",
          `Casino Gross Gaming Revenue (GGR) Bridge Proof (${pc.label})`,
          expGgr,
          ggrE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Table Win (${formatEntMoney(tWinE.value, periodCcy)}) + Slot Win (${formatEntMoney(sWinE.value, periodCcy)})${othGamE ? ` + Other (${formatEntMoney(othGamE.value, periodCcy)})` : ""} = ${formatEntMoney(expGgr, periodCcy)} vs reported GGR ${formatEntMoney(ggrE.value, periodCcy)}.`,
          refs,
          diff,
        );
      }

      // 10. Sports Franchise Revenue Bridge Proof: Media/Broadcast + Gate/Ticket + Sponsorship = Total Revenue
      if (mediaRevE && ticketRevE && !ticketRevInvalid && sponsRevE && totRevE && !totRevInvalid) {
        const expSp = mediaRevE.value + ticketRevE.value + sponsRevE.value;
        const diff = totRevE.value - expSp;
        const tol = localMoneyTol(mediaRevE, ticketRevE, sponsRevE, totRevE);
        pushCheck(
          "ENT_SPORTS_REV_BRIDGE_PROOF",
          `Sports Franchise Revenue Bridge (Media + Gate + Sponsorship) Proof (${pc.label})`,
          expSp,
          totRevE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Media (${formatEntMoney(mediaRevE.value, periodCcy)}) + Gate (${formatEntMoney(ticketRevE.value, periodCcy)}) + Sponsorship (${formatEntMoney(sponsRevE.value, periodCcy)}) = ${formatEntMoney(expSp, periodCcy)} vs Total ${formatEntMoney(totRevE.value, periodCcy)}.`,
          [mediaRevE.ref, ticketRevE.ref, sponsRevE.ref, totRevE.ref],
          diff,
        );
      }

      // 11. Sports Player Payroll % of Revenue Proof
      if (payrollE && !payrollInvalid && totRevE && !totRevInvalid && totRevE.value > 0 && payrollPctE && !payrollPctInvalid) {
        const expPay = payrollE.value / totRevE.value;
        const diff = payrollPctE.value - expPay;
        pushCheck(
          "ENT_PAYROLL_PCT_PROOF",
          `Sports Player Payroll (% of Revenue) Proof (${pc.label})`,
          expPay,
          payrollPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Player Payroll (${formatEntMoney(payrollE.value, periodCcy)}) / Total Revenue (${formatEntMoney(totRevE.value, periodCcy)}) = ${(expPay * 100).toFixed(2)}% vs reported ${(payrollPctE.value * 100).toFixed(2)}%.`,
          [payrollE.ref, totRevE.ref, payrollPctE.ref],
          diff,
        );
      }

      // 12. Adjusted EBITDA / Property EBITDAR Margin Proof
      const ebitdaDenomE = totRevE && !totRevInvalid ? totRevE : cruiseNetRevE ?? (ggrE && !ggrInvalid ? ggrE : undefined);
      if (ebitdaE && ebitdaDenomE && ebitdaDenomE.value > 0 && ebitdaMgnE && !ebitdaMgnInvalid) {
        const expEm = ebitdaE.value / ebitdaDenomE.value;
        const diff = ebitdaMgnE.value - expEm;
        pushCheck(
          "ENT_EBITDA_MARGIN_PROOF",
          `Adjusted EBITDA / Property EBITDAR Margin Proof (${pc.label})`,
          expEm,
          ebitdaMgnE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Adj EBITDA/EBITDAR (${formatEntMoney(ebitdaE.value, periodCcy)}) / Revenue (${formatEntMoney(ebitdaDenomE.value, periodCcy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
          [ebitdaE.ref, ebitdaDenomE.ref, ebitdaMgnE.ref],
          diff,
        );
      }

      // ── 5 Independent AMBER Institutional Entertainment / Sports / Cruise / Casino Risk Watches ──
      const effUtil =
        utilE && !utilInvalid
          ? utilE.value
          : attendE && !attendInvalid && capDenomE
            ? attendE.value / capDenomE.value
            : undefined;
      const utilFloor = isCruiseContext ? 0.85 : 0.7;
      if (effUtil !== undefined && effUtil < utilFloor) {
        const refs = utilE ? [utilE.ref] : [attendE!.ref, capDenomE!.ref];
        pushCheck(
          "ENT_WATCH_LOW_UTIL",
          `${isCruiseContext ? "Low Cruise Occupancy Watch (< 85%)" : "Low Venue Capacity Utilization Watch (< 70%)"} (${pc.label})`,
          `>= ${(utilFloor * 100).toFixed(0)}%`,
          effUtil,
          "PERCENT",
          "WARNING",
          `${isCruiseContext ? "Cruise Occupancy" : "Venue Utilization"} (${(effUtil * 100).toFixed(2)}%) is below ${(utilFloor * 100).toFixed(0)}% institutional operating-leverage threshold.`,
          refs,
        );
      }

      const effPayPct =
        payrollPctE && !payrollPctInvalid
          ? payrollPctE.value
          : payrollE && !payrollInvalid && totRevE && !totRevInvalid && totRevE.value > 0
            ? payrollE.value / totRevE.value
            : undefined;
      if (effPayPct !== undefined && effPayPct > 0.65) {
        const refs = payrollPctE ? [payrollPctE.ref] : [payrollE!.ref, totRevE!.ref];
        pushCheck(
          "ENT_WATCH_HIGH_PAYROLL",
          `Elevated Sports Player Payroll Watch (> 65% of Revenue) (${pc.label})`,
          "<= 65.00%",
          effPayPct,
          "PERCENT",
          "WARNING",
          `Player Payroll (${(effPayPct * 100).toFixed(2)}% of Revenue) exceeds 65% luxury-tax / franchise profitability guardrail.`,
          refs,
        );
      }

      // RT72-07: Emit independent Table Hold AND Slot Hold watches so dual breaches never swallow Slot Hold!
      const effTableHold = tHoldE && !tHoldInvalid ? tHoldE.value : tWinE && tDropE && !tDropInvalid && tDropE.value > 0 ? tWinE.value / tDropE.value : undefined;
      const effSlotHold = sHoldE && !sHoldInvalid ? sHoldE.value : sWinE && sHandleE && !sHandleInvalid && sHandleE.value > 0 ? sWinE.value / sHandleE.value : undefined;
      if (effTableHold !== undefined && (effTableHold < 0.12 || effTableHold > 0.3)) {
        const refs = tHoldE ? [tHoldE.ref] : [tWinE!.ref, tDropE!.ref];
        pushCheck(
          "ENT_WATCH_HOLD_VARIANCE",
          `Casino Table Hold % Variance Watch (${pc.label})`,
          "12.00% .. 30.00% Table Hold",
          effTableHold,
          "PERCENT",
          "WARNING",
          `Table Games Hold (${(effTableHold * 100).toFixed(2)}%) is outside normal 12%-30% band — normalize luck-adjusted EBITDAR.`,
          refs,
        );
      }
      if (effSlotHold !== undefined && effSlotHold < 0.05) {
        const refs = sHoldE ? [sHoldE.ref] : [sWinE!.ref, sHandleE!.ref];
        pushCheck(
          "ENT_WATCH_HOLD_VARIANCE",
          `Casino Slot Hold % Variance Watch (${pc.label})`,
          ">= 5.00% Slot Hold",
          effSlotHold,
          "PERCENT",
          "WARNING",
          `Slot Hold (${(effSlotHold * 100).toFixed(2)}%) is below 5.0% — monitor promotional free-play dilution.`,
          refs,
        );
      }

      const effYield = cruiseYieldE && !cruiseYieldInvalid ? cruiseYieldE.value : effCruiseRevE && albdE && !albdInvalid ? effCruiseRevE.value / albdE.value : undefined;
      const effNcc = nccAlbdE ? Math.abs(nccAlbdE.value) : nccTotE && albdE && !albdInvalid ? Math.abs(nccTotE.value) / albdE.value : undefined;
      if (effYield !== undefined && effYield > 0 && effNcc !== undefined && effNcc / effYield > 0.75) {
        const ratio = effNcc / effYield;
        const refs: EntCellRef[] = [];
        if (nccAlbdE) refs.push(nccAlbdE.ref);
        else if (nccTotE) refs.push(nccTotE.ref);
        if (cruiseYieldE) refs.push(cruiseYieldE.ref);
        else if (effCruiseRevE) refs.push(effCruiseRevE.ref);
        pushCheck(
          "ENT_WATCH_CRUISE_COST_SQUEEZE",
          `Cruise Cost Squeeze Watch (NCC ex-Fuel > 75% of Net Yield) (${pc.label})`,
          "<= 75.00% of Net Yield",
          ratio,
          "PERCENT",
          "WARNING",
          `NCC ex-Fuel (${formatEntUnitMoney(effNcc, periodCcy)}/ALBD) consumes ${(ratio * 100).toFixed(2)}% of Net Yield (${formatEntUnitMoney(effYield, periodCcy)}/ALBD).`,
          refs,
        );
      }

      const effEm = ebitdaMgnE && !ebitdaMgnInvalid ? ebitdaMgnE.value : ebitdaE && ebitdaDenomE && ebitdaDenomE.value > 0 ? ebitdaE.value / ebitdaDenomE.value : undefined;
      if (effEm !== undefined && effEm < 0.15) {
        const refs = ebitdaMgnE ? [ebitdaMgnE.ref] : [ebitdaE!.ref, ebitdaDenomE!.ref];
        pushCheck(
          "ENT_WATCH_WEAK_EBITDA",
          `Weak Venue / Property EBITDAR Margin Watch (< 15%) (${pc.label})`,
          ">= 15.00%",
          effEm,
          "PERCENT",
          "WARNING",
          `Adjusted EBITDA / Property EBITDAR Margin (${(effEm * 100).toFixed(2)}%) is below 15.0% institutional benchmark.`,
          refs,
        );
      }

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        attendance: attendE?.value,
        capacity: capE?.value,
        utilizationPct: effUtil,
        avgTicketPrice: atpE?.value,
        ticketRevenue: ticketRevE?.value,
        inParkPerCap: inParkPcE?.value,
        inParkRevenue: inParkRevE?.value,
        totalPerCapSpend: totPcE?.value,
        albd: albdE?.value,
        cruiseNetRevenue: effCruiseRevE?.value,
        cruiseNetYield: effYield,
        nccExFuelTotal: nccTotE?.value,
        nccExFuelPerAlbd: effNcc,
        tableDrop: tDropE?.value,
        tableHoldPct: effTableHold,
        tableWin: tWinE?.value,
        slotHandle: sHandleE?.value,
        slotHoldPct: effSlotHold,
        slotWin: sWinE?.value,
        otherGamingWin: othGamE?.value,
        ggr: ggrE?.value,
        mediaRightsRev: mediaRevE?.value,
        sponsorshipRev: sponsRevE?.value,
        totalRevenue: totRevE?.value,
        playerPayroll: payrollE?.value,
        payrollPct: effPayPct,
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

  const overallStatus: EntAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const latestRow = schedule.length > 0 ? schedule[schedule.length - 1] : undefined;
  const pickLatestRow = <K extends keyof EntPeriodSchedule>(k: K): EntPeriodSchedule | undefined => {
    for (let i = schedule.length - 1; i >= 0; i--) {
      if (schedule[i]![k] !== undefined) return schedule[i]!;
    }
    return undefined;
  };
  const attRow = pickLatestRow("attendance");
  const pcRow = pickLatestRow("totalPerCapSpend");
  const yieldRow = pickLatestRow("cruiseNetYield");
  const ggrRow = pickLatestRow("ggr");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Live Entertainment, Sports Franchises, Theme Parks, Cruises & Casinos Economics",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestAttendance: attRow?.attendance,
      latestAttendancePeriod: attRow?.period,
      latestUtilizationPct: pickLatestRow("utilizationPct")?.utilizationPct,
      latestTotalPerCapSpend: pcRow?.totalPerCapSpend,
      latestTotalPerCapCurrency: pcRow?.currency,
      latestCruiseNetYield: yieldRow?.cruiseNetYield,
      latestCruiseNetYieldCurrency: yieldRow?.currency,
      latestGgr: ggrRow?.ggr,
      latestGgrCurrency: ggrRow?.currency,
      latestTableHoldPct: pickLatestRow("tableHoldPct")?.tableHoldPct,
      latestPayrollPct: pickLatestRow("payrollPct")?.payrollPct,
      latestEbitdaMarginPct: pickLatestRow("ebitdaMarginPct")?.ebitdaMarginPct,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildSportsEntertainmentAuditMemoMarkdown(
  report: EntAuditReport,
  meta?: EngagementMetadata,
): string {
  const esc = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  const ccy = report.metrics.latestCurrency ?? report.currency;
  const lines: string[] = [
    `# Crossfoot Institutional Live Entertainment, Sports, Theme Parks, Cruises & Casinos Audit Memo`,
    ``,
    `- **Client / Source:** ${meta?.clientName ? esc(meta.clientName) : esc(report.sourceName)}`,
    ...(meta?.engagementPeriod ? [`- **Period:** ${esc(meta.engagementPeriod)}`] : []),
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestAttendance !== undefined) {
    lines.push(`- **Latest Attendance / PCDs (${esc(report.metrics.latestAttendancePeriod ?? report.metrics.latestPeriod ?? "Latest")}):** ${formatCount(report.metrics.latestAttendance)}`);
  }
  if (report.metrics.latestUtilizationPct !== undefined) {
    lines.push(`- **Latest Venue Utilization / Cruise Occupancy:** ${(report.metrics.latestUtilizationPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestTotalPerCapSpend !== undefined) {
    lines.push(`- **Latest Total Per-Capita Spend:** ${formatEntUnitMoney(report.metrics.latestTotalPerCapSpend, report.metrics.latestTotalPerCapCurrency ?? ccy)}`);
  }
  if (report.metrics.latestCruiseNetYield !== undefined) {
    lines.push(`- **Latest Cruise Net Yield:** ${formatEntUnitMoney(report.metrics.latestCruiseNetYield, report.metrics.latestCruiseNetYieldCurrency ?? ccy)}/ALBD`);
  }
  if (report.metrics.latestGgr !== undefined) {
    lines.push(`- **Latest Gross Gaming Revenue (GGR):** ${formatEntMoney(report.metrics.latestGgr, report.metrics.latestGgrCurrency ?? ccy)}`);
  }
  if (report.metrics.latestTableHoldPct !== undefined) {
    lines.push(`- **Latest Casino Table Hold %:** ${(report.metrics.latestTableHoldPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestPayrollPct !== undefined) {
    lines.push(`- **Latest Player Payroll % of Revenue:** ${(report.metrics.latestPayrollPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestEbitdaMarginPct !== undefined) {
    lines.push(`- **Latest Adjusted EBITDA / EBITDAR Margin:** ${(report.metrics.latestEbitdaMarginPct * 100).toFixed(2)}%`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Audit Notices & Warnings`);
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }

  lines.push(``, `## Audit Checks`);
  if (report.checks.length === 0) {
    lines.push(`_No live entertainment, sports franchise, theme park, cruise, or casino schedules detected in workbook._`);
  } else {
    lines.push(`| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`);
    lines.push(`| --- | --- | --- | --- | --- | --- | --- | --- |`);
    const fmt = (v: number | string, u: EntCheckUnit, c: string) => {
      if (typeof v !== "number") return esc(String(v));
      if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
      if (u === "UNIT_MONEY") return formatEntUnitMoney(v, c);
      if (u === "COUNT") return formatCount(v);
      return formatEntMoney(v, c);
    };
    for (const c of report.checks) {
      const refStr = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ");
      lines.push(
        `| ${c.id} | ${esc(c.period)} | ${esc(c.label)} | ${fmt(c.expected, c.unit, c.currency)} | ${fmt(c.actual, c.unit, c.currency)} | ${esc(refStr)} | **${c.status}** | ${esc(c.detail)} |`,
      );
    }
  }

  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic institutional entertainment & venue audit)._`);
  return lines.join("\n");
}

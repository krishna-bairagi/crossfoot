/**
 * Crossfoot v7.8.0 — Commercial Engine #56:
 * Institutional Industrial Machinery, Equipment Rental, MRO & Construction Engineering Economics Audit Engine.
 *
 * Audits Caterpillar, Deere Construction, United Rentals (URI), Ashtead/Sunbelt Rentals, Fluor, Jacobs,
 * AECOM, Vinci, Honeywell, GE Aerospace MRO, Otis, Carrier & Trane:
 *  1. Equipment Rental Fleet Time Utilization: Days on Rent / Available Fleet Days = Time Utilization %
 *  2. Equipment Rental Dollar Utilization: Annualized Rental Revenue / Average (or Ending) Fleet OEC = Dollar Util %
 *  3. Fleet Original Equipment Cost (OEC) Rollforward & Series-Grouped Carryforward: Beg + Gross CapEx − Disposals = End
 *  4. Net Rental CapEx Bridge: Gross Rental CapEx − Disposal Proceeds = Net Rental CapEx
 *  5. Aftermarket Parts & Service Attachment %: Aftermarket & MRO Revenue / Total Industrial Revenue = Aftermarket Mix %
 *  6. Industrial Book-to-Bill Ratio: New Orders / Industrial Revenue = Book-to-Bill (x)
 *  7. Industrial Backlog Rollforward, Contiguous Carryforward & Months Coverage: Beg + Orders − Rev = End; End / (Rev/12)
 *  8. ASC 606 Construction / EPC Percentage-of-Completion (POC): Costs Incurred / EAC = % Complete; Contract Value × % = Earned Rev
 *  9. Construction Over/Under-Billings (CIE / BIE): Earned Revenue − Progress Billings = CIE − BIE
 * 10. Industrial Gross Profit Bridge, Gross Margin % & Adjusted EBITDA Margin % Proofs
 * + 5 Independent AMBER Institutional Industrial & Equipment Risk Watches (Low Time Util < 60%, Low Dollar Util < 45%,
 *   Weak Book-to-Bill < 0.90x, Aging Rental Fleet > 54 mos, High Unbilled CIE > 15% of Revenue).
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type IndEquipCheckUnit = "CURRENCY" | "PERCENT" | "COUNT" | "MULTIPLE" | "MONTHS";
export type IndEquipCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface IndEquipCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface IndEquipAuditCheck {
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
  unit: IndEquipCheckUnit;
  status: IndEquipCheckStatus;
  detail: string;
  refs: IndEquipCellRef[];
}

export interface IndEquipPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Equipment Rental & Fleet OEC
  begOec?: number;
  grossRentalCapex?: number;
  oecDisposals?: number;
  endOec?: number;
  disposalProceeds?: number;
  netRentalCapex?: number;
  rentalRevenue?: number;
  daysOnRent?: number;
  availFleetDays?: number;
  timeUtilPct?: number;
  dollarUtilPct?: number;
  fleetAgeMonths?: number;
  // Industrial OEM, Aftermarket MRO & Backlog
  totalRevenue?: number;
  aftermarketRev?: number;
  aftermarketMixPct?: number;
  newOrders?: number;
  bookToBill?: number;
  begBacklog?: number;
  endBacklog?: number;
  backlogMonths?: number;
  // ASC 606 Construction / EPC POC & CIE/BIE
  contractValue?: number;
  cumCostsIncurred?: number;
  estTotalCost?: number;
  pocPct?: number;
  cumEarnedRev?: number;
  progressBillings?: number;
  cieUnderbillings?: number;
  bieOverbillings?: number;
  netBillingsPos?: number;
  // P&L Margins
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  moneyTol: number;
  begOecRefAddr?: string;
  endOecRefAddr?: string;
  begBacklogRefAddr?: string;
  endBacklogRefAddr?: string;
  totalRevRefAddr?: string;
}

export interface IndEquipAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestTimeUtilPct?: number;
  latestDollarUtilPct?: number;
  latestFleetAgeMonths?: number;
  latestAftermarketMixPct?: number;
  latestBookToBill?: number;
  latestBacklogMonths?: number;
  latestPocPct?: number;
  latestGrossMarginPct?: number;
  latestEbitdaMarginPct?: number;
}

export interface IndEquipAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: IndEquipAuditMetrics;
  schedule: IndEquipPeriodSchedule[];
  checks: IndEquipAuditCheck[];
  warnings: string[];
}

export interface IndEquipAuditOptions {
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

export function formatIndEquipMoney(val: number, ccy = "USD"): string {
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

function formatQty(val: number): string {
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
    .replace(
      /\b(?:fleet\s+days?|days?\s+on\s+rent|available\s+(?:fleet\s+)?days?|equipment\s+days?|rental\s+days?|units?|machines?|assets?)\s*\(?\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[tbmk])\s*\)?/gi,
      " ",
    )
    .replace(/\(\s*(?:in\s+)?(?:billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:fleet\s+days?|days?|units?|machines?)\s*\)/gi, " ");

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

function inferFleetDaysScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const m =
    text.match(/\b(?:fleet\s+days?|days?\s+on\s+rent|available\s+(?:fleet\s+)?days?|equipment\s+days?|rental\s+days?)\s*\(?\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[bmk])\b/i) ??
    text.match(/\(\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?)\s+(?:of\s+)?(?:fleet\s+days?|days?)\s*\)/i);
  return m ? parseUnitToken(m[1]!) : undefined;
}

function inferRowScale(label: string): number | undefined {
  if (!label) return undefined;
  const m = new RegExp(
    `\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actual|exact|ones|unscaled|mm|[TBMK])(?:\\s+(?:of\\s+)?(?:days?|fleet\\s+days?|units?))?\\s*\\)`,
    "i",
  ).exec(label);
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
  isZeroDash?: boolean;
} {
  if (!cell) return { value: undefined };
  if (cellErrorCode(cell) !== null) return { value: undefined };
  if (cell.isZeroDash) return { value: 0, isZeroDash: true };
  const eff = cellEffectiveValue(cell);
  const nfBps = Boolean(cell.isBpsFmt) || (typeof cell.numFmt === "string" && /\bbps\b/i.test(cell.numFmt));
  if (typeof eff === "number" && Number.isFinite(eff)) {
    return { value: eff, hadBps: nfBps || undefined, hasInlineSuffix: cell.inlineSuffixScaled || undefined };
  }
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^(?:n\/?a|nm|n\/?m|none)$/i.test(s)) return { value: undefined };
    if (/^[-–—\u2212]+$/.test(s) || /^nil$/i.test(s)) return { value: 0, isZeroDash: true };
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
      .replace(/\s+\b(?:mos?|months?|days?|x)\b/gi, "")
      .replace(/(?<=\d)(?:x|mos?)\b/gi, "")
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
  if (/(?:^|[\s\-_/]|(?<=\d))9m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M9", year, sub: 3, months: 9 };
  if (/(?:^|[\s\-_/]|(?<=\d))6m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M6", year, sub: 2, months: 6 };
  if (/(?:^|[\s\-_/]|(?<=\d))3m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M3", year, sub: 1, months: 3 };
  if (/(?:^|[\s\-_/]|(?<=\d))ytd(?:$|[\s\-_/']|(?=\d))/i.test(p)) {
    const qYtd = p.match(/(?:^|\b|(?<=\d))(?:q([1-4])|([1-4])q)(?:\b|(?=\d)|(?=\s|$))/i);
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
  const info = parsePeriodInfo(p);
  if (info.year === 0) return 99990000 + idx;
  let sub = 1200;
  if (info.kind === "Q") sub = info.sub * 300;
  else if (info.kind === "H") sub = info.sub === 1 ? 600 : 1200;
  else if (info.kind === "M3") sub = 301;
  else if (info.kind === "M6") sub = 601;
  else if (info.kind === "M9") sub = 901;
  else if (info.kind === "YTD") sub = info.sub > 0 ? info.sub * 300 + 2 : 1150;
  return info.year * 10000 + sub + idx * 0.0001;
}

function areContiguousPeriods(prevPeriod: string, nextPeriod: string): boolean {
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

type IndKey =
  | "BEG_OEC"
  | "GROSS_RENTAL_CAPEX"
  | "OEC_DISPOSALS"
  | "END_OEC"
  | "DISPOSAL_PROCEEDS"
  | "NET_RENTAL_CAPEX"
  | "RENTAL_REV"
  | "DAYS_ON_RENT"
  | "AVAIL_FLEET_DAYS"
  | "TIME_UTIL"
  | "DOLLAR_UTIL"
  | "FLEET_AGE_MONTHS"
  | "TOTAL_REV"
  | "AFTERMARKET_REV"
  | "AFTERMARKET_MIX"
  | "NEW_ORDERS"
  | "BOOK_TO_BILL"
  | "BEG_BACKLOG"
  | "END_BACKLOG"
  | "BACKLOG_MONTHS"
  | "CONTRACT_VALUE"
  | "CUM_COSTS_INCURRED"
  | "EST_TOTAL_COST"
  | "POC_PCT"
  | "CUM_EARNED_REV"
  | "PROGRESS_BILLINGS"
  | "CIE_UNDERBILLINGS"
  | "BIE_OVERBILLINGS"
  | "NET_BILLINGS_POS"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN"
  | "EBITDA"
  | "EBITDA_MARGIN";

interface ClassifiedIndRow {
  key: IndKey;
  priority: number;
  isGeneric?: boolean;
}

function classifyIndEquipRow(labelRaw: string): ClassifiedIndRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;

  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy|qoq|mom|bps\s+ch(?:g|ange)|delta\s+vs|variance)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|core|normalized)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasMoneyMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);
  const hasRateSlash = /\bper\s+|\/\s*(?:day|hr|hour|unit|machine|share|yr|mo)\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actual)|mm|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actual)|'?000s?|actual|exact|unscaled|%|bps|x|mos?|months?|days?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Equipment Rental Fleet & OEC
  if (/\b(?:(?:fleet\s+|equipment\s+)?time\s+utilization|physical\s+utilization)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "TIME_UTIL", priority: prio };
  }
  if (/\b(?:(?:fleet\s+|equipment\s+)?dollar\s+utilization|financial\s+utilization|oec\s+yield)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "DOLLAR_UTIL", priority: prio };
  }
  if (/\b(?:average\s+fleet\s+age|fleet\s+age)\b/i.test(lClean) && !hasMoneyMarker && !hasPctMarker) {
    return { key: "FLEET_AGE_MONTHS", priority: prio };
  }
  if (/\b(?:days?\s+on\s+rent|rented\s+(?:equipment\s+|fleet\s+)?days?|billed\s+rental\s+days?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "DAYS_ON_RENT", priority: prio };
  }
  if (/\b(?:available\s+(?:fleet\s+|rental\s+|equipment\s+)?days?|total\s+(?:fleet\s+|equipment\s+)?days?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "AVAIL_FLEET_DAYS", priority: prio };
  }
  if (/\b(?:(?:beginning|opening)\s+(?:rental\s+)?(?:fleet\s+)?oec|(?:beginning|opening)\s+original\s+equipment\s+cost|(?:fleet\s+)?oec,?\s+(?:beginning|opening))\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "BEG_OEC", priority: prio };
  }
  if (/\b(?:gross\s+rental\s+(?:equipment\s+)?cap(?:ital\s+expenditures?|ex)|rental\s+fleet\s+additions?|oec\s+additions?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "GROSS_RENTAL_CAPEX", priority: prio };
  }
  if (/\b(?:(?:fleet\s+)?oec\s+(?:disposals?|retirements?)|(?:fleet\s+)?disposals?\s+at\s+oec|original\s+cost\s+of\s+(?:fleet\s+)?disposals?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "OEC_DISPOSALS", priority: prio };
  }
  if (/\b(?:ending\s+(?:fleet\s+)?oec|ending\s+original\s+equipment\s+cost|(?:fleet\s+)?oec(?:,?\s+ending)?|original\s+equipment\s+cost)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\b(?:beginning|opening|average|avg|disposal|addition|yield)\b/i.test(l)) {
    return { key: "END_OEC", priority: /\b(?:ending|closing)\b/i.test(l) ? prio + 1 : prio };
  }
  if (/\b(?:proceeds?\s+from\s+(?:fleet\s+|rental\s+equipment\s+)?(?:disposals?|sales?)|(?:(?:fleet|equipment|rental)\s+)?disposal\s+proceeds?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "DISPOSAL_PROCEEDS", priority: prio };
  }
  if (/\b(?:net\s+rental\s+(?:equipment\s+)?cap(?:ital\s+expenditures?|ex))\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "NET_RENTAL_CAPEX", priority: prio };
  }
  if (/\b(?:equipment\s+rental\s+revenues?|rental\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\b(?:growth|margin|cost)\b/i.test(l)) {
    return { key: "RENTAL_REV", priority: prio, isGeneric: !/\bequipment\s+rental\b/i.test(l) };
  }

  // 2. Industrial OEM, Aftermarket MRO & Backlog
  if (
    (/\b(?:aftermarket(?:\s+parts?\s*(?:and|&|\/)\s*services?)?|parts?\s*(?:and|&|\/)\s*services?|mro)\s*(?:mix|attachment|share|as\s+(?:a\s+)?%|%|pct|ratio)(?=$|[\s,;:)/])/i.test(l) ||
      (hasPctMarker && /\b(?:aftermarket|parts?\s*(?:and|&|\/)\s*services?|mro)\b/i.test(lClean) && !/\b(?:growth|margin|change)\b/i.test(lClean))) &&
    !hasMoneyMarker
  ) {
    return { key: "AFTERMARKET_MIX", priority: prio };
  }
  if (/\b(?:aftermarket(?:\s+parts?\s*(?:and|&)\s*services?)?\s+revenues?|parts?\s*(?:and|&|\/)\s*services?\s+revenues?|mro\s+(?:services?\s+)?revenues?|service\s+and\s+parts\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "AFTERMARKET_REV", priority: prio };
  }
  if (/\b(?:book[- ]to[- ]bill(?:\s+ratio)?)\b/i.test(lClean) && !hasMoneyMarker && !hasPctMarker) {
    return { key: "BOOK_TO_BILL", priority: prio, isGeneric: true };
  }
  if (/\b(?:new\s+(?:equipment\s+|industrial\s+|epc\s+)?orders?|order\s+intake|industrial\s+bookings?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\b(?:backlog|book[- ]to[- ]bill)\b/i.test(l)) {
    return { key: "NEW_ORDERS", priority: prio, isGeneric: !/\b(?:equipment|industrial|epc|order\s+intake)\b/i.test(l) };
  }
  if (/\b(?:backlog\s+(?:coverage|months?|burn|runway)|months?\s+of\s+backlog)\b/i.test(lClean) && !hasMoneyMarker && !hasPctMarker) {
    return { key: "BACKLOG_MONTHS", priority: prio };
  }
  if (/\b(?:beginning\s+(?:order\s+|construction\s+|epc\s+)?backlog|backlog,?\s+beginning)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "BEG_BACKLOG", priority: prio, isGeneric: !/\b(?:order|construction|epc|industrial)\b/i.test(l) };
  }
  if (/\b(?:ending\s+(?:order\s+|construction\s+|epc\s+)?backlog|(?:total\s+)?(?:order\s+|construction\s+|epc\s+)?backlog(?:,?\s+ending)?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\b(?:beginning|opening|months?|coverage|burn|runway|change|cancellations?|adjustments?|fx|currency|acquisitions?|divestitures?|conversion|margin|removals?)\b/i.test(l)) {
    return { key: "END_BACKLOG", priority: /\b(?:ending|closing)\b/i.test(l) ? prio + 1 : prio, isGeneric: !/\b(?:order|construction|epc|industrial)\b/i.test(l) };
  }

  // 3. ASC 606 Construction / EPC Percentage-of-Completion (POC) & CIE/BIE
  if (
    (/\b(?:percentage[- ]of[- ]completion|percent(?:age)?\s+complete)\b/i.test(lClean) ||
      /\bpoc\s*(?:%|pct|percent(?:age)?|ratio)(?=$|[\s,;:)/])/i.test(l) ||
      (hasPctMarker && /\bpoc\b/i.test(lClean))) &&
    !hasMoneyMarker &&
    !/\b(?:revenues?|sales|costs?|profits?|billings?|backlog|eac|margin|assets?|liabilit(?:y|ies))\b/i.test(lClean)
  ) {
    return { key: "POC_PCT", priority: prio };
  }
  if (/\b(?:total\s+(?:construction\s+|epc\s+)?contract\s+(?:value|price)|fixed[- ]price\s+contract\s+value)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "CONTRACT_VALUE", priority: prio };
  }
  if (/\b(?:cumulative\s+(?:contract\s+)?costs?\s+incurred|costs?\s+incurred\s+to\s+date)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "CUM_COSTS_INCURRED", priority: prio };
  }
  if (/\b(?:total\s+estimated\s+(?:contract\s+)?costs?|estimated\s+cost\s+at\s+completion|\beac\b)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "EST_TOTAL_COST", priority: prio };
  }
  if (/\b(?:cumulative\s+(?:earned|recognized)\s+(?:contract\s+)?revenues?|earned\s+contract\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "CUM_EARNED_REV", priority: prio };
  }
  if (/\b(?:(?:cumulative\s+)?progress\s+billings?|billings?\s+to\s+date)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "PROGRESS_BILLINGS", priority: prio };
  }
  if (
    (/\bnet\s+(?:under[- ]?(?:billings?)?\s*\/\s*\(?over[- ]?(?:billings?)?\)?[- ]?billings?|underbillings?\s*\/\s*\(?overbillings?\)?|over[- ]?(?:billings?)?\s*\/\s*\(?under[- ]?(?:billings?)?\)?[- ]?billings?|overbillings?\s*\/\s*\(?underbillings?\)?|cie\s*\/\s*\(?bie\)?|bie\s*\/\s*\(?cie\)?|billings?\s+position)\b/i.test(
      lClean,
    ) ||
      /\bnet\s+(?:under|over)\s*\/\s*\(?(?:over|under)\)?[- ]?billings?\b/i.test(l)) &&
    !hasPctMarker &&
    !hasRateSlash
  ) {
    return { key: "NET_BILLINGS_POS", priority: prio };
  }
  if (/\b(?:costs?\s+(?:and\s+estimated\s+earnings?\s+)?in\s+excess\s+of\s+billings?|\bcie\b|under[- ]?billings?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "CIE_UNDERBILLINGS", priority: prio };
  }
  if (/\b(?:billings?\s+in\s+excess\s+of\s+costs?(?:\s+and\s+estimated\s+earnings?)?|\bbie\b|over[- ]?billings?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "BIE_OVERBILLINGS", priority: prio };
  }

  // 4. Industrial P&L
  if (/\b(?:(?:industrial\s+|adjusted\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "GROSS_MARGIN", priority: prio, isGeneric: !/\bindustrial\b/i.test(l) };
  }
  if (/\b(?:(?:adjusted\s+)?ebitda\s+margin)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "EBITDA_MARGIN", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\bmargin\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?ebitda)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\bmargin\b/i.test(l)) {
    return { key: "EBITDA", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:cost\s+of\s+(?:goods\s+sold|sales|revenues?)|\bcogs\b)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "COGS", priority: prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:total|consolidated|industrial|machinery|epc|construction)\s+(?:net\s+)?(?:revenues?|sales)|total\s+sales|net\s+(?:revenues?|sales))\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasRateSlash &&
    !/\b(?:rental|aftermarket|parts|mro|earned|cost(?:\s+of)?|margin|ratio|growth)\b/i.test(l)
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : prio, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<IndKey>(["TIME_UTIL", "DOLLAR_UTIL", "AFTERMARKET_MIX", "POC_PCT", "GROSS_MARGIN", "EBITDA_MARGIN"]);
const MONEY_KEYS = new Set<IndKey>([
  "BEG_OEC",
  "GROSS_RENTAL_CAPEX",
  "OEC_DISPOSALS",
  "END_OEC",
  "DISPOSAL_PROCEEDS",
  "NET_RENTAL_CAPEX",
  "RENTAL_REV",
  "TOTAL_REV",
  "AFTERMARKET_REV",
  "NEW_ORDERS",
  "BEG_BACKLOG",
  "END_BACKLOG",
  "CONTRACT_VALUE",
  "CUM_COSTS_INCURRED",
  "EST_TOTAL_COST",
  "CUM_EARNED_REV",
  "PROGRESS_BILLINGS",
  "CIE_UNDERBILLINGS",
  "BIE_OVERBILLINGS",
  "NET_BILLINGS_POS",
  "COGS",
  "GROSS_PROFIT",
  "EBITDA",
]);
const FLEET_DAY_KEYS = new Set<IndKey>(["DAYS_ON_RENT", "AVAIL_FLEET_DAYS"]);
const MULT_KEYS = new Set<IndKey>(["BOOK_TO_BILL"]);
const MONTH_KEYS = new Set<IndKey>(["FLEET_AGE_MONTHS", "BACKLOG_MONTHS"]);

const UNMISTAKABLE_IND_KEYS = new Set<IndKey>([
  "BEG_OEC",
  "GROSS_RENTAL_CAPEX",
  "OEC_DISPOSALS",
  "END_OEC",
  "DISPOSAL_PROCEEDS",
  "NET_RENTAL_CAPEX",
  "RENTAL_REV",
  "DAYS_ON_RENT",
  "AVAIL_FLEET_DAYS",
  "TIME_UTIL",
  "DOLLAR_UTIL",
  "FLEET_AGE_MONTHS",
  "AFTERMARKET_REV",
  "AFTERMARKET_MIX",
  "BACKLOG_MONTHS",
  "CONTRACT_VALUE",
  "CUM_COSTS_INCURRED",
  "EST_TOTAL_COST",
  "POC_PCT",
  "CUM_EARNED_REV",
  "PROGRESS_BILLINGS",
  "CIE_UNDERBILLINGS",
  "BIE_OVERBILLINGS",
  "NET_BILLINGS_POS",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedIndRow;
  sectionMoneyScale?: number;
  sectionFleetDayScale?: number;
  sectionCcy?: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonIndEquipSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], allSheetLabels = ""): boolean {
  const unmistakable = rows.some((r) => !r.classified.isGeneric && UNMISTAKABLE_IND_KEYS.has(r.classified.key));
  const combined = `${sheetName} ${bannerText}`;
  const allText = `${combined} ${allSheetLabels}`;
  const hasExplicitBanner =
    /\b(?:industrial|machinery|equipment\s+rental|united\s+rentals|ashtead|sunbelt|herc\s+rentals|caterpillar|deere|fluor|jacobs|aecom|vinci|epc\b|construction\s+engineering|mro\b|aftermarket)\b/i.test(
      combined,
    );
  // Strictly reject Defense/Aero, Auto/EV, Car/Property Rental/REIT, SaaS, Banks, Healthcare, Agri/CPG, Shipping, Airlines!
  const isOtherSector =
    /\b(?:defense|aerospace|lockheed|northrop|raytheon|rtx\b|general\s+dynamics|l3harris|boeing|airbus|pentagon|dod\b|govcon|funded\s+backlog|unfunded\s+backlog|cas\s+418|auto(?:motive)?\s+oem|auto\s+rental|car\s+rental|hertz|avis|ford\s+motor|tesla|rivian|stellantis|general\s+motors|vehicle\s+deliveries|zev\s+credits?|bev\b|saas|arr\b|ndr\b|bank(?:ing)?|basel|reit\b|prologis|ffo\b|affo\b|airline|rpk\b|ask\b|asm\b|rpm\b|telecom|wireless|utility|rate\s+base|pharma|biotech|semiconductor|wafer|maritime|shipping|container|teu\b|payments\s+fintech|streaming\s+subscribers|managed\s+care|medical\s+loss\s+ratio|hospital\s+beds?|cpg\b|agribusiness|timberland|crop\s+yield)\b/i.test(
      allText,
    );
  if (isOtherSector) return true;
  if (!unmistakable && !hasExplicitBanner) return true;
  return false;
}

export function runIndustrialEquipAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: IndEquipAuditOptions,
): IndEquipAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: IndEquipAuditCheck[] = [];
  const schedule: IndEquipPeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    addWarning("Industrial Machinery, Equipment Rental & EPC audit requires an .xlsx, .csv, or .tsv workbook.");
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional Industrial Machinery, Equipment Rental, MRO & Construction Engineering Economics",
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
    let sheetFleetDayScale: number | undefined;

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
        if (sheetFleetDayScale === undefined) sheetFleetDayScale = inferFleetDaysScaleFromText(rowText);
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
          if (sheetFleetDayScale === undefined) sheetFleetDayScale = inferFleetDaysScaleFromText(headerLabelText);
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
    const baseFleetDayScale = sheetFleetDayScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    const allRowLabels: string[] = [];
    let curMoneyScale = baseMoneyScale;
    let curFleetDayScale = baseFleetDayScale;
    let curSectionCcy = resolvedSheetCcy;

    for (let r = headerRow + 1; r <= sheet.rowCount; r++) {
      let label = getRowString(sheet, r, labelCol);
      if (!label && labelCol > 1) label = getRowString(sheet, r, 1);
      if (!label) continue;
      allRowLabels.push(label);

      let hasAnyNumeric = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (cellErrorCode(cell) !== null || parseNumericWithCurrency(cell).value !== undefined) {
          hasAnyNumeric = true;
          break;
        }
      }

      if (!hasAnyNumeric) {
        const subFd = inferFleetDaysScaleFromText(label);
        const hasExplicitMoneyCcy = new RegExp(CCY_TOK, "i").test(label);
        const subMoney = hasExplicitMoneyCcy ? inferMoneyScaleFromText(label) : undefined;
        const isStructuralCcy = new RegExp(`\\([^)]*${CCY_TOK}[^)]*\\)|\\bin\\s+(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b`, "i").test(label);
        const subCcy = isStructuralCcy ? inferCurrencyFromText(label) : undefined;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (subFd !== undefined) curFleetDayScale = subFd;
        if (subCcy) curSectionCcy = subCcy;
        continue;
      }

      const classified = classifyIndEquipRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionFleetDayScale: curFleetDayScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonIndEquipSheet(sheet.name, bannerText, extractedRows, allRowLabels.join(" "))) continue;

    let finalSheetCcy = resolvedSheetCcy;
    if (!sheetCcy) {
      const ccyCounts = new Map<string, number>();
      for (const er of extractedRows) {
        if (!MONEY_KEYS.has(er.classified.key)) continue;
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

    // Sheet-level whole-percent voting (immune to out-of-bounds [1..2.5] decimals!)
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
        const maxWholePct = er.classified.key === "DOLLAR_UTIL" ? 250 : 100;
        if (av >= 2.5 && av <= maxWholePct) sheetWholePctVotes += 3;
        else if (av > 0 && av <= 1) sheetDecPctVotes += 2;
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes >= sheetDecPctVotes;

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    const sheetSchedules: IndEquipPeriodSchedule[] = [];

    for (const pc of sortedPeriodCols) {
      const pInfo = parsePeriodInfo(pc.label);

      interface ValEntry {
        value: number;
        ref: IndEquipCellRef;
        priority: number;
        localScale: number;
        rowCcy: string;
        crossCcyBlocked?: boolean;
      }

      const vals = new Map<IndKey, ValEntry>();
      const erroredKeys = new Map<IndKey, { code: string; ref: IndEquipCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        const ref: IndEquipCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
        if (MONEY_KEYS.has(key) && rowCcy !== finalSheetCcy) {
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
          else if (sheetUsesWholePct) value = parsed.value / 100;
          localScale = 1;
        } else if (MONEY_KEYS.has(key)) {
          const rowSc = inferRowScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionMoneyScale ?? baseMoneyScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (FLEET_DAY_KEYS.has(key)) {
          const rowSc = inferRowScale(er.label);
          const sc = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionFleetDayScale ?? baseFleetDayScale);
          value = parsed.value * sc;
          localScale = sc;
        } else if (MULT_KEYS.has(key) || MONTH_KEYS.has(key)) {
          value = parsed.value;
          localScale = 1;
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, { value, ref, priority: er.classified.priority, localScale, rowCcy, crossCcyBlocked });
        }
      }

      const unitForKey = (k: IndKey): IndEquipCheckUnit => {
        if (PCT_KEYS.has(k)) return "PERCENT";
        if (MULT_KEYS.has(k)) return "MULTIPLE";
        if (MONTH_KEYS.has(k)) return "MONTHS";
        if (FLEET_DAY_KEYS.has(k)) return "COUNT";
        return "CURRENCY";
      };

      for (const [ek, info] of erroredKeys.entries()) {
        checkSeq++;
        checks.push({
          id: `IND-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: finalSheetCcy,
          accountKey: `IND_ERR_${ek}`,
          label: `Formula Error in ${info.ref.label ?? ek} (${pc.label})`,
          expected: "Finite Value",
          actual: info.code,
          unit: unitForKey(ek),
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
      const multTol = userMat === 0 ? 0.005 : 0.02;
      const moTol = userMat === 0 ? 0.05 : 0.25;

      const getVal = (k: IndKey): ValEntry | undefined => {
        if (erroredKeys.has(k)) return undefined;
        const v = vals.get(k);
        if (!v || v.crossCcyBlocked) return undefined;
        return v;
      };

      const begOecE = getVal("BEG_OEC");
      const grossCapexE = getVal("GROSS_RENTAL_CAPEX");
      const oecDispE = getVal("OEC_DISPOSALS");
      const endOecE = getVal("END_OEC");
      const dispProcE = getVal("DISPOSAL_PROCEEDS");
      const netCapexE = getVal("NET_RENTAL_CAPEX");
      const rentalRevE = getVal("RENTAL_REV");
      const daysRentE = getVal("DAYS_ON_RENT");
      const availDaysE = getVal("AVAIL_FLEET_DAYS");
      const timeUtilE = getVal("TIME_UTIL");
      const dollarUtilE = getVal("DOLLAR_UTIL");
      const fleetAgeE = getVal("FLEET_AGE_MONTHS");
      const totRevE = getVal("TOTAL_REV");
      const aftRevE = getVal("AFTERMARKET_REV");
      const aftMixE = getVal("AFTERMARKET_MIX");
      const ordersE = getVal("NEW_ORDERS");
      const btbE = getVal("BOOK_TO_BILL");
      const begBlE = getVal("BEG_BACKLOG");
      const endBlE = getVal("END_BACKLOG");
      const blMoE = getVal("BACKLOG_MONTHS");
      const contValE = getVal("CONTRACT_VALUE");
      const cumCostE = getVal("CUM_COSTS_INCURRED");
      const estCostE = getVal("EST_TOTAL_COST");
      const pocPctE = getVal("POC_PCT");
      const earnedRevE = getVal("CUM_EARNED_REV");
      const billingsE = getVal("PROGRESS_BILLINGS");
      const cieE = getVal("CIE_UNDERBILLINGS");
      const bieE = getVal("BIE_OVERBILLINGS");
      const netBillPosE = getVal("NET_BILLINGS_POS");
      const cogsE = getVal("COGS");
      const gpE = getVal("GROSS_PROFIT");
      const gmE = getVal("GROSS_MARGIN");
      const ebitdaE = getVal("EBITDA");
      const ebitdaMgnE = getVal("EBITDA_MARGIN");

      const sched: IndEquipPeriodSchedule = {
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: finalSheetCcy,
        monthsInPeriod: pInfo.months,
        begOec: begOecE?.value,
        grossRentalCapex: grossCapexE?.value,
        oecDisposals: oecDispE?.value,
        endOec: endOecE?.value,
        disposalProceeds: dispProcE?.value,
        netRentalCapex: netCapexE?.value,
        rentalRevenue: rentalRevE?.value,
        daysOnRent: daysRentE?.value,
        availFleetDays: availDaysE?.value,
        timeUtilPct: timeUtilE?.value,
        dollarUtilPct: dollarUtilE?.value,
        fleetAgeMonths: fleetAgeE?.value,
        totalRevenue: totRevE?.value,
        aftermarketRev: aftRevE?.value,
        aftermarketMixPct: aftMixE?.value,
        newOrders: ordersE?.value,
        bookToBill: btbE?.value,
        begBacklog: begBlE?.value,
        endBacklog: endBlE?.value,
        backlogMonths: blMoE?.value,
        contractValue: contValE?.value,
        cumCostsIncurred: cumCostE?.value,
        estTotalCost: estCostE?.value,
        pocPct: pocPctE?.value,
        cumEarnedRev: earnedRevE?.value,
        progressBillings: billingsE?.value,
        cieUnderbillings: cieE?.value,
        bieOverbillings: bieE?.value,
        netBillingsPos: netBillPosE?.value,
        cogs: cogsE?.value,
        grossProfit: gpE?.value,
        grossMarginPct: gmE?.value,
        ebitda: ebitdaE?.value,
        ebitdaMarginPct: ebitdaMgnE?.value,
        moneyTol,
        begOecRefAddr: begOecE?.ref.address,
        endOecRefAddr: endOecE?.ref.address,
        begBacklogRefAddr: begBlE?.ref.address,
        endBacklogRefAddr: endBlE?.ref.address,
        totalRevRefAddr: totRevE?.ref.address,
      };

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: IndEquipCheckUnit,
        status: IndEquipCheckStatus,
        detail: string,
        refs: IndEquipCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `IND-${checkSeq}`,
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

      // Domain guards
      let begOecInvalid = false;
      let endOecInvalid = false;
      let grossCapexInvalid = false;
      let rentalRevInvalid = false;
      let daysRentInvalid = false;
      let availDaysInvalid = false;
      let timeUtilInvalid = false;
      let dollarUtilInvalid = false;
      let fleetAgeInvalid = false;
      let totRevInvalid = false;
      let aftRevInvalid = false;
      let aftMixInvalid = false;
      let ordersInvalid = false;
      let btbInvalid = false;
      let begBlInvalid = false;
      let endBlInvalid = false;
      let blMoInvalid = false;
      let contValInvalid = false;
      let cumCostInvalid = false;
      let estCostInvalid = false;
      let pocInvalid = false;
      let billingsInvalid = false;
      let cieInvalid = false;
      let bieInvalid = false;
      let gmInvalid = false;
      let ebitdaMgnInvalid = false;

      if (begOecE && begOecE.value < 0) {
        begOecInvalid = true;
        pushCheck("IND_BEG_OEC_DOMAIN_ERR", `Negative Beginning Fleet OEC (${pc.label})`, ">= 0", begOecE.value, "CURRENCY", "FAIL", `Beginning OEC (${formatIndEquipMoney(begOecE.value, finalSheetCcy)}) cannot be negative.`, [begOecE.ref]);
      }
      if (endOecE && endOecE.value < 0) {
        endOecInvalid = true;
        pushCheck("IND_END_OEC_DOMAIN_ERR", `Negative Ending Fleet OEC (${pc.label})`, ">= 0", endOecE.value, "CURRENCY", "FAIL", `Ending OEC (${formatIndEquipMoney(endOecE.value, finalSheetCcy)}) cannot be negative.`, [endOecE.ref]);
      }
      if (grossCapexE && grossCapexE.value < 0) {
        grossCapexInvalid = true;
        pushCheck("IND_GROSS_CAPEX_DOMAIN_ERR", `Negative Gross Rental CapEx (${pc.label})`, ">= 0", grossCapexE.value, "CURRENCY", "FAIL", `Gross Rental CapEx (${formatIndEquipMoney(grossCapexE.value, finalSheetCcy)}) cannot be negative.`, [grossCapexE.ref]);
      }
      if (rentalRevE && rentalRevE.value < 0) {
        rentalRevInvalid = true;
        pushCheck("IND_RENTAL_REV_DOMAIN_ERR", `Negative Rental Revenue (${pc.label})`, ">= 0", rentalRevE.value, "CURRENCY", "FAIL", `Rental Revenue (${formatIndEquipMoney(rentalRevE.value, finalSheetCcy)}) cannot be negative.`, [rentalRevE.ref]);
      }
      if (daysRentE && daysRentE.value < 0) {
        daysRentInvalid = true;
        pushCheck("IND_DAYS_ON_RENT_DOMAIN_ERR", `Negative Days on Rent (${pc.label})`, ">= 0", daysRentE.value, "COUNT", "FAIL", `Days on Rent (${formatQty(daysRentE.value)}) cannot be negative.`, [daysRentE.ref]);
      }
      if (availDaysE && availDaysE.value <= 0) {
        availDaysInvalid = true;
        pushCheck("IND_AVAIL_DAYS_DOMAIN_ERR", `Non-Positive Available Fleet Days (${pc.label})`, "> 0", availDaysE.value, "COUNT", "FAIL", `Available Fleet Days (${formatQty(availDaysE.value)}) must be positive.`, [availDaysE.ref]);
      }
      if (timeUtilE && (timeUtilE.value < 0 || timeUtilE.value > 1.0)) {
        timeUtilInvalid = true;
        pushCheck("IND_TIME_UTIL_DOMAIN_ERR", `Time Utilization Out of Bounds (${pc.label})`, "0.00% .. 100.00%", timeUtilE.value, "PERCENT", "FAIL", `Time Utilization (${(timeUtilE.value * 100).toFixed(2)}%) must be in [0%, 100%].`, [timeUtilE.ref]);
      } else if (!timeUtilE && daysRentE && !daysRentInvalid && availDaysE && !availDaysInvalid && daysRentE.value > availDaysE.value) {
        timeUtilInvalid = true;
        pushCheck("IND_TIME_UTIL_DOMAIN_ERR", `Days on Rent Exceeds Available Fleet Days (${pc.label})`, "<= 100.00%", daysRentE.value / availDaysE.value, "PERCENT", "FAIL", `Days on Rent (${formatQty(daysRentE.value)}) exceeds Available Fleet Days (${formatQty(availDaysE.value)}).`, [daysRentE.ref, availDaysE.ref]);
      }
      if (dollarUtilE && (dollarUtilE.value < 0 || dollarUtilE.value > 2.5)) {
        dollarUtilInvalid = true;
        pushCheck("IND_DOLLAR_UTIL_DOMAIN_ERR", `Dollar Utilization Out of Bounds (${pc.label})`, "0.00% .. 250.00%", dollarUtilE.value, "PERCENT", "FAIL", `Dollar Utilization (${(dollarUtilE.value * 100).toFixed(2)}%) is outside institutional bounds.`, [dollarUtilE.ref]);
      }
      if (fleetAgeE && fleetAgeE.value < 0) {
        fleetAgeInvalid = true;
        pushCheck("IND_FLEET_AGE_DOMAIN_ERR", `Negative Fleet Age (${pc.label})`, ">= 0 mos", fleetAgeE.value, "MONTHS", "FAIL", `Fleet Age (${fleetAgeE.value.toFixed(1)} mos) cannot be negative.`, [fleetAgeE.ref]);
      }
      if (totRevE && totRevE.value < 0) {
        totRevInvalid = true;
        pushCheck("IND_TOTAL_REV_DOMAIN_ERR", `Negative Total Industrial Revenue (${pc.label})`, ">= 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatIndEquipMoney(totRevE.value, finalSheetCcy)}) cannot be negative.`, [totRevE.ref]);
      }
      if (aftRevE && aftRevE.value < 0) {
        aftRevInvalid = true;
        pushCheck("IND_AFTERMARKET_REV_DOMAIN_ERR", `Negative Aftermarket MRO Revenue (${pc.label})`, ">= 0", aftRevE.value, "CURRENCY", "FAIL", `Aftermarket Revenue (${formatIndEquipMoney(aftRevE.value, finalSheetCcy)}) cannot be negative.`, [aftRevE.ref]);
      }
      if (aftMixE && (aftMixE.value < 0 || aftMixE.value > 1.0)) {
        aftMixInvalid = true;
        pushCheck("IND_AFTERMARKET_MIX_DOMAIN_ERR", `Aftermarket Mix % Out of Bounds (${pc.label})`, "0.00% .. 100.00%", aftMixE.value, "PERCENT", "FAIL", `Aftermarket Mix (${(aftMixE.value * 100).toFixed(2)}%) must be in [0%, 100%].`, [aftMixE.ref]);
      }
      if (ordersE && ordersE.value < 0) {
        ordersInvalid = true;
        pushCheck("IND_NEW_ORDERS_DOMAIN_ERR", `Negative New Orders (${pc.label})`, ">= 0", ordersE.value, "CURRENCY", "FAIL", `New Orders (${formatIndEquipMoney(ordersE.value, finalSheetCcy)}) cannot be negative.`, [ordersE.ref]);
      }
      if (btbE && btbE.value < 0) {
        btbInvalid = true;
        pushCheck("IND_BOOK_TO_BILL_DOMAIN_ERR", `Negative Book-to-Bill (${pc.label})`, ">= 0x", btbE.value, "MULTIPLE", "FAIL", `Book-to-Bill (${btbE.value.toFixed(2)}x) cannot be negative.`, [btbE.ref]);
      }
      if (begBlE && begBlE.value < 0) {
        begBlInvalid = true;
        pushCheck("IND_BEG_BACKLOG_DOMAIN_ERR", `Negative Beginning Backlog (${pc.label})`, ">= 0", begBlE.value, "CURRENCY", "FAIL", `Beginning Backlog (${formatIndEquipMoney(begBlE.value, finalSheetCcy)}) cannot be negative.`, [begBlE.ref]);
      }
      if (endBlE && endBlE.value < 0) {
        endBlInvalid = true;
        pushCheck("IND_END_BACKLOG_DOMAIN_ERR", `Negative Ending Backlog (${pc.label})`, ">= 0", endBlE.value, "CURRENCY", "FAIL", `Ending Backlog (${formatIndEquipMoney(endBlE.value, finalSheetCcy)}) cannot be negative.`, [endBlE.ref]);
      }
      if (blMoE && blMoE.value < 0) {
        blMoInvalid = true;
        pushCheck("IND_BACKLOG_MONTHS_DOMAIN_ERR", `Negative Backlog Coverage Months (${pc.label})`, ">= 0 mos", blMoE.value, "MONTHS", "FAIL", `Backlog Coverage (${blMoE.value.toFixed(1)} mos) cannot be negative.`, [blMoE.ref]);
      }
      if (contValE && contValE.value <= 0) {
        contValInvalid = true;
        pushCheck("IND_CONTRACT_VAL_DOMAIN_ERR", `Non-Positive Contract Value (${pc.label})`, "> 0", contValE.value, "CURRENCY", "FAIL", `Total Contract Value (${formatIndEquipMoney(contValE.value, finalSheetCcy)}) must be positive.`, [contValE.ref]);
      }
      if (cumCostE && cumCostE.value < 0) {
        cumCostInvalid = true;
        pushCheck("IND_CUM_COSTS_DOMAIN_ERR", `Negative Cumulative Costs Incurred (${pc.label})`, ">= 0", cumCostE.value, "CURRENCY", "FAIL", `Cumulative Costs (${formatIndEquipMoney(cumCostE.value, finalSheetCcy)}) cannot be negative.`, [cumCostE.ref]);
      }
      if (estCostE && estCostE.value <= 0) {
        estCostInvalid = true;
        pushCheck("IND_EAC_DOMAIN_ERR", `Non-Positive Estimated Total Cost (EAC) (${pc.label})`, "> 0", estCostE.value, "CURRENCY", "FAIL", `Estimated Total Cost / EAC (${formatIndEquipMoney(estCostE.value, finalSheetCcy)}) must be positive.`, [estCostE.ref]);
      }
      if (pocPctE && (pocPctE.value < 0 || pocPctE.value > 1.0)) {
        pocInvalid = true;
        pushCheck("IND_POC_DOMAIN_ERR", `Percentage-of-Completion Out of Bounds (${pc.label})`, "0.00% .. 100.00%", pocPctE.value, "PERCENT", "FAIL", `POC % Complete (${(pocPctE.value * 100).toFixed(2)}%) must be in [0%, 100%].`, [pocPctE.ref]);
      }
      if (billingsE && billingsE.value < 0) {
        billingsInvalid = true;
        pushCheck("IND_BILLINGS_DOMAIN_ERR", `Negative Progress Billings (${pc.label})`, ">= 0", billingsE.value, "CURRENCY", "FAIL", `Progress Billings (${formatIndEquipMoney(billingsE.value, finalSheetCcy)}) cannot be negative.`, [billingsE.ref]);
      }
      if (cieE && cieE.value < 0) {
        cieInvalid = true;
        pushCheck("IND_CIE_DOMAIN_ERR", `Negative Costs in Excess of Billings (CIE) (${pc.label})`, ">= 0", cieE.value, "CURRENCY", "FAIL", `CIE Contract Asset (${formatIndEquipMoney(cieE.value, finalSheetCcy)}) cannot be negative.`, [cieE.ref]);
      }
      if (bieE && bieE.value < 0) {
        bieInvalid = true;
        pushCheck("IND_BIE_DOMAIN_ERR", `Negative Billings in Excess of Costs (BIE) (${pc.label})`, ">= 0", bieE.value, "CURRENCY", "FAIL", `Separate BIE Contract Liability (${formatIndEquipMoney(bieE.value, finalSheetCcy)}) should be unsigned >= 0 (or use single-row Net Under/(Over)-Billings).`, [bieE.ref]);
      }
      if (gmE && gmE.value > 1.0) {
        gmInvalid = true;
        pushCheck("IND_GROSS_MARGIN_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [gmE.ref]);
      }
      if (ebitdaMgnE && ebitdaMgnE.value > 1.0) {
        ebitdaMgnInvalid = true;
        pushCheck("IND_EBITDA_MARGIN_DOMAIN_ERR", `Adjusted EBITDA Margin Exceeds 100% (${pc.label})`, "<= 100.00%", ebitdaMgnE.value, "PERCENT", "FAIL", `Adjusted EBITDA Margin (${(ebitdaMgnE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [ebitdaMgnE.ref]);
      }

      // 1. Equipment Rental Fleet Time Utilization Proof
      if (daysRentE && !daysRentInvalid && availDaysE && !availDaysInvalid && timeUtilE && !timeUtilInvalid) {
        const expTu = daysRentE.value / availDaysE.value;
        const diff = timeUtilE.value - expTu;
        pushCheck(
          "IND_TIME_UTIL_PROOF",
          `Fleet Time Utilization Proof (${pc.label})`,
          expTu,
          timeUtilE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Days on Rent (${formatQty(daysRentE.value)}) / Available Fleet Days (${formatQty(availDaysE.value)}) = ${(expTu * 100).toFixed(2)}% vs reported ${(timeUtilE.value * 100).toFixed(2)}%.`,
          [daysRentE.ref, availDaysE.ref, timeUtilE.ref],
          diff,
        );
      }

      // 2. Equipment Rental Dollar Utilization Proof (Annualized Rental Rev / Avg or Ending Fleet OEC)
      const validBegOec = begOecE && !begOecInvalid ? begOecE.value : undefined;
      const validEndOec = endOecE && !endOecInvalid ? endOecE.value : undefined;
      const avgOec = validBegOec !== undefined && validEndOec !== undefined && validBegOec + validEndOec > 0 ? (validBegOec + validEndOec) / 2 : undefined;
      const primaryOec = avgOec ?? (validEndOec !== undefined && validEndOec > 0 ? validEndOec : undefined);
      if (rentalRevE && !rentalRevInvalid && primaryOec !== undefined && dollarUtilE && !dollarUtilInvalid) {
        const annFactor = 12 / pInfo.months;
        const annRentalRev = rentalRevE.value * annFactor;
        let usedOec = primaryOec;
        let oecLabel = avgOec ? "Avg OEC" : "Ending OEC";
        let expDu = annRentalRev / usedOec;
        if (avgOec && validEndOec && validEndOec > 0 && Math.abs(dollarUtilE.value - expDu) > pctTol) {
          const endDu = annRentalRev / validEndOec;
          if (Math.abs(dollarUtilE.value - endDu) <= pctTol) {
            usedOec = validEndOec;
            oecLabel = "Ending OEC";
            expDu = endDu;
          }
        }
        const refs: IndEquipCellRef[] = [rentalRevE.ref];
        if (begOecE && !begOecInvalid && oecLabel === "Avg OEC") refs.push(begOecE.ref);
        if (endOecE && !endOecInvalid) refs.push(endOecE.ref);
        refs.push(dollarUtilE.ref);
        const diff = dollarUtilE.value - expDu;
        pushCheck(
          "IND_DOLLAR_UTIL_PROOF",
          `Fleet Dollar Utilization (Rev / OEC) Proof (${pc.label})`,
          expDu,
          dollarUtilE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Annualized Rental Revenue (${formatIndEquipMoney(annRentalRev, finalSheetCcy)}) / ${oecLabel} (${formatIndEquipMoney(usedOec, finalSheetCcy)}) = ${(expDu * 100).toFixed(2)}% vs reported ${(dollarUtilE.value * 100).toFixed(2)}%.`,
          refs,
          diff,
        );
      }

      // 3. Fleet OEC Rollforward Proof (Beg OEC + Gross Rental CapEx - OEC Disposals = End OEC)
      if (begOecE && !begOecInvalid && grossCapexE && !grossCapexInvalid && oecDispE && endOecE && !endOecInvalid) {
        const expEnd = begOecE.value + grossCapexE.value - Math.abs(oecDispE.value);
        const diff = endOecE.value - expEnd;
        const tol = Math.max(localMoneyTol(begOecE, grossCapexE, oecDispE, endOecE), userMat === 0 ? 1e-4 : 0.001 * Math.max(Math.abs(expEnd), Math.abs(endOecE.value)));
        pushCheck(
          "IND_OEC_ROLLFORWARD_PROOF",
          `Rental Fleet OEC Rollforward Proof (${pc.label})`,
          expEnd,
          endOecE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Beg OEC (${formatIndEquipMoney(begOecE.value, finalSheetCcy)}) + Gross CapEx (${formatIndEquipMoney(grossCapexE.value, finalSheetCcy)}) − OEC Disposals (${formatIndEquipMoney(Math.abs(oecDispE.value), finalSheetCcy)}) = ${formatIndEquipMoney(expEnd, finalSheetCcy)} vs Ending OEC ${formatIndEquipMoney(endOecE.value, finalSheetCcy)}.`,
          [begOecE.ref, grossCapexE.ref, oecDispE.ref, endOecE.ref],
          diff,
        );
      }

      // 4. Net Rental CapEx Bridge Proof (Gross Rental CapEx - Disposal Proceeds = Net Rental CapEx)
      if (grossCapexE && !grossCapexInvalid && dispProcE && netCapexE) {
        const expNet = grossCapexE.value - Math.abs(dispProcE.value);
        const diff = netCapexE.value - expNet;
        const tol = Math.max(localMoneyTol(grossCapexE, dispProcE, netCapexE), userMat === 0 ? 1e-4 : 0.001 * Math.max(Math.abs(expNet), Math.abs(netCapexE.value)));
        pushCheck(
          "IND_NET_CAPEX_PROOF",
          `Net Rental CapEx Bridge Proof (${pc.label})`,
          expNet,
          netCapexE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Gross Rental CapEx (${formatIndEquipMoney(grossCapexE.value, finalSheetCcy)}) − Disposal Proceeds (${formatIndEquipMoney(Math.abs(dispProcE.value), finalSheetCcy)}) = ${formatIndEquipMoney(expNet, finalSheetCcy)} vs Net Rental CapEx ${formatIndEquipMoney(netCapexE.value, finalSheetCcy)}.`,
          [grossCapexE.ref, dispProcE.ref, netCapexE.ref],
          diff,
        );
      }

      // 5. Aftermarket Parts & Service Attachment % Proof
      if (aftRevE && !aftRevInvalid && totRevE && !totRevInvalid && totRevE.value > 0 && aftMixE && !aftMixInvalid) {
        const expAft = aftRevE.value / totRevE.value;
        const diff = aftMixE.value - expAft;
        pushCheck(
          "IND_AFTERMARKET_MIX_PROOF",
          `Aftermarket Parts & Service Mix % Proof (${pc.label})`,
          expAft,
          aftMixE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Aftermarket Revenue (${formatIndEquipMoney(aftRevE.value, finalSheetCcy)}) / Total Revenue (${formatIndEquipMoney(totRevE.value, finalSheetCcy)}) = ${(expAft * 100).toFixed(2)}% vs reported ${(aftMixE.value * 100).toFixed(2)}%.`,
          [aftRevE.ref, totRevE.ref, aftMixE.ref],
          diff,
        );
      }

      // 6. Industrial Book-to-Bill Ratio Proof
      if (ordersE && !ordersInvalid && totRevE && !totRevInvalid && totRevE.value > 0 && btbE && !btbInvalid) {
        const expBtb = ordersE.value / totRevE.value;
        const diff = btbE.value - expBtb;
        pushCheck(
          "IND_BOOK_TO_BILL_PROOF",
          `Industrial Book-to-Bill Ratio Proof (${pc.label})`,
          expBtb,
          btbE.value,
          "MULTIPLE",
          Math.abs(diff) <= multTol ? "PASS" : "FAIL",
          `New Orders (${formatIndEquipMoney(ordersE.value, finalSheetCcy)}) / Revenue (${formatIndEquipMoney(totRevE.value, finalSheetCcy)}) = ${expBtb.toFixed(2)}x vs reported ${btbE.value.toFixed(2)}x.`,
          [ordersE.ref, totRevE.ref, btbE.ref],
          diff,
        );
      }

      // 7. Industrial Backlog Rollforward & Coverage Months Proofs
      if (begBlE && !begBlInvalid && ordersE && !ordersInvalid && totRevE && !totRevInvalid && endBlE && !endBlInvalid) {
        const expBl = begBlE.value + ordersE.value - totRevE.value;
        const diff = endBlE.value - expBl;
        const tol = Math.max(localMoneyTol(begBlE, ordersE, totRevE, endBlE), userMat === 0 ? 1e-4 : 0.0015 * Math.max(Math.abs(expBl), Math.abs(endBlE.value)));
        pushCheck(
          "IND_BACKLOG_ROLLFORWARD_PROOF",
          `Industrial Order Backlog Rollforward Proof (${pc.label})`,
          expBl,
          endBlE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Beg Backlog (${formatIndEquipMoney(begBlE.value, finalSheetCcy)}) + New Orders (${formatIndEquipMoney(ordersE.value, finalSheetCcy)}) − Revenue (${formatIndEquipMoney(totRevE.value, finalSheetCcy)}) = ${formatIndEquipMoney(expBl, finalSheetCcy)} vs Ending Backlog ${formatIndEquipMoney(endBlE.value, finalSheetCcy)}.`,
          [begBlE.ref, ordersE.ref, totRevE.ref, endBlE.ref],
          diff,
        );
      }
      if (endBlE && !endBlInvalid && totRevE && !totRevInvalid && totRevE.value > 0 && blMoE && !blMoInvalid) {
        const monthlyRev = totRevE.value / pInfo.months;
        const expMo = endBlE.value / monthlyRev;
        const diff = blMoE.value - expMo;
        pushCheck(
          "IND_BACKLOG_MONTHS_PROOF",
          `Backlog Coverage (Months) Proof (${pc.label})`,
          expMo,
          blMoE.value,
          "MONTHS",
          Math.abs(diff) <= moTol ? "PASS" : "FAIL",
          `Ending Backlog (${formatIndEquipMoney(endBlE.value, finalSheetCcy)}) / Monthly Revenue (${formatIndEquipMoney(monthlyRev, finalSheetCcy)}/mo) = ${expMo.toFixed(1)} mos vs reported ${blMoE.value.toFixed(1)} mos.`,
          [endBlE.ref, totRevE.ref, blMoE.ref],
          diff,
        );
      }

      // 8. ASC 606 Construction / EPC Percentage-of-Completion (POC) Cost-to-Cost & Earned Revenue Proofs
      if (cumCostE && !cumCostInvalid && estCostE && !estCostInvalid && pocPctE && !pocInvalid) {
        const expPoc = cumCostE.value / estCostE.value;
        const diff = pocPctE.value - expPoc;
        pushCheck(
          "IND_POC_PCT_PROOF",
          `ASC 606 Construction POC % Complete Proof (${pc.label})`,
          expPoc,
          pocPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Cumulative Costs (${formatIndEquipMoney(cumCostE.value, finalSheetCcy)}) / Total EAC (${formatIndEquipMoney(estCostE.value, finalSheetCcy)}) = ${(expPoc * 100).toFixed(2)}% vs reported ${(pocPctE.value * 100).toFixed(2)}%.`,
          [cumCostE.ref, estCostE.ref, pocPctE.ref],
          diff,
        );
      }
      if (contValE && !contValInvalid && pocPctE && !pocInvalid && earnedRevE) {
        const expEarned = contValE.value * pocPctE.value;
        const diff = earnedRevE.value - expEarned;
        const tol = Math.max(localMoneyTol(contValE, earnedRevE), userMat === 0 ? 1e-4 : 0.0015 * Math.max(Math.abs(expEarned), Math.abs(earnedRevE.value)));
        pushCheck(
          "IND_POC_REV_PROOF",
          `ASC 606 POC Cumulative Earned Revenue Proof (${pc.label})`,
          expEarned,
          earnedRevE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Contract Value (${formatIndEquipMoney(contValE.value, finalSheetCcy)}) × POC (${(pocPctE.value * 100).toFixed(2)}%) = ${formatIndEquipMoney(expEarned, finalSheetCcy)} vs Cumulative Earned Revenue ${formatIndEquipMoney(earnedRevE.value, finalSheetCcy)}.`,
          [contValE.ref, pocPctE.ref, earnedRevE.ref],
          diff,
        );
      }

      // 9. Construction Over/Under-Billings (CIE / BIE or single-row Net Under/(Over)-Billings) Net Position Proof
      const hasValidSepBillPos = (cieE || bieE) && !cieInvalid && !bieInvalid;
      if (earnedRevE && billingsE && !billingsInvalid && (netBillPosE || hasValidSepBillPos)) {
        const expNet = earnedRevE.value - billingsE.value;
        const isOverFirst = Boolean(
          netBillPosE && /\bnet\s+(?:over[- ]?(?:billings?)?\s*\/\s*\(?under|bie\s*\/\s*\(?cie)/i.test(netBillPosE.ref.label ?? ""),
        );
        const actNet = netBillPosE
          ? isOverFirst
            ? -netBillPosE.value
            : netBillPosE.value
          : (cieE?.value ?? 0) - (bieE?.value ?? 0);
        const diff = actNet - expNet;
        const tol = Math.max(
          localMoneyTol(earnedRevE, billingsE, netBillPosE, cieE, bieE),
          userMat === 0 ? 1e-4 : 0.0015 * Math.max(Math.abs(expNet), Math.abs(actNet), Math.abs(earnedRevE.value)),
        );
        const refs: IndEquipCellRef[] = [earnedRevE.ref, billingsE.ref];
        if (netBillPosE) {
          refs.push(netBillPosE.ref);
        } else {
          if (cieE) refs.push(cieE.ref);
          if (bieE) refs.push(bieE.ref);
        }
        pushCheck(
          "IND_NET_BILLING_POS_PROOF",
          `Construction Net Under/(Over)-Billings (CIE − BIE) Proof (${pc.label})`,
          expNet,
          actNet,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Earned Revenue (${formatIndEquipMoney(earnedRevE.value, finalSheetCcy)}) − Progress Billings (${formatIndEquipMoney(billingsE.value, finalSheetCcy)}) = ${formatIndEquipMoney(expNet, finalSheetCcy)} vs reported Net Position ${formatIndEquipMoney(actNet, finalSheetCcy)}.`,
          refs,
          diff,
        );
      }

      // 10. Industrial Gross Profit Bridge, Gross Margin & Adjusted EBITDA Margin Proofs
      if (totRevE && !totRevInvalid && cogsE && gpE) {
        const expGp = totRevE.value - Math.abs(cogsE.value);
        const diff = gpE.value - expGp;
        const tol = Math.max(localMoneyTol(totRevE, cogsE, gpE), userMat === 0 ? 1e-4 : 0.001 * Math.max(Math.abs(expGp), Math.abs(gpE.value)));
        pushCheck(
          "IND_GROSS_PROFIT_PROOF",
          `Industrial Gross Profit Bridge Proof (${pc.label})`,
          expGp,
          gpE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Revenue (${formatIndEquipMoney(totRevE.value, finalSheetCcy)}) − COGS (${formatIndEquipMoney(Math.abs(cogsE.value), finalSheetCcy)}) = ${formatIndEquipMoney(expGp, finalSheetCcy)} vs Gross Profit ${formatIndEquipMoney(gpE.value, finalSheetCcy)}.`,
          [totRevE.ref, cogsE.ref, gpE.ref],
          diff,
        );
      }
      if (gpE && totRevE && !totRevInvalid && totRevE.value > 0 && gmE && !gmInvalid) {
        const expGm = gpE.value / totRevE.value;
        const diff = gmE.value - expGm;
        pushCheck(
          "IND_GROSS_MARGIN_PROOF",
          `Industrial Gross Margin Proof (${pc.label})`,
          expGm,
          gmE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Gross Profit (${formatIndEquipMoney(gpE.value, finalSheetCcy)}) / Revenue (${formatIndEquipMoney(totRevE.value, finalSheetCcy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
          [gpE.ref, totRevE.ref, gmE.ref],
          diff,
        );
      }
      if (ebitdaE && totRevE && !totRevInvalid && totRevE.value > 0 && ebitdaMgnE && !ebitdaMgnInvalid) {
        const expEm = ebitdaE.value / totRevE.value;
        const diff = ebitdaMgnE.value - expEm;
        pushCheck(
          "IND_EBITDA_MARGIN_PROOF",
          `Industrial Adjusted EBITDA Margin Proof (${pc.label})`,
          expEm,
          ebitdaMgnE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Adjusted EBITDA (${formatIndEquipMoney(ebitdaE.value, finalSheetCcy)}) / Revenue (${formatIndEquipMoney(totRevE.value, finalSheetCcy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
          [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
          diff,
        );
      }

      // ── 5 Independent AMBER Institutional Industrial & Equipment Risk Watches ──
      // Watch 1: Low Equipment Fleet Time Utilization (< 60%)
      const effTu =
        timeUtilE && !timeUtilInvalid
          ? timeUtilE.value
          : !timeUtilE && !timeUtilInvalid && daysRentE && !daysRentInvalid && availDaysE && !availDaysInvalid
            ? daysRentE.value / availDaysE.value
            : undefined;
      if (effTu !== undefined && effTu < 0.6) {
        const refs = [timeUtilE?.ref, daysRentE?.ref, availDaysE?.ref].filter((x): x is IndEquipCellRef => Boolean(x));
        pushCheck(
          "IND_WATCH_LOW_TIME_UTIL",
          `Low Fleet Time Utilization < 60% (${pc.label})`,
          ">= 60.00%",
          effTu,
          "PERCENT",
          "WARNING",
          `Fleet Time Utilization (${(effTu * 100).toFixed(2)}%) is below 60% — watch idle equipment depreciation drag and non-residential construction demand.`,
          refs,
        );
      }

      // Watch 2: Low Equipment Dollar Utilization (< 45%)
      const effDu =
        dollarUtilE && !dollarUtilInvalid
          ? dollarUtilE.value
          : !dollarUtilE && rentalRevE && !rentalRevInvalid && primaryOec !== undefined
            ? (rentalRevE.value * (12 / pInfo.months)) / primaryOec
            : undefined;
      if (effDu !== undefined && effDu < 0.45) {
        const refs: IndEquipCellRef[] = [];
        if (dollarUtilE?.ref) refs.push(dollarUtilE.ref);
        if (rentalRevE?.ref) refs.push(rentalRevE.ref);
        if (begOecE && !begOecInvalid && avgOec !== undefined) refs.push(begOecE.ref);
        if (endOecE && !endOecInvalid) refs.push(endOecE.ref);
        pushCheck(
          "IND_WATCH_LOW_DOLLAR_UTIL",
          `Low Fleet Dollar Utilization < 45% (${pc.label})`,
          ">= 45.00%",
          effDu,
          "PERCENT",
          "WARNING",
          `Fleet Dollar Utilization (${(effDu * 100).toFixed(2)}%) is below 45% — rental rate pressure or over-invested OEC fleet base.`,
          refs,
        );
      }

      // Watch 3: Weak Industrial Book-to-Bill (< 0.90x)
      const effBtb =
        btbE && !btbInvalid
          ? btbE.value
          : !btbE && ordersE && !ordersInvalid && totRevE && !totRevInvalid && totRevE.value > 0
            ? ordersE.value / totRevE.value
            : undefined;
      if (effBtb !== undefined && effBtb < 0.9) {
        const refs = [btbE?.ref, ordersE?.ref, totRevE?.ref].filter((x): x is IndEquipCellRef => Boolean(x));
        pushCheck(
          "IND_WATCH_WEAK_BOOK_TO_BILL",
          `Weak Industrial Book-to-Bill < 0.90x (${pc.label})`,
          ">= 0.90x",
          effBtb,
          "MULTIPLE",
          "WARNING",
          `Book-to-Bill (${effBtb.toFixed(2)}x) is below 0.90x — industrial backlog depletion risk.`,
          refs,
        );
      }

      // Watch 4: Aging Rental Equipment Fleet (> 54 months)
      if (fleetAgeE && !fleetAgeInvalid && fleetAgeE.value > 54) {
        pushCheck(
          "IND_WATCH_AGING_FLEET",
          `Aging Rental Fleet > 54 Months (${pc.label})`,
          "<= 54.0 mos",
          fleetAgeE.value,
          "MONTHS",
          "WARNING",
          `Average Fleet Age (${fleetAgeE.value.toFixed(1)} mos) exceeds 54 months — elevated repair/maintenance cost and deferred replacement CapEx cliff.`,
          [fleetAgeE.ref],
        );
      }

      // Watch 5: High Unbilled Construction CIE (> 15% of Revenue)
      const cieRevDenom = totRevE && !totRevInvalid && totRevE.value > 0 ? totRevE : earnedRevE && earnedRevE.value > 0 ? earnedRevE : undefined;
      const isOverFirstWatch = Boolean(
        netBillPosE && /\bnet\s+(?:over[- ]?(?:billings?)?\s*\/\s*\(?under|bie\s*\/\s*\(?cie)/i.test(netBillPosE.ref.label ?? ""),
      );
      const effCieVal =
        cieE && !cieInvalid && cieE.value > 0
          ? cieE.value
          : netBillPosE
            ? (isOverFirstWatch ? -netBillPosE.value : netBillPosE.value)
            : undefined;
      const effCieRef = cieE && !cieInvalid && cieE.value > 0 ? cieE.ref : netBillPosE?.ref;
      if (effCieVal !== undefined && effCieVal > 0 && effCieRef && cieRevDenom && effCieVal / cieRevDenom.value > 0.15) {
        const ratio = effCieVal / cieRevDenom.value;
        pushCheck(
          "IND_WATCH_HIGH_UNDERBILLING",
          `Elevated Unbilled Construction CIE > 15% of Revenue (${pc.label})`,
          "<= 15.00%",
          ratio,
          "PERCENT",
          "WARNING",
          `Unbilled Construction CIE (${formatIndEquipMoney(effCieVal, finalSheetCcy)}, ${(ratio * 100).toFixed(2)}% of revenue) exceeds 15% — inspect unapproved change orders and ASC 606 contract asset collectibility.`,
          [effCieRef, cieRevDenom.ref],
        );
      }

      const hasAnyVal =
        sched.begOec !== undefined ||
        sched.grossRentalCapex !== undefined ||
        sched.oecDisposals !== undefined ||
        sched.endOec !== undefined ||
        sched.netRentalCapex !== undefined ||
        sched.rentalRevenue !== undefined ||
        sched.timeUtilPct !== undefined ||
        sched.dollarUtilPct !== undefined ||
        sched.fleetAgeMonths !== undefined ||
        sched.totalRevenue !== undefined ||
        sched.aftermarketRev !== undefined ||
        sched.aftermarketMixPct !== undefined ||
        sched.newOrders !== undefined ||
        sched.bookToBill !== undefined ||
        sched.begBacklog !== undefined ||
        sched.endBacklog !== undefined ||
        sched.backlogMonths !== undefined ||
        sched.pocPct !== undefined ||
        sched.cumEarnedRev !== undefined ||
        sched.cieUnderbillings !== undefined ||
        sched.bieOverbillings !== undefined ||
        sched.netBillingsPos !== undefined ||
        sched.grossMarginPct !== undefined ||
        sched.ebitdaMarginPct !== undefined;
      if (hasAnyVal) {
        sheetSchedules.push(sched);
        schedule.push(sched);
      }
    }

    // Series-grouped Contiguous Carryforward for Fleet OEC & Industrial Backlog
    const seriesBuckets = new Map<string, IndEquipPeriodSchedule[]>();
    for (const s of sheetSchedules) {
      const pInfo = parsePeriodInfo(s.period);
      const arr = seriesBuckets.get(pInfo.kind) ?? [];
      arr.push(s);
      seriesBuckets.set(pInfo.kind, arr);
    }
    for (const bucket of seriesBuckets.values()) {
      for (let i = 1; i < bucket.length; i++) {
        const prev = bucket[i - 1]!;
        const curr = bucket[i]!;
        if (!areContiguousPeriods(prev.period, curr.period)) continue;
        if (prev.endOec !== undefined && curr.begOec !== undefined && prev.endOec >= 0 && curr.begOec >= 0) {
          const diff = curr.begOec - prev.endOec;
          const tol = userMat === 0 ? 1e-4 : Math.max(curr.moneyTol, 0.001 * Math.max(Math.abs(prev.endOec), Math.abs(curr.begOec)));
          const refs: IndEquipCellRef[] = [];
          if (prev.endOecRefAddr) refs.push({ sheet: sheet.name, address: prev.endOecRefAddr, label: `${prev.period} Ending OEC` });
          if (curr.begOecRefAddr) refs.push({ sheet: sheet.name, address: curr.begOecRefAddr, label: `${curr.period} Beginning OEC` });
          checkSeq++;
          checks.push({
            id: `IND-${checkSeq}`,
            sheet: sheet.name,
            period: curr.period,
            periodColIdx: curr.periodColIdx,
            currency: finalSheetCcy,
            accountKey: "IND_OEC_CARRYFORWARD_PROOF",
            label: `Rental Fleet OEC Carryforward (${prev.period} → ${curr.period})`,
            expected: prev.endOec,
            actual: curr.begOec,
            variance: diff,
            unit: "CURRENCY",
            status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
            detail: `${prev.period} Ending OEC (${formatIndEquipMoney(prev.endOec, finalSheetCcy)}) vs ${curr.period} Beginning OEC (${formatIndEquipMoney(curr.begOec, finalSheetCcy)}).`,
            refs,
          });
        }
        if (prev.endBacklog !== undefined && curr.begBacklog !== undefined && prev.endBacklog >= 0 && curr.begBacklog >= 0) {
          const diff = curr.begBacklog - prev.endBacklog;
          const tol = userMat === 0 ? 1e-4 : Math.max(curr.moneyTol, 0.001 * Math.max(Math.abs(prev.endBacklog), Math.abs(curr.begBacklog)));
          const refs: IndEquipCellRef[] = [];
          if (prev.endBacklogRefAddr) refs.push({ sheet: sheet.name, address: prev.endBacklogRefAddr, label: `${prev.period} Ending Backlog` });
          if (curr.begBacklogRefAddr) refs.push({ sheet: sheet.name, address: curr.begBacklogRefAddr, label: `${curr.period} Beginning Backlog` });
          checkSeq++;
          checks.push({
            id: `IND-${checkSeq}`,
            sheet: sheet.name,
            period: curr.period,
            periodColIdx: curr.periodColIdx,
            currency: finalSheetCcy,
            accountKey: "IND_BACKLOG_CARRYFORWARD_PROOF",
            label: `Industrial Backlog Carryforward (${prev.period} → ${curr.period})`,
            expected: prev.endBacklog,
            actual: curr.begBacklog,
            variance: diff,
            unit: "CURRENCY",
            status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
            detail: `${prev.period} Ending Backlog (${formatIndEquipMoney(prev.endBacklog, finalSheetCcy)}) vs ${curr.period} Beginning Backlog (${formatIndEquipMoney(curr.begBacklog, finalSheetCcy)}).`,
            refs,
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: IndEquipAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedAll = [...schedule].sort(
    (a, b) => periodChronoKey(a.period, a.periodColIdx) - periodChronoKey(b.period, b.periodColIdx),
  );
  const latest = sortedAll[sortedAll.length - 1];
  const findLatest = <T,>(fn: (s: IndEquipPeriodSchedule) => T | undefined): T | undefined => {
    for (let i = sortedAll.length - 1; i >= 0; i--) {
      const v = fn(sortedAll[i]!);
      if (v !== undefined) return v;
    }
    return undefined;
  };

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Industrial Machinery, Equipment Rental, MRO & Construction Engineering Economics",
      periodCount: schedule.length,
      latestPeriod: latest?.period,
      latestTimeUtilPct: findLatest((s) => s.timeUtilPct),
      latestDollarUtilPct: findLatest((s) => s.dollarUtilPct),
      latestFleetAgeMonths: findLatest((s) => s.fleetAgeMonths),
      latestAftermarketMixPct: findLatest((s) => s.aftermarketMixPct),
      latestBookToBill: findLatest((s) => s.bookToBill),
      latestBacklogMonths: findLatest((s) => s.backlogMonths),
      latestPocPct: findLatest((s) => s.pocPct),
      latestGrossMarginPct: findLatest((s) => s.grossMarginPct),
      latestEbitdaMarginPct: findLatest((s) => s.ebitdaMarginPct),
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

export function buildIndustrialEquipAuditMemoMarkdown(
  report: IndEquipAuditReport,
  engagement?: EngagementMetadata,
): string {
  const fmtVal = (v: number | string, u: IndEquipCheckUnit, ccy: string): string => {
    if (typeof v === "string") return mdEsc(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return formatQty(v);
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "MONTHS") return `${v.toFixed(1)} mos`;
    return formatIndEquipMoney(v, ccy);
  };

  const lines: string[] = [
    `# Crossfoot Industrial Machinery, Equipment Rental, MRO & Construction Engineering Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Client / Source:** ${mdEsc(engagement?.clientName ?? report.sourceName)}`,
    ...(engagement?.engagementPeriod ? [`- **Period:** ${mdEsc(engagement.engagementPeriod)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdEsc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestTimeUtilPct !== undefined) {
    lines.push(`- **Latest Fleet Time Utilization:** ${(report.metrics.latestTimeUtilPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestDollarUtilPct !== undefined) {
    lines.push(`- **Latest Fleet Dollar Utilization (Rev/OEC):** ${(report.metrics.latestDollarUtilPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestFleetAgeMonths !== undefined) {
    lines.push(`- **Latest Average Fleet Age:** ${report.metrics.latestFleetAgeMonths.toFixed(1)} mos`);
  }
  if (report.metrics.latestAftermarketMixPct !== undefined) {
    lines.push(`- **Latest Aftermarket Parts & Service Mix:** ${(report.metrics.latestAftermarketMixPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestBookToBill !== undefined) {
    lines.push(`- **Latest Book-to-Bill:** ${report.metrics.latestBookToBill.toFixed(2)}x`);
  }
  if (report.metrics.latestBacklogMonths !== undefined) {
    lines.push(`- **Latest Backlog Coverage:** ${report.metrics.latestBacklogMonths.toFixed(1)} mos`);
  }
  if (report.metrics.latestPocPct !== undefined) {
    lines.push(`- **Latest Construction POC % Complete:** ${(report.metrics.latestPocPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestGrossMarginPct !== undefined) {
    lines.push(`- **Latest Industrial Gross Margin:** ${(report.metrics.latestGrossMarginPct * 100).toFixed(2)}%`);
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
        `| ${c.id} | ${mdEsc(c.period)} | ${mdEsc(c.label)} | ${fmtVal(c.expected, c.unit, c.currency)} | ${fmtVal(c.actual, c.unit, c.currency)} | ${mdEsc(cells)} | **${c.status}** | ${mdEsc(c.detail)} |`,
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

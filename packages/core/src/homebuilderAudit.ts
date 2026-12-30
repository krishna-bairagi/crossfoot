import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";

export type HbCheckStatus = "PASS" | "WARNING" | "FAIL";
export type HbCheckUnit = "CURRENCY" | "PERCENT" | "HOMES" | "LOTS" | "ASP" | "PACE" | "YEARS" | "COMMUNITIES";

export interface HbCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface HbAuditCheck {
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
  unit: HbCheckUnit;
  status: HbCheckStatus;
  detail: string;
  refs: HbCellRef[];
}

export interface HbPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  begBacklogUnits?: number;
  grossOrders?: number;
  cancellations?: number;
  cancelRatePct?: number;
  netNewOrders?: number;
  closings?: number;
  endBacklogUnits?: number;
  begBacklogValue?: number;
  begBacklogValueCcy?: string;
  netOrderValue?: number;
  netOrderValueCcy?: string;
  endBacklogValue?: number;
  endBacklogValueCcy?: string;
  backlogAsp?: number;
  backlogAspCcy?: string;
  closingAsp?: number;
  closingAspCcy?: string;
  activeCommunities?: number;
  absorptionPace?: number;
  homeSalesRev?: number;
  homeSalesRevCcy?: string;
  landSalesRev?: number;
  landSalesRevCcy?: string;
  finServicesRev?: number;
  finServicesRevCcy?: string;
  otherRev?: number;
  otherRevCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  homeSalesCogs?: number;
  homeSalesCogsCcy?: string;
  grossProfit?: number;
  grossProfitCcy?: string;
  grossMarginPct?: number;
  sgaExpense?: number;
  sgaExpenseCcy?: string;
  sgaOutflow?: number;
  sgaPct?: number;
  finServicesPretax?: number;
  finServicesPretaxCcy?: string;
  pretaxIncome?: number;
  pretaxIncomeCcy?: string;
  pretaxMarginPct?: number;
  ownedLots?: number;
  optionedLots?: number;
  totalControlledLots?: number;
  optionedSharePct?: number;
  landSupplyYears?: number;
  hbDebt?: number;
  hbDebtCcy?: string;
  cashEquiv?: number;
  cashEquivCcy?: string;
  netDebt?: number;
  netDebtCcy?: string;
  equity?: number;
  equityCcy?: string;
  debtToCapPct?: number;
  moneyTol: number;
}

export interface HbAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestClosings?: number;
  latestNetOrders?: number;
  latestEndBacklogUnits?: number;
  latestEndBacklogValue?: number;
  latestEndBacklogCurrency?: string;
  latestClosingAsp?: number;
  latestClosingAspCurrency?: string;
  latestCancelRatePct?: number;
  latestAbsorptionPace?: number;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestGrossMarginPct?: number;
  latestPretaxMarginPct?: number;
  latestTotalLots?: number;
  latestOptionedSharePct?: number;
  latestLandSupplyYears?: number;
  latestDebtToCapPct?: number;
  latestCurrency: string;
}

export interface HbAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: HbAuditMetrics;
  schedule: HbPeriodSchedule[];
  checks: HbAuditCheck[];
  warnings: string[];
}

export interface HbAuditOptions {
  materiality?: number;
  currency?: string;
}

function colToLetter(col: number): string {
  let c = col;
  let s = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

function currencySymbol(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CNY": return "CN¥";
    case "INR": return "₹";
    case "KRW": return "₩";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "SGD": return "S$";
    case "HKD": return "HK$";
    case "NZD": return "NZ$";
    case "MXN": return "MX$";
    case "BRL": return "R$";
    case "CHF": return "CHF ";
    case "DKK": return "DKK ";
    case "SEK": return "SEK ";
    case "NOK": return "NOK ";
    default: return "$";
  }
}

export function formatHbMoney(v: number, currency = "USD"): string {
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const sym = currencySymbol(currency);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

export function formatHbAsp(v: number, currency = "USD"): string {
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const sym = currencySymbol(currency);
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

export function formatHbCount(v: number, unit: "homes" | "lots" | "communities" = "homes"): string {
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M ${unit}`;
  if (abs >= 1e3) return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: 0 })} ${unit}`;
  return `${sign}${abs.toFixed(0)} ${unit}`;
}

const CCY_TOK =
  "(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩])|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

function cellEffectiveValue(cell?: XlsxCellModel): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function cellErrorCode(cell?: XlsxCellModel): string | undefined {
  if (!cell) return undefined;
  const v = cellEffectiveValue(cell);
  if (typeof v === "string" && /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|FIELD!|UNKNOWN!|CYCLE!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return undefined;
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  if (!cell?.numFmt) return false;
  const stripped = cell.numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return stripped.includes("%");
}

function inferCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const m = numFmt.match(/\[\$([^-\]]+)/);
  if (m && m[1]) {
    const sym = m[1].trim();
    if (sym === "€" || sym === "EUR") return "EUR";
    if (sym === "£" || sym === "GBP") return "GBP";
    if (sym === "¥" || sym === "JPY") return "JPY";
    if (sym === "CN¥" || sym === "CNY" || sym === "RMB") return "CNY";
    if (sym === "₹" || sym === "INR") return "INR";
    if (sym === "₩" || sym === "KRW") return "KRW";
    if (sym === "C$" || sym === "CAD") return "CAD";
    if (sym === "A$" || sym === "AUD") return "AUD";
    if (sym === "S$" || sym === "SGD") return "SGD";
    if (sym === "HK$" || sym === "HKD") return "HKD";
    if (sym === "NZ$" || sym === "NZD") return "NZD";
    if (sym === "MX$" || sym === "MXN") return "MXN";
    if (sym === "R$" || sym === "BRL") return "BRL";
    if (sym === "CHF") return "CHF";
    if (sym === "DKK") return "DKK";
    if (sym === "SEK") return "SEK";
    if (sym === "NOK") return "NOK";
    if (sym === "$" || sym === "US$" || sym === "USD") return "USD";
  }
  const stripped = numFmt.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "");
  if (stripped.includes("€")) return "EUR";
  if (stripped.includes("£")) return "GBP";
  if (stripped.includes("₩")) return "KRW";
  if (stripped.includes("₹")) return "INR";
  if (stripped.includes("¥")) return "JPY";
  if (stripped.includes("$")) return "GENERIC_DOLLAR";
  return undefined;
}

const DOLLAR_CCYS = new Set(["USD", "AUD", "CAD", "SGD", "HKD", "NZD", "MXN", "BRL"]);
function resolveCellCurrency(parsedCcy: string | undefined, rowLabelCcy: string | undefined, sectionCcy: string): string {
  const effectiveRowCcy =
    rowLabelCcy === "GENERIC_DOLLAR" ? (DOLLAR_CCYS.has(sectionCcy) ? sectionCcy : "USD") : rowLabelCcy;
  if (parsedCcy === "GENERIC_DOLLAR") {
    if (effectiveRowCcy && DOLLAR_CCYS.has(effectiveRowCcy)) return effectiveRowCcy;
    if (DOLLAR_CCYS.has(sectionCcy)) return sectionCcy;
    return "USD";
  }
  return parsedCcy ?? effectiveRowCcy ?? sectionCcy;
}

function inferCurrencyFromText(text: string): string | undefined {
  const s = text;
  if (/\bEUR\b|€/i.test(s)) return "EUR";
  if (/\bGBP\b|£/i.test(s)) return "GBP";
  if (/\bCHF\b/i.test(s)) return "CHF";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(s)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(s)) return "AUD";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(s)) return "SGD";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(s)) return "HKD";
  if (/\bNZD\b|(?<![A-Za-z])NZ\$/i.test(s)) return "NZD";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(s)) return "BRL";
  if (/\bMXN\b|(?<![A-Za-z])MX\$/i.test(s)) return "MXN";
  if (/\bKRW\b|₩/i.test(s)) return "KRW";
  if (/\bCNY\b|\bRMB\b|CN¥/i.test(s)) return "CNY";
  if (/\bJPY\b|¥/i.test(s)) return "JPY";
  if (/\bINR\b|₹/i.test(s)) return "INR";
  if (/\bDKK\b/i.test(s)) return "DKK";
  if (/\bSEK\b/i.test(s)) return "SEK";
  if (/\bNOK\b/i.test(s)) return "NOK";
  if (/\bUSD\b|(?<![A-Za-z])US\$/i.test(s)) return "USD";
  if (/\$/i.test(s)) return "GENERIC_DOLLAR";
  return undefined;
}

interface ParsedCellNum {
  value?: number;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  hadMultipleX?: boolean;
  inlineScale?: number;
  isZeroDash?: boolean;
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
    const hadBps = /(?:\b|(?<=\d))bps\b/i.test(trimmed);
    const hadMultipleX = /(?<=\d)\s*[x×]\s*$/i.test(trimmed.replace(/^\((.+)\)$/, "$1"));
    const strCcy = inferCurrencyFromText(trimmed) ?? nfCcy;
    let s = trimmed
      .replace(/CN¥/g, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/g, "")
      .replace(/(?:\b|(?<=\d))bps\b/gi, "")
      .replace(/\/\s*(?:home|unit|lot|community|comm\.?|mo(?:nth)?)\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/[$€£¥₹₩]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1");
    s = s.replace(/(?<=[\dKkMmBb])\s*(?:[x×]|orders?|homes?|units?|lots?|communities|years?|yrs?)\s*$/i, "").replace(/[%\s]/g, "");
    let inlineScale: number | undefined;
    if (/trillions?$|tn$/i.test(s)) {
      inlineScale = 1e12;
      s = s.replace(/(?:trillions?|tn)$/i, "");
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
    // RT84-09: EU decimal-comma support ("12,5%", "24,125%", "2.500,75", "1,5M")
    if (/^[+-]?\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else if (/^[+-]?\d+,\d{1,2}$/.test(s) || (hadPercentSign && /^[+-]?\d+,\d{1,4}$/.test(s))) {
      s = s.replace(",", ".");
    } else {
      s = s.replace(/,/g, "");
    }
    if (/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) {
      const n = Number(s);
      if (Number.isFinite(n)) {
        return { value: n, hadPercentSign, hadBps, hadMultipleX, inlineScale, currency: strCcy };
      }
    }
  }
  return {};
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:dollars?\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:dollars?\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+|dollars?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:dollars?\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+|dollars?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:dollars?\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+|dollars?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:dollars?\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+|dollars?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferCountScaleFromText(label: string): number {
  // RT84-09: Support "(in thousands)", "(in 000s)", "(in K)", "(K)" and plural forms!
  if (/\(\s*(?:in\s+)?(?:millions?(?:\s+of)?(?:\s*(?:homes?|units?|lots?))?|M(?:\s*(?:homes?|units?|lots?))?)\s*\)|\bin\s+millions?(?:\s+of)?\s+(?:homes?|units?|lots?)\b/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?(?:\s+of)?(?:\s*(?:homes?|units?|lots?))?|K(?:\s*(?:homes?|units?|lots?))?|'?000s?(?:\s*(?:homes?|units?|lots?))?)\s*\)|\bin\s+(?:thousands?(?:\s+of)?|'?000s?)\s*(?:homes?|units?|lots?)?\b/i.test(label)) return 1e3;
  return 1;
}

interface PeriodKindInfo {
  kind: "FY" | "LTM" | "Q" | "H" | "YTD" | "OTHER";
  year: number;
  sub: number;
  months: number;
}

function parseExplicitDateParts(label: string): { y: number; m: number; d: number; ms: number } | null {
  const s = label.trim();
  const iso = s.match(/\b((?:19|20)\d{2})-(\d{1,2})-(\d{1,2})\b/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      const dt = new Date(Date.UTC(y, m - 1, d));
      if (dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d) return { y, m, d, ms: dt.getTime() };
    }
  }
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  };
  const mdy = s.match(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})\b/i);
  if (mdy) {
    const m = monMap[mdy[1]!.toLowerCase().slice(0, 3)]!;
    const d = Number(mdy[2]);
    const y = Number(mdy[3]);
    const dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d) return { y, m, d, ms: dt.getTime() };
  }
  return null;
}

function parsePeriodInfo(label: string): PeriodKindInfo {
  const s = label.trim();
  const q1 =
    s.match(/\bQ([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?\b/i) ??
    s.match(/\b([1-4])Q\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?\b/i) ??
    s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*Q([1-4])[AEFP]?\b/i);
  if (q1) {
    const isQFirst = /^(?:Q[1-4]|[1-4]Q)/i.test(q1[0]);
    const q = Number(isQFirst ? q1[1] : q1[2]);
    const yRaw = Number(isQFirst ? q1[2] : q1[1]);
    return { kind: "Q", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: q, months: 3 };
  }
  const hFirst = s.match(/\b(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?\b/i);
  if (hFirst) {
    const h = Number(hFirst[1] ?? hFirst[2]);
    const yRaw = Number(hFirst[3]);
    return { kind: "H", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: h, months: 6 };
  }
  const hSecond = s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*(?:([12])H|H([12]))[AEFP]?\b/i);
  if (hSecond) {
    const yRaw = Number(hSecond[1]);
    const h = Number(hSecond[2] ?? hSecond[3]);
    return { kind: "H", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: h, months: 6 };
  }
  const qEnded = s.match(/\bquarter\s+ended\b.*?((?:19|20)\d{2})\b/i);
  if (qEnded) {
    const dp = parseExplicitDateParts(s);
    const year = dp ? dp.y : Number(qEnded[1]);
    const sub = dp ? Math.ceil(dp.m / 3) : 1;
    return { kind: "Q", year, sub, months: 3 };
  }
  const mEnded = s.match(/\b(three|six|nine|twelve)\s+months\s+ended\b.*?((?:19|20)\d{2})\b/i);
  if (mEnded) {
    const word = mEnded[1]!.toLowerCase();
    const year = Number(mEnded[2]);
    if (word === "three") return { kind: "Q", year, sub: 1, months: 3 };
    if (word === "six") return { kind: "H", year, sub: 1, months: 6 };
    if (word === "nine") return { kind: "YTD", year, sub: 3, months: 9 };
    return { kind: "FY", year, sub: 0, months: 12 };
  }
  const mNum = s.match(/\b(3|6|9)M\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (mNum) {
    const m = Number(mNum[1]);
    const yRaw = Number(mNum[2]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: m === 3 ? "Q" : m === 6 ? "H" : "YTD", year, sub: m === 3 ? 1 : m === 6 ? 1 : 3, months: m };
  }
  const ytd = s.match(/\bYTD\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (ytd) {
    const yRaw = Number(ytd[1]);
    return { kind: "YTD", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 0 };
  }
  const ltm = s.match(/\b(?:LTM|TTM)\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (ltm) {
    const yRaw = Number(ltm[1]);
    return { kind: "LTM", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 12 };
  }
  const fySlash = s.match(/\bFY\s*['’]?(\d{2})\/(\d{2})\b/i);
  if (fySlash) {
    return { kind: "FY", year: 2000 + Number(fySlash[2]), sub: 0, months: 12 };
  }
  const m12 = s.match(/\b12M\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (m12) {
    const yRaw = Number(m12[1]);
    return { kind: "FY", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 12 };
  }
  const monYr = s.match(/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[- ]['’]?(\d{2,4})$/i);
  if (monYr) {
    const yRaw = Number(monYr[1]);
    return { kind: "FY", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 12 };
  }
  const fy = s.match(/\b(?:FY|CY)\s*['’]?(\d{2,4})[AEFP]?\b/i) ?? s.match(/\b((?:19|20)\d{2})[AEFP]?\b/);
  if (fy) {
    const yRaw = Number(fy[1]);
    return { kind: "FY", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 12 };
  }
  return { kind: "OTHER", year: 0, sub: 0, months: 12 };
}

function periodChronoKey(label: string, fallbackCol: number): number {
  const dp = parseExplicitDateParts(label);
  if (dp) return dp.y * 10000 + dp.m * 100 + dp.d;
  const info = parsePeriodInfo(label);
  if (info.year > 0) {
    const subRank = info.kind === "Q" ? info.sub * 300 : info.kind === "H" ? info.sub * 600 : info.kind === "YTD" ? 950 : 1299;
    return info.year * 10000 + subRank;
  }
  return fallbackCol;
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 60) return false;
  if (/\b(?:note|metric|item|line|description|account|category|total|variance|change|diff|delta|yoy|qoq|bps)\b/i.test(t)) return false;
  const tBase = t.replace(/\s*\(\s*(?:audited|unaudited|actual|actuals|est\.?|estimated|restated|preliminary|pro\s+forma)\s*\)\s*$/i, "").trim();
  if (/^(?:FY|CY|LTM|TTM|3M|6M|9M|12M|YTD)\s*['’]?\d{2,4}(?:\/\d{2})?[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:Q[1-4]|[1-4]Q|[12]H|H[12])\s*['’]?(?:FY\s*)?\d{2,4}[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:19|20)\d{2}[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[- ]['’]?\d{2,4}$/i.test(tBase)) return true;
  if (/^(?:FY|CY)?\s*\d{2,4}\s*[-/ ]?\s*(?:Q[1-4]|[12]H|H[12])[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:(?:fiscal\s+)?year|three\s+months|six\s+months|nine\s+months|twelve\s+months|quarter)\s+ended\b/i.test(tBase)) return true;
  const strippedDate = tBase.replace(/^(?:as\s+of\s+|ended\s+)/i, "").trim();
  if (
    /^(?:(?:19|20)\d{2}-\d{1,2}-\d{1,2}|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2})$/i.test(
      strippedDate,
    )
  ) {
    return parseExplicitDateParts(strippedDate) !== null;
  }
  return false;
}

type HbKey =
  | "BEG_BACKLOG_UNITS"
  | "GROSS_ORDERS"
  | "CANCELLATIONS"
  | "CANCEL_RATE_PCT"
  | "NET_NEW_ORDERS"
  | "CLOSINGS"
  | "END_BACKLOG_UNITS"
  | "BEG_BACKLOG_VALUE"
  | "NET_ORDER_VALUE"
  | "END_BACKLOG_VALUE"
  | "BACKLOG_ASP"
  | "CLOSING_ASP"
  | "ACTIVE_COMMUNITIES"
  | "ABSORPTION_PACE"
  | "HOME_SALES_REV"
  | "LAND_SALES_REV"
  | "FIN_SERVICES_REV"
  | "OTHER_REV"
  | "TOTAL_REVENUE"
  | "HOME_SALES_COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "SGA_EXPENSE"
  | "SGA_PCT"
  | "FIN_SERVICES_PRETAX"
  | "PRETAX_INCOME"
  | "PRETAX_MARGIN_PCT"
  | "OWNED_LOTS"
  | "OPTIONED_LOTS"
  | "TOTAL_CONTROLLED_LOTS"
  | "OPTIONED_SHARE_PCT"
  | "LAND_SUPPLY_YEARS"
  | "HB_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "EQUITY"
  | "DEBT_TO_CAP_PCT";

interface ClassifiedHbRow {
  key: HbKey;
  priority: number;
}

function classifyHbRow(rawLabel: string, sectionMoneyScale = 1): ClassifiedHbRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 160) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isConsolidated = /\bconsolidated\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|illustrative|run[- ]rate)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(
    `\\(\\s*(?:in\\s+)?(?:dollars?\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])\\b|\\b(?:(?:amounts?|dollars?)\\s+in\\s+(?:${CCY_TOK}\\s*)?|in\\s+${CCY_TOK}\\s*)(?:trillions?|millions?|billions?|thousands?)\\b`,
    "i",
  ).test(l);
  const hasLargeMoneyScaleMarker = new RegExp(
    `\\(\\s*(?:in\\s+)?(?:dollars?\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|billions?|millions?|tn|bn|mm|mn|[TBM])\\b|\\b(?:(?:amounts?|dollars?)\\s+in\\s+(?:${CCY_TOK}\\s*)?|in\\s+${CCY_TOK}\\s*)(?:trillions?|millions?|billions?)\\b`,
    "i",
  ).test(l);
  const hasExplicitUnitParen = /\(\s*(?:in\s+)?(?:thousands?\s+of\s+)?(?:homes?|units?|lots?|communities)\s*\)/i.test(l);
  const hasUnitCountHint = hasExplicitUnitParen || /\bunits?\b/i.test(l);
  // RT84-08 + RT84-05: Recognize ($), ($K), ($ in thousands), ($M) as dollar-value hints!
  const hasAnyCurrencyParen = new RegExp(`\\(\\s*${CCY_TOK}(?:,?\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])?)?\\s*\\)`, "i").test(l);
  const hasDollarValueHint = /\b(?:value|dollar|sales\s+value)\b/i.test(l) || hasMoneyScaleMarker || hasAnyCurrencyParen;
  const isGrowthOrChange = /\b(?:growth|change|yoy|qoq)\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|dollars?\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|homes?|units?|lots?|communities|orders\/comm\/(?:mo|qtr)|yrs?|years?|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Percentages, Rates, Absorption Pace, Years of Supply & ASP
  if (/\b(?:cancell?ation\s+rate|cancel\s+rate|order\s+cancell?ation\s*%)\b/i.test(lClean) && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "CANCEL_RATE_PCT", priority: prio };
  }
  if (/\b(?:(?:monthly\s+|quarterly\s+)?absorption\s+(?:pace|rate)|orders?\s+per\s+community(?:\s+per\s+(?:month|quarter|qtr))?|sales\s+pace)\b/i.test(lClean) && !hasLargeMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "ABSORPTION_PACE", priority: prio };
  }
  if (/\b(?:(?:homebuilding\s+|home\s+sales?\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange && !/\bland\b/i.test(lClean)) {
    const isAdj = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "GROSS_MARGIN_PCT", priority: isNonGaap ? 1 : isAdj ? 2 : isTotal ? 3 : 2 };
  }
  if (/\b(?:(?:homebuilding\s+)?sg&a\s+(?:%|pct|ratio|as\s+%\s+of\s+(?:rev|sales|home\s+sales)|margin))\b/i.test(l) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "SGA_PCT", priority: prio };
  }
  if (/\b(?:sg&a|selling,?\s+general\s+and\s+administrative)\b/i.test(lClean) && hasPctMarker && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "SGA_PCT", priority: prio };
  }
  if (/\b(?:pre[- ]?tax\s+(?:income\s+)?margin|ebt\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "PRETAX_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:optioned\s+lots?\s*(?:share|%|pct|as\s+%\s+of\s+total)|%\s+optioned\s+lots?)\b/i.test(l) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "OPTIONED_SHARE_PCT", priority: prio };
  }
  if (/\b(?:years?\s+of\s+(?:total\s+|controlled\s+)?(?:land|lot)\s+supply|(?:land|lot)\s+supply\s+(?:years?|yrs?))\b/i.test(lClean) && !hasLargeMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange && !/\bowned\b/i.test(lClean)) {
    return { key: "LAND_SUPPLY_YEARS", priority: prio };
  }
  if (/\b(?:(?:homebuilding\s+)?debt[- ]to[- ](?:total\s+)?cap(?:italization|ital)?(?:\s+ratio)?|debt\s*\/\s*(?:total\s+)?cap(?:italization|ital)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange && !/\bnet\b/i.test(lClean)) {
    return { key: "DEBT_TO_CAP_PCT", priority: prio };
  }
  if (/\b(?:backlog\s+(?:average|avg\.?)\s+(?:selling|sales?)\s+price|backlog\s+asp|(?:average|avg\.?)\s+(?:selling|sales?)?\s*price\s+(?:in|of)\s+backlog)\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "BACKLOG_ASP", priority: prio };
  }
  if (/\b(?:(?:closing|delivered|settlement|homes?\s+(?:closed|delivered|settled)|home\s+sales?)?\s*(?:average|avg\.?)\s+(?:selling|sales?|closing|settlement)\s+price|(?:average|avg\.?)\s+(?:selling|sales?|closing|settlement)?\s*price\s+of\s+homes?\s+(?:delivered|closed|settled)|(?:closing|delivered|home\s+sales?)?\s*\basp\b)\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange && !/\b(?:backlog|orders?)\b/i.test(l)) {
    return { key: "CLOSING_ASP", priority: prio };
  }

  // 2. Backlog Value ($M/$K) & Net Order Value — matched BEFORE Backlog Units when value/$ scale is explicit!
  if (/\b(?:beginning|opening|beg\.?)\s+(?:sales\s+)?backlog\b/i.test(lClean) && hasDollarValueHint && !hasPctMarker && !isGrowthOrChange) {
    return { key: "BEG_BACKLOG_VALUE", priority: prio };
  }
  if (/\b(?:ending|closing|end\.?)\s+(?:sales\s+)?backlog\b/i.test(lClean) && hasDollarValueHint && !hasPctMarker && !isGrowthOrChange) {
    return { key: "END_BACKLOG_VALUE", priority: prio };
  }
  if (/\b(?:(?:sales\s+)?backlog\s+(?:dollar\s+)?value|dollar\s+value\s+of\s+backlog)\b/i.test(lClean) && !/\b(?:beginning|opening|beg\.?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "END_BACKLOG_VALUE", priority: prio };
  }
  if (
    (/\b(?:net\s+(?:new\s+)?(?:home\s+)?(?:sales\s+)?orders?\s+(?:dollar\s+)?value|dollar\s+value\s+of\s+net\s+(?:new\s+)?orders?|new\s+orders?\s+value)\b/i.test(lClean) ||
      (/\bnet\s+(?:new\s+)?(?:home\s+)?(?:sales\s+)?orders?\b/i.test(lClean) && hasDollarValueHint && !hasExplicitUnitParen)) &&
    !hasPctMarker &&
    !isGrowthOrChange
  ) {
    return { key: "NET_ORDER_VALUE", priority: prio };
  }

  // 3. Backlog Units, Orders, Cancellations, Closings, Communities & Lots (physical counts!)
  // RT84-05: Require either explicit unit marker OR non-monetary section scale (or "homes") before matching bare Beginning/Ending Backlog as units!
  const allowBareBacklogUnits = !hasDollarValueHint && (hasExplicitUnitParen || /\bhomes?\b/i.test(l) || sectionMoneyScale === 1);
  if (/\b(?:beginning|opening|beg\.?)\s+(?:sales\s+)?backlog\b/i.test(lClean) && allowBareBacklogUnits && !hasPctMarker && !isGrowthOrChange) {
    return { key: "BEG_BACKLOG_UNITS", priority: prio };
  }
  if (/\b(?:ending|closing|end\.?)\s+(?:sales\s+)?backlog\b/i.test(lClean) && allowBareBacklogUnits && !hasPctMarker && !isGrowthOrChange) {
    return { key: "END_BACKLOG_UNITS", priority: prio };
  }
  if (/\b(?:(?:sales\s+)?backlog\s+(?:units?|homes?)|homes?\s+in\s+backlog|backlog,?\s+end\s+of\s+period)\b/i.test(lClean) && !/\b(?:beginning|opening|beg\.?)\b/i.test(lClean) && !hasDollarValueHint && !hasPctMarker && !isGrowthOrChange) {
    return { key: "END_BACKLOG_UNITS", priority: prio };
  }
  if (/\b(?:gross\s+(?:new\s+)?(?:home\s+|sales\s+)?orders?|gross\s+contracts?\s+signed)\b/i.test(lClean) && !hasDollarValueHint && !hasPctMarker && !isGrowthOrChange && !/\b(?:price|\basp\b)\b/i.test(l)) {
    return { key: "GROSS_ORDERS", priority: prio };
  }
  if (/\b(?:(?:order\s+)?cancell?ations?|cancell?ed\s+(?:orders?|homes?))\b/i.test(lClean) && !hasDollarValueHint && !hasPctMarker && !isGrowthOrChange && !/\b(?:rate|%)\b/i.test(l)) {
    return { key: "CANCELLATIONS", priority: prio };
  }
  if (/\b(?:net\s+(?:new\s+)?(?:home\s+)?(?:sales\s+)?orders?|net\s+orders?)\b/i.test(lClean) && !hasDollarValueHint && !hasPctMarker && !isGrowthOrChange && !/\b(?:per\s+comm|price|\basp\b)\b/i.test(l)) {
    return { key: "NET_NEW_ORDERS", priority: prio };
  }
  if (/\b(?:homes?\s+(?:delivered|closed|settled)|(?:home\s+)?(?:deliveries|closings|settlements))\b/i.test(lClean) && !hasDollarValueHint && !hasPctMarker && !isGrowthOrChange && !/\b(?:revenue|sales|asp|price|backlog|loan|mortgage|refi|origination|funded)\b/i.test(l)) {
    return { key: "CLOSINGS", priority: prio };
  }
  if (/\b(?:(?:average|avg\.?|ending|active)\s+(?:selling\s+)?communities|active\s+community\s+count|community\s+count)\b/i.test(lClean) && !hasDollarValueHint && !hasPctMarker && !isGrowthOrChange) {
    const isAvg = /\b(?:average|avg\.?)\b/i.test(lClean);
    return { key: "ACTIVE_COMMUNITIES", priority: isNonGaap ? 1 : isAvg ? 3 : prio };
  }
  if (/\b(?:(?:lots?|land)\s+owned|owned\s+lots?)\b/i.test(lClean) && !hasDollarValueHint && !hasPctMarker && !isGrowthOrChange && !/\b(?:share|%|value|book|cost|supply)\b/i.test(l)) {
    return { key: "OWNED_LOTS", priority: prio };
  }
  if (/\b(?:(?:lots?|land)\s+(?:optioned|controlled\s+(?:via\s+option|under\s+(?:option|purchase)\s*(?:contracts?|agreements?)?))|optioned\s+lots?|lots?\s+under\s+(?:option|purchase\s+(?:contracts?|agreements?)))\b/i.test(lClean) && !hasDollarValueHint && !hasPctMarker && !isGrowthOrChange && !/\b(?:share|%|value|book|cost|supply)\b/i.test(l)) {
    return { key: "OPTIONED_LOTS", priority: prio };
  }
  if (/\b(?:total\s+(?:controlled\s+)?lots?|lots?\s+owned\s+and\s+(?:controlled|optioned)|controlled\s+lots?)\b/i.test(lClean) && !hasDollarValueHint && !hasPctMarker && !isGrowthOrChange && !/\b(?:supply|years?|share|%|value|purchase\s+contracts?|option\s+contracts?)\b/i.test(l)) {
    return { key: "TOTAL_CONTROLLED_LOTS", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }

  // 4. Cost of Home Sales (matched BEFORE revenue!)
  if (/\b(?:cost\s+of\s+(?:home\s+sales?|homes?\s+sold|revenues?|sales?)|home\s+sales?\s+cost\s+of\s+sales?|homebuilding\s+cost\s+of\s+sales?|\bcogs\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\bland\b/i.test(l)) {
    const isHomeSpecific = /\b(?:home\s+sales?|homes?\s+sold|homebuilding)\b/i.test(lClean);
    return { key: "HOME_SALES_COGS", priority: isNonGaap ? 1 : isHomeSpecific ? 3 : isTotal ? 3 : 2 };
  }

  // 5. Homebuilding Revenue Mix & Total Revenue
  const isNonRevGuard = /\b(?:cost\s+of|deferred|unearned|pre[- ]?tax|income|profit|margin|sg&a|commission|warranty|interest|impairment|deposit|backlog|expense)\b/i.test(lClean);
  if (!isNonRevGuard && !hasPctMarker && !hasUnitCountHint && !isGrowthOrChange) {
    if (
      /\b(?:total\s+(?:homebuilding\s+|consolidated\s+)?(?:revenues?|net\s+sales)|consolidated\s+(?:revenues?|net\s+sales)|^total\s+revenues?$|^revenues?$)\b/i.test(lClean) &&
      !/\b(?:home\s+sales?|land|financial\s+services?|mortgage)\b/i.test(l)
    ) {
      // RT84-08: Consolidated Total Revenue (prio 4) beats Homebuilding-only Total Revenue (prio 3)!
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
    if (/\b(?:home\s+sales?\s+(?:revenues?|net\s+sales)|^home\s+sales?$|revenues?\s+from\s+home\s+sales?|homebuilding\s+(?:home\s+)?sales?\s+revenues?)\b/i.test(lClean) && !/\b(?:asp|price|units?)\b/i.test(l)) {
      return { key: "HOME_SALES_REV", priority: prio };
    }
    if (/\b(?:land\s+(?:and\s+lot\s+)?sales?\s+(?:revenues?)?|lot\s+sales?\s+revenues?)\b/i.test(lClean)) {
      return { key: "LAND_SALES_REV", priority: prio };
    }
    if (/\b(?:financial\s+services?\s+(?:revenues?|net\s+sales)|mortgage\s+(?:banking\s+)?revenues?)\b/i.test(lClean)) {
      return { key: "FIN_SERVICES_REV", priority: prio };
    }
    if (/\b(?:other\s+(?:homebuilding\s+)?(?:revenues?|net\s+sales))\b/i.test(lClean) && !/\btotal\b/i.test(l)) {
      return { key: "OTHER_REV", priority: prio };
    }
  }

  // 6. Gross Profit, SG&A, Financial Services Pre-Tax, Pre-Tax Income & Capitalization
  if (/\b(?:(?:homebuilding\s+|home\s+sales?\s+)?gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|land)\b/i.test(l)) {
    const isHomeSpecific = /\b(?:homebuilding|home\s+sales?)\b/i.test(lClean);
    return { key: "GROSS_PROFIT", priority: isNonGaap ? 1 : isHomeSpecific ? 3 : prio };
  }
  if (/\b(?:(?:homebuilding\s+)?(?:sg&a|selling,?\s+general\s+and\s+administrative|general\s+and\s+administrative)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%)\b/i.test(l)) {
    return { key: "SGA_EXPENSE", priority: prio };
  }
  if (/\b(?:financial\s+services?\s+(?:pre[- ]?tax\s+income|operating\s+income|income\s+before\s+(?:income\s+)?taxes?))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "FIN_SERVICES_PRETAX", priority: prio };
  }
  if (/\b(?:(?:consolidated\s+|total\s+|homebuilding\s+)?(?:pre[- ]?tax\s+income|income\s+before\s+(?:income\s+)?taxes?|earnings?\s+before\s+(?:income\s+)?taxes?|\bebt\b))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:financial\s+services?|margin)\b/i.test(l)) {
    return { key: "PRETAX_INCOME", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
  }
  if (/\b(?:(?:homebuilding\s+|total\s+|gross\s+)?net\s+debt)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:cap|capital|ebitda|leverage|ratio)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: prio };
  }
  if (/\b(?:(?:homebuilding\s+|total\s+|gross\s+)?(?:notes\s+payable|debt(?:\s+and\s+finance\s+lease\s+obligations)?|borrowings))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:net|cap|capital|ebitda|leverage|service|due\s+in|maturit|current\s+portion|short[- ]term|financial\s+services?|mortgage|warehouse|issuance|extinguish|bad\s+debt|repayment|proceeds)\b/i.test(l)) {
    const isHbDebt = /\b(?:homebuilding|total)\b/i.test(lClean);
    return { key: "HB_DEBT", priority: isNonGaap ? 1 : isHbDebt ? 3 : prio };
  }
  if (/\b(?:(?:homebuilding\s+|unrestricted\s+)?cash\s+and\s+cash\s+equivalents?|unrestricted\s+cash|\bcash\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:flow|operating|free|provided|used|paid|restricted|sweep|beginning|ending|opening|closing|start\s+of|end\s+of|change\s+in|balance\s+at|financial\s+services?|mortgage|dividend|tax|land)\b/i.test(l)) {
    return { key: "CASH_EQUIV", priority: prio };
  }
  if (/\b(?:(?:total\s+)?(?:stockholders'?|shareholders'?|owners'?)\s+equity|book\s+equity)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:return|roe|ratio|debt)\b/i.test(l)) {
    return { key: "EQUITY", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }

  return null;
}

const PCT_KEYS = new Set<HbKey>([
  "CANCEL_RATE_PCT",
  "GROSS_MARGIN_PCT",
  "SGA_PCT",
  "PRETAX_MARGIN_PCT",
  "OPTIONED_SHARE_PCT",
  "DEBT_TO_CAP_PCT",
]);
const MONEY_KEYS = new Set<HbKey>([
  "BEG_BACKLOG_VALUE",
  "NET_ORDER_VALUE",
  "END_BACKLOG_VALUE",
  "HOME_SALES_REV",
  "LAND_SALES_REV",
  "FIN_SERVICES_REV",
  "OTHER_REV",
  "TOTAL_REVENUE",
  "HOME_SALES_COGS",
  "GROSS_PROFIT",
  "SGA_EXPENSE",
  "FIN_SERVICES_PRETAX",
  "PRETAX_INCOME",
  "HB_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
  "EQUITY",
]);
const COUNT_KEYS = new Set<HbKey>([
  "BEG_BACKLOG_UNITS",
  "GROSS_ORDERS",
  "CANCELLATIONS",
  "NET_NEW_ORDERS",
  "CLOSINGS",
  "END_BACKLOG_UNITS",
  "ACTIVE_COMMUNITIES",
  "OWNED_LOTS",
  "OPTIONED_LOTS",
  "TOTAL_CONTROLLED_LOTS",
]);
const ASP_KEYS = new Set<HbKey>(["BACKLOG_ASP", "CLOSING_ASP"]);

const CORE_HB_KEYS = new Set<HbKey>([
  "BEG_BACKLOG_UNITS",
  "GROSS_ORDERS",
  "CANCELLATIONS",
  "CANCEL_RATE_PCT",
  "NET_NEW_ORDERS",
  "CLOSINGS",
  "END_BACKLOG_UNITS",
  "END_BACKLOG_VALUE",
  "BACKLOG_ASP",
  "CLOSING_ASP",
  "ACTIVE_COMMUNITIES",
  "ABSORPTION_PACE",
  "HOME_SALES_REV",
  "OWNED_LOTS",
  "OPTIONED_LOTS",
  "TOTAL_CONTROLLED_LOTS",
  "LAND_SUPPLY_YEARS",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedHbRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonHomebuilderSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitHbBanner =
    /\b(?:d\.?r\.?\s+horton|lennar|pultegroup|pulte\s+homes|nvr\b|toll\s+brothers|kb\s+home|meritage\s+homes|taylor\s+morrison|tri\s+pointe|century\s+communities|homebuilder|homebuilding|residential\s+developer)\b/i.test(
      combined,
    );
  const hasTrueHbKey = rows.some((r) =>
    [
      "BEG_BACKLOG_UNITS",
      "END_BACKLOG_UNITS",
      "CLOSINGS",
      "CANCEL_RATE_PCT",
      "ACTIVE_COMMUNITIES",
      "ABSORPTION_PACE",
      "HOME_SALES_REV",
      "OWNED_LOTS",
      "OPTIONED_LOTS",
      "TOTAL_CONTROLLED_LOTS",
    ].includes(r.classified.key),
  );
  // RT84-05: Strictly reject EPC/Defense/Multifamily-SFR-Storage REITs/Mortgage Banks/Building Materials + all other sectors!
  const isHardOtherSector =
    /\b(?:\bffo\b|\baffo\b|same[- ]store\s+noi|\bnoi\b|cap\s+rate|\breit\b|multifamily|apartments?\b|self[- ]storage|storage\s+units?|\bwalt\b|epc\b|percentage[- ]of[- ]completion|funded\s+backlog|unfunded\s+backlog|contract\s+awards?|shipbuilding|defense\s+contract|aircraft\s+deliver|mortgage\s+servicing|\bmsr\b|locked\s+pipeline|building\s+materials|lumber\s+distribut|builders\s+firstsource|containerboard|mill\s+operating\s+rate|occ\s+fiber|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|bioreactor|pull[- ]through|consumables?\s+revenues?|gross[- ]to[- ]net|\bgtn\b|rnpv\b|\barr\b|\bndr\b|\bgrr\b|crpo\b|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|combined\s+ratio|tvpi\b|moic\b|arpu\b|revpar\b)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  if (!hasExplicitHbBanner && !hasTrueHbKey) return true;
  if (!rows.some((r) => CORE_HB_KEYS.has(r.classified.key))) return true;
  return false;
}

export function runHomebuilderAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: HbAuditOptions,
): HbAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: HbAuditCheck[] = [];
  const schedule: HbPeriodSchedule[] = [];

  const userMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const userCcy = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;
  let workbookCurrency = userCcy ?? "USD";
  let currencyDetected = Boolean(userCcy);

  const sheets = input.xlsxModel?.sheets ?? [];
  if (sheets.length === 0) {
    return {
      sourceName,
      currency: workbookCurrency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional Homebuilders, Residential Developers & Building Products",
        periodCount: 0,
        latestCurrency: workbookCurrency,
      },
      schedule: [],
      checks: [],
      warnings: ["No spreadsheet workbook provided for Homebuilders & Residential Developers audit."],
    };
  }

  let checkCounter = 0;

  for (const sheet of sheets) {
    const maxRow = Math.min(sheet.rowCount, 400);
    const maxCol = Math.min(sheet.colCount, 40);

    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];

    for (let r = 1; r <= Math.min(maxRow, 25); r++) {
      const found: Array<{ col: number; label: string }> = [];
      for (let c = 1; c <= maxCol; c++) {
        const txt = getRowString(sheet, r, c);
        if (isPeriodHeader(txt)) found.push({ col: c, label: txt });
      }
      if (found.length >= 1) {
        headerRow = r;
        periodCols = found;
        const firstPeriodCol = found[0]!.col;
        let bestLc = 1;
        let bestScore = -1;
        for (let lc = 1; lc < firstPeriodCol; lc++) {
          let nonEmpty = 0;
          for (let sr = r + 1; sr <= Math.min(maxRow, r + 40); sr++) {
            const s = getRowString(sheet, sr, lc);
            if (s && /[A-Za-z]/.test(s)) nonEmpty++;
          }
          if (nonEmpty > bestScore) {
            bestScore = nonEmpty;
            bestLc = lc;
          }
        }
        labelCol = bestLc;
        break;
      }
    }

    if (headerRow === -1 || periodCols.length === 0) continue;

    let bannerText = "";
    for (let r = 1; r <= Math.min(headerRow + 1, 10); r++) {
      for (let c = 1; c <= Math.min(maxCol, 8); c++) {
        const t = getRowString(sheet, r, c);
        if (t) bannerText += " " + t;
      }
    }

    const baseMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const sheetCcy = inferCurrencyFromText(bannerText);
    const extractedRows: ExtractedRow[] = [];
    let currentSectionScale = baseMoneyScale;
    let currentSectionCcy = userCcy ?? (sheetCcy && sheetCcy !== "GENERIC_DOLLAR" ? sheetCcy : "USD");
    const numericDataLabelParts: string[] = [];

    for (let r = headerRow + 1; r <= maxRow; r++) {
      let label = getRowString(sheet, r, labelCol);
      if (!label && labelCol > 1) label = getRowString(sheet, r, 1);
      if (!label) continue;

      let hasAnyDataCell = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (!cell) continue;
        if (cellErrorCode(cell) || parseNumericWithCurrency(cell).value !== undefined) {
          hasAnyDataCell = true;
          break;
        }
      }
      if (!hasAnyDataCell) {
        const secScale = inferMoneyScaleFromText(label);
        if (secScale !== undefined) currentSectionScale = secScale;
        const secCcy = inferCurrencyFromText(label);
        if (secCcy && secCcy !== "GENERIC_DOLLAR") currentSectionCcy = userCcy ?? secCcy;
        continue;
      }

      numericDataLabelParts.push(label);
      const classified = classifyHbRow(label, currentSectionScale);
      if (!classified) continue;
      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: currentSectionScale,
        sectionCcy: currentSectionCcy,
      });
    }

    if (extractedRows.length === 0) continue;
    if (isNonHomebuilderSheet(sheet.name, bannerText, extractedRows, numericDataLabelParts.join(" "))) continue;

    // Consensus currency detection
    const ccyVotes = new Map<string, number>();
    for (const er of extractedRows) {
      if (!MONEY_KEYS.has(er.classified.key) && !ASP_KEYS.has(er.classified.key)) continue;
      const rc = inferCurrencyFromText(er.label);
      if (rc && rc !== "GENERIC_DOLLAR") ccyVotes.set(rc, (ccyVotes.get(rc) ?? 0) + 1);
    }
    let consensusCcy: string | undefined;
    let bestCcyCount = 0;
    for (const [k, cnt] of ccyVotes) {
      if (cnt > bestCcyCount) {
        bestCcyCount = cnt;
        consensusCcy = k;
      }
    }
    const finalSheetCcy = userCcy ?? (sheetCcy && sheetCcy !== "GENERIC_DOLLAR" ? sheetCcy : undefined) ?? consensusCcy ?? "USD";
    if (!currencyDetected && ((sheetCcy && sheetCcy !== "GENERIC_DOLLAR") || finalSheetCcy !== "USD")) {
      workbookCurrency = finalSheetCcy;
      currencyDetected = true;
    }

    // Whole-percent vs decimal voting (wholeLo = 1.05 so surge decimals aren't divided by 100)
    const keyUsesWholePct = new Map<HbKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      for (const pc of periodCols) {
        for (const er of extractedRows) {
          if (er.classified.key !== pk) continue;
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          if (!cell || cellHasRealPercentFmt(cell)) continue;
          const parsed = parseNumericWithCurrency(cell);
          if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || parsed.hadMultipleX || /\bbps\b/i.test(er.label)) continue;
          const av = Math.abs(parsed.value);
          if (av > 1.05 && av <= 100) wVotes += 1;
          else if (av > 0 && av <= 1.05) dVotes += 1;
        }
      }
      keyUsesWholePct.set(pk, wVotes > 0 && wVotes >= dVotes);
    }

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

    // RT84-06: Track prior period ending backlog with exact PeriodKindInfo for STRICT period adjacency!
    const prevSeriesEndUnits = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: HbCellRef }>();
    const prevSeriesEndVal = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: HbCellRef; ccy: string; scale: number }>();
    const isConsecutivePeriod = (prev: PeriodKindInfo, cur: PeriodKindInfo): boolean => {
      if (prev.kind !== cur.kind || prev.year === 0 || cur.year === 0) return false;
      if (cur.kind === "FY") return cur.year === prev.year + 1;
      if (cur.kind === "Q") return cur.year * 4 + cur.sub === prev.year * 4 + prev.sub + 1;
      if (cur.kind === "H") return cur.year * 2 + cur.sub === prev.year * 2 + prev.sub + 1;
      return false;
    };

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
        ref: HbCellRef;
        priority: number;
        scale: number;
        ccy: string;
      }

      const vals = new Map<HbKey, ValEntry>();
      const errKeys = new Map<HbKey, { code: string; ref: HbCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: HbCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          const prevErr = errKeys.get(er.classified.key);
          if (!prevErr || er.classified.priority > prevErr.priority) {
            errKeys.set(er.classified.key, { code: ec, ref, priority: er.classified.priority });
          }
          continue;
        }
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;
        const key = er.classified.key;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) v = v / 10000;
          else if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && keyUsesWholePct.get(key)) v = v / 100;
        } else if (MONEY_KEYS.has(key)) {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? er.sectionMoneyScale;
            v = v * usedScale;
          }
        } else if (COUNT_KEYS.has(key)) {
          const baseCntScale = inferCountScaleFromText(er.label);
          usedScale = baseCntScale * (parsed.inlineScale ?? 1);
          v = v * usedScale;
        } else if (ASP_KEYS.has(key)) {
          // RT84-09: Inherit sectionMoneyScale === 1e3 (or 1e6 when v < 10) when ASP row omits explicit ($K)!
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const rowScale = inferMoneyScaleFromText(er.label);
            if (rowScale !== undefined) {
              usedScale = rowScale;
              v = v * usedScale;
            } else if (er.sectionMoneyScale === 1e3 && Math.abs(v) > 0 && Math.abs(v) < 10_000) {
              usedScale = 1e3;
              v = v * usedScale;
            } else if (er.sectionMoneyScale === 1e6 && Math.abs(v) > 0 && Math.abs(v) < 10) {
              usedScale = 1e6;
              v = v * usedScale;
            }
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
            ccy: userCcy ?? resolveCellCurrency(parsed.currency, rowLabelCcy, er.sectionCcy),
          });
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set(
        [...vals.entries()]
          .filter(([k]) => MONEY_KEYS.has(k) || ASP_KEYS.has(k))
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: HbCheckUnit,
        status: HbCheckStatus,
        detail: string,
        refs: HbCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `HB-${checkCounter}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: overrideCcy ?? periodCcy,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: HbCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "HB_CURRENCY_MISMATCH",
          `Currency Mismatch in ${contextLabel} (${pc.label})`,
          "Single currency",
          ccyList,
          unit,
          "FAIL",
          `Cannot reconcile ${contextLabel} across mismatched currencies (${ccyList}) without explicit FX conversion.`,
          entries.map((e) => e.ref),
        );
        return true;
      };

      for (const [k, info] of errKeys) {
        const valid = vals.get(k);
        if (valid && valid.priority > info.priority) continue;
        pushCheck(
          `HB_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const begUnitsE = vals.get("BEG_BACKLOG_UNITS");
      const grossOrdE = vals.get("GROSS_ORDERS");
      const cancE = vals.get("CANCELLATIONS");
      const cancRateE = vals.get("CANCEL_RATE_PCT");
      const netOrdE = vals.get("NET_NEW_ORDERS");
      const closingsE = vals.get("CLOSINGS");
      const endUnitsE = vals.get("END_BACKLOG_UNITS");
      const begValE = vals.get("BEG_BACKLOG_VALUE");
      const netOrdValE = vals.get("NET_ORDER_VALUE");
      const endValE = vals.get("END_BACKLOG_VALUE");
      const bklgAspE = vals.get("BACKLOG_ASP");
      const closeAspE = vals.get("CLOSING_ASP");
      const activeCommE = vals.get("ACTIVE_COMMUNITIES");
      const paceE = vals.get("ABSORPTION_PACE");
      const homeRevE = vals.get("HOME_SALES_REV");
      const landRevE = vals.get("LAND_SALES_REV");
      const finRevE = vals.get("FIN_SERVICES_REV");
      const otherRevE = vals.get("OTHER_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const cogsE = vals.get("HOME_SALES_COGS");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN_PCT");
      const sgaE = vals.get("SGA_EXPENSE");
      const sgaPctE = vals.get("SGA_PCT");
      const finPtE = vals.get("FIN_SERVICES_PRETAX");
      const ptE = vals.get("PRETAX_INCOME");
      const ptMgnE = vals.get("PRETAX_MARGIN_PCT");
      const ownedLotsE = vals.get("OWNED_LOTS");
      const optLotsE = vals.get("OPTIONED_LOTS");
      const totLotsE = vals.get("TOTAL_CONTROLLED_LOTS");
      const optShareE = vals.get("OPTIONED_SHARE_PCT");
      const landYrsE = vals.get("LAND_SUPPLY_YEARS");
      const debtE = vals.get("HB_DEBT");
      const cashE = vals.get("CASH_EQUIV");
      const netDebtE = vals.get("NET_DEBT");
      const eqE = vals.get("EQUITY");
      const dtcE = vals.get("DEBT_TO_CAP_PCT");

      // Mixed-sign expense outflow helper
      const expenseOutflow = (e: ValEntry) => (e.value < 0 ? -e.value : e.value);

      const periodMaxMoneyScale = Math.max(
        baseMoneyScale,
        ...[...vals.entries()].filter(([k]) => MONEY_KEYS.has(k)).map(([, ve]) => ve.scale),
      );
      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, periodMaxMoneyScale * 0.015);
      const localMoneyTol = (...entries: Array<ValEntry | undefined>) => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        const validScales = entries.filter((e): e is ValEntry => Boolean(e)).map((e) => e.scale);
        const maxS = validScales.length > 0 ? Math.max(...validScales) : baseMoneyScale;
        return Math.max(100, maxS * 0.015);
      };
      const pctTol = 0.0025;
      const isAmbiguousYtd = pInfo.kind === "YTD" && pInfo.months === 0;
      const annFactor = pInfo.months > 0 && pInfo.months < 12 ? 12 / pInfo.months : 1;

      // Domain guards
      let closingsInv = false;
      let endUnitsInv = false;
      let commInv = false;
      let cancRateInv = false;
      let homeRevInv = false;
      let totRevInv = false;
      let gmInv = false;
      let optShareInv = false;
      let debtInv = false;
      let cashInv = false;
      let dtcInv = false;

      if (closingsE && closingsE.value <= 0) {
        closingsInv = true;
        pushCheck("HB_CLOSINGS_DOMAIN_ERR", `Non-Positive Home Closings (${pc.label})`, "> 0 homes", closingsE.value, "HOMES", "FAIL", `Homes delivered/closed must be positive.`, [closingsE.ref]);
      }
      if (endUnitsE && endUnitsE.value < 0) {
        endUnitsInv = true;
        pushCheck("HB_BACKLOG_DOMAIN_ERR", `Negative Ending Backlog Units (${pc.label})`, ">= 0 homes", endUnitsE.value, "HOMES", "FAIL", `Ending backlog units cannot be negative.`, [endUnitsE.ref]);
      }
      if (activeCommE && activeCommE.value <= 0) {
        commInv = true;
        pushCheck("HB_COMM_DOMAIN_ERR", `Non-Positive Active Communities (${pc.label})`, "> 0 communities", activeCommE.value, "COMMUNITIES", "FAIL", `Active selling communities must be positive.`, [activeCommE.ref]);
      }
      if (cancRateE && (cancRateE.value < 0 || cancRateE.value > 1.0)) {
        cancRateInv = true;
        pushCheck("HB_CANCEL_RATE_DOMAIN_ERR", `Cancellation Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", cancRateE.value, "PERCENT", "FAIL", `Cancellation Rate (${(cancRateE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [cancRateE.ref]);
      }
      if (homeRevE && homeRevE.value <= 0) {
        homeRevInv = true;
        pushCheck("HB_HOME_REV_DOMAIN_ERR", `Non-Positive Home Sales Revenue (${pc.label})`, "> 0", homeRevE.value, "CURRENCY", "FAIL", `Home Sales Revenue must be positive.`, [homeRevE.ref], undefined, homeRevE.ccy);
      }
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("HB_TOT_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Homebuilding Revenue must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("HB_GM_DOMAIN_ERR", `Homebuilding Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(1)}%) cannot exceed 100.0%.`, [gmE.ref]);
      }
      if (optShareE && (optShareE.value < 0 || optShareE.value > 1.0)) {
        optShareInv = true;
        pushCheck("HB_OPT_SHARE_DOMAIN_ERR", `Optioned Lot Share Out of Bounds (${pc.label})`, "0.00% .. 100.00%", optShareE.value, "PERCENT", "FAIL", `Optioned Lot Share (${(optShareE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [optShareE.ref]);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("HB_DEBT_DOMAIN_ERR", `Negative Homebuilding Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Homebuilding Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("HB_CASH_DOMAIN_ERR", `Negative Cash / Bank Overdraft (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash (${formatHbMoney(cashE.value, cashE.ccy)}) is negative (bank overdraft).`, [cashE.ref], undefined, cashE.ccy);
      }
      // RT84-20: Distressed negative-equity builders legitimately have Debt-to-Cap > 100% or < 0%
      if (dtcE && !(eqE && eqE.value <= 0) && (dtcE.value < 0 || dtcE.value > 1.0)) {
        dtcInv = true;
        pushCheck("HB_DTC_DOMAIN_ERR", `Debt-to-Capitalization Out of Bounds (${pc.label})`, "0.00% .. 100.00%", dtcE.value, "PERCENT", "FAIL", `Debt-to-Capitalization (${(dtcE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [dtcE.ref]);
      }

      // RT84-06: Strict period kind key (FY, Q, H only — skip LTM/YTD/OTHER for carryforward!)
      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? pInfo.kind : undefined;

      // 1. Backlog Units Rollforward & Strict-Adjacency Carryforward
      let unitRollforwardPassed = false;
      if (begUnitsE && netOrdE && closingsE && !closingsInv && endUnitsE && !endUnitsInv) {
        const expEnd = begUnitsE.value + netOrdE.value - closingsE.value;
        const diff = endUnitsE.value - expEnd;
        const unitTol = Math.max(1, 0.005 * Math.max(Math.abs(expEnd), Math.abs(endUnitsE.value)));
        unitRollforwardPassed = Math.abs(diff) <= unitTol;
        pushCheck(
          "HB_BACKLOG_UNITS_ROLLFORWARD",
          `Backlog Units Rollforward Proof (Beg + Net Orders − Closings) (${pc.label})`,
          expEnd,
          endUnitsE.value,
          "HOMES",
          unitRollforwardPassed ? "PASS" : "FAIL",
          `Beg Backlog (${formatHbCount(begUnitsE.value)}) + Net Orders (${formatHbCount(netOrdE.value)}) − Closings (${formatHbCount(closingsE.value)}) = ${formatHbCount(expEnd)} vs reported End Backlog ${formatHbCount(endUnitsE.value)}.`,
          [begUnitsE.ref, netOrdE.ref, closingsE.ref, endUnitsE.ref],
          diff,
        );
      }
      const prevUnits = seriesKey ? prevSeriesEndUnits.get(seriesKey) : undefined;
      if (prevUnits && begUnitsE && isConsecutivePeriod(prevUnits.pInfo, pInfo)) {
        const diff = begUnitsE.value - prevUnits.value;
        const unitTol = Math.max(1, 0.005 * Math.max(Math.abs(prevUnits.value), Math.abs(begUnitsE.value)));
        pushCheck(
          "HB_BACKLOG_UNITS_CARRYFORWARD",
          `Backlog Units Carryforward (${prevUnits.period} End → ${pc.label} Beg)`,
          prevUnits.value,
          begUnitsE.value,
          "HOMES",
          Math.abs(diff) <= unitTol ? "PASS" : "FAIL",
          `${prevUnits.period} Ending Backlog (${formatHbCount(prevUnits.value)}) vs ${pc.label} Beginning Backlog (${formatHbCount(begUnitsE.value)}).`,
          [prevUnits.ref, begUnitsE.ref],
          diff,
        );
      }
      if (seriesKey && endUnitsE && !endUnitsInv) {
        prevSeriesEndUnits.set(seriesKey, { value: endUnitsE.value, period: pc.label, pInfo, ref: endUnitsE.ref });
      }

      // 2. Backlog Value Rollforward & Strict-Adjacency Carryforward (RT84-07 + RT84-22!)
      if (begValE && netOrdValE && homeRevE && !homeRevInv && endValE) {
        if (!hasCurrencyMismatch("Backlog Dollar Value Rollforward", "CURRENCY", [begValE, netOrdValE, homeRevE, endValE])) {
          const expEndVal = begValE.value + netOrdValE.value - homeRevE.value;
          const diff = endValE.value - expEndVal;
          const tol = Math.max(localMoneyTol(begValE, netOrdValE, homeRevE, endValE), 0.005 * Math.max(Math.abs(expEndVal), Math.abs(endValE.value)));
          const driftTol = 0.05 * Math.max(Math.abs(expEndVal), Math.abs(endValE.value));
          const status: HbCheckStatus =
            Math.abs(diff) <= tol ? "PASS" : unitRollforwardPassed && Math.abs(diff) <= driftTol ? "WARNING" : "FAIL";
          pushCheck(
            "HB_BACKLOG_VALUE_ROLLFORWARD",
            `Backlog Dollar Value Rollforward (Beg + Order Value − Home Sales) (${pc.label})`,
            expEndVal,
            endValE.value,
            "CURRENCY",
            status,
            status === "WARNING"
              ? `Beg Backlog (${formatHbMoney(begValE.value, endValE.ccy)}) + Net Order Value (${formatHbMoney(netOrdValE.value, endValE.ccy)}) − Home Sales (${formatHbMoney(homeRevE.value, endValE.ccy)}) = ${formatHbMoney(expEndVal, endValE.ccy)} vs End Backlog ${formatHbMoney(endValE.value, endValE.ccy)} (units tied — verify design-center upgrades, closing incentives or M&A).`
              : `Beg Backlog (${formatHbMoney(begValE.value, endValE.ccy)}) + Net Order Value (${formatHbMoney(netOrdValE.value, endValE.ccy)}) − Home Sales (${formatHbMoney(homeRevE.value, endValE.ccy)}) = ${formatHbMoney(expEndVal, endValE.ccy)} vs End Backlog ${formatHbMoney(endValE.value, endValE.ccy)}.`,
            [begValE.ref, netOrdValE.ref, homeRevE.ref, endValE.ref],
            diff,
            endValE.ccy,
          );
        }
      }
      const prevVal = seriesKey ? prevSeriesEndVal.get(seriesKey) : undefined;
      if (prevVal && begValE && isConsecutivePeriod(prevVal.pInfo, pInfo)) {
        if (prevVal.ccy !== begValE.ccy) {
          pushCheck(
            "HB_CURRENCY_MISMATCH",
            `Currency Mismatch in Backlog Value Carryforward (${prevVal.period} → ${pc.label})`,
            "Single currency",
            `${prevVal.ccy} vs ${begValE.ccy}`,
            "CURRENCY",
            "FAIL",
            `Cannot carryforward Ending Backlog Value across mismatched currencies (${prevVal.ccy} vs ${begValE.ccy}).`,
            [prevVal.ref, begValE.ref],
          );
        } else {
          const diff = begValE.value - prevVal.value;
          const tol = Math.max(localMoneyTol(begValE), prevVal.scale * 0.015);
          pushCheck(
            "HB_BACKLOG_VALUE_CARRYFORWARD",
            `Backlog Value Carryforward (${prevVal.period} End → ${pc.label} Beg)`,
            prevVal.value,
            begValE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${prevVal.period} Ending Backlog Value (${formatHbMoney(prevVal.value, begValE.ccy)}) vs ${pc.label} Beginning Backlog Value (${formatHbMoney(begValE.value, begValE.ccy)}).`,
            [prevVal.ref, begValE.ref],
            diff,
            begValE.ccy,
          );
        }
      }
      if (seriesKey && endValE) {
        prevSeriesEndVal.set(seriesKey, { value: endValE.value, period: pc.label, pInfo, ref: endValE.ref, ccy: endValE.ccy, scale: endValE.scale });
      }

      // 3. Backlog ASP Proof (End Backlog Value / End Backlog Units)
      if (endValE && endUnitsE && !endUnitsInv && endUnitsE.value > 0 && bklgAspE) {
        if (!hasCurrencyMismatch("Backlog ASP", "ASP", [endValE, bklgAspE])) {
          const expAsp = endValE.value / endUnitsE.value;
          const diff = bklgAspE.value - expAsp;
          const tol = Math.max(500, 0.005 * Math.abs(expAsp));
          pushCheck(
            "HB_BACKLOG_ASP_PROOF",
            `Backlog Average Selling Price (ASP) Proof (${pc.label})`,
            expAsp,
            bklgAspE.value,
            "ASP",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `End Backlog Value (${formatHbMoney(endValE.value, bklgAspE.ccy)}) / End Backlog Units (${formatHbCount(endUnitsE.value)}) = ${formatHbAsp(expAsp, bklgAspE.ccy)} vs reported ${formatHbAsp(bklgAspE.value, bklgAspE.ccy)}.`,
            [endValE.ref, endUnitsE.ref, bklgAspE.ref],
            diff,
            bklgAspE.ccy,
          );
        }
      }

      // 4. Net New Orders Bridge Proof (Gross Orders - Cancellations = Net New Orders)
      if (grossOrdE && cancE && netOrdE) {
        const cancOut = Math.abs(cancE.value);
        const expNet = grossOrdE.value - cancOut;
        const diff = netOrdE.value - expNet;
        const unitTol = Math.max(1, 0.005 * Math.max(Math.abs(expNet), Math.abs(netOrdE.value)));
        pushCheck(
          "HB_NET_ORDERS_PROOF",
          `Net New Orders Bridge Proof (Gross Orders − Cancellations) (${pc.label})`,
          expNet,
          netOrdE.value,
          "HOMES",
          Math.abs(diff) <= unitTol ? "PASS" : "FAIL",
          `Gross Orders (${formatHbCount(grossOrdE.value)}) − Cancellations (${formatHbCount(cancOut)}) = ${formatHbCount(expNet)} vs reported Net New Orders ${formatHbCount(netOrdE.value)}.`,
          [grossOrdE.ref, cancE.ref, netOrdE.ref],
          diff,
        );
      }

      // 5. Cancellation Rate Proof (RT84-16: match "Beg. Backlog" with optional dot & NEVER silently fall back to grossOrders!)
      const isBegBacklogCancelBasis = Boolean(cancRateE && /\bbeg(?:inning)?\.?\s+backlog\b/i.test(cancRateE.ref.label ?? ""));
      const cancelDenomE = isBegBacklogCancelBasis
        ? begUnitsE && begUnitsE.value > 0
          ? begUnitsE
          : undefined
        : grossOrdE && grossOrdE.value > 0
          ? grossOrdE
          : undefined;
      if (cancE && cancelDenomE && cancRateE && !cancRateInv) {
        const expCanc = Math.abs(cancE.value) / cancelDenomE.value;
        const diff = cancRateE.value - expCanc;
        pushCheck(
          "HB_CANCEL_RATE_PROOF",
          `Order Cancellation Rate Proof (${pc.label})`,
          expCanc,
          cancRateE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Cancellations (${formatHbCount(Math.abs(cancE.value))}) / ${isBegBacklogCancelBasis ? "Beg Backlog" : "Gross Orders"} (${formatHbCount(cancelDenomE.value)}) = ${(expCanc * 100).toFixed(2)}% vs reported ${(cancRateE.value * 100).toFixed(2)}%.`,
          [cancE.ref, cancelDenomE.ref, cancRateE.ref],
          diff,
        );
      }

      // 6. Absorption Pace Proof (RT84-15: detect quarterly pace labels like "orders/comm/qtr" or "quarterly"!)
      const isQuarterlyPaceLabel = Boolean(paceE && /\b(?:quarterly|per\s+(?:quarter|qtr))\b|\/\s*(?:qtr|quarter)\b/i.test(paceE.ref.label ?? ""));
      if (!isAmbiguousYtd && netOrdE && activeCommE && !commInv && paceE && pInfo.months > 0) {
        const paceDivisor = isQuarterlyPaceLabel ? pInfo.months / 3 : pInfo.months;
        const expPace = netOrdE.value / (activeCommE.value * paceDivisor);
        const diff = paceE.value - expPace;
        const paceTol = Math.max(0.05, 0.01 * Math.abs(expPace));
        pushCheck(
          "HB_ABSORPTION_PACE_PROOF",
          `${isQuarterlyPaceLabel ? "Quarterly" : "Monthly"} Absorption Pace Proof (${pc.label})`,
          expPace,
          paceE.value,
          "PACE",
          Math.abs(diff) <= paceTol ? "PASS" : "FAIL",
          `Net New Orders (${formatHbCount(netOrdE.value)}) / (${activeCommE.value.toFixed(0)} communities${paceDivisor !== 1 ? ` × ${paceDivisor} ${isQuarterlyPaceLabel ? "qtrs" : "mos"}` : ""}) = ${expPace.toFixed(2)}/${isQuarterlyPaceLabel ? "qtr" : "mo"} vs reported ${paceE.value.toFixed(2)}.`,
          [netOrdE.ref, activeCommE.ref, paceE.ref],
          diff,
        );
      }

      // 7. Closing ASP Proof (Home Sales Revenue / Homes Delivered)
      if (homeRevE && !homeRevInv && closingsE && !closingsInv && closeAspE) {
        if (!hasCurrencyMismatch("Closing ASP", "ASP", [homeRevE, closeAspE])) {
          const expAsp = homeRevE.value / closingsE.value;
          const diff = closeAspE.value - expAsp;
          const tol = Math.max(500, 0.005 * Math.abs(expAsp));
          pushCheck(
            "HB_CLOSING_ASP_PROOF",
            `Closing Average Selling Price (ASP) Proof (Home Sales ÷ Closings) (${pc.label})`,
            expAsp,
            closeAspE.value,
            "ASP",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Home Sales Revenue (${formatHbMoney(homeRevE.value, closeAspE.ccy)}) / Closings (${formatHbCount(closingsE.value)}) = ${formatHbAsp(expAsp, closeAspE.ccy)} vs reported ${formatHbAsp(closeAspE.value, closeAspE.ccy)}.`,
            [homeRevE.ref, closingsE.ref, closeAspE.ref],
            diff,
            closeAspE.ccy,
          );
        }
      }

      // 8. Homebuilding Revenue Mix Bridge
      const revParts = [homeRevE, landRevE, finRevE, otherRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && revParts.length >= 2) {
        if (!hasCurrencyMismatch("Homebuilding Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          pushCheck(
            "HB_REV_MIX_PROOF",
            `Homebuilding Revenue Mix Bridge (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of Homebuilding & Financial Services revenue lines = ${formatHbMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatHbMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.map((r) => r.ref), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 9. Homebuilding Gross Profit Bridge (Home Sales Revenue - Home Sales COGS = Gross Profit)
      const gpRevBaseE = homeRevE && !homeRevInv ? homeRevE : totRevE && !totRevInv ? totRevE : undefined;
      if (gpRevBaseE && cogsE && gpE) {
        if (!hasCurrencyMismatch("Homebuilding Gross Profit", "CURRENCY", [gpRevBaseE, cogsE, gpE])) {
          const effCogs = expenseOutflow(cogsE);
          const expGp = gpRevBaseE.value - effCogs;
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(gpRevBaseE, cogsE, gpE);
          pushCheck(
            "HB_GROSS_PROFIT_PROOF",
            `Homebuilding Gross Profit Bridge (Home Sales − Cost of Home Sales) (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${gpRevBaseE.ref.label ?? "Home Sales"} (${formatHbMoney(gpRevBaseE.value, gpE.ccy)}) − Cost of Sales (${formatHbMoney(effCogs, gpE.ccy)}) = ${formatHbMoney(expGp, gpE.ccy)} vs Gross Profit ${formatHbMoney(gpE.value, gpE.ccy)}.`,
            [gpRevBaseE.ref, cogsE.ref, gpE.ref],
            diff,
            gpE.ccy,
          );
        }
      }

      // 10. Homebuilding Gross Margin Proof
      const effGpVal = gpE ? gpE.value : gpRevBaseE && cogsE && gpRevBaseE.ccy === cogsE.ccy ? gpRevBaseE.value - expenseOutflow(cogsE) : undefined;
      if (gpRevBaseE && gmE && !gmInv && (gpE || cogsE)) {
        const gmEntries = [gpRevBaseE, ...(gpE ? [gpE] : [cogsE!])];
        if (!hasCurrencyMismatch("Homebuilding Gross Margin", "PERCENT", gmEntries)) {
          const expGm = effGpVal! / gpRevBaseE.value;
          const diff = gmE.value - expGm;
          const refs = [...(gpE ? [gpE.ref] : [gpRevBaseE.ref, cogsE!.ref]), gpRevBaseE.ref, gmE.ref].filter(
            (r, i, arr) => arr.findIndex((x) => x.sheet === r.sheet && x.address === r.address) === i,
          );
          pushCheck(
            "HB_GROSS_MARGIN_PROOF",
            `Homebuilding Gross Margin Proof (Gross Profit ÷ Home Sales) (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatHbMoney(effGpVal!, gpRevBaseE.ccy)}) / ${gpRevBaseE.ref.label ?? "Home Sales"} (${formatHbMoney(gpRevBaseE.value, gpRevBaseE.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            refs,
            diff,
            gpRevBaseE.ccy,
          );
        }
      }

      // 11. SG&A % of Revenue Proof (RT84-21: Honor explicit "% of Home Sales" vs "% of Total Revenue" label first!)
      const sgaOutVal = sgaE ? expenseOutflow(sgaE) : undefined;
      if (sgaE && sgaPctE && (gpRevBaseE || (totRevE && !totRevInv))) {
        const sgaLabel = sgaPctE.ref.label ?? "";
        const explicitHomeDenom = /\b(?:of\s+home\s+sales?|homebuilding\s+sg&a)\b/i.test(sgaLabel) && homeRevE && !homeRevInv;
        const explicitTotalDenom = /\bof\s+total\s+(?:rev|sales)\b/i.test(sgaLabel) && totRevE && !totRevInv;
        const primaryRevE = explicitTotalDenom ? totRevE! : explicitHomeDenom ? homeRevE! : gpRevBaseE ?? totRevE!;
        const altRevE = !explicitHomeDenom && !explicitTotalDenom && totRevE && !totRevInv && totRevE !== primaryRevE ? totRevE : undefined;
        const chosenRevE =
          primaryRevE.ccy === sgaE.ccy
            ? altRevE && altRevE.ccy === sgaE.ccy && Math.abs(sgaPctE.value - sgaOutVal! / altRevE.value) < Math.abs(sgaPctE.value - sgaOutVal! / primaryRevE.value)
              ? altRevE
              : primaryRevE
            : altRevE && altRevE.ccy === sgaE.ccy
              ? altRevE
              : primaryRevE;
        if (!hasCurrencyMismatch("SG&A % of Revenue", "PERCENT", [sgaE, chosenRevE])) {
          const expSgaPct = sgaOutVal! / chosenRevE.value;
          const diff = sgaPctE.value - expSgaPct;
          pushCheck(
            "HB_SGA_PCT_PROOF",
            `Homebuilding SG&A % of Revenue Proof (${pc.label})`,
            expSgaPct,
            sgaPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `SG&A (${formatHbMoney(sgaOutVal!, chosenRevE.ccy)}) / ${chosenRevE.ref.label ?? "Revenue"} (${formatHbMoney(chosenRevE.value, chosenRevE.ccy)}) = ${(expSgaPct * 100).toFixed(2)}% vs reported ${(sgaPctE.value * 100).toFixed(2)}%.`,
            [sgaE.ref, chosenRevE.ref, sgaPctE.ref],
            diff,
            chosenRevE.ccy,
          );
        }
      }

      // 12. Pre-Tax Income Bridge (RT84-07 + RT84-23: Handle Homebuilding-only Pre-Tax vs Consolidated & downgrade unbridged Land/Other/Impairment variance!)
      const ptIsHomebuildingOnly = Boolean(ptE && /\bhomebuilding\b/i.test(ptE.ref.label ?? "") && !/\bconsolidated\b/i.test(ptE.ref.label ?? ""));
      const effectiveFinPtE = ptIsHomebuildingOnly ? undefined : finPtE;
      if ((gpE || (gpRevBaseE && cogsE)) && sgaE && ptE) {
        const ptEntries = [...(gpE ? [gpE] : [gpRevBaseE!, cogsE!]), sgaE, ...(effectiveFinPtE ? [effectiveFinPtE] : []), ptE];
        if (!hasCurrencyMismatch("Pre-Tax Income Bridge", "CURRENCY", ptEntries)) {
          const gpBase = gpE ? gpE.value : gpRevBaseE!.value - expenseOutflow(cogsE!);
          const expPt = gpBase - sgaOutVal! + (effectiveFinPtE ? effectiveFinPtE.value : 0);
          const diff = ptE.value - expPt;
          const tol = localMoneyTol(...ptEntries);
          const hasUnbridgedReconcilers = Boolean(landRevE || otherRevE) && Math.abs(diff) <= Math.max(tol, 0.15 * Math.max(Math.abs(expPt), Math.abs(ptE.value)));
          const ptStatus: HbCheckStatus = Math.abs(diff) <= tol ? "PASS" : hasUnbridgedReconcilers ? "WARNING" : "FAIL";
          pushCheck(
            "HB_PRETAX_BRIDGE_PROOF",
            `Pre-Tax Income Bridge Proof (GP − SG&A${effectiveFinPtE ? " + Fin Svcs" : ""}) (${pc.label})`,
            expPt,
            ptE.value,
            "CURRENCY",
            ptStatus,
            ptStatus === "WARNING"
              ? `Gross Profit (${formatHbMoney(gpBase, ptE.ccy)}) − SG&A (${formatHbMoney(sgaOutVal!, ptE.ccy)})${effectiveFinPtE ? ` + Fin Services Pre-Tax (${formatHbMoney(effectiveFinPtE.value, ptE.ccy)})` : ""} = ${formatHbMoney(expPt, ptE.ccy)} vs reported Pre-Tax Income ${formatHbMoney(ptE.value, ptE.ccy)} (verify land sales GP, impairments, corporate G&A or interest/other income).`
              : `Gross Profit (${formatHbMoney(gpBase, ptE.ccy)}) − SG&A (${formatHbMoney(sgaOutVal!, ptE.ccy)})${effectiveFinPtE ? ` + Fin Services Pre-Tax (${formatHbMoney(effectiveFinPtE.value, ptE.ccy)})` : ""} = ${formatHbMoney(expPt, ptE.ccy)} vs reported Pre-Tax Income ${formatHbMoney(ptE.value, ptE.ccy)}.`,
            ptEntries.map((e) => e.ref),
            diff,
            ptE.ccy,
          );
        }
      }

      // 13. Pre-Tax Margin Proof
      const ptMarginDenomE = totRevE && !totRevInv ? totRevE : gpRevBaseE;
      if (ptE && ptMarginDenomE && ptMgnE) {
        if (!hasCurrencyMismatch("Pre-Tax Margin", "PERCENT", [ptE, ptMarginDenomE])) {
          const expPtMgn = ptE.value / ptMarginDenomE.value;
          const diff = ptMgnE.value - expPtMgn;
          pushCheck(
            "HB_PRETAX_MARGIN_PROOF",
            `Pre-Tax Margin Proof (Pre-Tax Income ÷ Total Revenue) (${pc.label})`,
            expPtMgn,
            ptMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Pre-Tax Income (${formatHbMoney(ptE.value, ptMarginDenomE.ccy)}) / Total Revenue (${formatHbMoney(ptMarginDenomE.value, ptMarginDenomE.ccy)}) = ${(expPtMgn * 100).toFixed(2)}% vs reported ${(ptMgnE.value * 100).toFixed(2)}%.`,
            [ptE.ref, ptMarginDenomE.ref, ptMgnE.ref],
            diff,
            ptMarginDenomE.ccy,
          );
        }
      }

      // 14. Land & Lots Control Mix Proof (Owned + Optioned = Total Controlled Lots) & Optioned Share %
      if (ownedLotsE && optLotsE && totLotsE) {
        const expLots = ownedLotsE.value + optLotsE.value;
        const diff = totLotsE.value - expLots;
        const lotTol = Math.max(10, 0.005 * Math.max(Math.abs(expLots), Math.abs(totLotsE.value)));
        pushCheck(
          "HB_LAND_LOTS_MIX_PROOF",
          `Land & Lots Control Mix Proof (Owned + Optioned = Total Lots) (${pc.label})`,
          expLots,
          totLotsE.value,
          "LOTS",
          Math.abs(diff) <= lotTol ? "PASS" : "FAIL",
          `Owned Lots (${formatHbCount(ownedLotsE.value, "lots")}) + Optioned Lots (${formatHbCount(optLotsE.value, "lots")}) = ${formatHbCount(expLots, "lots")} vs Total Controlled Lots ${formatHbCount(totLotsE.value, "lots")}.`,
          [ownedLotsE.ref, optLotsE.ref, totLotsE.ref],
          diff,
        );
      }
      const effTotLots = totLotsE?.value ?? (ownedLotsE && optLotsE ? ownedLotsE.value + optLotsE.value : undefined);
      if (optLotsE && effTotLots && effTotLots > 0 && optShareE && !optShareInv) {
        const expOptPct = optLotsE.value / effTotLots;
        const diff = optShareE.value - expOptPct;
        pushCheck(
          "HB_OPTIONED_SHARE_PROOF",
          `Optioned Lot Share Proof (Optioned ÷ Total Controlled Lots) (${pc.label})`,
          expOptPct,
          optShareE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Optioned Lots (${formatHbCount(optLotsE.value, "lots")}) / Total Controlled Lots (${formatHbCount(effTotLots, "lots")}) = ${(expOptPct * 100).toFixed(2)}% vs reported ${(optShareE.value * 100).toFixed(2)}%.`,
          [optLotsE.ref, ...(totLotsE ? [totLotsE.ref] : [ownedLotsE!.ref]), optShareE.ref],
          diff,
        );
      }

      // 15. Years of Land Supply Proof (Total Controlled Lots / Annualized Closings)
      if (!isAmbiguousYtd && effTotLots && effTotLots > 0 && closingsE && !closingsInv && landYrsE) {
        const annClosings = closingsE.value * annFactor;
        const expYrs = effTotLots / annClosings;
        const diff = landYrsE.value - expYrs;
        const yrsTol = Math.max(0.1, 0.015 * Math.abs(expYrs));
        pushCheck(
          "HB_LAND_SUPPLY_YEARS_PROOF",
          `Years of Land Supply Proof (Controlled Lots ÷ Annualized Closings) (${pc.label})`,
          expYrs,
          landYrsE.value,
          "YEARS",
          Math.abs(diff) <= yrsTol ? "PASS" : "FAIL",
          `Total Controlled Lots (${formatHbCount(effTotLots, "lots")}) / ${annFactor > 1 ? `Annualized (${annFactor}×) ` : ""}Closings (${formatHbCount(annClosings)}) = ${expYrs.toFixed(2)} yrs vs reported ${landYrsE.value.toFixed(2)} yrs.`,
          [...(totLotsE ? [totLotsE.ref] : [ownedLotsE!.ref, optLotsE!.ref]), closingsE.ref, landYrsE.ref],
          diff,
        );
      }

      // 16. Debt-to-Capitalization & Net Debt Proofs
      if (debtE && !debtInv && eqE && eqE.value > 0 && dtcE && !dtcInv) {
        if (!hasCurrencyMismatch("Debt-to-Capitalization", "PERCENT", [debtE, eqE])) {
          const expDtc = debtE.value / (debtE.value + eqE.value);
          const diff = dtcE.value - expDtc;
          pushCheck(
            "HB_DEBT_TO_CAP_PROOF",
            `Debt-to-Capitalization Proof (Debt ÷ [Debt + Equity]) (${pc.label})`,
            expDtc,
            dtcE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Homebuilding Debt (${formatHbMoney(debtE.value, debtE.ccy)}) / Total Capital (${formatHbMoney(debtE.value + eqE.value, debtE.ccy)}) = ${(expDtc * 100).toFixed(2)}% vs reported ${(dtcE.value * 100).toFixed(2)}%.`,
            [debtE.ref, eqE.ref, dtcE.ref],
            diff,
            debtE.ccy,
          );
        }
      }
      if (debtE && !debtInv && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Homebuilding Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "HB_NET_DEBT_PROOF",
            `Homebuilding Net Debt Bridge Proof (Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Homebuilding Debt (${formatHbMoney(debtE.value, netDebtE.ccy)}) − Cash (${formatHbMoney(cashE.value, netDebtE.ccy)}) = ${formatHbMoney(expNd, netDebtE.ccy)} vs reported Net Debt ${formatHbMoney(netDebtE.value, netDebtE.ccy)}.`,
            [debtE.ref, cashE.ref, netDebtE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      const repCanc = cancRateE && !cancRateInv ? cancRateE.value : undefined;
      const compCanc = cancE && cancelDenomE ? Math.abs(cancE.value) / cancelDenomE.value : undefined;
      const effCanc = repCanc ?? compCanc;
      const watchCanc = repCanc !== undefined && compCanc !== undefined ? Math.max(repCanc, compCanc) : effCanc;
      if (watchCanc !== undefined && watchCanc > 0.20) {
        const refs = compCanc !== undefined && (repCanc === undefined || compCanc > repCanc)
          ? [...(cancRateE ? [cancRateE.ref] : []), cancE!.ref, cancelDenomE!.ref]
          : [cancRateE!.ref];
        pushCheck(
          "HB_WATCH_HIGH_CANCEL_RATE",
          `Elevated Order Cancellation Rate Watch (> 20.0%) (${pc.label})`,
          "<= 20.00%",
          watchCanc,
          "PERCENT",
          "WARNING",
          `Cancellation Rate (${(watchCanc * 100).toFixed(1)}%) exceeds 20.0% — elevated mortgage rate shock / buyer fallout risk.`,
          refs,
        );
      }

      const repPace = paceE ? (isQuarterlyPaceLabel ? paceE.value / 3 : paceE.value) : undefined;
      const compPace = !isAmbiguousYtd && netOrdE && activeCommE && !commInv && pInfo.months > 0 ? netOrdE.value / (activeCommE.value * pInfo.months) : undefined;
      const effPace = repPace ?? compPace;
      const watchPace = repPace !== undefined && compPace !== undefined ? Math.min(repPace, compPace) : effPace;
      if (watchPace !== undefined && watchPace < 2.5) {
        const refs = compPace !== undefined && (repPace === undefined || compPace < repPace)
          ? [...(paceE ? [paceE.ref] : []), netOrdE!.ref, activeCommE!.ref]
          : [paceE!.ref];
        pushCheck(
          "HB_WATCH_LOW_ABSORPTION",
          `Slow Monthly Absorption Pace Watch (< 2.50/comm/mo) (${pc.label})`,
          ">= 2.50/mo",
          watchPace,
          "PACE",
          "WARNING",
          `Monthly absorption pace (${watchPace.toFixed(2)} orders/community/month) is below 2.50 — monitor spec inventory buildup and incentive pressure.`,
          refs,
        );
      }

      const repGm = gmE && !gmInv ? gmE.value : undefined;
      // RT84-17 + RT84-22: Check currency equality before computing compGm AND deduplicate watch refs!
      const compGm = effGpVal !== undefined && gpRevBaseE && (!gpE || gpE.ccy === gpRevBaseE.ccy) ? effGpVal / gpRevBaseE.value : undefined;
      const effGm = repGm ?? compGm;
      const watchGm = repGm !== undefined && compGm !== undefined ? Math.min(repGm, compGm) : effGm;
      if (watchGm !== undefined && watchGm < 0.20) {
        const rawRefs = compGm !== undefined && (repGm === undefined || compGm < repGm)
          ? [...(gmE ? [gmE.ref] : []), ...(gpE ? [gpE.ref] : [gpRevBaseE!.ref, cogsE!.ref]), gpRevBaseE!.ref]
          : [gmE!.ref];
        const refs = rawRefs.filter((r, i, arr) => arr.findIndex((x) => x.sheet === r.sheet && x.address === r.address) === i);
        pushCheck(
          "HB_WATCH_LOW_GROSS_MARGIN",
          `Compressed Homebuilding Gross Margin Watch (< 20.0%) (${pc.label})`,
          ">= 20.00%",
          watchGm,
          "PERCENT",
          "WARNING",
          `Homebuilding Gross Margin (${(watchGm * 100).toFixed(1)}%) is below 20.0% — watch mortgage rate buydowns, price cuts, and land impairment risk.`,
          refs,
        );
      }

      const repOpt = optShareE && !optShareInv ? optShareE.value : undefined;
      const compOpt = optLotsE && effTotLots && effTotLots > 0 ? optLotsE.value / effTotLots : undefined;
      const effOpt = repOpt ?? compOpt;
      const watchOpt = repOpt !== undefined && compOpt !== undefined ? Math.min(repOpt, compOpt) : effOpt;
      if (watchOpt !== undefined && watchOpt < 0.40) {
        const refs = compOpt !== undefined && (repOpt === undefined || compOpt < repOpt)
          ? [...(optShareE ? [optShareE.ref] : []), optLotsE!.ref, ...(totLotsE ? [totLotsE.ref] : [ownedLotsE!.ref])]
          : [optShareE!.ref];
        pushCheck(
          "HB_WATCH_LOW_OPTIONED_SHARE",
          `Land-Heavy Balance Sheet Watch (Optioned Lots < 40.0%) (${pc.label})`,
          ">= 40.00%",
          watchOpt,
          "PERCENT",
          "WARNING",
          `Optioned Lot Share (${(watchOpt * 100).toFixed(1)}%) is below 40.0% — higher on-balance-sheet land ownership increases downturn write-down exposure.`,
          refs,
        );
      }

      const repDtc = dtcE && !dtcInv ? dtcE.value : undefined;
      const compDtc = debtE && !debtInv && eqE && eqE.value > 0 && debtE.ccy === eqE.ccy ? debtE.value / (debtE.value + eqE.value) : undefined;
      const effDtc = repDtc ?? compDtc;
      const watchDtc = repDtc !== undefined && compDtc !== undefined ? Math.max(repDtc, compDtc) : effDtc;
      if (watchDtc !== undefined && watchDtc > 0.40) {
        const refs = compDtc !== undefined && (repDtc === undefined || compDtc > repDtc)
          ? [...(dtcE ? [dtcE.ref] : []), debtE!.ref, eqE!.ref]
          : [dtcE!.ref];
        pushCheck(
          "HB_WATCH_HIGH_DEBT_TO_CAP",
          `Elevated Homebuilding Debt-to-Capitalization Watch (> 40.0%) (${pc.label})`,
          "<= 40.00%",
          watchDtc,
          "PERCENT",
          "WARNING",
          `Debt-to-Capitalization (${(watchDtc * 100).toFixed(1)}%) exceeds 40.0% — elevated balance sheet leverage across residential housing cycles.`,
          refs,
        );
      }

      const effBklgAsp = bklgAspE?.value ?? (endValE && endUnitsE && !endUnitsInv && endUnitsE.value > 0 ? endValE.value / endUnitsE.value : undefined);
      const effCloseAsp = closeAspE?.value ?? (homeRevE && !homeRevInv && closingsE && !closingsInv ? homeRevE.value / closingsE.value : undefined);
      const effPtMgn = ptMgnE?.value ?? (ptE && ptMarginDenomE && ptE.ccy === ptMarginDenomE.ccy ? ptE.value / ptMarginDenomE.value : undefined);
      const effLandYrs = landYrsE?.value ?? (!isAmbiguousYtd && effTotLots && closingsE && !closingsInv ? effTotLots / (closingsE.value * annFactor) : undefined);
      const effNetDebt = netDebtE?.value ?? (debtE && !debtInv && cashE && !cashInv && debtE.ccy === cashE.ccy ? debtE.value - cashE.value : undefined);

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        begBacklogUnits: begUnitsE?.value,
        grossOrders: grossOrdE?.value,
        cancellations: cancE?.value,
        cancelRatePct: effCanc,
        netNewOrders: netOrdE?.value,
        closings: closingsE?.value,
        endBacklogUnits: endUnitsE?.value,
        begBacklogValue: begValE?.value,
        begBacklogValueCcy: begValE?.ccy,
        netOrderValue: netOrdValE?.value,
        netOrderValueCcy: netOrdValE?.ccy,
        endBacklogValue: endValE?.value,
        endBacklogValueCcy: endValE?.ccy,
        backlogAsp: effBklgAsp,
        backlogAspCcy: bklgAspE?.ccy ?? endValE?.ccy,
        closingAsp: effCloseAsp,
        closingAspCcy: closeAspE?.ccy ?? homeRevE?.ccy,
        activeCommunities: activeCommE?.value,
        absorptionPace: effPace,
        homeSalesRev: homeRevE?.value,
        homeSalesRevCcy: homeRevE?.ccy,
        landSalesRev: landRevE?.value,
        landSalesRevCcy: landRevE?.ccy,
        finServicesRev: finRevE?.value,
        finServicesRevCcy: finRevE?.ccy,
        otherRev: otherRevE?.value,
        otherRevCcy: otherRevE?.ccy,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        homeSalesCogs: cogsE?.value,
        homeSalesCogsCcy: cogsE?.ccy,
        grossProfit: effGpVal,
        grossProfitCcy: gpE?.ccy ?? gpRevBaseE?.ccy,
        grossMarginPct: effGm,
        sgaExpense: sgaE?.value,
        sgaExpenseCcy: sgaE?.ccy,
        sgaOutflow: sgaOutVal,
        sgaPct: sgaPctE?.value,
        finServicesPretax: finPtE?.value,
        finServicesPretaxCcy: finPtE?.ccy,
        pretaxIncome: ptE?.value,
        pretaxIncomeCcy: ptE?.ccy,
        pretaxMarginPct: effPtMgn,
        ownedLots: ownedLotsE?.value,
        optionedLots: optLotsE?.value,
        totalControlledLots: effTotLots,
        optionedSharePct: effOpt,
        landSupplyYears: effLandYrs,
        hbDebt: debtE?.value,
        hbDebtCcy: debtE?.ccy,
        cashEquiv: cashE?.value,
        cashEquivCcy: cashE?.ccy,
        netDebt: effNetDebt,
        netDebtCcy: netDebtE?.ccy ?? debtE?.ccy,
        equity: eqE?.value,
        equityCcy: eqE?.ccy,
        debtToCapPct: effDtc,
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

  const overallStatus: HbAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof HbPeriodSchedule>(k: K): HbPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const bklgValRow = pickLatest("endBacklogValue");
  const aspRow = pickLatest("closingAsp");
  const revRow = pickLatest("totalRevenue") ?? pickLatest("homeSalesRev");
  const lotRow = pickLatest("totalControlledLots");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Homebuilders, Residential Developers & Building Products",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestClosings: pickLatest("closings")?.closings,
      latestNetOrders: pickLatest("netNewOrders")?.netNewOrders,
      latestEndBacklogUnits: pickLatest("endBacklogUnits")?.endBacklogUnits,
      latestEndBacklogValue: bklgValRow?.endBacklogValue,
      latestEndBacklogCurrency: bklgValRow?.endBacklogValueCcy ?? bklgValRow?.homeSalesRevCcy ?? bklgValRow?.currency,
      latestClosingAsp: aspRow?.closingAsp,
      latestClosingAspCurrency: aspRow?.closingAspCcy ?? aspRow?.homeSalesRevCcy ?? aspRow?.currency,
      latestCancelRatePct: pickLatest("cancelRatePct")?.cancelRatePct,
      latestAbsorptionPace: pickLatest("absorptionPace")?.absorptionPace,
      latestTotalRevenue: revRow?.totalRevenue ?? revRow?.homeSalesRev,
      latestTotalRevenueCurrency: revRow?.totalRevenueCcy ?? revRow?.homeSalesRevCcy ?? revRow?.currency,
      latestGrossMarginPct: revRow?.grossMarginPct ?? pickLatest("grossMarginPct")?.grossMarginPct,
      latestPretaxMarginPct: revRow?.pretaxMarginPct ?? pickLatest("pretaxMarginPct")?.pretaxMarginPct,
      latestTotalLots: lotRow?.totalControlledLots,
      latestOptionedSharePct: lotRow?.optionedSharePct ?? pickLatest("optionedSharePct")?.optionedSharePct,
      latestLandSupplyYears: lotRow?.landSupplyYears ?? pickLatest("landSupplyYears")?.landSupplyYears,
      latestDebtToCapPct: pickLatest("debtToCapPct")?.debtToCapPct,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildHomebuilderAuditMemoMarkdown(
  report: HbAuditReport,
  meta?: EngagementMetadata,
): string {
  const esc = (s: string) =>
    s
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/`/g, "\\`")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
  const fmtVal = (v: number | string, u: HbCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "HOMES") return formatHbCount(v, "homes");
    if (u === "LOTS") return formatHbCount(v, "lots");
    if (u === "COMMUNITIES") return formatHbCount(v, "communities");
    if (u === "ASP") return formatHbAsp(v, ccy);
    if (u === "PACE") return `${v.toFixed(2)}/mo`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    return formatHbMoney(v, ccy);
  };
  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Homebuilders, Residential Developers & Building Products Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestClosings !== undefined) lines.push(`- **Homes Delivered (Closings):** ${formatHbCount(m.latestClosings)}`);
  if (m.latestNetOrders !== undefined) lines.push(`- **Net New Orders:** ${formatHbCount(m.latestNetOrders)}`);
  if (m.latestEndBacklogUnits !== undefined) lines.push(`- **Ending Backlog Units:** ${formatHbCount(m.latestEndBacklogUnits)}${m.latestEndBacklogValue !== undefined ? ` (${formatHbMoney(m.latestEndBacklogValue, m.latestEndBacklogCurrency ?? mCcy)})` : ""}`);
  else if (m.latestEndBacklogValue !== undefined) lines.push(`- **Ending Backlog Value:** ${formatHbMoney(m.latestEndBacklogValue, m.latestEndBacklogCurrency ?? mCcy)}`);
  if (m.latestClosingAsp !== undefined) lines.push(`- **Closing ASP:** ${formatHbAsp(m.latestClosingAsp, m.latestClosingAspCurrency ?? mCcy)}`);
  if (m.latestCancelRatePct !== undefined) lines.push(`- **Cancellation Rate:** ${(m.latestCancelRatePct * 100).toFixed(1)}%`);
  if (m.latestAbsorptionPace !== undefined) lines.push(`- **Monthly Absorption Pace:** ${m.latestAbsorptionPace.toFixed(2)} orders/comm/mo`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Homebuilding Revenue:** ${formatHbMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? mCcy)}`);
  if (m.latestGrossMarginPct !== undefined) lines.push(`- **Homebuilding Gross Margin:** ${(m.latestGrossMarginPct * 100).toFixed(1)}%`);
  if (m.latestPretaxMarginPct !== undefined) lines.push(`- **Pre-Tax Margin:** ${(m.latestPretaxMarginPct * 100).toFixed(1)}%`);
  if (m.latestTotalLots !== undefined) lines.push(`- **Total Controlled Lots:** ${formatHbCount(m.latestTotalLots, "lots")}${m.latestOptionedSharePct !== undefined ? ` (${(m.latestOptionedSharePct * 100).toFixed(1)}% optioned)` : ""}${m.latestLandSupplyYears !== undefined ? ` · ${m.latestLandSupplyYears.toFixed(1)} yrs supply` : ""}`);
  if (m.latestDebtToCapPct !== undefined) lines.push(`- **Debt-to-Capitalization:** ${(m.latestDebtToCapPct * 100).toFixed(1)}%`);
  if (report.warnings.length > 0) {
    lines.push("", "## Methodology Warnings");
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }
  lines.push(
    "",
    "## Audit Checks",
    "| ID | Period | Check | Expected | Actual | Cells | Status | Detail |",
    "| --- | --- | --- | --- | --- | --- | --- | --- |",
  );
  for (const c of report.checks) {
    const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
    lines.push(
      `| ${esc(c.id)} | ${esc(c.period)} | ${esc(c.label)} | ${fmtVal(c.expected, c.unit, c.currency)} | ${fmtVal(c.actual, c.unit, c.currency)} | ${esc(cells)} | **${c.status}** | ${esc(c.detail)} |`,
    );
  }
  return lines.join("\n");
}

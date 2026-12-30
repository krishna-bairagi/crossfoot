import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";

export type QsrCheckStatus = "PASS" | "WARNING" | "FAIL";
export type QsrCheckUnit = "CURRENCY" | "PERCENT" | "UNITS" | "MULTIPLE";

export interface QsrCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface QsrAuditCheck {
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
  unit: QsrCheckUnit;
  status: QsrCheckStatus;
  detail: string;
  refs: QsrCellRef[];
}

export interface QsrPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  begUnits?: number;
  unitOpenings?: number;
  unitClosures?: number;
  unitNetOther?: number;
  endUnits?: number;
  companyUnits?: number;
  franchisedUnits?: number;
  franchisedMixPct?: number;
  companySales?: number;
  companySalesCcy?: string;
  franchiseeSales?: number;
  franchiseeSalesCcy?: string;
  systemwideSales?: number;
  systemwideSalesCcy?: string;
  auv?: number;
  auvCcy?: string;
  compSalesPct?: number;
  compTrafficPct?: number;
  compTicketPct?: number;
  compMixPct?: number;
  franchiseRoyaltyRev?: number;
  franchiseRoyaltyRevCcy?: string;
  supplyChainRev?: number;
  adFundOtherRev?: number;
  adFundOtherRevCcy?: string;
  channelDevOtherRev?: number;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  royaltyRatePct?: number;
  foodPaperCost?: number;
  foodPaperCostCcy?: string;
  foodPaperPct?: number;
  laborCost?: number;
  laborCostCcy?: string;
  laborPct?: number;
  occupancyOtherCost?: number;
  occupancyOtherCostCcy?: string;
  occupancyOtherPct?: number;
  otherOpCost?: number;
  preOpeningCost?: number;
  restaurantProfit?: number;
  restaurantProfitCcy?: string;
  restaurantMarginPct?: number;
  primeCostPct?: number;
  gaExpense?: number;
  gaExpenseCcy?: string;
  gaOutflow?: number;
  gaPctSystemwide?: number;
  gaPctRevenue?: number;
  adjEbitda?: number;
  adjEbitdaCcy?: string;
  adjEbitdaMarginPct?: number;
  ocf?: number;
  ocfCcy?: string;
  capex?: number;
  capexCcy?: string;
  fcf?: number;
  fcfCcy?: string;
  fcfConversionPct?: number;
  totalDebt?: number;
  totalDebtCcy?: string;
  cashEquiv?: number;
  cashEquivCcy?: string;
  netDebt?: number;
  netDebtCcy?: string;
  netLeverageX?: number;
  moneyTol: number;
}

export interface QsrAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndUnits?: number;
  latestFranchisedMixPct?: number;
  latestSystemwideSales?: number;
  latestSystemwideSalesCurrency?: string;
  latestAuv?: number;
  latestAuvCurrency?: string;
  latestCompSalesPct?: number;
  latestCompTrafficPct?: number;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestRoyaltyRatePct?: number;
  latestRestaurantMarginPct?: number;
  latestPrimeCostPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestNetLeverageX?: number;
  latestCurrency: string;
}

export interface QsrAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: QsrAuditMetrics;
  schedule: QsrPeriodSchedule[];
  checks: QsrAuditCheck[];
  warnings: string[];
}

export interface QsrAuditOptions {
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

export function formatQsrMoney(v: number, currency = "USD"): string {
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const sym = currencySymbol(currency);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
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

function parseNumericWithCurrency(cell?: XlsxCellModel, euLocale = false): ParsedCellNum {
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
      .replace(/\/\s*(?:unit|restaurant|store|location)\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/[$€£¥₹₩]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1");
    s = s.replace(/(?<=[\dKkMmBb])\s*(?:[x×]|units?|restaurants?|stores?|locations?)\s*$/i, "").replace(/[%\s]/g, "");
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
    if (/^[+-]?\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else if (/^[+-]?\d{1,3}(?:\.\d{3}){2,}$/.test(s)) {
      s = s.replace(/\./g, "");
    } else if (euLocale && !hadPercentSign && !hadMultipleX && !hadBps && inlineScale === undefined && /^[+-]?\d{1,3}\.\d{3}$/.test(s)) {
      s = s.replace(/\./g, "");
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
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferUnitCountScaleFromText(label: string): number {
  if (/\(\s*(?:in\s+)?(?:millions?(?:\s+of)?(?:\s*(?:units?|restaurants?|stores?))?|M\s*(?:units?|restaurants?|stores?))\s*\)/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?(?:\s+of)?(?:\s*(?:units?|restaurants?|stores?))?|K\s*(?:units?|restaurants?|stores?)|'?000s?(?:\s*(?:units?|restaurants?|stores?))?)\s*\)/i.test(label)) return 1e3;
  return 1;
}

function inferAuvScaleFromText(label: string): number | undefined {
  const std = inferMoneyScaleFromText(label);
  if (std !== undefined) return std;
  if (/\(\s*(?:trillions?|tn|T)\s*\)/i.test(label)) return 1e12;
  if (/\(\s*(?:billions?|bn|B)\s*\)/i.test(label)) return 1e9;
  if (/\(\s*(?:millions?|mm|mn|M)\s*\)/i.test(label)) return 1e6;
  if (/\(\s*(?:thousands?|'?000s?|K)\s*\)/i.test(label)) return 1e3;
  return undefined;
}

interface PeriodKindInfo {
  kind: "FY" | "LTM" | "Q" | "H" | "YTD" | "OTHER";
  year: number;
  sub: number;
  months: number;
  weeks?: number;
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
  const wkMatch = s.match(/\(\s*(5[23])\s*(?:weeks?|wks?)\s*\)|\b(5[23])[- ]?(?:weeks?|wks?)\b/i);
  const weeks = wkMatch ? Number(wkMatch[1] ?? wkMatch[2]) : undefined;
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
  const mNum = s.match(/\b(3|6|9|12)M\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (mNum) {
    const m = Number(mNum[1]);
    const yRaw = Number(mNum[2]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    if (m === 12) return { kind: "FY", year, sub: 0, months: 12, weeks };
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
    return { kind: "LTM", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 12, weeks };
  }
  const fySlashFull = s.match(/\b(?:FY\s*)?((?:19|20)\d{2})\/(\d{2})\b/i);
  if (fySlashFull) {
    const yStart = Number(fySlashFull[1]);
    const century = Math.floor(yStart / 100) * 100;
    const endTwo = Number(fySlashFull[2]);
    const yEnd = endTwo < yStart % 100 ? century + 100 + endTwo : century + endTwo;
    return { kind: "FY", year: yEnd, sub: 0, months: 12, weeks };
  }
  const fySlash = s.match(/\bFY\s*['’]?(\d{2})\/(\d{2})\b/i);
  if (fySlash) return { kind: "FY", year: 2000 + Number(fySlash[2]), sub: 0, months: 12, weeks };
  const fy = s.match(/\b(?:FY|CY)\s*['’]?(\d{2,4})[AEFP]?\b/i) ?? s.match(/\b((?:19|20)\d{2})[AEFP]?\b/);
  if (fy) {
    const yRaw = Number(fy[1]);
    return { kind: "FY", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 12, weeks };
  }
  return { kind: "OTHER", year: 0, sub: 0, months: 12, weeks };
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
  if (!t || t.length > 65) return false;
  if (/\b(?:note|metric|item|line|description|account|category|total|variance|change|diff|delta|yoy|qoq|bps)\b/i.test(t)) return false;
  const tBase = t
    .replace(/\s*\(\s*(?:audited|unaudited|actual|actuals|est\.?|estimated|restated|preliminary|pro\s+forma|5[23]\s*(?:weeks?|wks?))\s*\)\s*$/i, "")
    .trim();
  if (/^(?:FY|CY|LTM|TTM|3M|6M|9M|12M|YTD)\s*['’]?\d{2,4}(?:\/\d{2})?[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:Q[1-4]|[1-4]Q|[12]H|H[12])\s*['’]?(?:FY\s*)?\d{2,4}[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:19|20)\d{2}(?:\/\d{2})?[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[- ]['’]?\d{2,4}$/i.test(tBase)) return true;
  if (/^(?:FY|CY)?\s*\d{2,4}\s*[-/ ]?\s*(?:Q[1-4]|[12]H|H[12])[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:(?:fiscal\s+)?year|three\s+months|six\s+months|nine\s+months|twelve\s+months|quarter)\s+ended\b/i.test(tBase)) return true;
  const strippedDate = tBase.replace(/^(?:as\s+(?:of|at)\s+|ended\s+)/i, "").trim();
  if (/^(?:(?:19|20)\d{2}-\d{1,2}-\d{1,2}|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2})$/i.test(strippedDate)) {
    return parseExplicitDateParts(strippedDate) !== null;
  }
  return false;
}

type QsrKey =
  | "BEG_UNITS"
  | "UNIT_OPENINGS"
  | "UNIT_CLOSURES"
  | "UNIT_NET_OTHER"
  | "END_UNITS"
  | "COMPANY_UNITS"
  | "FRANCHISED_UNITS"
  | "FRANCHISED_MIX_PCT"
  | "COMPANY_SALES"
  | "FRANCHISEE_SALES"
  | "SYSTEMWIDE_SALES"
  | "AUV"
  | "COMP_SALES_PCT"
  | "COMP_TRAFFIC_PCT"
  | "COMP_TICKET_PCT"
  | "COMP_MIX_PCT"
  | "FRANCHISE_ROYALTY_REV"
  | "SUPPLY_CHAIN_REV"
  | "AD_FUND_OTHER_REV"
  | "CHANNEL_DEV_REV"
  | "TOTAL_REVENUE"
  | "ROYALTY_RATE_PCT"
  | "FOOD_PAPER_COST"
  | "FOOD_PAPER_PCT"
  | "LABOR_COST"
  | "LABOR_PCT"
  | "OCCUPANCY_OTHER_COST"
  | "OCCUPANCY_OTHER_PCT"
  | "OTHER_OP_COST"
  | "PRE_OPENING_COST"
  | "RESTAURANT_PROFIT"
  | "RESTAURANT_MARGIN_PCT"
  | "GA_EXPENSE"
  | "GA_PCT_SYSTEMWIDE"
  | "GA_PCT_REVENUE"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_CONVERSION_PCT"
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "NET_LEVERAGE_X";

interface ClassifiedQsrRow {
  key: QsrKey;
  priority: number;
  additive?: boolean;
}

function classifyQsrRow(rawLabel: string, inMoneyRevContext = false): ClassifiedQsrRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 160) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const hasExplicitUnitMarker = /\(\s*(?:units?|restaurants?|stores?|locations?|count)\s*\)|\b(?:unit|store|restaurant)\s+count\b/i.test(l);
  const isTotal = /\b(?:total|consolidated|systemwide)\b/i.test(l);
  const isConsolidated = /\bconsolidated\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|illustrative|run[- ]rate)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(
    `\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])\\b|\\b(?:(?:amounts?|dollars?|euros?)\\s+in\\s+(?:${CCY_TOK}\\s*)?|in\\s+${CCY_TOK}\\s*)(?:trillions?|millions?|billions?|thousands?)\\b`,
    "i",
  ).test(l);
  const hasLargeMoneyScaleMarker = new RegExp(
    `\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|billions?|millions?|tn|bn|mm|mn|[TBM])\\b|\\b(?:(?:amounts?|dollars?|euros?)\\s+in\\s+(?:${CCY_TOK}\\s*)?|in\\s+${CCY_TOK}\\s*)(?:trillions?|millions?|billions?)\\b`,
    "i",
  ).test(l);
  const isGrowthOrChange = /\b(?:growth|change|yoy|qoq)\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:dollars?|euros?)\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|units?|restaurants?|stores?|locations?|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Same-Store Sales Decomposition, AUV, Multiples & Ratios
  if (/\b(?:(?:comparable|comp|same[- ]store|same[- ]restaurant)\s+(?:guest\s+)?(?:traffic|transactions?|guest\s+counts?)(?:\s+(?:growth|change))?)\b/i.test(lClean) && !hasLargeMoneyScaleMarker) {
    return { key: "COMP_TRAFFIC_PCT", priority: prio };
  }
  if (/\b(?:(?:comparable|comp|same[- ]store|same[- ]restaurant)\s+(?:average\s+)?(?:ticket|check|price(?:\s*\/\s*mix)?)(?:\s+(?:growth|change))?|average\s+(?:check|ticket)\s+(?:growth|change))\b/i.test(lClean) && !hasLargeMoneyScaleMarker) {
    return { key: "COMP_TICKET_PCT", priority: prio };
  }
  if (/\b(?:(?:comparable|comp|same[- ]store|same[- ]restaurant|menu)\s+mix(?:\s+(?:impact|growth|change))?)\b/i.test(lClean) && !hasLargeMoneyScaleMarker && !/\b(?:franchised?|channel|product|digital)\b/i.test(lClean)) {
    return { key: "COMP_MIX_PCT", priority: prio };
  }
  if (/\b(?:(?:comparable|comp|same[- ]store|same[- ]restaurant)\s+(?:restaurant\s+|systemwide\s+)?sales?(?:\s+(?:growth|change))?|\bsss\b(?:\s+growth)?)\b/i.test(lClean) && !hasLargeMoneyScaleMarker && !/\b(?:traffic|ticket|check|mix)\b/i.test(lClean)) {
    return { key: "COMP_SALES_PCT", priority: prio };
  }
  if (/\b(?:average\s+unit\s+volume|\bauv\b|average\s+restaurant\s+(?:sales|volume)|sales\s+per\s+(?:restaurant|unit))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "AUV", priority: prio };
  }
  if (/\b(?:(?:effective\s+)?(?:franchise\s+)?royalty\s+rate|effective\s+franchise\s+take\s+rate)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "ROYALTY_RATE_PCT", priority: prio };
  }
  if ((/\b(?:franchised?\s+(?:unit\s+|restaurant\s+|store\s+)?(?:mix|penetration|share))\b/i.test(lClean) || (/\bfranchised\b/i.test(lClean) && hasPctMarker && !/\b(?:royalt|margin|sales|revenue|take\s+rate)\b/i.test(lClean))) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FRANCHISED_MIX_PCT", priority: prio };
  }
  const isFranchisedExpenseLine = /\bfranchised?\b/i.test(lClean);
  if (!isFranchisedExpenseLine && /\b(?:food(?:,?\s+beverage)?(?:\s+(?:and|&)\s+(?:paper|packaging|beverage))?(?:\s+(?:costs?|expenses?))?)\b/i.test(lClean) && (hasPctMarker || /\b(?:ratio|as\s+%\s+of)\b/i.test(l)) && !hasMoneyScaleMarker && !isGrowthOrChange && !/\b(?:sales?|revenues?|distribution)\b/i.test(lClean)) {
    return { key: "FOOD_PAPER_PCT", priority: prio };
  }
  if (!isFranchisedExpenseLine && /\b(?:(?:restaurant\s+)?labor(?:\s+(?:and|&)\s+benefits?)?(?:\s+(?:costs?|expenses?))?|payroll\s+(?:and|&)\s+employee\s+benefits?)\b/i.test(lClean) && (hasPctMarker || /\b(?:ratio|as\s+%\s+of)\b/i.test(l)) && !hasMoneyScaleMarker && !isGrowthOrChange && !/\bwarehouse\b/i.test(lClean)) {
    return { key: "LABOR_PCT", priority: prio };
  }
  if (!isFranchisedExpenseLine && /\b(?:occupancy(?:\s+(?:and|&)\s+other(?:\s+operating)?)?(?:\s+(?:costs?|expenses?))?)\b/i.test(lClean) && (hasPctMarker || /\b(?:ratio|as\s+%\s+of)\b/i.test(l)) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "OCCUPANCY_OTHER_PCT", priority: prio };
  }
  if (/\b(?:(?:restaurant[- ]level|store[- ]level|company[- ]operated\s+restaurant)\s+(?:operating\s+)?margin|^restaurant\s+margin$)\b/i.test(lClean) && hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "RESTAURANT_PROFIT", priority: prio };
  }
  if (/\b(?:(?:restaurant[- ]level|store[- ]level|company[- ]operated\s+restaurant)\s+(?:operating\s+)?margin|^restaurant\s+margin$)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "RESTAURANT_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:g&a|sg&a|general\s+and\s+administrative)\b/i.test(lClean) && /\b(?:systemwide)\b/i.test(l) && (hasPctMarker || /\b(?:%|ratio|as\s+%)\b/i.test(l)) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "GA_PCT_SYSTEMWIDE", priority: prio };
  }
  if (/\b(?:g&a|sg&a|general\s+and\s+administrative)\b/i.test(lClean) && (hasPctMarker || /\b(?:ratio|as\s+%\s+of)\b/i.test(l)) && !/\b(?:systemwide)\b/i.test(l) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "GA_PCT_REVENUE", priority: prio };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?ebitda\s+margin)\b/i.test(lClean) && !/\b(?:restaurant|store)[- ]level\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:fcf\s+conversion|free\s+cash\s+flow\s+conversion)\b/i.test(lClean) && !/\b(?:of|\/)\s+(?:adj\.?\s+)?(?:net\s+income|\bni\b|earnings)\b/i.test(l) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FCF_CONVERSION_PCT", priority: prio };
  }
  if (/\b(?:net\s+(?:debt\s*(?:\/|to)\s*(?:adj\.?\s*)?ebitda|leverage(?:\s+ratio)?))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "NET_LEVERAGE_X", priority: prio };
  }

  // 2. Systemwide Restaurant Unit Count Rollforward & Ownership Mix (RT86-02: guard SBUX revenue-table "Company-operated stores" / "Licensed stores"!)
  const isUnitCostLine = /\b(?:costs?|expenses?|fees?|spend|pre[- ]opening|impairment|charges?|sales|revenue|revenues)\b/i.test(lClean);
  const treatStoresAsRevenue = !hasExplicitUnitMarker && (hasMoneyScaleMarker || inMoneyRevContext) && /\b(?:company[- ]operated\s+stores?|licensed\s+stores?)\b/i.test(lClean);
  if (!isUnitCostLine && !treatStoresAsRevenue && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    if (/\b(?:beginning|opening|beg\.?)\s+(?:systemwide\s+|total\s+)?(?:restaurants?|units?|stores?|locations?)\b/i.test(lClean)) {
      return { key: "BEG_UNITS", priority: prio };
    }
    if (/\b(?:(?:new\s+)?(?:restaurant|unit|store)\s+openings?|restaurants?\s+opened|units?\s+opened|stores?\s+opened)\b/i.test(lClean)) {
      return { key: "UNIT_OPENINGS", priority: prio };
    }
    if (/\b(?:(?:restaurant|unit|store)\s+closures?|restaurants?\s+closed|units?\s+closed|stores?\s+closed)\b/i.test(lClean)) {
      return { key: "UNIT_CLOSURES", priority: prio };
    }
    if (/\b(?:(?:restaurants?|units?|stores?)\s+(?:acquired|disposed|refranchised|transferred)|(?:restaurant|unit|store)\s+(?:acquisitions?|dispositions?|transfers?|net\s+other)|net\s+other\s+(?:unit|restaurant)\s+changes?)\b/i.test(lClean)) {
      return { key: "UNIT_NET_OTHER", priority: prio };
    }
    if (/\b(?:company[- ]operated|company[- ]owned)\s+(?:restaurants?|units?|stores?|locations?)\b/i.test(lClean)) {
      return { key: "COMPANY_UNITS", priority: prio };
    }
    if (/\b(?:franchised?|licensed|franchisee[- ]operated)\s+(?:restaurants?|units?|stores?|locations?)\b/i.test(lClean)) {
      return { key: "FRANCHISED_UNITS", priority: prio };
    }
    if (/\b(?:(?:ending|end\.?|total|systemwide)\s+(?:systemwide\s+)?(?:restaurants?|units?|stores?|locations?)|(?:restaurant|unit)\s+count)\b/i.test(lClean) && !/\b(?:beginning|opening|beg\.?|openings?|closures?|company|franchised?|licensed|per\s+unit|per\s+restaurant)\b/i.test(lClean)) {
      return { key: "END_UNITS", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
    }
  }

  // 3. Systemwide Sales, Franchisee Sales, Company Sales & Consolidated Revenue (RT86-01 & RT86-02: Yum!/DPZ/SBUX/WING real 10-K labels + additive sub-lines!)
  const isNonRevGuard = /\b(?:cost\s+of|profit|margin|ebitda|expense|g&a|sg&a|food|labor|occupancy|auv|per\s+unit|per\s+restaurant|royalty\s+rate|take\s+rate)\b/i.test(lClean);
  if (!isNonRevGuard && !hasPctMarker && !isGrowthOrChange) {
    if (/\b(?:(?:total\s+)?systemwide\s+(?:restaurant\s+)?sales?)\b/i.test(lClean)) {
      return { key: "SYSTEMWIDE_SALES", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
    }
    if (/\b(?:(?:franchised?|franchisee|licensed\s+store)\s+(?:restaurant\s+)?sales?|sales\s+by\s+franchisees?)\b/i.test(lClean) && !/\b(?:royalt|fees?|revenue|property)\b/i.test(lClean)) {
      return { key: "FRANCHISEE_SALES", priority: prio };
    }
    if (/\b(?:(?:company[- ]operated|company[- ]owned)\s+(?:restaurant\s+|store\s+)?(?:sales?|revenues?)|sales\s+by\s+company[- ]operated\s+restaurants?|^company\s+sales$|(?:u\.?s\.?\s+)?company[- ]owned\s+stores?)\b/i.test(lClean) || (treatStoresAsRevenue && /\bcompany[- ]operated\s+stores?\b/i.test(lClean))) {
      return { key: "COMPANY_SALES", priority: prio };
    }
    if (/\b(?:franchise\s+contributions?\s+for\s+advertising|(?:advertising|ad)\s+(?:fund(?:\s+(?:contributions?|revenues?))?|fees?))\b/i.test(lClean)) {
      return { key: "AD_FUND_OTHER_REV", priority: prio, additive: !isTotal };
    }
    if (/\b(?:supply\s+chain(?:\s+(?:revenues?|sales))?)\b/i.test(lClean)) {
      return { key: "SUPPLY_CHAIN_REV", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:u\.?s\.?\s+|international\s+|intl\.?\s+)?franchise\s+(?:royalties?|fees?|revenues?|and\s+property\s+revenues?)(?:\s+(?:and|&)\s+(?:fees?|rent|royalties?|other))?|royalty\s+(?:revenues?|income)(?:,?\s+franchise\s+fees(?:\s+and\s+other)?)?|revenues?\s+from\s+franchised\s+restaurants?)\b/i.test(lClean) || (treatStoresAsRevenue && /\blicensed\s+stores?\b/i.test(lClean))) {
      return { key: "FRANCHISE_ROYALTY_REV", priority: prio, additive: !isTotal };
    }
    if (/\b(?:channel\s+development|other\s+(?:franchise\s+|restaurant\s+)?revenues?)\b/i.test(lClean)) {
      return { key: "CHANNEL_DEV_REV", priority: prio, additive: !isTotal };
    }
    if (
      /\b(?:total\s+(?:consolidated\s+)?(?:net\s+)?revenues?|consolidated\s+(?:net\s+)?revenues?|^total\s+(?:net\s+)?revenues?$|^revenues?$|^net\s+revenues?$)\b/i.test(lClean) &&
      !/\b(?:company|franchise|franchised|royalty|ad\s+fund|advertising|supply\s+chain|systemwide|channel\s+development)\b/i.test(l)
    ) {
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
  }

  // 4. Restaurant-Level P&L Costs & Profit, G&A, Adjusted EBITDA, Cash Flow & Net Debt
  if (!isFranchisedExpenseLine && /\b(?:food(?:,?\s+beverage)?(?:\s+(?:and|&)\s+(?:paper|packaging|beverage))?\s+(?:costs?|expenses?)|food,?\s+beverage\s+(?:and|&)\s+(?:packaging|paper)|food\s+(?:and|&)\s+(?:paper|beverage))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%|sales?|revenues?|distribution|product\s+cost)\b/i.test(l)) {
    return { key: "FOOD_PAPER_COST", priority: prio };
  }
  if (!isFranchisedExpenseLine && /\b(?:(?:restaurant\s+)?labor(?:\s+(?:and|&)\s+benefits?)?(?:\s+(?:costs?|expenses?))?|payroll\s+(?:and|&)\s+employee\s+benefits?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%|warehouse)\b/i.test(l)) {
    return { key: "LABOR_COST", priority: prio };
  }
  if (!isFranchisedExpenseLine && /\b(?:occupancy(?:\s+(?:and|&)\s+other(?:\s+operating)?)?(?:\s+(?:costs?|expenses?))?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%)\b/i.test(l)) {
    return { key: "OCCUPANCY_OTHER_COST", priority: prio };
  }
  if (!isFranchisedExpenseLine && /\b(?:other\s+(?:restaurant\s+)?operating\s+(?:costs?|expenses?)|restaurant\s+expenses?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%|occupancy)\b/i.test(l)) {
    return { key: "OTHER_OP_COST", priority: prio, additive: !isTotal };
  }
  if (/\b(?:pre[- ]opening\s+(?:costs?|expenses?))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "PRE_OPENING_COST", priority: prio };
  }
  if (/\b(?:(?:restaurant[- ]level|store[- ]level|company[- ]operated\s+restaurant)\s+(?:operating\s+)?(?:profit|income|earnings))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\bmargin\b/i.test(l)) {
    return { key: "RESTAURANT_PROFIT", priority: prio };
  }
  if (/\b(?:(?:corporate\s+)?(?:g&a|sg&a|general\s+and\s+administrative|selling,?\s+general\s+and\s+administrative)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%|systemwide)\b/i.test(l)) {
    return { key: "GA_EXPENSE", priority: prio };
  }
  if (/\b(?:(?:adjusted|adj\.?|consolidated|total)?\s*ebitda)\b/i.test(lClean) && !/\b(?:restaurant|store)[- ]level\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|leverage|debt|multiple|conversion|ratio)\b/i.test(l)) {
    const isAdj = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "ADJ_EBITDA", priority: isNonGaap ? 1 : isAdj ? 3 : prio };
  }
  if (/\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:provided\s+by|generated\s+(?:by|from)|from)\s+(?:operating\s+activities|operations)|\bocf\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "OCF", priority: prio };
  }
  if (/\b(?:capital\s+(?:expenditures?|spending)|purchases\s+of\s+property,?\s+plant\s+and\s+equipment|\bcapex\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:intensity|%)\b/i.test(l)) {
    return { key: "CAPEX", priority: prio };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|conversion|yield)\b/i.test(l)) {
    return { key: "FCF", priority: prio };
  }
  if (/\b(?:net\s+debt)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ebitda|leverage|ratio)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: prio };
  }
  if (/\b(?:(?:total|gross)\s+(?:debt|borrowings))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:net|ebitda|leverage|service|issuance|repayment)\b/i.test(l)) {
    return { key: "TOTAL_DEBT", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (/\b(?:cash\s+and\s+cash\s+equivalents?|unrestricted\s+cash|\bcash\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:flow|operating|free|provided|used|paid|restricted|beginning|ending|opening|closing|start\s+of|end\s+of|change\s+in|balance\s+at)\b/i.test(l)) {
    return { key: "CASH_EQUIV", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<QsrKey>([
  "FRANCHISED_MIX_PCT",
  "COMP_SALES_PCT",
  "COMP_TRAFFIC_PCT",
  "COMP_TICKET_PCT",
  "COMP_MIX_PCT",
  "ROYALTY_RATE_PCT",
  "FOOD_PAPER_PCT",
  "LABOR_PCT",
  "OCCUPANCY_OTHER_PCT",
  "RESTAURANT_MARGIN_PCT",
  "GA_PCT_SYSTEMWIDE",
  "GA_PCT_REVENUE",
  "ADJ_EBITDA_MARGIN_PCT",
  "FCF_CONVERSION_PCT",
]);
const MONEY_KEYS = new Set<QsrKey>([
  "COMPANY_SALES",
  "FRANCHISEE_SALES",
  "SYSTEMWIDE_SALES",
  "FRANCHISE_ROYALTY_REV",
  "SUPPLY_CHAIN_REV",
  "AD_FUND_OTHER_REV",
  "CHANNEL_DEV_REV",
  "TOTAL_REVENUE",
  "FOOD_PAPER_COST",
  "LABOR_COST",
  "OCCUPANCY_OTHER_COST",
  "OTHER_OP_COST",
  "PRE_OPENING_COST",
  "RESTAURANT_PROFIT",
  "GA_EXPENSE",
  "ADJ_EBITDA",
  "OCF",
  "CAPEX",
  "FCF",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
]);
const UNIT_KEYS = new Set<QsrKey>([
  "BEG_UNITS",
  "UNIT_OPENINGS",
  "UNIT_CLOSURES",
  "UNIT_NET_OTHER",
  "END_UNITS",
  "COMPANY_UNITS",
  "FRANCHISED_UNITS",
]);
const CORE_QSR_KEYS = new Set<QsrKey>([
  "SYSTEMWIDE_SALES",
  "FRANCHISEE_SALES",
  "COMPANY_SALES",
  "AUV",
  "FRANCHISE_ROYALTY_REV",
  "ROYALTY_RATE_PCT",
  "FRANCHISED_UNITS",
  "COMPANY_UNITS",
  "RESTAURANT_PROFIT",
  "RESTAURANT_MARGIN_PCT",
  "FOOD_PAPER_COST",
  "FOOD_PAPER_PCT",
  "LABOR_COST",
  "LABOR_PCT",
  "COMP_TRAFFIC_PCT",
  "COMP_TICKET_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedQsrRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonRestaurantSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitQsrBanner =
    /\b(?:mcdonald'?s|starbucks|chipotle|domino'?s|restaurant\s+brands|burger\s+king|tim\s+hortons|popeyes|yum!\s+brands|yum\s+china|kfc\b|taco\s+bell|pizza\s+hut|wendy'?s|darden\s+restaurants|olive\s+garden|longhorn|wingstop|cava\s+group|shake\s+shack|texas\s+roadhouse|brinker|chili'?s|papa\s+john'?s|jack\s+in\s+the\s+box|cracker\s+barrel|sweetgreen|dutch\s+bros|krispy\s+kreme|amrest|qsr\b|quick[- ]service\s+restaurant|fast[- ]casual|casual\s+dining|franchise\s+restaurant|foodservice\s+chain|restaurant\s+group)\b/i.test(
      combined,
    );
  const trueQsrKeySet = new Set([
    "SYSTEMWIDE_SALES",
    "FRANCHISEE_SALES",
    "AUV",
    "FRANCHISE_ROYALTY_REV",
    "ROYALTY_RATE_PCT",
    "RESTAURANT_PROFIT",
    "RESTAURANT_MARGIN_PCT",
    "FOOD_PAPER_COST",
    "FOOD_PAPER_PCT",
    "LABOR_COST",
    "LABOR_PCT",
    "FRANCHISED_UNITS",
    "COMPANY_UNITS",
  ]);
  const distinctTrueQsrKeys = new Set(rows.map((r) => r.classified.key).filter((k) => trueQsrKeySet.has(k)));
  const hasTrueQsrKey = distinctTrueQsrKeys.size >= 1;
  // Always-hard competing sectors (including distributors, C-stores, ghost kitchens/delivery marketplaces, theaters, breweries)
  const isHardOtherSector =
    /\b(?:revpar\b|\badr\b|available\s+room|\bffo\b|\baffo\b|same[- ]store\s+noi|homes?\s+delivered|optioned\s+lots?|active\s+selling\s+communities|containerboard|mill\s+operating\s+rate|occ\s+fiber|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|bioreactor|pull[- ]through|gross[- ]to[- ]net|\bgtn\b|rnpv\b|\barr\b|\bndr\b|\bgrr\b|crpo\b|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|combined\s+ratio|tvpi\b|moic\b|arpu\b|pharmacy\s+scripts?|lvmh|herm[eè]s|richemont|kering|lululemon|nike\b|dtc\s+penetration|supermarket|warehouse\s+club|membership\s+fee\s+income|department\s+store|new\s+vehicles?\s+retailed|sysco|us\s+foods|performance\s+food\s+group|foodservice\s+distribut|warehouse\s+labor|convenience\s+store|fuel\s+gallons|casey'?s|7[- ]eleven|ghost\s+kitchen|gross\s+order\s+value|\bgov\b|doordash|uber\s+eats|box\s+office|admissions|concessions\s+per\s+patron|hectoliters|barrels?\s+sold)\b/i.test(
      allDataText,
    );
  // Soft overlapping terms (e.g., SBUX "Channel Development (Grocery & CPG)", MCD "Effective Franchise Take Rate", DPZ "Digital GMV", CMG "Sales per sq ft")
  // only reject when the sheet is NOT an explicit QSR banner AND has < 2 distinct core QSR keys!
  const isSoftOverlapSector =
    /\b(?:grocery|take\s+rate|sales\s+per\s+sq\.?\s*ft\.?|\bgmv\b|gross\s+merchandise\s+value|cap\s+rate|occupancy\s+rate)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  if (isSoftOverlapSector && !hasExplicitQsrBanner && distinctTrueQsrKeys.size < 2) return true;
  if (!hasExplicitQsrBanner && !hasTrueQsrKey) return true;
  if (!rows.some((r) => CORE_QSR_KEYS.has(r.classified.key)) && !(hasExplicitQsrBanner && rows.some((r) => UNIT_KEYS.has(r.classified.key)))) return true;
  return false;
}

export function runRestaurantQsrAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: QsrAuditOptions,
): QsrAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: QsrAuditCheck[] = [];
  const schedule: QsrPeriodSchedule[] = [];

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
        standardLabel: "Institutional Restaurants, QSR, Franchise Systems & Foodservice Chains",
        periodCount: 0,
        latestCurrency: workbookCurrency,
      },
      schedule: [],
      checks: [],
      warnings: ["No spreadsheet workbook provided for Restaurants, QSR & Franchise Systems audit."],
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
    let inUnitSection = /\b(?:unit\s+count|store\s+count|restaurant\s+count|store\s+rollforward|unit\s+rollforward)\b/i.test(bannerText);
    let inRevenueSection = /\b(?:net\s+revenues?|consolidated\s+revenues?|statements?\s+of\s+(?:earnings|operations|income))\b/i.test(bannerText);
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
        if (/\b(?:unit|store|restaurant)\s+(?:count|rollforward|summary|counts?)\b/i.test(label)) {
          inUnitSection = true;
          inRevenueSection = false;
        } else if (/\b(?:net\s+revenues?|revenues?\s+by|revenue\s+mix|statements?\s+of\s+(?:earnings|operations|income)|revenues?:?$)\b/i.test(label)) {
          inRevenueSection = true;
          inUnitSection = false;
        }
        continue;
      }

      numericDataLabelParts.push(label);
      const inMoneyRevContext = !inUnitSection && (inRevenueSection || currentSectionScale >= 1e3);
      const classified = classifyQsrRow(label, inMoneyRevContext);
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
    if (isNonRestaurantSheet(sheet.name, bannerText, extractedRows, numericDataLabelParts.join(" "))) continue;

    const ccyVotes = new Map<string, number>();
    for (const er of extractedRows) {
      if (!MONEY_KEYS.has(er.classified.key) && er.classified.key !== "AUV") continue;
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

    let hasEuDecimalComma = false;
    for (const pc of periodCols) {
      for (const er of extractedRows) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        const ev = cellEffectiveValue(cell);
        if (typeof ev === "string" && /\d,\d{1,2}\s*%?$|\d\.\d{3},\d/.test(ev.trim())) {
          hasEuDecimalComma = true;
          break;
        }
      }
      if (hasEuDecimalComma) break;
    }
    const isEuLocale = finalSheetCcy === "EUR" || finalSheetCcy === "CHF" || hasEuDecimalComma;
    const sheetContextText = `${sheet.name} ${bannerText} ${numericDataLabelParts.join(" ")}`;
    const isCasualSteakhousePeer = /\b(?:texas\s+roadhouse|darden\s+restaurants|olive\s+garden|longhorn|brinker|chili'?s|cracker\s+barrel|casual\s+dining|steakhouse)\b/i.test(sheetContextText);
    const isKnownFranchisedQsrBanner = /\b(?:mcdonald'?s|domino'?s|restaurant\s+brands|burger\s+king|tim\s+hortons|popeyes|yum!\s+brands|kfc\b|taco\s+bell|pizza\s+hut|wendy'?s|wingstop|papa\s+john'?s|jack\s+in\s+the\s+box|franchise\s+system|qsr\b)\b/i.test(sheetContextText);

    const keyUsesWholePct = new Map<QsrKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      for (const pc of periodCols) {
        for (const er of extractedRows) {
          if (er.classified.key !== pk) continue;
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          if (!cell || cellHasRealPercentFmt(cell)) continue;
          // RT86-05: Never apply EU dot-thousands stripping to percentage rows!
          const parsed = parseNumericWithCurrency(cell, false);
          if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || parsed.hadMultipleX || /\bbps\b/i.test(er.label)) continue;
          const av = Math.abs(parsed.value);
          if (av > 1.05 && av <= 150) wVotes += 1;
          else if (av > 0 && av <= 1.05) dVotes += 1;
        }
      }
      keyUsesWholePct.set(pk, wVotes > 0 && wVotes >= dVotes);
    }

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    const prevSeriesEndUnits = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: QsrCellRef }>();
    const isConsecutivePeriod = (prev: PeriodKindInfo, cur: PeriodKindInfo): boolean => {
      if (prev.kind !== cur.kind || prev.year === 0 || cur.year === 0) return false;
      if (cur.kind === "FY") return cur.year === prev.year + 1;
      if (cur.kind === "Q") return cur.year * 4 + cur.sub === prev.year * 4 + prev.sub + 1;
      if (cur.kind === "H") return cur.year * 2 + cur.sub === prev.year * 2 + prev.sub + 1;
      return false;
    };

    for (let pcIdx = 0; pcIdx < sortedPeriodCols.length; pcIdx++) {
      const pc = sortedPeriodCols[pcIdx]!;
      const pInfo = parsePeriodInfo(pc.label);

      interface ValEntry {
        value: number;
        ref: QsrCellRef;
        extraRefs?: QsrCellRef[];
        priority: number;
        scale: number;
        ccy: string;
        additive?: boolean;
      }

      const vals = new Map<QsrKey, ValEntry>();
      const errKeys = new Map<QsrKey, { code: string; ref: QsrCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: QsrCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          const prevErr = errKeys.get(er.classified.key);
          if (!prevErr || er.classified.priority > prevErr.priority) {
            errKeys.set(er.classified.key, { code: ec, ref, priority: er.classified.priority });
          }
          continue;
        }
        const key = er.classified.key;
        // RT86-05: Only apply EU dot-thousands stripping to MONEY_KEYS, UNIT_KEYS, and AUV — NEVER to PCT_KEYS or NET_LEVERAGE_X!
        const useEuForKey = isEuLocale && !PCT_KEYS.has(key) && key !== "NET_LEVERAGE_X";
        const parsed = parseNumericWithCurrency(cell, useEuForKey);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) v = v / 10000;
          else if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && keyUsesWholePct.get(key)) v = v / 100;
        } else if (key === "AUV") {
          // RT86-04: Scale-isolated AUV with bare (K)/(M)/(B) row-label scale support!
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const rowScale = inferAuvScaleFromText(er.label);
            if (rowScale !== undefined) {
              usedScale = rowScale;
              v = v * usedScale;
            }
          }
        } else if (MONEY_KEYS.has(key)) {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? er.sectionMoneyScale;
            v = v * usedScale;
          }
        } else if (UNIT_KEYS.has(key)) {
          usedScale = inferUnitCountScaleFromText(er.label) * (parsed.inlineScale ?? 1);
          v = v * usedScale;
        }

        const rowLabelCcy = inferCurrencyFromText(er.label);
        const resolvedCcy = userCcy ?? resolveCellCurrency(parsed.currency, rowLabelCcy, er.sectionCcy);
        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, {
            value: v,
            ref,
            priority: er.classified.priority,
            scale: usedScale,
            ccy: resolvedCcy,
            additive: er.classified.additive,
          });
        } else if (
          er.classified.additive &&
          existing.additive &&
          er.classified.priority === existing.priority &&
          existing.ccy === resolvedCcy
        ) {
          // RT86-01: Accumulate additive sub-lines (e.g., U.S. + International Franchise Royalties; multiple Other OpEx/Rev rows)!
          existing.value += v;
          existing.scale = Math.max(existing.scale, usedScale);
          existing.extraRefs = [...(existing.extraRefs ?? []), ref];
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set(
        [...vals.entries()]
          .filter(([k]) => MONEY_KEYS.has(k) || k === "AUV")
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: QsrCheckUnit,
        status: QsrCheckStatus,
        detail: string,
        refs: QsrCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `QSR-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: QsrCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "QSR_CURRENCY_MISMATCH",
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
          `QSR_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const entryRefs = (e: ValEntry): QsrCellRef[] => [e.ref, ...(e.extraRefs ?? [])];
      const begUnitsE = vals.get("BEG_UNITS");
      const openUnitsE = vals.get("UNIT_OPENINGS");
      const closeUnitsE = vals.get("UNIT_CLOSURES");
      const otherUnitsE = vals.get("UNIT_NET_OTHER");
      const endUnitsE = vals.get("END_UNITS");
      const coUnitsE = vals.get("COMPANY_UNITS");
      const frUnitsE = vals.get("FRANCHISED_UNITS");
      const frMixE = vals.get("FRANCHISED_MIX_PCT");
      const coSalesE = vals.get("COMPANY_SALES");
      const frSalesE = vals.get("FRANCHISEE_SALES");
      const sysSalesE = vals.get("SYSTEMWIDE_SALES");
      const auvE = vals.get("AUV");
      const compSalesE = vals.get("COMP_SALES_PCT");
      const compTrafE = vals.get("COMP_TRAFFIC_PCT");
      const compTickE = vals.get("COMP_TICKET_PCT");
      const compMixE = vals.get("COMP_MIX_PCT");
      const royRevE = vals.get("FRANCHISE_ROYALTY_REV");
      const supChainE = vals.get("SUPPLY_CHAIN_REV");
      const adOtherE = vals.get("AD_FUND_OTHER_REV");
      const chanDevE = vals.get("CHANNEL_DEV_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const royRateE = vals.get("ROYALTY_RATE_PCT");
      const foodE = vals.get("FOOD_PAPER_COST");
      const foodPctE = vals.get("FOOD_PAPER_PCT");
      const laborE = vals.get("LABOR_COST");
      const laborPctE = vals.get("LABOR_PCT");
      const occE = vals.get("OCCUPANCY_OTHER_COST");
      const occPctE = vals.get("OCCUPANCY_OTHER_PCT");
      const otherOpE = vals.get("OTHER_OP_COST");
      const preOpenE = vals.get("PRE_OPENING_COST");
      const restProfE = vals.get("RESTAURANT_PROFIT");
      const restMgnE = vals.get("RESTAURANT_MARGIN_PCT");
      const gaE = vals.get("GA_EXPENSE");
      const gaSysPctE = vals.get("GA_PCT_SYSTEMWIDE");
      const gaRevPctE = vals.get("GA_PCT_REVENUE");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebitdaMgnE = vals.get("ADJ_EBITDA_MARGIN_PCT");
      const ocfE = vals.get("OCF");
      const capexE = vals.get("CAPEX");
      const fcfE = vals.get("FCF");
      const fcfConvE = vals.get("FCF_CONVERSION_PCT");
      const debtE = vals.get("TOTAL_DEBT");
      const cashE = vals.get("CASH_EQUIV");
      const netDebtE = vals.get("NET_DEBT");
      const netLevE = vals.get("NET_LEVERAGE_X");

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
      const annFactor = pInfo.months > 0 && pInfo.months < 12 ? 12 / pInfo.months : pInfo.weeks === 53 ? 52 / 53 : 1;

      // Domain guards (RT86-07: complete negative-value domain checks + negative EBITDA positive leverage guard!)
      let begUnitsInv = false;
      let openUnitsInv = false;
      let endUnitsInv = false;
      let coUnitsInv = false;
      let frUnitsInv = false;
      let sysSalesInv = false;
      let frSalesInv = false;
      let totRevInv = false;
      let coSalesInv = false;
      let frMixInv = false;
      let royRateInv = false;
      let debtInv = false;
      let cashInv = false;

      if (begUnitsE && begUnitsE.value < 0) {
        begUnitsInv = true;
        pushCheck("QSR_BEG_UNITS_DOMAIN_ERR", `Negative Beginning Unit Count (${pc.label})`, ">= 0 units", begUnitsE.value, "UNITS", "FAIL", `Beginning restaurant unit count cannot be negative.`, [begUnitsE.ref]);
      }
      if (openUnitsE && openUnitsE.value < 0) {
        openUnitsInv = true;
        pushCheck("QSR_OPENINGS_DOMAIN_ERR", `Negative New Restaurant Openings (${pc.label})`, ">= 0 units", openUnitsE.value, "UNITS", "FAIL", `New restaurant openings (${openUnitsE.value.toFixed(0)}) cannot be negative.`, [openUnitsE.ref]);
      }
      if (endUnitsE && endUnitsE.value < 0) {
        endUnitsInv = true;
        pushCheck("QSR_UNITS_DOMAIN_ERR", `Negative Ending Unit Count (${pc.label})`, ">= 0 units", endUnitsE.value, "UNITS", "FAIL", `Systemwide restaurant unit count cannot be negative.`, [endUnitsE.ref]);
      }
      if (coUnitsE && coUnitsE.value < 0) {
        coUnitsInv = true;
        pushCheck("QSR_CO_UNITS_DOMAIN_ERR", `Negative Company-Operated Unit Count (${pc.label})`, ">= 0 units", coUnitsE.value, "UNITS", "FAIL", `Company-operated unit count cannot be negative.`, [coUnitsE.ref]);
      }
      if (frUnitsE && frUnitsE.value < 0) {
        frUnitsInv = true;
        pushCheck("QSR_FR_UNITS_DOMAIN_ERR", `Negative Franchised Unit Count (${pc.label})`, ">= 0 units", frUnitsE.value, "UNITS", "FAIL", `Franchised unit count cannot be negative.`, [frUnitsE.ref]);
      }
      if (sysSalesE && sysSalesE.value <= 0) {
        sysSalesInv = true;
        pushCheck("QSR_SYS_SALES_DOMAIN_ERR", `Non-Positive Systemwide Sales (${pc.label})`, "> 0", sysSalesE.value, "CURRENCY", "FAIL", `Systemwide Sales must be positive.`, [sysSalesE.ref], undefined, sysSalesE.ccy);
      }
      if (frSalesE && frSalesE.value < 0) {
        frSalesInv = true;
        pushCheck("QSR_FR_SALES_DOMAIN_ERR", `Negative Franchisee Sales (${pc.label})`, ">= 0", frSalesE.value, "CURRENCY", "FAIL", `Franchisee Sales cannot be negative.`, [frSalesE.ref], undefined, frSalesE.ccy);
      }
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("QSR_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Consolidated Total Revenue must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (coSalesE && coSalesE.value < 0) {
        coSalesInv = true;
        pushCheck("QSR_CO_SALES_DOMAIN_ERR", `Negative Company-Operated Sales (${pc.label})`, ">= 0", coSalesE.value, "CURRENCY", "FAIL", `Company-Operated Restaurant Sales cannot be negative.`, [coSalesE.ref], undefined, coSalesE.ccy);
      }
      if (frMixE && (frMixE.value < 0 || frMixE.value > 1.0)) {
        frMixInv = true;
        pushCheck("QSR_FR_MIX_DOMAIN_ERR", `Franchised Mix Out of Bounds (${pc.label})`, "0.00% .. 100.00%", frMixE.value, "PERCENT", "FAIL", `Franchised Unit Mix (${(frMixE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [frMixE.ref]);
      }
      if (royRateE && (royRateE.value < 0 || royRateE.value > 0.50)) {
        royRateInv = true;
        pushCheck("QSR_ROY_RATE_DOMAIN_ERR", `Effective Royalty Rate Out of Bounds (${pc.label})`, "0.00% .. 50.00%", royRateE.value, "PERCENT", "FAIL", `Effective Franchise Royalty Rate (${(royRateE.value * 100).toFixed(2)}%) is outside [0%, 50%].`, [royRateE.ref]);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("QSR_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("QSR_CASH_DOMAIN_ERR", `Negative Cash / Bank Overdraft (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash (${formatQsrMoney(cashE.value, cashE.ccy)}) is negative (bank overdraft).`, [cashE.ref], undefined, cashE.ccy);
      }
      if (ebitdaE && ebitdaE.value <= 0 && netLevE && netLevE.value > 0) {
        pushCheck("QSR_NET_LEVERAGE_DOMAIN_ERR", `Positive Net Leverage on Non-Positive EBITDA (${pc.label})`, "N/M (EBITDA <= 0)", netLevE.value, "MULTIPLE", "FAIL", `Reported positive Net Leverage (${netLevE.value.toFixed(2)}x) is invalid when Adjusted EBITDA (${formatQsrMoney(ebitdaE.value, ebitdaE.ccy)}) is non-positive.`, [ebitdaE.ref, netLevE.ref]);
      }

      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? pInfo.kind : undefined;

      // 1. Unit Count Rollforward & Strict-Adjacency Carryforward
      if (begUnitsE && !begUnitsInv && openUnitsE && !openUnitsInv && closeUnitsE && endUnitsE && !endUnitsInv) {
        const netOtherVal = otherUnitsE ? otherUnitsE.value : 0;
        const expEnd = begUnitsE.value + openUnitsE.value - Math.abs(closeUnitsE.value) + netOtherVal;
        const diff = endUnitsE.value - expEnd;
        const otherPart = otherUnitsE ? ` + Other/Refran (${netOtherVal >= 0 ? "+" : ""}${netOtherVal.toFixed(0)})` : "";
        pushCheck(
          "QSR_UNIT_ROLLFORWARD",
          `Systemwide Unit Rollforward (Beg + Openings − Closures${otherUnitsE ? " + Other" : ""}) (${pc.label})`,
          expEnd,
          endUnitsE.value,
          "UNITS",
          Math.abs(diff) <= 1 ? "PASS" : "FAIL",
          `Beg Units (${begUnitsE.value.toFixed(0)}) + Openings (${openUnitsE.value.toFixed(0)}) − Closures (${Math.abs(closeUnitsE.value).toFixed(0)})${otherPart} = ${expEnd.toFixed(0)} vs Ending Units ${endUnitsE.value.toFixed(0)}.`,
          [begUnitsE.ref, openUnitsE.ref, closeUnitsE.ref, ...(otherUnitsE ? [otherUnitsE.ref] : []), endUnitsE.ref],
          diff,
        );
      }
      const prevU = seriesKey ? prevSeriesEndUnits.get(seriesKey) : undefined;
      if (prevU && begUnitsE && isConsecutivePeriod(prevU.pInfo, pInfo)) {
        const diff = begUnitsE.value - prevU.value;
        pushCheck(
          "QSR_UNIT_CARRYFORWARD",
          `Systemwide Unit Carryforward (${prevU.period} End → ${pc.label} Beg)`,
          prevU.value,
          begUnitsE.value,
          "UNITS",
          Math.abs(diff) <= 1 ? "PASS" : "FAIL",
          `${prevU.period} Ending Units (${prevU.value.toFixed(0)}) vs ${pc.label} Beginning Units (${begUnitsE.value.toFixed(0)}).`,
          [prevU.ref, begUnitsE.ref],
          diff,
        );
      }
      if (seriesKey && endUnitsE && !endUnitsInv) {
        prevSeriesEndUnits.set(seriesKey, { value: endUnitsE.value, period: pc.label, pInfo, ref: endUnitsE.ref });
      }

      // 2. Ownership Mix Bridge (Company Units + Franchised Units = Ending Systemwide Units) & Franchised Mix %
      const effEndUnitsE =
        endUnitsE ??
        (coUnitsE && !coUnitsInv && frUnitsE && !frUnitsInv
          ? { value: coUnitsE.value + frUnitsE.value, ref: coUnitsE.ref, priority: coUnitsE.priority, scale: 1, ccy: periodCcy }
          : undefined);
      if (coUnitsE && !coUnitsInv && frUnitsE && !frUnitsInv && endUnitsE && !endUnitsInv) {
        const expTotU = coUnitsE.value + frUnitsE.value;
        const diff = endUnitsE.value - expTotU;
        pushCheck(
          "QSR_OWNERSHIP_MIX_PROOF",
          `Unit Ownership Mix Bridge (Company + Franchised = Systemwide) (${pc.label})`,
          expTotU,
          endUnitsE.value,
          "UNITS",
          Math.abs(diff) <= 1 ? "PASS" : "FAIL",
          `Company Units (${coUnitsE.value.toFixed(0)}) + Franchised Units (${frUnitsE.value.toFixed(0)}) = ${expTotU.toFixed(0)} vs Systemwide Units ${endUnitsE.value.toFixed(0)}.`,
          [coUnitsE.ref, frUnitsE.ref, endUnitsE.ref],
          diff,
        );
      }
      if (frUnitsE && !frUnitsInv && effEndUnitsE && effEndUnitsE.value > 0 && frMixE && !frMixInv) {
        const expFrMix = frUnitsE.value / effEndUnitsE.value;
        const diff = frMixE.value - expFrMix;
        pushCheck(
          "QSR_FRANCHISED_MIX_PROOF",
          `Franchised Unit Mix Proof (Franchised ÷ Systemwide Units) (${pc.label})`,
          expFrMix,
          frMixE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Franchised Units (${frUnitsE.value.toFixed(0)}) / Systemwide Units (${effEndUnitsE.value.toFixed(0)}) = ${(expFrMix * 100).toFixed(2)}% vs reported ${(frMixE.value * 100).toFixed(2)}%.`,
          [frUnitsE.ref, ...(endUnitsE ? [endUnitsE.ref] : [coUnitsE!.ref]), frMixE.ref],
          diff,
        );
      }

      // 3. Systemwide Sales Bridge (Company-Operated Sales + Franchisee Sales = Systemwide Sales)
      const effSysSalesE =
        sysSalesE ??
        (coSalesE && !coSalesInv && frSalesE && !frSalesInv && coSalesE.ccy === frSalesE.ccy
          ? { value: coSalesE.value + frSalesE.value, ref: coSalesE.ref, priority: coSalesE.priority, scale: Math.max(coSalesE.scale, frSalesE.scale), ccy: coSalesE.ccy }
          : undefined);
      if (coSalesE && !coSalesInv && frSalesE && !frSalesInv && sysSalesE && !sysSalesInv) {
        if (!hasCurrencyMismatch("Systemwide Sales Bridge", "CURRENCY", [coSalesE, frSalesE, sysSalesE])) {
          const expSys = coSalesE.value + frSalesE.value;
          const diff = sysSalesE.value - expSys;
          const tol = localMoneyTol(coSalesE, frSalesE, sysSalesE);
          pushCheck(
            "QSR_SYSTEMWIDE_SALES_PROOF",
            `Systemwide Sales Bridge (Company Sales + Franchisee Sales) (${pc.label})`,
            expSys,
            sysSalesE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Company Sales (${formatQsrMoney(coSalesE.value, sysSalesE.ccy)}) + Franchisee Sales (${formatQsrMoney(frSalesE.value, sysSalesE.ccy)}) = ${formatQsrMoney(expSys, sysSalesE.ccy)} vs Systemwide Sales ${formatQsrMoney(sysSalesE.value, sysSalesE.ccy)}.`,
            [coSalesE.ref, frSalesE.ref, sysSalesE.ref],
            diff,
            sysSalesE.ccy,
          );
        }
      }

      // 4. Average Unit Volume (AUV) Proof (Annualized Systemwide or Company Sales ÷ Ending or Avg Units — RT86-04: works on 100%-company chains too!)
      const auvSalesE =
        effSysSalesE && !sysSalesInv
          ? effSysSalesE
          : coSalesE && !coSalesInv && !frUnitsE
            ? coSalesE
            : !frUnitsE && totRevE && !totRevInv
              ? totRevE
              : undefined;
      const auvUnitsEnd = effSysSalesE ? effEndUnitsE : coUnitsE ?? effEndUnitsE;
      if (!isAmbiguousYtd && auvSalesE && auvUnitsEnd && auvUnitsEnd.value > 0 && auvE) {
        if (!hasCurrencyMismatch("Average Unit Volume (AUV)", "CURRENCY", [auvSalesE, auvE])) {
          const expEndAuv = (auvSalesE.value * annFactor) / auvUnitsEnd.value;
          const avgUnits = begUnitsE && !begUnitsInv && begUnitsE.value > 0 ? (begUnitsE.value + auvUnitsEnd.value) / 2 : undefined;
          const expAvgAuv = avgUnits ? (auvSalesE.value * annFactor) / avgUnits : undefined;
          const useAvg = expAvgAuv !== undefined && Math.abs(auvE.value - expAvgAuv) < Math.abs(auvE.value - expEndAuv);
          const expAuv = useAvg ? expAvgAuv! : expEndAuv;
          const diff = auvE.value - expAuv;
          const tol = Math.max(5000, 0.015 * Math.abs(expAuv));
          pushCheck(
            "QSR_AUV_PROOF",
            `Average Unit Volume (AUV) Proof (${pc.label})`,
            expAuv,
            auvE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Annualized Sales (${formatQsrMoney(auvSalesE.value * annFactor, auvE.ccy)}) / ${useAvg ? `Avg Units (${avgUnits!.toFixed(1)})` : `Ending Units (${auvUnitsEnd.value.toFixed(0)})`} = ${formatQsrMoney(expAuv, auvE.ccy)} vs reported AUV ${formatQsrMoney(auvE.value, auvE.ccy)}.`,
            [auvSalesE.ref, ...(useAvg && begUnitsE ? [begUnitsE.ref] : []), auvUnitsEnd.ref, auvE.ref],
            diff,
            auvE.ccy,
          );
        }
      }

      // 5. Same-Store Sales (Comp Sales) Decomposition Proof (Additive or Multiplicative Traffic + Ticket [+ Mix])
      if (compSalesE && compTrafE && compTickE) {
        const mixVal = compMixE ? compMixE.value : 0;
        const expAdd = compTrafE.value + compTickE.value + mixVal;
        const expMult = compMixE
          ? (1 + compTrafE.value) * (1 + compTickE.value) * (1 + compMixE.value) - 1
          : (1 + compTrafE.value) * (1 + compTickE.value) - 1;
        const useMult = Math.abs(compSalesE.value - expMult) < Math.abs(compSalesE.value - expAdd);
        const expComp = useMult ? expMult : expAdd;
        const diff = compSalesE.value - expComp;
        const formulaLbl = useMult
          ? compMixE ? "(1+Traffic)(1+Ticket)(1+Mix)−1" : "(1+Traffic)(1+Ticket)−1"
          : compMixE ? "Traffic + Ticket + Mix" : "Traffic + Ticket";
        pushCheck(
          "QSR_COMP_SALES_DECOMP_PROOF",
          `Same-Store Sales Decomposition (${formulaLbl}) (${pc.label})`,
          expComp,
          compSalesE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Comp Traffic (${(compTrafE.value * 100).toFixed(2)}%) & Comp Ticket (${(compTickE.value * 100).toFixed(2)}%)${compMixE ? ` & Comp Mix (${(compMixE.value * 100).toFixed(2)}%)` : ""} → ${(expComp * 100).toFixed(2)}% vs reported Comp Sales ${(compSalesE.value * 100).toFixed(2)}%.`,
          [compTrafE.ref, compTickE.ref, ...(compMixE ? [compMixE.ref] : []), compSalesE.ref],
          diff,
        );
      }

      // 6. Consolidated Revenue Mix Bridge (RT86-01: includes Supply Chain & Channel Dev/Other + additive Royalties!) & Effective Franchise Royalty Rate %
      const revParts = [coSalesE, royRevE, supChainE, adOtherE, chanDevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && revParts.length >= 2) {
        if (!hasCurrencyMismatch("Consolidated Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          pushCheck(
            "QSR_CONSOL_REV_MIX_PROOF",
            `Consolidated Revenue Mix Bridge (Company Sales + Franchise Royalties${supChainE ? " + Supply Chain" : ""}${adOtherE ? " + Ad Fund" : ""}${chanDevE ? " + Other" : ""}) (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of revenue streams = ${formatQsrMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatQsrMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.flatMap((e) => entryRefs(e)), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (royRevE && frSalesE && !frSalesInv && frSalesE.value > 0 && royRateE && !royRateInv) {
        if (!hasCurrencyMismatch("Effective Franchise Royalty Rate", "PERCENT", [royRevE, frSalesE])) {
          const expRoy = royRevE.value / frSalesE.value;
          const diff = royRateE.value - expRoy;
          pushCheck(
            "QSR_ROYALTY_RATE_PROOF",
            `Effective Franchise Royalty Rate Proof (Royalties ÷ Franchisee Sales) (${pc.label})`,
            expRoy,
            royRateE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Franchise Royalties (${formatQsrMoney(royRevE.value, frSalesE.ccy)}) / Franchisee Sales (${formatQsrMoney(frSalesE.value, frSalesE.ccy)}) = ${(expRoy * 100).toFixed(2)}% vs reported ${(royRateE.value * 100).toFixed(2)}%.`,
            [...entryRefs(royRevE), frSalesE.ref, royRateE.ref],
            diff,
            frSalesE.ccy,
          );
        }
      }

      // 7. Restaurant-Level Four-Wall Unit Economics (RT86-01: supports split Occupancy + Other Operating Costs!)
      const foodOut = foodE ? expenseOutflow(foodE) : undefined;
      const laborOut = laborE ? expenseOutflow(laborE) : undefined;
      const occOut = occE ? expenseOutflow(occE) : undefined;
      const otherOpOut = otherOpE ? expenseOutflow(otherOpE) : undefined;
      const preOpenOut = preOpenE ? expenseOutflow(preOpenE) : undefined;
      const restRevBaseE = coSalesE && !coSalesInv && coSalesE.value > 0 ? coSalesE : !frUnitsE && !royRevE && totRevE && !totRevInv ? totRevE : undefined;

      if (foodE && restRevBaseE && foodPctE) {
        if (!hasCurrencyMismatch("Food & Paper Cost %", "PERCENT", [foodE, restRevBaseE])) {
          const expFp = foodOut! / restRevBaseE.value;
          const diff = foodPctE.value - expFp;
          pushCheck(
            "QSR_FOOD_PAPER_PCT_PROOF",
            `Food, Beverage & Paper Cost % Proof (${pc.label})`,
            expFp,
            foodPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Food & Paper (${formatQsrMoney(foodOut!, restRevBaseE.ccy)}) / Company Sales (${formatQsrMoney(restRevBaseE.value, restRevBaseE.ccy)}) = ${(expFp * 100).toFixed(2)}% vs reported ${(foodPctE.value * 100).toFixed(2)}%.`,
            [foodE.ref, restRevBaseE.ref, foodPctE.ref],
            diff,
            restRevBaseE.ccy,
          );
        }
      }
      if (laborE && restRevBaseE && laborPctE) {
        if (!hasCurrencyMismatch("Restaurant Labor Cost %", "PERCENT", [laborE, restRevBaseE])) {
          const expLb = laborOut! / restRevBaseE.value;
          const diff = laborPctE.value - expLb;
          pushCheck(
            "QSR_LABOR_PCT_PROOF",
            `Restaurant Labor & Benefits % Proof (${pc.label})`,
            expLb,
            laborPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Labor Cost (${formatQsrMoney(laborOut!, restRevBaseE.ccy)}) / Company Sales (${formatQsrMoney(restRevBaseE.value, restRevBaseE.ccy)}) = ${(expLb * 100).toFixed(2)}% vs reported ${(laborPctE.value * 100).toFixed(2)}%.`,
            [laborE.ref, restRevBaseE.ref, laborPctE.ref],
            diff,
            restRevBaseE.ccy,
          );
        }
      }
      if (occE && restRevBaseE && occPctE) {
        if (!hasCurrencyMismatch("Occupancy & Other Cost %", "PERCENT", [occE, restRevBaseE])) {
          const expOc = occOut! / restRevBaseE.value;
          const diff = occPctE.value - expOc;
          pushCheck(
            "QSR_OCCUPANCY_PCT_PROOF",
            `Occupancy & Other Operating Cost % Proof (${pc.label})`,
            expOc,
            occPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Occupancy & Other (${formatQsrMoney(occOut!, restRevBaseE.ccy)}) / Company Sales (${formatQsrMoney(restRevBaseE.value, restRevBaseE.ccy)}) = ${(expOc * 100).toFixed(2)}% vs reported ${(occPctE.value * 100).toFixed(2)}%.`,
            [occE.ref, restRevBaseE.ref, occPctE.ref],
            diff,
            restRevBaseE.ccy,
          );
        }
      }
      if (restRevBaseE && foodE && laborE && (occE || otherOpE) && restProfE) {
        const rpEntries = [
          restRevBaseE,
          foodE,
          laborE,
          ...(occE ? [occE] : []),
          ...(otherOpE ? [otherOpE] : []),
          ...(preOpenE ? [preOpenE] : []),
          restProfE,
        ];
        if (!hasCurrencyMismatch("Restaurant-Level Profit Bridge", "CURRENCY", rpEntries)) {
          const expNoPre = restRevBaseE.value - foodOut! - laborOut! - (occOut ?? 0) - (otherOpOut ?? 0);
          const expWithPre = preOpenOut !== undefined ? expNoPre - preOpenOut : undefined;
          const usePre = expWithPre !== undefined && Math.abs(restProfE.value - expWithPre) < Math.abs(restProfE.value - expNoPre);
          const expRp = usePre ? expWithPre! : expNoPre;
          const diff = restProfE.value - expRp;
          const tol = localMoneyTol(...rpEntries);
          const costDesc = [
            `Food (${formatQsrMoney(foodOut!, restProfE.ccy)})`,
            `Labor (${formatQsrMoney(laborOut!, restProfE.ccy)})`,
            ...(occOut !== undefined ? [`Occupancy (${formatQsrMoney(occOut, restProfE.ccy)})`] : []),
            ...(otherOpOut !== undefined ? [`Other Op (${formatQsrMoney(otherOpOut, restProfE.ccy)})`] : []),
            ...(usePre && preOpenOut !== undefined ? [`Pre-Opening (${formatQsrMoney(preOpenOut, restProfE.ccy)})`] : []),
          ].join(" − ");
          pushCheck(
            "QSR_RESTAURANT_PROFIT_PROOF",
            `Restaurant-Level Operating Profit Bridge (Sales − Food − Labor${occE ? " − Occupancy" : ""}${otherOpE ? " − Other Op" : ""}${usePre ? " − Pre-Opening" : ""}) (${pc.label})`,
            expRp,
            restProfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Company Sales (${formatQsrMoney(restRevBaseE.value, restProfE.ccy)}) − ${costDesc} = ${formatQsrMoney(expRp, restProfE.ccy)} vs reported ${formatQsrMoney(restProfE.value, restProfE.ccy)}.`,
            rpEntries.flatMap((e) => entryRefs(e)),
            diff,
            restProfE.ccy,
          );
        }
      }
      const sameWallCcy =
        restRevBaseE &&
        foodE &&
        laborE &&
        (occE || otherOpE) &&
        restRevBaseE.ccy === foodE.ccy &&
        foodE.ccy === laborE.ccy &&
        (!occE || occE.ccy === restRevBaseE.ccy) &&
        (!otherOpE || otherOpE.ccy === restRevBaseE.ccy);
      const effRestProfVal =
        restProfE?.value ??
        (sameWallCcy ? restRevBaseE!.value - foodOut! - laborOut! - (occOut ?? 0) - (otherOpOut ?? 0) : undefined);
      if (restRevBaseE && restMgnE && (restProfE || (foodE && laborE && (occE || otherOpE)))) {
        const rmEntries = [
          restRevBaseE,
          ...(restProfE ? [restProfE] : [foodE!, laborE!, ...(occE ? [occE] : []), ...(otherOpE ? [otherOpE] : [])]),
        ];
        if (!hasCurrencyMismatch("Restaurant-Level Margin", "PERCENT", rmEntries)) {
          const expRm = effRestProfVal! / restRevBaseE.value;
          const diff = restMgnE.value - expRm;
          pushCheck(
            "QSR_RESTAURANT_MARGIN_PROOF",
            `Restaurant-Level Operating Margin Proof (${pc.label})`,
            expRm,
            restMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Restaurant-Level Profit (${formatQsrMoney(effRestProfVal!, restRevBaseE.ccy)}) / Company Sales (${formatQsrMoney(restRevBaseE.value, restRevBaseE.ccy)}) = ${(expRm * 100).toFixed(2)}% vs reported ${(restMgnE.value * 100).toFixed(2)}%.`,
            [...rmEntries.flatMap((e) => entryRefs(e)), restMgnE.ref],
            diff,
            restRevBaseE.ccy,
          );
        }
      }

      // 8. G&A % of Systemwide Sales (or Revenue) & Adjusted EBITDA Margin %
      const gaOut = gaE ? expenseOutflow(gaE) : undefined;
      if (gaE && effSysSalesE && !sysSalesInv && gaSysPctE) {
        if (!hasCurrencyMismatch("G&A % of Systemwide Sales", "PERCENT", [gaE, effSysSalesE])) {
          const expGaSys = gaOut! / effSysSalesE.value;
          const diff = gaSysPctE.value - expGaSys;
          pushCheck(
            "QSR_GA_PCT_SYS_PROOF",
            `G&A % of Systemwide Sales Proof (${pc.label})`,
            expGaSys,
            gaSysPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `G&A Expense (${formatQsrMoney(gaOut!, effSysSalesE.ccy)}) / Systemwide Sales (${formatQsrMoney(effSysSalesE.value, effSysSalesE.ccy)}) = ${(expGaSys * 100).toFixed(2)}% vs reported ${(gaSysPctE.value * 100).toFixed(2)}%.`,
            [gaE.ref, effSysSalesE.ref, gaSysPctE.ref],
            diff,
            effSysSalesE.ccy,
          );
        }
      }
      if (gaE && totRevE && !totRevInv && gaRevPctE) {
        if (!hasCurrencyMismatch("G&A % of Revenue", "PERCENT", [gaE, totRevE])) {
          const expGaRev = gaOut! / totRevE.value;
          const diff = gaRevPctE.value - expGaRev;
          pushCheck(
            "QSR_GA_PCT_REV_PROOF",
            `G&A % of Consolidated Revenue Proof (${pc.label})`,
            expGaRev,
            gaRevPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `G&A Expense (${formatQsrMoney(gaOut!, totRevE.ccy)}) / Total Revenue (${formatQsrMoney(totRevE.value, totRevE.ccy)}) = ${(expGaRev * 100).toFixed(2)}% vs reported ${(gaRevPctE.value * 100).toFixed(2)}%.`,
            [gaE.ref, totRevE.ref, gaRevPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (ebitdaE && totRevE && !totRevInv && ebitdaMgnE) {
        if (!hasCurrencyMismatch("Adjusted EBITDA Margin", "PERCENT", [ebitdaE, totRevE])) {
          const expEm = ebitdaE.value / totRevE.value;
          const diff = ebitdaMgnE.value - expEm;
          pushCheck(
            "QSR_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin Proof (${pc.label})`,
            expEm,
            ebitdaMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Adjusted EBITDA (${formatQsrMoney(ebitdaE.value, totRevE.ccy)}) / Total Revenue (${formatQsrMoney(totRevE.value, totRevE.ccy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 9. FCF Bridge, FCF Conversion, Net Debt Bridge & Net Leverage
      if (ocfE && capexE && fcfE) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "QSR_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatQsrMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatQsrMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatQsrMoney(expFcf, fcfE.ccy)} vs FCF ${formatQsrMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, capexE.ref, fcfE.ref],
            diff,
            fcfE.ccy,
          );
        }
      }
      const effFcfE =
        fcfE ??
        (ocfE && capexE && ocfE.ccy === capexE.ccy
          ? { value: ocfE.value - Math.abs(capexE.value), ref: ocfE.ref, priority: ocfE.priority, scale: ocfE.scale, ccy: ocfE.ccy }
          : undefined);
      if (effFcfE && ebitdaE && ebitdaE.value > 0 && fcfConvE) {
        const fcEntries = [...(fcfE ? [fcfE] : [ocfE!, capexE!]), ebitdaE];
        if (!hasCurrencyMismatch("FCF Conversion", "PERCENT", fcEntries)) {
          const expFc = effFcfE.value / ebitdaE.value;
          const diff = fcfConvE.value - expFc;
          pushCheck(
            "QSR_FCF_CONVERSION_PROOF",
            `Free Cash Flow Conversion Proof (FCF ÷ Adj. EBITDA) (${pc.label})`,
            expFc,
            fcfConvE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `FCF (${formatQsrMoney(effFcfE.value, ebitdaE.ccy)}) / Adj. EBITDA (${formatQsrMoney(ebitdaE.value, ebitdaE.ccy)}) = ${(expFc * 100).toFixed(2)}% vs reported ${(fcfConvE.value * 100).toFixed(2)}%.`,
            [...fcEntries.map((e) => e.ref), fcfConvE.ref],
            diff,
            ebitdaE.ccy,
          );
        }
      }
      if (debtE && !debtInv && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "QSR_NET_DEBT_PROOF",
            `Net Debt Bridge Proof (Total Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatQsrMoney(debtE.value, netDebtE.ccy)}) − Cash (${formatQsrMoney(cashE.value, netDebtE.ccy)}) = ${formatQsrMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatQsrMoney(netDebtE.value, netDebtE.ccy)}.`,
            [debtE.ref, cashE.ref, netDebtE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }
      const effNetDebtE =
        netDebtE ??
        (debtE && !debtInv && cashE && !cashInv && debtE.ccy === cashE.ccy
          ? { value: debtE.value - cashE.value, ref: debtE.ref, priority: debtE.priority, scale: debtE.scale, ccy: debtE.ccy }
          : undefined);
      if (!isAmbiguousYtd && effNetDebtE && ebitdaE && ebitdaE.value > 0 && netLevE) {
        const nlEntries = [...(netDebtE ? [netDebtE] : [debtE!, cashE!]), ebitdaE];
        if (!hasCurrencyMismatch("Net Leverage", "MULTIPLE", nlEntries)) {
          const expNl = effNetDebtE.value / (ebitdaE.value * annFactor);
          const diff = netLevE.value - expNl;
          const levTol = Math.max(0.05, 0.015 * Math.abs(expNl));
          pushCheck(
            "QSR_NET_LEVERAGE_PROOF",
            `Net Leverage Proof (Net Debt ÷ Annualized Adj. EBITDA) (${pc.label})`,
            expNl,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= levTol ? "PASS" : "FAIL",
            `Net Debt (${formatQsrMoney(effNetDebtE.value, ebitdaE.ccy)}) / Annualized Adj. EBITDA (${formatQsrMoney(ebitdaE.value * annFactor, ebitdaE.ccy)}) = ${expNl.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [...nlEntries.map((e) => e.ref), netLevE.ref],
            diff,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      if (compSalesE && compSalesE.value < 0) {
        pushCheck(
          "QSR_WATCH_NEG_COMP_SALES",
          `Negative Same-Store Sales Watch (< 0.0%) (${pc.label})`,
          ">= 0.00%",
          compSalesE.value,
          "PERCENT",
          "WARNING",
          `Comparable / same-store sales (${(compSalesE.value * 100).toFixed(1)}%) turned negative — monitor guest traffic and menu price elasticity.`,
          [compSalesE.ref],
        );
      }
      if (compTrafE && compTrafE.value < 0) {
        pushCheck(
          "QSR_WATCH_NEG_COMP_TRAFFIC",
          `Negative Comparable Guest Traffic Watch (< 0.0%) (${pc.label})`,
          ">= 0.00%",
          compTrafE.value,
          "PERCENT",
          "WARNING",
          `Comparable guest traffic (${(compTrafE.value * 100).toFixed(1)}%) declined — menu price hikes masking underlying transaction attrition.`,
          [compTrafE.ref],
        );
      }

      const repRestMgn = restMgnE?.value;
      // RT86-06: Guard currency match between restProfE and restRevBaseE before computing compRestMgn!
      const compRestMgn =
        effRestProfVal !== undefined &&
        restRevBaseE &&
        (!restProfE || restProfE.ccy === restRevBaseE.ccy)
          ? effRestProfVal / restRevBaseE.value
          : undefined;
      const effRestMgn = repRestMgn ?? compRestMgn;
      const watchRestMgn = repRestMgn !== undefined && compRestMgn !== undefined ? Math.min(repRestMgn, compRestMgn) : effRestMgn;
      if (watchRestMgn !== undefined && watchRestMgn < 0.15) {
        const refs = compRestMgn !== undefined && (repRestMgn === undefined || compRestMgn < repRestMgn)
          ? [...(restMgnE ? [restMgnE.ref] : []), ...(restProfE ? [restProfE.ref] : [foodE!.ref, laborE!.ref, ...(occE ? [occE.ref] : []), ...(otherOpE ? [otherOpE.ref] : [])]), restRevBaseE!.ref]
          : [restMgnE!.ref];
        pushCheck(
          "QSR_WATCH_LOW_REST_MARGIN",
          `Compressed Restaurant-Level Margin Watch (< 15.0%) (${pc.label})`,
          ">= 15.00%",
          watchRestMgn,
          "PERCENT",
          "WARNING",
          `Restaurant-level operating margin (${(watchRestMgn * 100).toFixed(1)}%) is below 15.0% — watch commodity inflation, wage pressure, and four-wall unit payback.`,
          refs,
        );
      }

      const effFoodPct = foodPctE?.value ?? (foodE && restRevBaseE && foodE.ccy === restRevBaseE.ccy ? foodOut! / restRevBaseE.value : undefined);
      const effLaborPct = laborPctE?.value ?? (laborE && restRevBaseE && laborE.ccy === restRevBaseE.ccy ? laborOut! / restRevBaseE.value : undefined);
      const effPrimePct = effFoodPct !== undefined && effLaborPct !== undefined ? effFoodPct + effLaborPct : undefined;
      const primeThreshold = isCasualSteakhousePeer ? 0.68 : 0.65;
      if (effPrimePct !== undefined && effPrimePct > primeThreshold) {
        const refs = [
          ...(foodPctE ? [foodPctE.ref] : foodE ? [foodE.ref] : []),
          ...(laborPctE ? [laborPctE.ref] : laborE ? [laborE.ref] : []),
          ...(restRevBaseE && (!foodPctE || !laborPctE) ? [restRevBaseE.ref] : []),
        ];
        const primePctStr = `${(primeThreshold * 100).toFixed(1)}%`;
        pushCheck(
          "QSR_WATCH_HIGH_PRIME_COST",
          `Elevated Restaurant Prime Cost Watch (Food + Labor > ${primePctStr}) (${pc.label})`,
          `<= ${(primeThreshold * 100).toFixed(2)}%`,
          effPrimePct,
          "PERCENT",
          "WARNING",
          `Prime Cost (Food ${(effFoodPct! * 100).toFixed(1)}% + Labor ${(effLaborPct! * 100).toFixed(1)}% = ${(effPrimePct * 100).toFixed(1)}%) exceeds ${primePctStr} of sales — severe four-wall margin compression risk.`,
          refs,
        );
      }

      const effFrMixPct = frMixE && !frMixInv ? frMixE.value : frUnitsE && !frUnitsInv && effEndUnitsE && effEndUnitsE.value > 0 ? frUnitsE.value / effEndUnitsE.value : undefined;
      const isHeavilyFranchised = effFrMixPct !== undefined ? effFrMixPct >= 0.75 : isKnownFranchisedQsrBanner;
      const levThreshold = isHeavilyFranchised ? 4.5 : 3.5;
      const repLev = netLevE?.value;
      const compLev = !isAmbiguousYtd && effNetDebtE && ebitdaE && ebitdaE.value > 0 && effNetDebtE.ccy === ebitdaE.ccy ? effNetDebtE.value / (ebitdaE.value * annFactor) : undefined;
      const effLev = repLev ?? compLev;
      const watchLev = repLev !== undefined && compLev !== undefined ? Math.max(repLev, compLev) : effLev;
      if (watchLev !== undefined && watchLev > levThreshold) {
        const refs = compLev !== undefined && (repLev === undefined || compLev > repLev)
          ? [...(netLevE ? [netLevE.ref] : []), ...(netDebtE ? [netDebtE.ref] : [debtE!.ref, cashE!.ref]), ebitdaE!.ref]
          : [netLevE!.ref];
        pushCheck(
          "QSR_WATCH_HIGH_NET_LEVERAGE",
          `Elevated Net Leverage Watch (> ${levThreshold.toFixed(1)}x) (${pc.label})`,
          `<= ${levThreshold.toFixed(2)}x`,
          watchLev,
          "MULTIPLE",
          "WARNING",
          `Net Leverage (${watchLev.toFixed(2)}x) exceeds ${levThreshold.toFixed(1)}x ${isHeavilyFranchised ? "franchised QSR whole-business securitization" : "company-operated restaurant"} threshold.`,
          refs,
        );
      }

      const effAuv = auvE?.value ?? (!isAmbiguousYtd && auvSalesE && auvUnitsEnd && auvUnitsEnd.value > 0 ? (auvSalesE.value * annFactor) / auvUnitsEnd.value : undefined);
      const effRoyRate = royRateE && !royRateInv ? royRateE.value : royRevE && frSalesE && frSalesE.value > 0 && royRevE.ccy === frSalesE.ccy ? royRevE.value / frSalesE.value : undefined;
      const effEbitdaMgn = ebitdaMgnE?.value ?? (ebitdaE && totRevE && !totRevInv && ebitdaE.ccy === totRevE.ccy ? ebitdaE.value / totRevE.value : undefined);
      const effFcfConv = fcfConvE?.value ?? (effFcfE && ebitdaE && ebitdaE.value > 0 && effFcfE.ccy === ebitdaE.ccy ? effFcfE.value / ebitdaE.value : undefined);

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        begUnits: begUnitsE?.value,
        unitOpenings: openUnitsE?.value,
        unitClosures: closeUnitsE?.value,
        unitNetOther: otherUnitsE?.value,
        endUnits: effEndUnitsE?.value,
        companyUnits: coUnitsE?.value,
        franchisedUnits: frUnitsE?.value,
        franchisedMixPct: effFrMixPct,
        companySales: coSalesE?.value,
        companySalesCcy: coSalesE?.ccy,
        franchiseeSales: frSalesE?.value,
        franchiseeSalesCcy: frSalesE?.ccy,
        systemwideSales: effSysSalesE?.value,
        systemwideSalesCcy: effSysSalesE?.ccy,
        auv: effAuv,
        auvCcy: auvE?.ccy ?? auvSalesE?.ccy,
        compSalesPct: compSalesE?.value,
        compTrafficPct: compTrafE?.value,
        compTicketPct: compTickE?.value,
        compMixPct: compMixE?.value,
        franchiseRoyaltyRev: royRevE?.value,
        franchiseRoyaltyRevCcy: royRevE?.ccy,
        supplyChainRev: supChainE?.value,
        adFundOtherRev: adOtherE?.value,
        adFundOtherRevCcy: adOtherE?.ccy,
        channelDevOtherRev: chanDevE?.value,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        royaltyRatePct: effRoyRate,
        foodPaperCost: foodE?.value,
        foodPaperCostCcy: foodE?.ccy,
        foodPaperPct: effFoodPct,
        laborCost: laborE?.value,
        laborCostCcy: laborE?.ccy,
        laborPct: effLaborPct,
        occupancyOtherCost: occE?.value,
        occupancyOtherCostCcy: occE?.ccy,
        occupancyOtherPct: occPctE?.value,
        otherOpCost: otherOpE?.value,
        preOpeningCost: preOpenE?.value,
        restaurantProfit: effRestProfVal,
        restaurantProfitCcy: restProfE?.ccy ?? restRevBaseE?.ccy,
        restaurantMarginPct: effRestMgn,
        primeCostPct: effPrimePct,
        gaExpense: gaE?.value,
        gaExpenseCcy: gaE?.ccy,
        gaOutflow: gaOut,
        gaPctSystemwide: gaSysPctE?.value,
        gaPctRevenue: gaRevPctE?.value,
        adjEbitda: ebitdaE?.value,
        adjEbitdaCcy: ebitdaE?.ccy,
        adjEbitdaMarginPct: effEbitdaMgn,
        ocf: ocfE?.value,
        ocfCcy: ocfE?.ccy,
        capex: capexE?.value,
        capexCcy: capexE?.ccy,
        fcf: effFcfE?.value,
        fcfCcy: effFcfE?.ccy,
        fcfConversionPct: effFcfConv,
        totalDebt: debtE?.value,
        totalDebtCcy: debtE?.ccy,
        cashEquiv: cashE?.value,
        cashEquivCcy: cashE?.ccy,
        netDebt: effNetDebtE?.value,
        netDebtCcy: effNetDebtE?.ccy,
        netLeverageX: effLev,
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

  const overallStatus: QsrAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof QsrPeriodSchedule>(k: K): QsrPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const sysRow = pickLatest("systemwideSales");
  const auvRow = pickLatest("auv");
  const revRow = pickLatest("totalRevenue");
  const fcfRow = pickLatest("fcf");
  const ndRow = pickLatest("netDebt");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Restaurants, QSR, Franchise Systems & Foodservice Chains",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestEndUnits: pickLatest("endUnits")?.endUnits,
      latestFranchisedMixPct: pickLatest("franchisedMixPct")?.franchisedMixPct,
      latestSystemwideSales: sysRow?.systemwideSales,
      latestSystemwideSalesCurrency: sysRow?.systemwideSalesCcy ?? sysRow?.currency,
      latestAuv: auvRow?.auv,
      latestAuvCurrency: auvRow?.auvCcy ?? auvRow?.currency,
      latestCompSalesPct: pickLatest("compSalesPct")?.compSalesPct,
      latestCompTrafficPct: pickLatest("compTrafficPct")?.compTrafficPct,
      latestTotalRevenue: revRow?.totalRevenue,
      latestTotalRevenueCurrency: revRow?.totalRevenueCcy ?? revRow?.currency,
      latestRoyaltyRatePct: pickLatest("royaltyRatePct")?.royaltyRatePct,
      latestRestaurantMarginPct: pickLatest("restaurantMarginPct")?.restaurantMarginPct,
      latestPrimeCostPct: pickLatest("primeCostPct")?.primeCostPct,
      latestAdjEbitdaMarginPct: pickLatest("adjEbitdaMarginPct")?.adjEbitdaMarginPct,
      latestFcf: fcfRow?.fcf,
      latestFcfCurrency: fcfRow?.fcfCcy ?? fcfRow?.currency,
      latestNetDebt: ndRow?.netDebt,
      latestNetDebtCurrency: ndRow?.netDebtCcy ?? ndRow?.currency,
      latestNetLeverageX: pickLatest("netLeverageX")?.netLeverageX,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildRestaurantQsrAuditMemoMarkdown(
  report: QsrAuditReport,
  meta?: EngagementMetadata,
): string {
  const esc = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF]/g, "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/`/g, "\\`")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
  const fmtVal = (v: number | string, u: QsrCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "UNITS") return `${Math.round(v).toLocaleString("en-US")} units`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    return formatQsrMoney(v, ccy);
  };
  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Restaurants, QSR, Franchise Systems & Foodservice Chains Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestEndUnits !== undefined) lines.push(`- **Systemwide Units:** ${Math.round(m.latestEndUnits).toLocaleString("en-US")}`);
  if (m.latestFranchisedMixPct !== undefined) lines.push(`- **Franchised Unit Mix:** ${(m.latestFranchisedMixPct * 100).toFixed(1)}%`);
  if (m.latestSystemwideSales !== undefined) lines.push(`- **Systemwide Sales:** ${formatQsrMoney(m.latestSystemwideSales, m.latestSystemwideSalesCurrency ?? mCcy)}`);
  if (m.latestAuv !== undefined) lines.push(`- **Average Unit Volume (AUV):** ${formatQsrMoney(m.latestAuv, m.latestAuvCurrency ?? mCcy)}`);
  if (m.latestCompSalesPct !== undefined) lines.push(`- **Same-Store Sales Growth:** ${(m.latestCompSalesPct * 100).toFixed(1)}%`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Consolidated Revenue:** ${formatQsrMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? mCcy)}`);
  if (m.latestRoyaltyRatePct !== undefined) lines.push(`- **Effective Royalty Rate:** ${(m.latestRoyaltyRatePct * 100).toFixed(2)}%`);
  if (m.latestRestaurantMarginPct !== undefined) lines.push(`- **Restaurant-Level Margin:** ${(m.latestRestaurantMarginPct * 100).toFixed(1)}%`);
  if (m.latestPrimeCostPct !== undefined) lines.push(`- **Prime Cost (Food + Labor):** ${(m.latestPrimeCostPct * 100).toFixed(1)}%`);
  if (m.latestAdjEbitdaMarginPct !== undefined) lines.push(`- **Adjusted EBITDA Margin:** ${(m.latestAdjEbitdaMarginPct * 100).toFixed(1)}%`);
  if (m.latestFcf !== undefined) lines.push(`- **Free Cash Flow:** ${formatQsrMoney(m.latestFcf, m.latestFcfCurrency ?? mCcy)}`);
  if (m.latestNetLeverageX !== undefined) lines.push(`- **Net Leverage:** ${m.latestNetLeverageX.toFixed(2)}x`);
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

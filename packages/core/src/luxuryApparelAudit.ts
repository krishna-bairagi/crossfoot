import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";

export type LuxCheckStatus = "PASS" | "WARNING" | "FAIL";
export type LuxCheckUnit = "CURRENCY" | "PERCENT" | "STORES" | "SQFT" | "PER_SQFT" | "DAYS" | "TURNS";

export interface LuxCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface LuxAuditCheck {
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
  unit: LuxCheckUnit;
  status: LuxCheckStatus;
  detail: string;
  refs: LuxCellRef[];
}

export interface LuxPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  begStores?: number;
  storeOpenings?: number;
  storeClosures?: number;
  storeNetOther?: number;
  endStores?: number;
  totalSqFt?: number;
  areaUnit?: "SQFT" | "SQM";
  salesPerSqFt?: number;
  salesPerSqFtCcy?: string;
  salesPerStore?: number;
  salesPerStoreCcy?: string;
  compSalesGrowthPct?: number;
  retailRev?: number;
  retailRevCcy?: string;
  ecomRev?: number;
  ecomRevCcy?: string;
  dtcRev?: number;
  dtcRevCcy?: string;
  wholesaleRev?: number;
  wholesaleRevCcy?: string;
  licensingRev?: number;
  licensingRevCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  dtcSharePct?: number;
  ecomSharePct?: number;
  americasRev?: number;
  emeaRev?: number;
  apacRev?: number;
  greaterChinaRev?: number;
  japanRowRev?: number;
  otherGeoRev?: number;
  cogs?: number;
  cogsCcy?: string;
  grossProfit?: number;
  grossProfitCcy?: string;
  grossMarginPct?: number;
  marketingExp?: number;
  marketingExpCcy?: string;
  marketingPct?: number;
  sgaExpense?: number;
  sgaExpenseCcy?: string;
  sgaOutflow?: number;
  sgaPct?: number;
  daExpense?: number;
  otherOpex?: number;
  ebit?: number;
  ebitCcy?: string;
  ebitMarginPct?: number;
  inventory?: number;
  inventoryCcy?: string;
  invTurnover?: number;
  dioDays?: number;
  ocf?: number;
  ocfCcy?: string;
  capex?: number;
  capexCcy?: string;
  fcf?: number;
  fcfCcy?: string;
  fcfMarginPct?: number;
  totalDebt?: number;
  totalDebtCcy?: string;
  cashEquiv?: number;
  cashEquivCcy?: string;
  netDebt?: number;
  netDebtCcy?: string;
  moneyTol: number;
}

export interface LuxAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndStores?: number;
  latestSalesPerSqFt?: number;
  latestSalesPerSqFtCurrency?: string;
  latestAreaUnit?: "SQFT" | "SQM";
  latestCompSalesGrowthPct?: number;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestDtcSharePct?: number;
  latestEcomSharePct?: number;
  latestGrossMarginPct?: number;
  latestEbitMarginPct?: number;
  latestDioDays?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestCurrency: string;
}

export interface LuxAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LuxAuditMetrics;
  schedule: LuxPeriodSchedule[];
  checks: LuxAuditCheck[];
  warnings: string[];
}

export interface LuxAuditOptions {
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

export function formatLuxMoney(v: number, currency = "USD"): string {
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const sym = currencySymbol(currency);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

export function formatLuxPerSqFt(v: number, currency = "USD", areaUnit: "SQFT" | "SQM" = "SQFT"): string {
  const sign = v < 0 ? "-" : "";
  const sym = currencySymbol(currency);
  const suffix = areaUnit === "SQM" ? "/sqm" : "/sqft";
  return `${sign}${sym}${Math.abs(v).toLocaleString("en-US", { maximumFractionDigits: 0 })}${suffix}`;
}

export function formatLuxSqFt(v: number, areaUnit: "SQFT" | "SQM" = "SQFT"): string {
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const suffix = areaUnit === "SQM" ? "m²" : "sqft";
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M ${suffix}`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K ${suffix}`;
  return `${sign}${abs.toFixed(0)} ${suffix}`;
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
      .replace(/\/\s*(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2|store|boutique)\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/[$€£¥₹₩]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1");
    s = s.replace(/(?<=[\dKkMmBb])\s*(?:[x×]|stores?|boutiques?|sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2|days?|turns?)\s*$/i, "").replace(/[%\s]/g, "");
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
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferSqFtScaleFromText(label: string): number {
  if (/\(\s*(?:in\s+)?(?:millions?(?:\s+of)?(?:\s*(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2))?|M\s*(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2)|MM\s*(?:sqft|sqm))\s*\)|\bin\s+millions?(?:\s+of)?(?:\s+(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2))?\b/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?(?:\s+of)?(?:\s*(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2))?|K\s*(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2)|'?000s?(?:\s*(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2))?)\s*\)|\bin\s+(?:thousands?(?:\s+of)?|'?000s?)(?:\s*(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2))?\b/i.test(label)) return 1e3;
  return 1;
}

function inferCountScaleFromText(label: string): number {
  if (/\(\s*(?:in\s+)?(?:millions?(?:\s+of)?(?:\s*(?:stores?|boutiques?))?|M\s*(?:stores?|boutiques?))\s*\)/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?(?:\s+of)?(?:\s*(?:stores?|boutiques?))?|K\s*(?:stores?|boutiques?)|'?000s?(?:\s*(?:stores?|boutiques?))?)\s*\)/i.test(label)) return 1e3;
  return 1;
}

function inferAreaUnitFromText(label: string): "SQFT" | "SQM" | undefined {
  if (/(?:m²|\bm2\b|\bsq\.?\s*m\.?\b|\bsqm\b|\bsquare\s+met(?:er|re)s?\b)/i.test(label)) return "SQM";
  if (/(?:\bsq\.?\s*ft\.?\b|\bsqft\b|\bsquare\s+f(?:oo|ee)t\b)/i.test(label)) return "SQFT";
  return undefined;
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
  const mNum = s.match(/\b(3|6|9|12)M\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (mNum) {
    const m = Number(mNum[1]);
    const yRaw = Number(mNum[2]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    if (m === 12) return { kind: "FY", year, sub: 0, months: 12 };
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
  const fySlashFull = s.match(/\b(?:FY\s*)?((?:19|20)\d{2})\/(\d{2})\b/i);
  if (fySlashFull) {
    const yStart = Number(fySlashFull[1]);
    const century = Math.floor(yStart / 100) * 100;
    const endTwo = Number(fySlashFull[2]);
    const yEnd = endTwo < yStart % 100 ? century + 100 + endTwo : century + endTwo;
    return { kind: "FY", year: yEnd, sub: 0, months: 12 };
  }
  const fySlash = s.match(/\bFY\s*['’]?(\d{2})\/(\d{2})\b/i);
  if (fySlash) return { kind: "FY", year: 2000 + Number(fySlash[2]), sub: 0, months: 12 };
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

type LuxKey =
  | "BEG_STORES"
  | "STORE_OPENINGS"
  | "STORE_CLOSURES"
  | "STORE_NET_OTHER"
  | "END_STORES"
  | "TOTAL_SQFT"
  | "SALES_PER_SQFT"
  | "SALES_PER_STORE"
  | "COMP_SALES_GROWTH_PCT"
  | "RETAIL_REV"
  | "ECOM_REV"
  | "DTC_REV"
  | "WHOLESALE_REV"
  | "LICENSING_REV"
  | "TOTAL_REVENUE"
  | "DTC_SHARE_PCT"
  | "ECOM_SHARE_PCT"
  | "AMERICAS_REV"
  | "EMEA_REV"
  | "APAC_REV"
  | "GREATER_CHINA_REV"
  | "JAPAN_ROW_REV"
  | "OTHER_GEO_REV"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "MARKETING_EXP"
  | "MARKETING_PCT"
  | "SGA_EXPENSE"
  | "SGA_PCT"
  | "DA_EXPENSE"
  | "OTHER_OPEX"
  | "EBIT"
  | "EBIT_MARGIN_PCT"
  | "INVENTORY"
  | "INV_TURNOVER"
  | "DIO_DAYS"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_MARGIN_PCT"
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT";

interface ClassifiedLuxRow {
  key: LuxKey;
  priority: number;
}

function classifyLuxRow(rawLabel: string): ClassifiedLuxRow | null {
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
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:dollars?|euros?)\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|stores?|boutiques?|M\s*(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2)|K\s*(?:sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2)|sq\.?\s*ft\.?|sqft|sq\.?\s*m\.?|sqm|m²|m2|days?|turns?|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();
  const isSubSegmentModifier = /\b(?:retail|wholesale|digital|e[- ]?commerce|outlet|store|boutique|americas|emea|apac|china|europe|japan)\b/i.test(lClean);

  // 1. Productivity, Comp Sales, Percentages, Turns & DIO
  if (/\b(?:(?:comparable|comp|same[- ]store|organic\s+brand)\s+(?:store\s+|retail\s+)?sales?\s+(?:growth|change)|comparable\s+sales?\s*(?:%|growth)?)\b/i.test(lClean) && !hasLargeMoneyScaleMarker) {
    return { key: "COMP_SALES_GROWTH_PCT", priority: prio };
  }
  if (/(?:\b(?:(?:retail\s+|boutique\s+)?(?:store\s+|boutique\s+)?sales?|revenue)\s*(?:per|\/)\s*(?:sq\.?\s*ft\.?|sqft|square\s+foot|sq\.?\s*m\.?|sqm|square\s+met(?:er|re)|m²|m2))/i.test(l) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "SALES_PER_SQFT", priority: prio };
  }
  if (/\b(?:(?:average\s+|avg\.?\s+)?(?:retail\s+|boutique\s+)?(?:store\s+|boutique\s+)?sales?\s*(?:per|\/)\s*(?:store|boutique)|revenue\s*(?:per|\/)\s*(?:store|boutique))\b/i.test(l) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "SALES_PER_STORE", priority: prio };
  }
  if (/\b(?:(?:dtc|direct[- ]to[- ]consumer)\s+(?:penetration|share|mix|%|pct|as\s+%\s+of\s+(?:rev|sales)))\b/i.test(l) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "DTC_SHARE_PCT", priority: prio };
  }
  if (/\b(?:(?:e[- ]?commerce|digital|online)\s+(?:penetration|share|mix|%|pct|as\s+%\s+of\s+(?:rev|sales)))\b/i.test(l) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "ECOM_SHARE_PCT", priority: prio };
  }
  if (/\b(?:gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "GROSS_PROFIT", priority: isSubSegmentModifier ? 1 : prio };
  }
  if (/\b(?:gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "GROSS_MARGIN_PCT", priority: isSubSegmentModifier ? 1 : prio };
  }
  if (/\b(?:(?:marketing|advertising|a&p|demand\s+creation)\s+(?:intensity|%|pct|ratio|as\s+%\s+of\s+(?:rev|sales)))\b/i.test(l) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "MARKETING_PCT", priority: isSubSegmentModifier ? 1 : prio };
  }
  if (/\b(?:sg&a|selling(?:,?\s+general)?\s+and\s+administrative)\b/i.test(lClean) && (hasPctMarker || /\b(?:ratio|as\s+%\s+of)\b/i.test(l)) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "SGA_PCT", priority: prio };
  }
  if (/\b(?:(?:operating|ebit|recurring\s+operating)\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "EBIT_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:fcf\s+margin|free\s+cash\s+flow\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FCF_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:inventory\s+turnover(?:\s+ratio)?|inventory\s+turns?)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "INV_TURNOVER", priority: prio };
  }
  if (/\b(?:days?\s+inventory\s+outstanding|\bdio\b|days?\s+in\s+inventory)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "DIO_DAYS", priority: prio };
  }

  // 2. Boutique / Store Count Rollforward & Square Footage / Floor Area
  const isStoreCostLine = /\b(?:costs?|expenses?|fees?|spend|pre[- ]opening|impairment|charges?)\b/i.test(lClean);
  if (/\b(?:beginning|opening|beg\.?)\s+(?:retail\s+|brand\s+|directly\s+operated\s+)?(?:stores?|boutiques?|dos)\b/i.test(lClean) && !isStoreCostLine && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "BEG_STORES", priority: prio };
  }
  if (/\b(?:(?:new\s+)?(?:store|boutique)\s+openings?|stores?\s+opened|boutiques?\s+opened)\b/i.test(lClean) && !isStoreCostLine && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "STORE_OPENINGS", priority: prio };
  }
  if (/\b(?:(?:store|boutique)\s+closures?|stores?\s+closed|boutiques?\s+closed)\b/i.test(lClean) && !isStoreCostLine && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "STORE_CLOSURES", priority: prio };
  }
  if (/\b(?:(?:stores?|boutiques?)\s+(?:acquired|disposed|transferred|converted|relocated)|(?:store|boutique)\s+(?:acquisitions?|dispositions?|transfers?|conversions?|relocations?|net\s+other)|net\s+(?:store|boutique)\s+(?:acquisitions?|transfers?|conversions?))\b/i.test(lClean) && !isStoreCostLine && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "STORE_NET_OTHER", priority: prio };
  }
  if (/\b(?:(?:ending|end\.?|total|directly\s+operated)\s+(?:retail\s+|brand\s+)?(?:stores?|boutiques?)|boutique\s+count|store\s+count)\b/i.test(lClean) && !isStoreCostLine && !/\b(?:beginning|opening|beg\.?|openings?|closures?|per\s+store|per\s+boutique)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "END_STORES", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (/\b(?:(?:total|gross|retail|selling)\s+(?:retail\s+)?(?:square\s+footage|sq\.?\s*ft\.?|sqft|square\s+met(?:er|re)s?|sq\.?\s*m\.?|sqm|floor\s+space|selling\s+(?:area|space)|sales\s+area|\bgla\b)|(?:selling|sales)\s+(?:area|space)|gross\s+leasable\s+area)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !/(?:per|\/)\s*(?:sq|ft|m²|m2|sqm)\b/i.test(l) && !isGrowthOrChange) {
    return { key: "TOTAL_SQFT", priority: prio };
  }

  // 3. COGS (matched before revenue!)
  if (/\b(?:cost\s+of\s+(?:sales?|revenues?|goods\s+sold|products?\s+sold)|\bcogs\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "COGS", priority: isNonGaap ? 1 : isTotal ? 3 : 2 };
  }

  // 4. Channel & Geographic Revenue Mix + Total Brand Revenue
  const isNonRevGuard = /\b(?:cost\s+of|deferred|unearned|profit|margin|income|ebit|expense|sg&a|marketing|inventory|per\s+sq|per\s+store|per\s+boutique)\b/i.test(lClean);
  if (!isNonRevGuard && !hasPctMarker && !isGrowthOrChange) {
    if (
      /\b(?:total\s+(?:brand\s+|group\s+|consolidated\s+)?(?:revenues?|net\s+sales)|consolidated\s+(?:revenues?|net\s+sales)|^net\s+(?:sales|revenues?)$|^total\s+revenues?$|^revenues?$)\b/i.test(lClean) &&
      !/\b(?:retail|boutique|e[- ]?commerce|digital|dtc|direct|wholesale|licensing|franchise|concessions?|americas|united\s+states|europe|emea|emeia|asia|apac|china|japan)\b/i.test(l)
    ) {
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
    if (/\b(?:(?:direct[- ]to[- ]consumer|\bdtc\b|nike\s+direct|brand\s+direct)(?:\s+(?:revenues?|net\s+sales|sales))?)\b/i.test(lClean)) {
      return { key: "DTC_REV", priority: prio };
    }
    if (/\b(?:(?:brick[- ]and[- ]mortar\s+|owned\s+|boutique\s+|brand\s+|company[- ]operated\s+)?retail\s+(?:store\s+)?(?:revenues?|net\s+sales|sales)|(?:in[- ]store|store|boutique|company[- ]operated\s+stores?)\s+(?:revenues?|net\s+sales|sales))\b/i.test(lClean)) {
      return { key: "RETAIL_REV", priority: prio };
    }
    if (/\b(?:(?:e[- ]?commerce|digital|online)\s+(?:revenues?|net\s+sales|sales))\b/i.test(lClean)) {
      return { key: "ECOM_REV", priority: prio };
    }
    if (/\b(?:wholesale(?:\s+(?:revenues?|net\s+sales|sales))?)\b/i.test(lClean)) {
      return { key: "WHOLESALE_REV", priority: prio };
    }
    if (/\b(?:(?:licensing|royalty|other\s+brand|franchise|concessions?|global\s+brand\s+divisions?|selective\s+retailing|wines?\s*(?:and|&)\s*spirits?|other\s+channel)(?:\s+(?:revenues?|net\s+sales|sales))?)\b/i.test(lClean)) {
      return { key: "LICENSING_REV", priority: prio };
    }
    if (/\b(?:(?:americas|north\s+america|united\s+states|\bu\.?s\.?\b)(?:\s+(?:revenues?|net\s+sales|sales))?)\b/i.test(lClean) && !/\b(?:latin\s+america)\b/i.test(lClean)) {
      return { key: "AMERICAS_REV", priority: prio };
    }
    if (/\b(?:(?:emea|emeia|europe(?:,?\s*middle\s+east\s*(?:and|&)\s*africa)?)(?:\s+(?:revenues?|net\s+sales|sales))?)\b/i.test(lClean)) {
      return { key: "EMEA_REV", priority: prio };
    }
    if (/\b(?:(?:greater\s+china|mainland\s+china|china)(?:\s+(?:revenues?|net\s+sales|sales))?)\b/i.test(lClean)) {
      return { key: "GREATER_CHINA_REV", priority: prio };
    }
    if (/\b(?:(?:apac|asia[- ]pacific(?:\s*(?:and|&)\s*latin\s+america)?|asia\s+ex[- ]japan|\ba\.?p\.?l\.?a\.?\b)(?:\s+(?:revenues?|net\s+sales|sales))?)\b/i.test(lClean)) {
      return { key: "APAC_REV", priority: prio };
    }
    if (/\b(?:(?:japan|rest\s+of\s+world|\brow\b)(?:\s+(?:revenues?|net\s+sales|sales))?)\b/i.test(lClean)) {
      return { key: "JAPAN_ROW_REV", priority: prio };
    }
    if (/\b(?:(?:latin\s+america|other\s+(?:regions?|geographies?))(?:\s+(?:revenues?|net\s+sales|sales))?)\b/i.test(lClean)) {
      return { key: "OTHER_GEO_REV", priority: prio };
    }
  }

  // 5. Gross Profit, Marketing, SG&A, D&A, Other OpEx, EBIT, Inventory, Cash Flow & Net Debt
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\bmargin\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: isSubSegmentModifier ? 1 : prio };
  }
  if (/\b(?:(?:marketing|advertising|a&p|demand\s+creation)(?:\s+(?:and\s+advertising\s+)?(?:expenses?|costs?|spend))?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:intensity|ratio|%)\b/i.test(l)) {
    return { key: "MARKETING_EXP", priority: isSubSegmentModifier ? 1 : prio };
  }
  if (/\b(?:(?:sg&a|selling(?:,?\s+general)?\s+and\s+administrative|operating\s+overhead|store\s+and\s+corporate\s+sg&a)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%)\b/i.test(l)) {
    return { key: "SGA_EXPENSE", priority: prio };
  }
  if (/\b(?:(?:store\s+)?depreciation(?:\s+and\s+amortization)?|\bd&a\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:accumulated|ebitda)\b/i.test(l)) {
    return { key: "DA_EXPENSE", priority: prio };
  }
  if (/\b(?:restructuring(?:\s+(?:and\s+impairment\s+)?(?:costs?|charges?|expenses?))?|store\s+impairment(?:\s+charges?)?|pre[- ]opening\s+(?:costs?|expenses?)|other\s+operating\s+(?:expenses?|costs?|charges?|items?))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "OTHER_OPEX", priority: prio };
  }
  if (/\b(?:profit\s+from\s+recurring\s+operations|earnings?\s+before\s+interest\s+and\s+taxes|(?:recurring\s+|adjusted\s+|adj\.?\s+)?operating\s+(?:income|profit)|\bebit\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|cash\s+flow|activities|ebitda)\b/i.test(l)) {
    const isAdjEbit = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    const isRecurringEbit = /\brecurring\b/i.test(lClean);
    return { key: "EBIT", priority: isNonGaap || isAdjEbit ? 1 : isRecurringEbit ? 3 : prio };
  }
  if (/\b(?:(?:ending\s+|merchandise\s+|finished\s+goods\s+|total\s+)?inventor(?:y|ies))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:turnover|turns?|days?|dio|write|provision|impairment|change\s+in)\b/i.test(l)) {
    return { key: "INVENTORY", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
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

const PCT_KEYS = new Set<LuxKey>([
  "COMP_SALES_GROWTH_PCT",
  "DTC_SHARE_PCT",
  "ECOM_SHARE_PCT",
  "GROSS_MARGIN_PCT",
  "MARKETING_PCT",
  "SGA_PCT",
  "EBIT_MARGIN_PCT",
  "FCF_MARGIN_PCT",
]);
const MONEY_KEYS = new Set<LuxKey>([
  "RETAIL_REV",
  "ECOM_REV",
  "DTC_REV",
  "WHOLESALE_REV",
  "LICENSING_REV",
  "TOTAL_REVENUE",
  "AMERICAS_REV",
  "EMEA_REV",
  "APAC_REV",
  "GREATER_CHINA_REV",
  "JAPAN_ROW_REV",
  "OTHER_GEO_REV",
  "COGS",
  "GROSS_PROFIT",
  "MARKETING_EXP",
  "SGA_EXPENSE",
  "DA_EXPENSE",
  "OTHER_OPEX",
  "EBIT",
  "INVENTORY",
  "OCF",
  "CAPEX",
  "FCF",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
]);
const STORE_KEYS = new Set<LuxKey>(["BEG_STORES", "STORE_OPENINGS", "STORE_CLOSURES", "STORE_NET_OTHER", "END_STORES"]);
const CORE_LUX_KEYS = new Set<LuxKey>([
  "BEG_STORES",
  "END_STORES",
  "TOTAL_SQFT",
  "SALES_PER_SQFT",
  "SALES_PER_STORE",
  "DTC_REV",
  "DTC_SHARE_PCT",
  "WHOLESALE_REV",
  "ECOM_REV",
  "ECOM_SHARE_PCT",
  "COMP_SALES_GROWTH_PCT",
  "INV_TURNOVER",
  "DIO_DAYS",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedLuxRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonLuxurySheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitLuxBanner =
    /\b(?:lvmh|herm[eè]s|richemont|kering|nike\b|lululemon|inditex|zara\b|tapestry|ralph\s+lauren|deckers|moncler|prada\b|burberry|capri\s+holdings|cartier|swatch\s+group|luxury\s+goods|apparel|footwear|fashion\s+(?:and|&)\s+leather|brand\s+house|boutiques?|high\s+jewel(?:ry|lery))\b/i.test(
      combined,
    );
  const hasTrueLuxKey = rows.some((r) =>
    ["DTC_REV", "DTC_SHARE_PCT", "ECOM_SHARE_PCT"].includes(r.classified.key),
  );
  // Strictly reject QSR/Restaurants, Big-Box/Warehouse/Discount, Department Stores, Auto Dealers, Online Marketplaces,
  // Hospitality/Grocery/REIT/Homebuilder/Packaging/Lessors/Airlines/Banks/BDCs/CleanEnergy/LifeSci/SaaS/Chemicals/Telecom/Pharma
  const isHardStructuralOtherKpi =
    /\b(?:revpar\b|\badr\b|available\s+room|occupancy\s+rate|\bffo\b|\baffo\b|same[- ]store\s+noi|cap\s+rate|homes?\s+delivered|optioned\s+lots?|active\s+selling\s+communities|containerboard|mill\s+operating\s+rate|occ\s+fiber|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|bioreactor|pull[- ]through|gross[- ]to[- ]net|\bgtn\b|rnpv\b|\barr\b|\bndr\b|\bgrr\b|crpo\b|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|combined\s+ratio|tvpi\b|moic\b|arpu\b|pharmacy\s+scripts?|systemwide\s+sales|average\s+unit\s+volume|\bauv\b|franchise\s+royalt|company[- ]operated\s+restaurants?|restaurant[- ]level\s+margin|membership\s+fee\s+income|new\s+vehicles?\s+retailed|used\s+vehicles?\s+retailed|f&i\s+gross|\bgmv\b|gross\s+merchandise\s+value|take\s+rate)\b/i.test(
      allDataText,
    );
  const isHardOtherBannerSector =
    /\b(?:mcdonald'?s|starbucks|chipotle|domino'?s|yum!\s+brands|restaurant\s+brands|wendy'?s|darden\s+restaurants|qsr\b|fast[- ]casual|quick[- ]service\s+restaurant|walmart|target\s+corp|costco|home\s+depot|lowe'?s|dollar\s+general|dollar\s+tree|big[- ]box|warehouse\s+club|discount\s+retail|macy'?s|nordstrom|kohl'?s|dillard'?s|department\s+store|autonation|carmax|lithia\s+motors|auto\s+dealer|online\s+marketplace)\b/i.test(
      allDataText,
    );
  const isGroceryKpiOrBanner =
    /\b(?:grocery|supermarket)\b/i.test(numericDataLabels) ||
    (!hasExplicitLuxBanner && /\b(?:grocery|supermarket)\b/i.test(combined));
  if (isHardStructuralOtherKpi || isHardOtherBannerSector || isGroceryKpiOrBanner) return true;
  if (!hasExplicitLuxBanner && !hasTrueLuxKey) return true;
  if (!rows.some((r) => CORE_LUX_KEYS.has(r.classified.key))) return true;
  return false;
}

export function runLuxuryApparelAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: LuxAuditOptions,
): LuxAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: LuxAuditCheck[] = [];
  const schedule: LuxPeriodSchedule[] = [];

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
        standardLabel: "Institutional Luxury Goods, Apparel, Footwear & Global Brand Houses",
        periodCount: 0,
        latestCurrency: workbookCurrency,
      },
      schedule: [],
      checks: [],
      warnings: ["No spreadsheet workbook provided for Luxury Goods, Apparel & Brand Houses audit."],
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
      const classified = classifyLuxRow(label);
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
    if (isNonLuxurySheet(sheet.name, bannerText, extractedRows, numericDataLabelParts.join(" "))) continue;

    const ccyVotes = new Map<string, number>();
    for (const er of extractedRows) {
      if (!MONEY_KEYS.has(er.classified.key) && er.classified.key !== "SALES_PER_SQFT" && er.classified.key !== "SALES_PER_STORE") continue;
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

    // Detect European locale (EUR/CHF currency or decimal-comma cells like "12,5%" or "1.234,5")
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

    // Detect peer tier for watch thresholds & metric area unit
    const sheetContextText = `${sheet.name} ${bannerText} ${numericDataLabelParts.join(" ")}`;
    const isWatchJewelryHouse = /\b(?:watches?\s*(?:and|&)\s*jewel(?:ry|lery)|high\s+jewel(?:ry|lery)|richemont|cartier|tiffany|rolex|swatch\s+group|patek|audemars|van\s+cleef)\b/i.test(sheetContextText);
    const isAthleticWholesalePeer = /\b(?:nike\b|adidas|puma\b|under\s+armour|skechers|asics|new\s+balance|athletic\s+footwear|sportswear)\b/i.test(sheetContextText);
    let sheetAreaUnit: "SQFT" | "SQM" = "SQFT";
    for (const er of extractedRows) {
      if (er.classified.key === "TOTAL_SQFT" || er.classified.key === "SALES_PER_SQFT") {
        const au = inferAreaUnitFromText(er.label);
        if (au) {
          sheetAreaUnit = au;
          break;
        }
      }
    }

    const keyUsesWholePct = new Map<LuxKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      for (const pc of periodCols) {
        for (const er of extractedRows) {
          if (er.classified.key !== pk) continue;
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          if (!cell || cellHasRealPercentFmt(cell)) continue;
          const parsed = parseNumericWithCurrency(cell, isEuLocale);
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
    const prevSeriesEndStores = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: LuxCellRef }>();
    const prevSeriesEndSqFt = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: LuxCellRef }>();
    const prevSeriesEndInv = new Map<string, { value: number; ccy: string; period: string; pInfo: PeriodKindInfo; ref: LuxCellRef }>();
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
        ref: LuxCellRef;
        priority: number;
        scale: number;
        ccy: string;
      }

      const vals = new Map<LuxKey, ValEntry>();
      const errKeys = new Map<LuxKey, { code: string; ref: LuxCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: LuxCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          const prevErr = errKeys.get(er.classified.key);
          if (!prevErr || er.classified.priority > prevErr.priority) {
            errKeys.set(er.classified.key, { code: ec, ref, priority: er.classified.priority });
          }
          continue;
        }
        const parsed = parseNumericWithCurrency(cell, isEuLocale);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;
        const key = er.classified.key;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) v = v / 10000;
          else if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && keyUsesWholePct.get(key)) v = v / 100;
        } else if (key === "TOTAL_SQFT") {
          usedScale = inferSqFtScaleFromText(er.label) * (parsed.inlineScale ?? 1);
          v = v * usedScale;
        } else if (key === "SALES_PER_SQFT" || key === "SALES_PER_STORE") {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const explicitRowScale = inferMoneyScaleFromText(er.label);
            if (explicitRowScale !== undefined) {
              usedScale = explicitRowScale;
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
        } else if (STORE_KEYS.has(key)) {
          usedScale = inferCountScaleFromText(er.label) * (parsed.inlineScale ?? 1);
          v = v * usedScale;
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
          .filter(([k]) => MONEY_KEYS.has(k) || k === "SALES_PER_SQFT" || k === "SALES_PER_STORE")
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: LuxCheckUnit,
        status: LuxCheckStatus,
        detail: string,
        refs: LuxCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `LUX-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: LuxCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "LUX_CURRENCY_MISMATCH",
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
          `LUX_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const begStoresE = vals.get("BEG_STORES");
      const openStoresE = vals.get("STORE_OPENINGS");
      const closeStoresE = vals.get("STORE_CLOSURES");
      const otherStoresE = vals.get("STORE_NET_OTHER");
      const endStoresE = vals.get("END_STORES");
      const sqFtE = vals.get("TOTAL_SQFT");
      const salesSqFtE = vals.get("SALES_PER_SQFT");
      const salesStoreE = vals.get("SALES_PER_STORE");
      const compE = vals.get("COMP_SALES_GROWTH_PCT");
      const retailRevE = vals.get("RETAIL_REV");
      const ecomRevE = vals.get("ECOM_REV");
      const dtcRevE = vals.get("DTC_REV");
      const whslRevE = vals.get("WHOLESALE_REV");
      const licRevE = vals.get("LICENSING_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const dtcPctE = vals.get("DTC_SHARE_PCT");
      const ecomPctE = vals.get("ECOM_SHARE_PCT");
      const amerRevE = vals.get("AMERICAS_REV");
      const emeaRevE = vals.get("EMEA_REV");
      const apacRevE = vals.get("APAC_REV");
      const chinaRevE = vals.get("GREATER_CHINA_REV");
      const jpRowRevE = vals.get("JAPAN_ROW_REV");
      const otherGeoRevE = vals.get("OTHER_GEO_REV");
      const cogsE = vals.get("COGS");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN_PCT");
      const mktE = vals.get("MARKETING_EXP");
      const mktPctE = vals.get("MARKETING_PCT");
      const sgaE = vals.get("SGA_EXPENSE");
      const sgaPctE = vals.get("SGA_PCT");
      const daE = vals.get("DA_EXPENSE");
      const otherOpexE = vals.get("OTHER_OPEX");
      const ebitE = vals.get("EBIT");
      const ebitMgnE = vals.get("EBIT_MARGIN_PCT");
      const invE = vals.get("INVENTORY");
      const invTurnE = vals.get("INV_TURNOVER");
      const dioE = vals.get("DIO_DAYS");
      const ocfE = vals.get("OCF");
      const capexE = vals.get("CAPEX");
      const fcfE = vals.get("FCF");
      const fcfMgnE = vals.get("FCF_MARGIN_PCT");
      const debtE = vals.get("TOTAL_DEBT");
      const cashE = vals.get("CASH_EQUIV");
      const netDebtE = vals.get("NET_DEBT");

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
      let endStoresInv = false;
      let sqFtInv = false;
      let totRevInv = false;
      let gmInv = false;
      let dtcPctInv = false;
      let ecomPctInv = false;
      let invInv = false;
      let debtInv = false;
      let cashInv = false;

      if (endStoresE && endStoresE.value < 0) {
        endStoresInv = true;
        pushCheck("LUX_STORES_DOMAIN_ERR", `Negative Ending Store Count (${pc.label})`, ">= 0 stores", endStoresE.value, "STORES", "FAIL", `Store / boutique count cannot be negative.`, [endStoresE.ref]);
      }
      if (sqFtE && sqFtE.value <= 0) {
        sqFtInv = true;
        pushCheck("LUX_SQFT_DOMAIN_ERR", `Non-Positive Retail Square Footage (${pc.label})`, "> 0 sqft", sqFtE.value, "SQFT", "FAIL", `Gross retail square footage must be positive.`, [sqFtE.ref]);
      }
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("LUX_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Brand Revenue must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("LUX_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(1)}%) cannot exceed 100.0%.`, [gmE.ref]);
      }
      if (dtcPctE && (dtcPctE.value < 0 || dtcPctE.value > 1.0)) {
        dtcPctInv = true;
        pushCheck("LUX_DTC_PCT_DOMAIN_ERR", `DTC Share Out of Bounds (${pc.label})`, "0.00% .. 100.00%", dtcPctE.value, "PERCENT", "FAIL", `DTC Share (${(dtcPctE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [dtcPctE.ref]);
      }
      if (ecomPctE && (ecomPctE.value < 0 || ecomPctE.value > 1.0)) {
        ecomPctInv = true;
        pushCheck("LUX_ECOM_PCT_DOMAIN_ERR", `E-Commerce Share Out of Bounds (${pc.label})`, "0.00% .. 100.00%", ecomPctE.value, "PERCENT", "FAIL", `E-Commerce Share (${(ecomPctE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [ecomPctE.ref]);
      }
      if (invE && invE.value <= 0) {
        invInv = true;
        pushCheck("LUX_INV_DOMAIN_ERR", `Non-Positive Inventory Balance (${pc.label})`, "> 0", invE.value, "CURRENCY", "FAIL", `Merchandise inventory must be positive.`, [invE.ref], undefined, invE.ccy);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("LUX_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("LUX_CASH_DOMAIN_ERR", `Negative Cash / Bank Overdraft (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash (${formatLuxMoney(cashE.value, cashE.ccy)}) is negative (bank overdraft).`, [cashE.ref], undefined, cashE.ccy);
      }

      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? pInfo.kind : undefined;

      // 1. Boutique / Store Count Rollforward & Strict-Adjacency Carryforward
      if (begStoresE && openStoresE && closeStoresE && endStoresE && !endStoresInv) {
        const netOtherVal = otherStoresE ? otherStoresE.value : 0;
        const expEnd = begStoresE.value + Math.abs(openStoresE.value) - Math.abs(closeStoresE.value) + netOtherVal;
        const diff = endStoresE.value - expEnd;
        const otherPart = otherStoresE ? ` + Other/Transfers (${netOtherVal >= 0 ? "+" : ""}${netOtherVal.toFixed(0)})` : "";
        pushCheck(
          "LUX_STORE_ROLLFORWARD",
          `Boutique / Store Count Rollforward (Beg + Openings − Closures${otherStoresE ? " + Other" : ""}) (${pc.label})`,
          expEnd,
          endStoresE.value,
          "STORES",
          Math.abs(diff) <= 1 ? "PASS" : "FAIL",
          `Beg Stores (${begStoresE.value.toFixed(0)}) + Openings (${Math.abs(openStoresE.value).toFixed(0)}) − Closures (${Math.abs(closeStoresE.value).toFixed(0)})${otherPart} = ${expEnd.toFixed(0)} vs reported End Stores ${endStoresE.value.toFixed(0)}.`,
          [begStoresE.ref, openStoresE.ref, closeStoresE.ref, ...(otherStoresE ? [otherStoresE.ref] : []), endStoresE.ref],
          diff,
        );
      }
      const prevSt = seriesKey ? prevSeriesEndStores.get(seriesKey) : undefined;
      if (prevSt && begStoresE && isConsecutivePeriod(prevSt.pInfo, pInfo)) {
        const diff = begStoresE.value - prevSt.value;
        pushCheck(
          "LUX_STORE_CARRYFORWARD",
          `Boutique / Store Carryforward (${prevSt.period} End → ${pc.label} Beg)`,
          prevSt.value,
          begStoresE.value,
          "STORES",
          Math.abs(diff) <= 1 ? "PASS" : "FAIL",
          `${prevSt.period} Ending Stores (${prevSt.value.toFixed(0)}) vs ${pc.label} Beginning Stores (${begStoresE.value.toFixed(0)}).`,
          [prevSt.ref, begStoresE.ref],
          diff,
        );
      }
      if (seriesKey && endStoresE && !endStoresInv) {
        prevSeriesEndStores.set(seriesKey, { value: endStoresE.value, period: pc.label, pInfo, ref: endStoresE.ref });
      }

      // 2. DTC Bridge (Retail + E-Commerce = DTC) when all 3 reported
      if (retailRevE && ecomRevE && dtcRevE) {
        if (!hasCurrencyMismatch("DTC Channel Bridge", "CURRENCY", [retailRevE, ecomRevE, dtcRevE])) {
          const expDtc = retailRevE.value + ecomRevE.value;
          const diff = dtcRevE.value - expDtc;
          const tol = localMoneyTol(retailRevE, ecomRevE, dtcRevE);
          pushCheck(
            "LUX_DTC_BRIDGE_PROOF",
            `Direct-to-Consumer Bridge (Retail Stores + E-Commerce = DTC) (${pc.label})`,
            expDtc,
            dtcRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Retail (${formatLuxMoney(retailRevE.value, dtcRevE.ccy)}) + E-Commerce (${formatLuxMoney(ecomRevE.value, dtcRevE.ccy)}) = ${formatLuxMoney(expDtc, dtcRevE.ccy)} vs DTC ${formatLuxMoney(dtcRevE.value, dtcRevE.ccy)}.`,
            [retailRevE.ref, ecomRevE.ref, dtcRevE.ref],
            diff,
            dtcRevE.ccy,
          );
        }
      }

      // 3. Channel Revenue Mix Bridge (DTC [or Retail + Ecom] + Wholesale + Licensing = Total Revenue)
      const effDtcE =
        dtcRevE ??
        (retailRevE && ecomRevE && retailRevE.ccy === ecomRevE.ccy
          ? { value: retailRevE.value + ecomRevE.value, ref: retailRevE.ref, priority: retailRevE.priority, scale: Math.max(retailRevE.scale, ecomRevE.scale), ccy: retailRevE.ccy }
          : undefined);
      const chanParts = dtcRevE
        ? [dtcRevE, whslRevE, licRevE].filter((x): x is ValEntry => Boolean(x))
        : [retailRevE, ecomRevE, whslRevE, licRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && chanParts.length >= 2) {
        if (!hasCurrencyMismatch("Channel Revenue Mix", "CURRENCY", [...chanParts, totRevE])) {
          const expRev = chanParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...chanParts, totRevE);
          pushCheck(
            "LUX_CHANNEL_MIX_PROOF",
            `Brand Channel Revenue Mix Bridge (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of channel revenues = ${formatLuxMoney(expRev, totRevE.ccy)} vs Total Brand Revenue ${formatLuxMoney(totRevE.value, totRevE.ccy)}.`,
            [...chanParts.map((r) => r.ref), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 4. Geographic Region Revenue Mix Bridge (Americas + EMEA + APAC + Greater China + Japan/RoW + Other = Total Revenue)
      const geoParts = [amerRevE, emeaRevE, apacRevE, chinaRevE, jpRowRevE, otherGeoRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && geoParts.length >= 2) {
        if (!hasCurrencyMismatch("Geographic Revenue Mix", "CURRENCY", [...geoParts, totRevE])) {
          const expGeo = geoParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expGeo;
          const tol = localMoneyTol(...geoParts, totRevE);
          pushCheck(
            "LUX_GEO_MIX_PROOF",
            `Geographic Region Revenue Mix Bridge (${pc.label})`,
            expGeo,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of regional revenues = ${formatLuxMoney(expGeo, totRevE.ccy)} vs Total Brand Revenue ${formatLuxMoney(totRevE.value, totRevE.ccy)}.`,
            [...geoParts.map((r) => r.ref), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 5. Retail Productivity: Sales per Sq Ft / Sq M & Sales per Boutique
      const impliedRetailRevE =
        !retailRevE && dtcRevE && ecomRevE && dtcRevE.ccy === ecomRevE.ccy && dtcRevE.value >= ecomRevE.value
          ? { value: dtcRevE.value - ecomRevE.value, ref: dtcRevE.ref, priority: dtcRevE.priority, scale: Math.max(dtcRevE.scale, ecomRevE.scale), ccy: dtcRevE.ccy }
          : undefined;
      const isPureRetailRev = Boolean(retailRevE || impliedRetailRevE);
      const prodRevE = retailRevE ?? impliedRetailRevE ?? effDtcE ?? (totRevE && !totRevInv ? totRevE : undefined);
      const prevSq = seriesKey ? prevSeriesEndSqFt.get(seriesKey) : undefined;
      if (!isAmbiguousYtd && prodRevE && sqFtE && !sqFtInv && salesSqFtE) {
        if (!hasCurrencyMismatch("Sales per Sq Ft", "PER_SQFT", [prodRevE, salesSqFtE])) {
          const expEndSq = (prodRevE.value * annFactor) / sqFtE.value;
          const avgSq = prevSq && isConsecutivePeriod(prevSq.pInfo, pInfo) && prevSq.value > 0 ? (prevSq.value + sqFtE.value) / 2 : undefined;
          const expAvgSq = avgSq ? (prodRevE.value * annFactor) / avgSq : undefined;
          const useAvgSq = expAvgSq !== undefined && Math.abs(salesSqFtE.value - expAvgSq) < Math.abs(salesSqFtE.value - expEndSq);
          const expSqFt = useAvgSq ? expAvgSq! : expEndSq;
          const diff = salesSqFtE.value - expSqFt;
          const tol = Math.max(5, 0.01 * Math.abs(expSqFt));
          const sqStatus: LuxCheckStatus = Math.abs(diff) <= tol ? "PASS" : isPureRetailRev ? "FAIL" : "WARNING";
          const areaWord = sheetAreaUnit === "SQM" ? "Sq M" : "Sq Ft";
          const revLabel = retailRevE ? (retailRevE.ref.label ?? "Retail Sales") : impliedRetailRevE ? "Implied Store Sales (DTC − E-Com)" : `${prodRevE.ref.label ?? "Blended Revenue"} (includes non-store channel)`;
          pushCheck(
            "LUX_SALES_PER_SQFT_PROOF",
            `Retail Productivity Proof (Sales ÷ ${areaWord}) (${pc.label})`,
            expSqFt,
            salesSqFtE.value,
            "PER_SQFT",
            sqStatus,
            `${revLabel} (${formatLuxMoney(prodRevE.value * annFactor, salesSqFtE.ccy)}) / ${useAvgSq ? `Avg ${formatLuxSqFt(avgSq!, sheetAreaUnit)}` : formatLuxSqFt(sqFtE.value, sheetAreaUnit)} = ${formatLuxPerSqFt(expSqFt, salesSqFtE.ccy, sheetAreaUnit)} vs reported ${formatLuxPerSqFt(salesSqFtE.value, salesSqFtE.ccy, sheetAreaUnit)}${sqStatus === "WARNING" ? " — blended numerator includes digital/wholesale revenue." : "."}`,
            [prodRevE.ref, ...(impliedRetailRevE && ecomRevE ? [ecomRevE.ref] : []), ...(useAvgSq && prevSq ? [prevSq.ref] : []), sqFtE.ref, salesSqFtE.ref],
            diff,
            salesSqFtE.ccy,
          );
        }
      }
      if (seriesKey && sqFtE && !sqFtInv) {
        prevSeriesEndSqFt.set(seriesKey, { value: sqFtE.value, period: pc.label, pInfo, ref: sqFtE.ref });
      }
      if (!isAmbiguousYtd && prodRevE && endStoresE && !endStoresInv && endStoresE.value > 0 && salesStoreE) {
        if (!hasCurrencyMismatch("Sales per Boutique", "CURRENCY", [prodRevE, salesStoreE])) {
          const expPerEnd = (prodRevE.value * annFactor) / endStoresE.value;
          const avgStores = begStoresE && begStoresE.value > 0 ? (begStoresE.value + endStoresE.value) / 2 : undefined;
          const expPerAvg = avgStores ? (prodRevE.value * annFactor) / avgStores : undefined;
          const useAvg = expPerAvg !== undefined && Math.abs(salesStoreE.value - expPerAvg) < Math.abs(salesStoreE.value - expPerEnd);
          const expStore = useAvg ? expPerAvg! : expPerEnd;
          const diff = salesStoreE.value - expStore;
          const tol = Math.max(5000, 0.01 * Math.abs(expStore));
          const stStatus: LuxCheckStatus = Math.abs(diff) <= tol ? "PASS" : isPureRetailRev ? "FAIL" : "WARNING";
          pushCheck(
            "LUX_SALES_PER_STORE_PROOF",
            `Average Sales per Boutique Proof (${pc.label})`,
            expStore,
            salesStoreE.value,
            "CURRENCY",
            stStatus,
            `${prodRevE.ref.label ?? "Retail Sales"} (${formatLuxMoney(prodRevE.value * annFactor, salesStoreE.ccy)}) / ${useAvg ? `Avg Stores (${avgStores!.toFixed(1)})` : `End Stores (${endStoresE.value.toFixed(0)})`} = ${formatLuxMoney(expStore, salesStoreE.ccy)} vs reported ${formatLuxMoney(salesStoreE.value, salesStoreE.ccy)}${stStatus === "WARNING" ? " — blended numerator includes digital/wholesale revenue." : "."}`,
            [prodRevE.ref, ...(impliedRetailRevE && ecomRevE ? [ecomRevE.ref] : []), ...(useAvg && begStoresE ? [begStoresE.ref] : []), endStoresE.ref, salesStoreE.ref],
            diff,
            salesStoreE.ccy,
          );
        }
      }

      // 6. DTC Penetration % & E-Commerce Penetration %
      if (effDtcE && totRevE && !totRevInv && dtcPctE && !dtcPctInv) {
        const dtcEntries = [...(dtcRevE ? [dtcRevE] : [retailRevE!, ecomRevE!]), totRevE];
        if (!hasCurrencyMismatch("DTC Penetration %", "PERCENT", dtcEntries)) {
          const expDtcPct = effDtcE.value / totRevE.value;
          const diff = dtcPctE.value - expDtcPct;
          pushCheck(
            "LUX_DTC_SHARE_PROOF",
            `Direct-to-Consumer (DTC) Penetration Proof (${pc.label})`,
            expDtcPct,
            dtcPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `DTC Revenue (${formatLuxMoney(effDtcE.value, totRevE.ccy)}) / Total Revenue (${formatLuxMoney(totRevE.value, totRevE.ccy)}) = ${(expDtcPct * 100).toFixed(2)}% vs reported ${(dtcPctE.value * 100).toFixed(2)}%.`,
            [...dtcEntries.map((e) => e.ref), dtcPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (ecomRevE && totRevE && !totRevInv && ecomPctE && !ecomPctInv) {
        if (!hasCurrencyMismatch("E-Commerce Penetration %", "PERCENT", [ecomRevE, totRevE])) {
          const expEcomPct = ecomRevE.value / totRevE.value;
          const diff = ecomPctE.value - expEcomPct;
          pushCheck(
            "LUX_ECOM_SHARE_PROOF",
            `E-Commerce / Digital Penetration Proof (${pc.label})`,
            expEcomPct,
            ecomPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `E-Commerce Revenue (${formatLuxMoney(ecomRevE.value, totRevE.ccy)}) / Total Revenue (${formatLuxMoney(totRevE.value, totRevE.ccy)}) = ${(expEcomPct * 100).toFixed(2)}% vs reported ${(ecomPctE.value * 100).toFixed(2)}%.`,
            [ecomRevE.ref, totRevE.ref, ecomPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 7. Gross Profit Bridge & Gross Margin Proof
      if (totRevE && !totRevInv && cogsE && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, cogsE, gpE])) {
          const effCogs = expenseOutflow(cogsE);
          const expGp = totRevE.value - effCogs;
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, cogsE, gpE);
          pushCheck(
            "LUX_GROSS_PROFIT_PROOF",
            `Brand Gross Profit Bridge (Total Revenue − COGS) (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatLuxMoney(totRevE.value, gpE.ccy)}) − COGS (${formatLuxMoney(effCogs, gpE.ccy)}) = ${formatLuxMoney(expGp, gpE.ccy)} vs Gross Profit ${formatLuxMoney(gpE.value, gpE.ccy)}.`,
            [totRevE.ref, cogsE.ref, gpE.ref],
            diff,
            gpE.ccy,
          );
        }
      }
      const effGpVal = gpE ? gpE.value : totRevE && cogsE && totRevE.ccy === cogsE.ccy ? totRevE.value - expenseOutflow(cogsE) : undefined;
      if (totRevE && !totRevInv && gmE && !gmInv && (gpE || cogsE)) {
        const gmEntries = [totRevE, ...(gpE ? [gpE] : [cogsE!])];
        if (!hasCurrencyMismatch("Gross Margin", "PERCENT", gmEntries)) {
          const expGm = effGpVal! / totRevE.value;
          const diff = gmE.value - expGm;
          const refs = [...(gpE ? [gpE.ref] : [totRevE.ref, cogsE!.ref]), totRevE.ref, gmE.ref].filter(
            (r, i, arr) => arr.findIndex((x) => x.sheet === r.sheet && x.address === r.address) === i,
          );
          pushCheck(
            "LUX_GROSS_MARGIN_PROOF",
            `Brand Gross Margin Proof (Gross Profit ÷ Total Revenue) (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatLuxMoney(effGpVal!, totRevE.ccy)}) / Total Revenue (${formatLuxMoney(totRevE.value, totRevE.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            refs,
            diff,
            totRevE.ccy,
          );
        }
      }

      // 8. Marketing Intensity % & SG&A % Proofs
      const mktOutVal = mktE ? expenseOutflow(mktE) : undefined;
      const sgaOutVal = sgaE ? expenseOutflow(sgaE) : undefined;
      if (mktE && totRevE && !totRevInv && mktPctE) {
        if (!hasCurrencyMismatch("Marketing Intensity %", "PERCENT", [mktE, totRevE])) {
          const expMktPct = mktOutVal! / totRevE.value;
          const diff = mktPctE.value - expMktPct;
          pushCheck(
            "LUX_MARKETING_PCT_PROOF",
            `Marketing & A&P Intensity Proof (${pc.label})`,
            expMktPct,
            mktPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Marketing Expense (${formatLuxMoney(mktOutVal!, totRevE.ccy)}) / Total Revenue (${formatLuxMoney(totRevE.value, totRevE.ccy)}) = ${(expMktPct * 100).toFixed(2)}% vs reported ${(mktPctE.value * 100).toFixed(2)}%.`,
            [mktE.ref, totRevE.ref, mktPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (sgaE && totRevE && !totRevInv && sgaPctE) {
        if (!hasCurrencyMismatch("SG&A Ratio %", "PERCENT", [sgaE, totRevE])) {
          const expSgaPct = sgaOutVal! / totRevE.value;
          const diff = sgaPctE.value - expSgaPct;
          pushCheck(
            "LUX_SGA_PCT_PROOF",
            `SG&A Expense % of Revenue Proof (${pc.label})`,
            expSgaPct,
            sgaPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `SG&A Expense (${formatLuxMoney(sgaOutVal!, totRevE.ccy)}) / Total Revenue (${formatLuxMoney(totRevE.value, totRevE.ccy)}) = ${(expSgaPct * 100).toFixed(2)}% vs reported ${(sgaPctE.value * 100).toFixed(2)}%.`,
            [sgaE.ref, totRevE.ref, sgaPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 9. Operating Income (EBIT) Bridge & Margin Proofs
      const daOutVal = daE ? expenseOutflow(daE) : undefined;
      const otherOpexOutVal = otherOpexE ? expenseOutflow(otherOpexE) : undefined;
      if ((gpE || (totRevE && cogsE)) && sgaE && ebitE) {
        const ebEntries = [
          ...(gpE ? [gpE] : [totRevE!, cogsE!]),
          sgaE,
          ...(mktE ? [mktE] : []),
          ...(daE ? [daE] : []),
          ...(otherOpexE ? [otherOpexE] : []),
          ebitE,
        ];
        if (!hasCurrencyMismatch("Operating Income Bridge", "CURRENCY", ebEntries)) {
          const gpBase = gpE ? gpE.value : totRevE!.value - expenseOutflow(cogsE!);
          const candidates: Array<{ exp: number; desc: string; labelSuffix: string }> = [
            {
              exp: gpBase - sgaOutVal!,
              desc: `Gross Profit (${formatLuxMoney(gpBase, ebitE.ccy)}) − SG&A (${formatLuxMoney(sgaOutVal!, ebitE.ccy)})`,
              labelSuffix: "",
            },
          ];
          if (mktOutVal !== undefined) {
            candidates.push({
              exp: gpBase - sgaOutVal! - mktOutVal,
              desc: `Gross Profit (${formatLuxMoney(gpBase, ebitE.ccy)}) − SG&A (${formatLuxMoney(sgaOutVal!, ebitE.ccy)}) − Marketing (${formatLuxMoney(mktOutVal, ebitE.ccy)})`,
              labelSuffix: " − Marketing",
            });
          }
          if (daOutVal !== undefined) {
            const baseList = [...candidates];
            for (const c of baseList) {
              candidates.push({
                exp: c.exp - daOutVal,
                desc: `${c.desc} − D&A (${formatLuxMoney(daOutVal, ebitE.ccy)})`,
                labelSuffix: `${c.labelSuffix} − D&A`,
              });
            }
          }
          if (otherOpexOutVal !== undefined) {
            const baseList = [...candidates];
            for (const c of baseList) {
              candidates.push({
                exp: c.exp - otherOpexOutVal,
                desc: `${c.desc} − Other OpEx (${formatLuxMoney(otherOpexOutVal, ebitE.ccy)})`,
                labelSuffix: `${c.labelSuffix} − Other OpEx`,
              });
            }
          }
          let bestCand = candidates[0]!;
          for (const c of candidates) {
            if (Math.abs(ebitE.value - c.exp) < Math.abs(ebitE.value - bestCand.exp)) bestCand = c;
          }
          const expEbit = bestCand.exp;
          const diff = ebitE.value - expEbit;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "LUX_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (GP − SG&A${bestCand.labelSuffix}) (${pc.label})`,
            expEbit,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${bestCand.desc} = ${formatLuxMoney(expEbit, ebitE.ccy)} vs reported EBIT ${formatLuxMoney(ebitE.value, ebitE.ccy)}.`,
            ebEntries.map((e) => e.ref),
            diff,
            ebitE.ccy,
          );
        }
      }
      if (ebitE && totRevE && !totRevInv && ebitMgnE) {
        if (!hasCurrencyMismatch("Operating Margin", "PERCENT", [ebitE, totRevE])) {
          const expEbitMgn = ebitE.value / totRevE.value;
          const diff = ebitMgnE.value - expEbitMgn;
          pushCheck(
            "LUX_EBIT_MARGIN_PROOF",
            `Operating (EBIT) Margin Proof (${pc.label})`,
            expEbitMgn,
            ebitMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Operating Income (${formatLuxMoney(ebitE.value, totRevE.ccy)}) / Total Revenue (${formatLuxMoney(totRevE.value, totRevE.ccy)}) = ${(expEbitMgn * 100).toFixed(2)}% vs reported ${(ebitMgnE.value * 100).toFixed(2)}%.`,
            [ebitE.ref, totRevE.ref, ebitMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 10. Inventory Turnover & Days Inventory Outstanding (DIO) Proofs (Ending or Average Inventory, 365 or 360 days)
      const prevInv = seriesKey ? prevSeriesEndInv.get(seriesKey) : undefined;
      const avgInvVal =
        invE && !invInv && prevInv && prevInv.ccy === invE.ccy && isConsecutivePeriod(prevInv.pInfo, pInfo) && prevInv.value > 0
          ? (prevInv.value + invE.value) / 2
          : undefined;
      if (!isAmbiguousYtd && cogsE && invE && !invInv && invTurnE) {
        if (!hasCurrencyMismatch("Inventory Turnover", "TURNS", [cogsE, invE])) {
          const annCogs = expenseOutflow(cogsE) * annFactor;
          const expTurnEnd = annCogs / invE.value;
          const expTurnAvg = avgInvVal !== undefined ? annCogs / avgInvVal : undefined;
          const useAvgInv = expTurnAvg !== undefined && Math.abs(invTurnE.value - expTurnAvg) < Math.abs(invTurnE.value - expTurnEnd);
          const expTurn = useAvgInv ? expTurnAvg! : expTurnEnd;
          const diff = invTurnE.value - expTurn;
          const turnTol = Math.max(0.05, 0.015 * Math.abs(expTurn));
          pushCheck(
            "LUX_INV_TURNOVER_PROOF",
            `Inventory Turnover Proof (Annualized COGS ÷ ${useAvgInv ? "Avg " : ""}Inventory) (${pc.label})`,
            expTurn,
            invTurnE.value,
            "TURNS",
            Math.abs(diff) <= turnTol ? "PASS" : "FAIL",
            `COGS (${formatLuxMoney(annCogs, cogsE.ccy)}) / ${useAvgInv ? `Avg Inventory (${formatLuxMoney(avgInvVal!, invE.ccy)})` : `Inventory (${formatLuxMoney(invE.value, invE.ccy)})`} = ${expTurn.toFixed(2)}x vs reported ${invTurnE.value.toFixed(2)}x.`,
            [cogsE.ref, ...(useAvgInv && prevInv ? [prevInv.ref] : []), invE.ref, invTurnE.ref],
            diff,
          );
        }
      }
      if (!isAmbiguousYtd && cogsE && expenseOutflow(cogsE) > 0 && invE && !invInv && dioE) {
        if (!hasCurrencyMismatch("Days Inventory Outstanding", "DAYS", [cogsE, invE])) {
          const annCogs = expenseOutflow(cogsE) * annFactor;
          const dioCands: Array<{ exp: number; days: number; useAvg: boolean }> = [
            { exp: (invE.value / annCogs) * 365, days: 365, useAvg: false },
            { exp: (invE.value / annCogs) * 360, days: 360, useAvg: false },
          ];
          if (avgInvVal !== undefined) {
            dioCands.push(
              { exp: (avgInvVal / annCogs) * 365, days: 365, useAvg: true },
              { exp: (avgInvVal / annCogs) * 360, days: 360, useAvg: true },
            );
          }
          let bestDio = dioCands[0]!;
          for (const c of dioCands) {
            if (Math.abs(dioE.value - c.exp) < Math.abs(dioE.value - bestDio.exp)) bestDio = c;
          }
          const expDio = bestDio.exp;
          const diff = dioE.value - expDio;
          const dioTol = Math.max(1.5, 0.015 * Math.abs(expDio));
          pushCheck(
            "LUX_DIO_PROOF",
            `Days Inventory Outstanding (DIO) Proof (${bestDio.useAvg ? "Avg " : ""}Inventory ÷ COGS × ${bestDio.days}) (${pc.label})`,
            expDio,
            dioE.value,
            "DAYS",
            Math.abs(diff) <= dioTol ? "PASS" : "FAIL",
            `${bestDio.useAvg ? `Avg Inventory (${formatLuxMoney(avgInvVal!, invE.ccy)})` : `Inventory (${formatLuxMoney(invE.value, invE.ccy)})`} / Annualized COGS (${formatLuxMoney(annCogs, cogsE.ccy)}) × ${bestDio.days} = ${expDio.toFixed(1)} days vs reported ${dioE.value.toFixed(1)} days.`,
            [...(bestDio.useAvg && prevInv ? [prevInv.ref] : []), invE.ref, cogsE.ref, dioE.ref],
            diff,
          );
        }
      }
      if (seriesKey && invE && !invInv) {
        prevSeriesEndInv.set(seriesKey, { value: invE.value, ccy: invE.ccy, period: pc.label, pInfo, ref: invE.ref });
      }

      // 11. Free Cash Flow Bridge & FCF Margin + Net Debt Bridge
      if (ocfE && capexE && fcfE) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "LUX_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatLuxMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatLuxMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatLuxMoney(expFcf, fcfE.ccy)} vs FCF ${formatLuxMoney(fcfE.value, fcfE.ccy)}.`,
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
      if (effFcfE && totRevE && !totRevInv && fcfMgnE) {
        const fmEntries = [...(fcfE ? [fcfE] : [ocfE!, capexE!]), totRevE];
        if (!hasCurrencyMismatch("FCF Margin", "PERCENT", fmEntries)) {
          const expFm = effFcfE.value / totRevE.value;
          const diff = fcfMgnE.value - expFm;
          pushCheck(
            "LUX_FCF_MARGIN_PROOF",
            `Free Cash Flow Margin Proof (FCF ÷ Total Revenue) (${pc.label})`,
            expFm,
            fcfMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `FCF (${formatLuxMoney(effFcfE.value, totRevE.ccy)}) / Total Revenue (${formatLuxMoney(totRevE.value, totRevE.ccy)}) = ${(expFm * 100).toFixed(2)}% vs reported ${(fcfMgnE.value * 100).toFixed(2)}%.`,
            [...fmEntries.map((e) => e.ref), fcfMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (debtE && !debtInv && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "LUX_NET_DEBT_PROOF",
            `Net Debt Bridge Proof (Total Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatLuxMoney(debtE.value, netDebtE.ccy)}) − Cash (${formatLuxMoney(cashE.value, netDebtE.ccy)}) = ${formatLuxMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatLuxMoney(netDebtE.value, netDebtE.ccy)}.`,
            [debtE.ref, cashE.ref, netDebtE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      if (compE && compE.value < 0) {
        pushCheck(
          "LUX_WATCH_NEG_COMP_SALES",
          `Negative Comparable / Organic Sales Watch (< 0.0%) (${pc.label})`,
          ">= 0.00%",
          compE.value,
          "PERCENT",
          "WARNING",
          `Comparable / organic brand sales growth (${(compE.value * 100).toFixed(1)}%) turned negative — monitor brand heat and aspirational consumer demand.`,
          [compE.ref],
        );
      }

      const repGm = gmE && !gmInv ? gmE.value : undefined;
      const compGm = effGpVal !== undefined && totRevE && !totRevInv && (!gpE || gpE.ccy === totRevE.ccy) ? effGpVal / totRevE.value : undefined;
      const effGm = repGm ?? compGm;
      const watchGm = repGm !== undefined && compGm !== undefined ? Math.min(repGm, compGm) : effGm;
      const repDtcPre = dtcPctE && !dtcPctInv ? dtcPctE.value : undefined;
      const compDtcPre = effDtcE && totRevE && !totRevInv && effDtcE.ccy === totRevE.ccy ? effDtcE.value / totRevE.value : undefined;
      const watchDtcPre = repDtcPre !== undefined && compDtcPre !== undefined ? Math.min(repDtcPre, compDtcPre) : (repDtcPre ?? compDtcPre);
      const isWholesaleHeavyAthletic = isAthleticWholesalePeer && (watchDtcPre === undefined || watchDtcPre < 0.55);
      const gmWatchThreshold = isWholesaleHeavyAthletic ? 0.40 : 0.50;
      if (watchGm !== undefined && watchGm < gmWatchThreshold) {
        const rawRefs = compGm !== undefined && (repGm === undefined || compGm < repGm)
          ? [...(gmE ? [gmE.ref] : []), ...(gpE ? [gpE.ref] : [totRevE!.ref, cogsE!.ref]), totRevE!.ref]
          : [gmE!.ref];
        const refs = rawRefs.filter((r, i, arr) => arr.findIndex((x) => x.sheet === r.sheet && x.address === r.address) === i);
        const gmPctStr = `${(gmWatchThreshold * 100).toFixed(1)}%`;
        pushCheck(
          "LUX_WATCH_LOW_GROSS_MARGIN",
          `Compressed Brand Gross Margin Watch (< ${gmPctStr}) (${pc.label})`,
          `>= ${(gmWatchThreshold * 100).toFixed(2)}%`,
          watchGm,
          "PERCENT",
          "WARNING",
          `Brand Gross Margin (${(watchGm * 100).toFixed(1)}%) is below ${gmPctStr} — watch promotional markdowns, outlet mix, and wholesale discounting.`,
          refs,
        );
      }

      const repDio = dioE?.value;
      const compDio = !isAmbiguousYtd && cogsE && expenseOutflow(cogsE) > 0 && invE && !invInv && cogsE.ccy === invE.ccy ? (invE.value / (expenseOutflow(cogsE) * annFactor)) * 365 : undefined;
      const effDio = repDio ?? compDio;
      const watchDio = repDio !== undefined && compDio !== undefined ? Math.max(repDio, compDio) : effDio;
      const dioWatchThreshold = isWatchJewelryHouse ? 365 : 150;
      if (watchDio !== undefined && watchDio > dioWatchThreshold) {
        const refs = compDio !== undefined && (repDio === undefined || compDio > repDio)
          ? [...(dioE ? [dioE.ref] : []), invE!.ref, cogsE!.ref]
          : [dioE!.ref];
        pushCheck(
          "LUX_WATCH_HIGH_DIO",
          `Elevated Inventory Days (DIO) Watch (> ${dioWatchThreshold} Days) (${pc.label})`,
          `<= ${dioWatchThreshold.toFixed(1)} days`,
          watchDio,
          "DAYS",
          "WARNING",
          `Days Inventory Outstanding (${watchDio.toFixed(1)} days) exceeds ${dioWatchThreshold} days — monitor seasonal stock overhang and markdown reserve adequacy.`,
          refs,
        );
      }

      const repDtc = dtcPctE && !dtcPctInv ? dtcPctE.value : undefined;
      const compDtc = effDtcE && totRevE && !totRevInv && effDtcE.ccy === totRevE.ccy ? effDtcE.value / totRevE.value : undefined;
      const effDtcPct = repDtc ?? compDtc;
      const watchDtc = repDtc !== undefined && compDtc !== undefined ? Math.min(repDtc, compDtc) : effDtcPct;
      if (watchDtc !== undefined && watchDtc < 0.40) {
        const refs = compDtc !== undefined && (repDtc === undefined || compDtc < repDtc)
          ? [...(dtcPctE ? [dtcPctE.ref] : []), ...(dtcRevE ? [dtcRevE.ref] : [retailRevE!.ref, ecomRevE!.ref]), totRevE!.ref]
          : [dtcPctE!.ref];
        pushCheck(
          "LUX_WATCH_LOW_DTC_SHARE",
          `Low Direct-to-Consumer (DTC) Penetration Watch (< 40.0%) (${pc.label})`,
          ">= 40.00%",
          watchDtc,
          "PERCENT",
          "WARNING",
          `DTC Penetration (${(watchDtc * 100).toFixed(1)}%) is below 40.0% — elevated wholesale/department-store channel risk and weaker brand pricing control.`,
          refs,
        );
      }

      const repEbitMgn = ebitMgnE?.value;
      const compEbitMgn = ebitE && totRevE && !totRevInv && ebitE.ccy === totRevE.ccy ? ebitE.value / totRevE.value : undefined;
      const effEbitMgn = repEbitMgn ?? compEbitMgn;
      const watchEbitMgn = repEbitMgn !== undefined && compEbitMgn !== undefined ? Math.min(repEbitMgn, compEbitMgn) : effEbitMgn;
      if (watchEbitMgn !== undefined && watchEbitMgn < 0.12) {
        const refs = compEbitMgn !== undefined && (repEbitMgn === undefined || compEbitMgn < repEbitMgn)
          ? [...(ebitMgnE ? [ebitMgnE.ref] : []), ebitE!.ref, totRevE!.ref]
          : [ebitMgnE!.ref];
        pushCheck(
          "LUX_WATCH_LOW_EBIT_MARGIN",
          `Compressed Operating (EBIT) Margin Watch (< 12.0%) (${pc.label})`,
          ">= 12.00%",
          watchEbitMgn,
          "PERCENT",
          "WARNING",
          `Operating Margin (${(watchEbitMgn * 100).toFixed(1)}%) is below 12.0% — fixed boutique rent and A&P spend causing operating deleverage.`,
          refs,
        );
      }

      const effEcomPct = ecomPctE && !ecomPctInv ? ecomPctE.value : ecomRevE && totRevE && !totRevInv && ecomRevE.ccy === totRevE.ccy ? ecomRevE.value / totRevE.value : undefined;
      const effSalesSqFt = salesSqFtE?.value ?? (!isAmbiguousYtd && prodRevE && sqFtE && !sqFtInv ? (prodRevE.value * annFactor) / sqFtE.value : undefined);
      const effSalesStore = salesStoreE?.value ?? (!isAmbiguousYtd && prodRevE && endStoresE && !endStoresInv && endStoresE.value > 0 ? (prodRevE.value * annFactor) / endStoresE.value : undefined);
      const effInvTurn = invTurnE?.value ?? (!isAmbiguousYtd && cogsE && invE && !invInv && cogsE.ccy === invE.ccy ? (expenseOutflow(cogsE) * annFactor) / invE.value : undefined);
      const effFcfMgn = fcfMgnE?.value ?? (effFcfE && totRevE && !totRevInv && effFcfE.ccy === totRevE.ccy ? effFcfE.value / totRevE.value : undefined);
      const effNetDebt = netDebtE?.value ?? (debtE && !debtInv && cashE && !cashInv && debtE.ccy === cashE.ccy ? debtE.value - cashE.value : undefined);

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        begStores: begStoresE?.value,
        storeOpenings: openStoresE?.value,
        storeClosures: closeStoresE?.value,
        storeNetOther: otherStoresE?.value,
        endStores: endStoresE?.value,
        totalSqFt: sqFtE?.value,
        areaUnit: sheetAreaUnit,
        salesPerSqFt: effSalesSqFt,
        salesPerSqFtCcy: salesSqFtE?.ccy ?? prodRevE?.ccy,
        salesPerStore: effSalesStore,
        salesPerStoreCcy: salesStoreE?.ccy ?? prodRevE?.ccy,
        compSalesGrowthPct: compE?.value,
        retailRev: retailRevE?.value,
        retailRevCcy: retailRevE?.ccy,
        ecomRev: ecomRevE?.value,
        ecomRevCcy: ecomRevE?.ccy,
        dtcRev: effDtcE?.value,
        dtcRevCcy: effDtcE?.ccy,
        wholesaleRev: whslRevE?.value,
        wholesaleRevCcy: whslRevE?.ccy,
        licensingRev: licRevE?.value,
        licensingRevCcy: licRevE?.ccy,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        dtcSharePct: effDtcPct,
        ecomSharePct: effEcomPct,
        americasRev: amerRevE?.value,
        emeaRev: emeaRevE?.value,
        apacRev: apacRevE?.value,
        greaterChinaRev: chinaRevE?.value,
        japanRowRev: jpRowRevE?.value,
        otherGeoRev: otherGeoRevE?.value,
        cogs: cogsE?.value,
        cogsCcy: cogsE?.ccy,
        grossProfit: effGpVal,
        grossProfitCcy: gpE?.ccy ?? totRevE?.ccy,
        grossMarginPct: effGm,
        marketingExp: mktE?.value,
        marketingExpCcy: mktE?.ccy,
        marketingPct: mktPctE?.value,
        sgaExpense: sgaE?.value,
        sgaExpenseCcy: sgaE?.ccy,
        sgaOutflow: sgaOutVal,
        sgaPct: sgaPctE?.value,
        daExpense: daE?.value,
        otherOpex: otherOpexE?.value,
        ebit: ebitE?.value,
        ebitCcy: ebitE?.ccy,
        ebitMarginPct: effEbitMgn,
        inventory: invE?.value,
        inventoryCcy: invE?.ccy,
        invTurnover: effInvTurn,
        dioDays: effDio,
        ocf: ocfE?.value,
        ocfCcy: ocfE?.ccy,
        capex: capexE?.value,
        capexCcy: capexE?.ccy,
        fcf: effFcfE?.value,
        fcfCcy: effFcfE?.ccy,
        fcfMarginPct: effFcfMgn,
        totalDebt: debtE?.value,
        totalDebtCcy: debtE?.ccy,
        cashEquiv: cashE?.value,
        cashEquivCcy: cashE?.ccy,
        netDebt: effNetDebt,
        netDebtCcy: netDebtE?.ccy ?? debtE?.ccy,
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

  const overallStatus: LuxAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof LuxPeriodSchedule>(k: K): LuxPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const sqFtRow = pickLatest("salesPerSqFt");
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
      standardLabel: "Institutional Luxury Goods, Apparel, Footwear & Global Brand Houses",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestEndStores: pickLatest("endStores")?.endStores,
      latestSalesPerSqFt: sqFtRow?.salesPerSqFt,
      latestSalesPerSqFtCurrency: sqFtRow?.salesPerSqFtCcy ?? sqFtRow?.currency,
      latestAreaUnit: sqFtRow?.areaUnit ?? latestRow?.areaUnit,
      latestCompSalesGrowthPct: pickLatest("compSalesGrowthPct")?.compSalesGrowthPct,
      latestTotalRevenue: revRow?.totalRevenue,
      latestTotalRevenueCurrency: revRow?.totalRevenueCcy ?? revRow?.currency,
      latestDtcSharePct: revRow?.dtcSharePct ?? pickLatest("dtcSharePct")?.dtcSharePct,
      latestEcomSharePct: revRow?.ecomSharePct ?? pickLatest("ecomSharePct")?.ecomSharePct,
      latestGrossMarginPct: revRow?.grossMarginPct ?? pickLatest("grossMarginPct")?.grossMarginPct,
      latestEbitMarginPct: revRow?.ebitMarginPct ?? pickLatest("ebitMarginPct")?.ebitMarginPct,
      latestDioDays: pickLatest("dioDays")?.dioDays,
      latestFcf: fcfRow?.fcf,
      latestFcfCurrency: fcfRow?.fcfCcy ?? fcfRow?.currency,
      latestNetDebt: ndRow?.netDebt,
      latestNetDebtCurrency: ndRow?.netDebtCcy ?? ndRow?.currency,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildLuxuryApparelAuditMemoMarkdown(
  report: LuxAuditReport,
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
  const m = report.metrics;
  const memoAreaUnit = m.latestAreaUnit ?? "SQFT";
  const fmtVal = (v: number | string, u: LuxCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "STORES") return `${Math.round(v).toLocaleString("en-US")} stores`;
    if (u === "SQFT") return formatLuxSqFt(v, memoAreaUnit);
    if (u === "PER_SQFT") return formatLuxPerSqFt(v, ccy, memoAreaUnit);
    if (u === "DAYS") return `${v.toFixed(1)} days`;
    if (u === "TURNS") return `${v.toFixed(2)}x`;
    return formatLuxMoney(v, ccy);
  };
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Luxury Goods, Apparel, Footwear & Global Brand Houses Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestEndStores !== undefined) lines.push(`- **Directly Operated Stores / Boutiques:** ${Math.round(m.latestEndStores).toLocaleString("en-US")}`);
  if (m.latestSalesPerSqFt !== undefined) lines.push(`- **Sales / ${memoAreaUnit === "SQM" ? "Sq M" : "Sq Ft"}:** ${formatLuxPerSqFt(m.latestSalesPerSqFt, m.latestSalesPerSqFtCurrency ?? mCcy, memoAreaUnit)}`);
  if (m.latestCompSalesGrowthPct !== undefined) lines.push(`- **Comparable Sales Growth:** ${(m.latestCompSalesGrowthPct * 100).toFixed(1)}%`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Brand Revenue:** ${formatLuxMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? mCcy)}`);
  if (m.latestDtcSharePct !== undefined) lines.push(`- **DTC Penetration:** ${(m.latestDtcSharePct * 100).toFixed(1)}%`);
  if (m.latestEcomSharePct !== undefined) lines.push(`- **E-Commerce Penetration:** ${(m.latestEcomSharePct * 100).toFixed(1)}%`);
  if (m.latestGrossMarginPct !== undefined) lines.push(`- **Gross Margin:** ${(m.latestGrossMarginPct * 100).toFixed(1)}%`);
  if (m.latestEbitMarginPct !== undefined) lines.push(`- **Operating (EBIT) Margin:** ${(m.latestEbitMarginPct * 100).toFixed(1)}%`);
  if (m.latestDioDays !== undefined) lines.push(`- **Days Inventory Outstanding (DIO):** ${m.latestDioDays.toFixed(1)} days`);
  if (m.latestFcf !== undefined) lines.push(`- **Free Cash Flow:** ${formatLuxMoney(m.latestFcf, m.latestFcfCurrency ?? mCcy)}`);
  if (m.latestNetDebt !== undefined) lines.push(`- **Net Debt:** ${formatLuxMoney(m.latestNetDebt, m.latestNetDebtCurrency ?? mCcy)}`);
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

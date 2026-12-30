import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";

export type GrocCheckStatus = "PASS" | "WARNING" | "FAIL";
export type GrocCheckUnit = "CURRENCY" | "PERCENT" | "STORES" | "DAYS" | "TURNS" | "MULTIPLE" | "PER_UNIT";

export interface GrocCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface GrocAuditCheck {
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
  unit: GrocCheckUnit;
  status: GrocCheckStatus;
  detail: string;
  refs: GrocCellRef[];
}

export interface GrocPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  weeksInPeriod?: number;
  begStores?: number;
  storeOpenings?: number;
  storeClosures?: number;
  storeNetOther?: number;
  endStores?: number;
  groceryMerchSales?: number;
  groceryMerchSalesCcy?: string;
  pharmacySales?: number;
  pharmacySalesCcy?: string;
  fuelSales?: number;
  fuelSalesCcy?: string;
  membershipFeeRev?: number;
  membershipFeeRevCcy?: string;
  otherRetailRev?: number;
  otherRetailRevCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  salesPerStore?: number;
  salesPerStoreCcy?: string;
  compSalesPct?: number;
  compTrafficPct?: number;
  compBasketPct?: number;
  paidMembers?: number;
  membershipArpu?: number;
  membershipArpuCcy?: string;
  renewalRatePct?: number;
  fuelGallons?: number;
  fuelMarginPerGal?: number;
  fuelMarginPerGalCcy?: string;
  fuelGrossProfit?: number;
  fuelGrossProfitCcy?: string;
  pharmacyScripts?: number;
  revPerScript?: number;
  revPerScriptCcy?: string;
  cogs?: number;
  cogsCcy?: string;
  grossProfit?: number;
  grossProfitCcy?: string;
  grossProfitWasDerived?: boolean;
  grossMarginPct?: number;
  sgaExpense?: number;
  sgaExpenseCcy?: string;
  sgaOutflow?: number;
  sgaPct?: number;
  daExpense?: number;
  otherOpex?: number;
  ebit?: number;
  ebitCcy?: string;
  ebitMarginPct?: number;
  adjEbitda?: number;
  adjEbitdaCcy?: string;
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
  netLeverageX?: number;
  moneyTol: number;
}

export interface GrocAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndStores?: number;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestCompSalesPct?: number;
  latestRenewalRatePct?: number;
  latestGrossMarginPct?: number;
  latestEbitMarginPct?: number;
  latestInvTurnover?: number;
  latestDioDays?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestNetLeverageX?: number;
  latestCurrency: string;
}

export interface GrocAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: GrocAuditMetrics;
  schedule: GrocPeriodSchedule[];
  checks: GrocAuditCheck[];
  warnings: string[];
}

export interface GrocAuditOptions {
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

export function formatGrocMoney(v: number, currency = "USD"): string {
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const sym = currencySymbol(currency);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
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
  hadCents?: boolean;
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
    const hadCents = /(?:¢|\bcents?\b|\bcpg\b)/i.test(trimmed);
    const strCcy = inferCurrencyFromText(trimmed) ?? nfCcy;
    let s = trimmed
      .replace(/CN¥/g, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/g, "")
      .replace(/(?:\b|(?<=\d))bps\b/gi, "")
      .replace(/\/\s*(?:gal(?:lon)?|script|rx|member|store|club|warehouse)\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|cpg|cents?)\b/gi, "")
      .replace(/[$€£¥₹₩¢]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1");
    s = s.replace(/(?<=[\dKkMmBb])\s*(?:[x×]|stores?|clubs?|warehouses?|gallons?|gal|scripts?|members?|days?|turns?)\s*$/i, "").replace(/[%\s]/g, "");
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
    } else if (euLocale && !hadPercentSign && !hadMultipleX && !hadBps && !hadCents && inlineScale === undefined && /^[+-]?\d{1,3}\.\d{3}$/.test(s)) {
      s = s.replace(/\./g, "");
    } else if (/^[+-]?\d+,\d{1,2}$/.test(s) || (hadPercentSign && /^[+-]?\d+,\d{1,4}$/.test(s))) {
      s = s.replace(",", ".");
    } else {
      s = s.replace(/,/g, "");
    }
    if (/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) {
      const n = Number(s);
      if (Number.isFinite(n)) {
        return { value: n, hadPercentSign, hadBps, hadMultipleX, hadCents, inlineScale, currency: strCcy };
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
  if (/\(\s*(?:in\\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferCountScaleFromText(label: string): number {
  if (/\(\s*(?:in\s+)?(?:billions?(?:\s+of)?(?:\s*(?:gallons?|liters?|litres?|scripts?|members?|stores?|clubs?|warehouses?))?|B(?:\s*(?:gallons?|liters?|litres?|scripts?|members?|stores?))?|bn)\s*\)|\bin\s+billions?\b/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:millions?(?:\s+of)?(?:\s*(?:gallons?|liters?|litres?|scripts?|members?|stores?|clubs?|warehouses?))?|M(?:\s*(?:gallons?|liters?|litres?|scripts?|members?|stores?))?|MM|Mn)\s*\)|\bin\s+millions?\b/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?(?:\s+of)?(?:\s*(?:gallons?|liters?|litres?|scripts?|members?|stores?|clubs?|warehouses?))?|K(?:\s*(?:gallons?|liters?|litres?|scripts?|members?|stores?))?|'?000s?(?:\s*(?:gallons?|liters?|litres?|scripts?|members?|stores?))?)\s*\)|\bin\s+thousands?\b/i.test(label)) return 1e3;
  return 1;
}

function inferPerStoreScaleFromText(label: string): number | undefined {
  const std = inferMoneyScaleFromText(label);
  if (std !== undefined) return std;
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
    .replace(/\s*\(\s*(?:audited|unaudited|actual|actuals|est\.?|estimated|restated|preliminary|pro\s+forma|5[23][- ]?(?:weeks?|wks?))\s*\)\s*$/i, "")
    .trim();
  if (/^(?:FY|CY|LTM|TTM|3M|6M|9M|12M|YTD)\s*['’]?\d{2,4}(?:\/\d{2})?[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:Q[1-4]|[1-4]Q|[12]H|H[12])\s*['’]?(?:FY\s*)?\d{2,4}[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:19|20)\d{2}(?:\/\d{2})?[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[- ]['’]?\d{2,4}$/i.test(tBase)) return true;
  if (/^(?:FY|CY)?\s*\d{2,4}\s*[-/ ]?\s*(?:Q[1-4]|[12]H|H[12])[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:(?:fiscal\s+)?year|three\s+months|six\s+months|nine\s+months|twelve\s+months|quarter|5[23][- ]?(?:weeks?|wks?))\s+ended\b/i.test(tBase)) return true;
  const strippedDate = tBase.replace(/^(?:as\s+(?:of|at)\s+|ended\s+)/i, "").trim();
  if (/^(?:(?:19|20)\d{2}-\d{1,2}-\d{1,2}|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2})$/i.test(strippedDate)) {
    return parseExplicitDateParts(strippedDate) !== null;
  }
  return false;
}

type GrocKey =
  | "BEG_STORES"
  | "STORE_OPENINGS"
  | "STORE_CLOSURES"
  | "STORE_NET_OTHER"
  | "END_STORES"
  | "GROCERY_MERCH_SALES"
  | "PHARMACY_SALES"
  | "FUEL_SALES"
  | "MEMBERSHIP_FEE_REV"
  | "OTHER_RETAIL_REV"
  | "NET_SALES"
  | "TOTAL_REVENUE"
  | "SALES_PER_STORE"
  | "COMP_SALES_PCT"
  | "COMP_TRAFFIC_PCT"
  | "COMP_BASKET_PCT"
  | "PAID_MEMBERS"
  | "MEMBERSHIP_ARPU"
  | "RENEWAL_RATE_PCT"
  | "FUEL_GALLONS"
  | "FUEL_MARGIN_PER_GAL"
  | "FUEL_GROSS_PROFIT"
  | "PHARMACY_SCRIPTS"
  | "REV_PER_SCRIPT"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "SGA_EXPENSE"
  | "SGA_PCT"
  | "DA_EXPENSE"
  | "OTHER_OPEX"
  | "EBIT"
  | "EBIT_MARGIN_PCT"
  | "ADJ_EBITDA"
  | "INVENTORY"
  | "INV_TURNOVER"
  | "DIO_DAYS"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_MARGIN_PCT"
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "NET_LEVERAGE_X";

interface ClassifiedGrocRow {
  key: GrocKey;
  priority: number;
  additive?: boolean;
  isGenericMerch?: boolean;
  isLiter?: boolean;
}

function classifyGrocRow(rawLabel: string): ClassifiedGrocRow | null {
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
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:dollars?|euros?)\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+of\s+(?:gallons?|liters?|litres?|scripts?|members?))?|'?000s?|actuals?|exact|unscaled|%|bps|x|stores?|clubs?|warehouses?|M\s*(?:gallons?|liters?|litres?)|B\s*(?:gallons?|liters?|litres?)|gallons?|liters?|litres?|M\s*scripts?|scripts?|M\s*members?|members?|days?|turns?|cpg|cpl|cents\/gal|cents\/lit(?:er|re)|\$\/gal|\$\/lit(?:er|re)|\$\/script|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Comp Sales, Member Renewal, Fuel Margin $/gal or $/liter, Rev/Script, Membership ARPU, Sales/Store, Margins & Ratios
  if (/\b(?:(?:comparable|comp|identical|same[- ]store)\s+(?:customer\s+|guest\s+)?(?:traffic|transactions?|shopping\s+frequency)(?:\s+(?:growth|change))?)\b/i.test(lClean) && !hasLargeMoneyScaleMarker) {
    return { key: "COMP_TRAFFIC_PCT", priority: prio };
  }
  if (/\b(?:(?:comparable|comp|identical|same[- ]store)\s+(?:average\s+)?(?:basket|ticket)(?:\s+(?:size\s+)?(?:growth|change))?|average\s+(?:basket|ticket)\s+(?:growth|change))\b/i.test(lClean) && !hasLargeMoneyScaleMarker) {
    return { key: "COMP_BASKET_PCT", priority: prio };
  }
  if (/\b(?:(?:comparable|comp|identical|same[- ]store)\s+(?:store\s+|club\s+|warehouse\s+|merchandise\s+|grocery\s+|pharmacy\s+|inside\s+)?(?:sales?|revenues?)(?:\s+(?:ex[- ]fuel|without\s+fuel|excluding\s+fuel))?(?:\s+(?:growth|change))?)\b/i.test(lClean) && !hasLargeMoneyScaleMarker && !/\b(?:traffic|basket|ticket)\b/i.test(lClean)) {
    return { key: "COMP_SALES_PCT", priority: prio };
  }
  if (/\b(?:(?:member(?:ship)?|worldwide|u\.?s\.?\s+and\s+canada)\s+renewal\s+rate)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "RENEWAL_RATE_PCT", priority: prio };
  }
  if (/\b(?:(?:membership\s+fee\s+)?(?:revenue\s+)?per\s+(?:paid\s+)?member|membership\s+arpu|average\s+membership\s+fee)\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "MEMBERSHIP_ARPU", priority: prio };
  }
  if (
    /(?:\bfuel\s+(?:gross\s+)?margin\s*(?:per|\/)\s*(?:gal(?:lon)?|lit(?:er|re))\b|\bcents\s+per\s+(?:gal(?:lon)?|lit(?:er|re))\b|\bcpg\b|\bcpl\b|\bfuel\s+(?:gross\s+)?margin\s*\(\s*(?:(?:US|C|A)?\$|€|£|¢|cents?)\s*\/\s*(?:gal(?:lon)?|lit(?:er|re))\s*\))/i.test(l) &&
    !hasPctMarker &&
    !hasLargeMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    return { key: "FUEL_MARGIN_PER_GAL", priority: prio, isLiter: /lit(?:er|re)|\bcpl\b/i.test(l) };
  }
  if (/\b(?:(?:pharmacy\s+)?(?:revenue|sales)\s*(?:per|\/)\s*(?:prescription|script|\brx\b)|average\s+revenue\s+per\s+(?:prescription|script))\b/i.test(l) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "REV_PER_SCRIPT", priority: prio };
  }
  if (/\b(?:(?:average\s+|avg\.?\s+)?(?:net\s+)?(?:sales|revenue)\s*(?:per|\/)\s*(?:store|club|warehouse|location))\b/i.test(l) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "SALES_PER_STORE", priority: prio };
  }
  if (/\b(?:fuel\s+gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/(?:per|\/)\s*(?:gal|lit)/i.test(l)) {
    return { key: "FUEL_GROSS_PROFIT", priority: prio };
  }
  if (/\b(?:gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !/\bfuel\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "GROSS_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:sg&a|selling,?\s+general\s+and\s+administrative|operating,?\s+(?:selling,?\s+)?general\s+and\s+administrative)\b/i.test(lClean) && (hasPctMarker || /\b(?:ratio|as\s+%\s+of)\b/i.test(l)) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "SGA_PCT", priority: prio };
  }
  if (/\b(?:(?:operating|ebit)\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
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
  if (/\b(?:net\s+(?:debt\s*(?:\/|to)\s*(?:adj\.?\s*)?ebitda|leverage(?:\s+ratio)?))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "NET_LEVERAGE_X", priority: prio };
  }

  // 2. Store / Warehouse / Club Rollforward & Operational Volumes (Paid Members, Fuel Gallons/Liters, Pharmacy Scripts)
  const isCountCostGuard = /\b(?:costs?|expenses?|fees?|spend|pre[- ]?opening|impairment|charges?|sales|revenues?|margin|profit)\b/i.test(lClean);
  if (!isCountCostGuard && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    if (/\b(?:beginning|opening|beg\.?)\s+(?:retail\s+|total\s+)?(?:stores?|clubs?|warehouses?|locations?)\b/i.test(lClean)) {
      return { key: "BEG_STORES", priority: prio };
    }
    if (/\b(?:(?:new\s+)?(?:store|club|warehouse)\s+openings?|stores?\s+opened|clubs?\s+opened|warehouses?\s+opened)\b/i.test(lClean)) {
      return { key: "STORE_OPENINGS", priority: prio };
    }
    if (/\b(?:(?:store|club|warehouse)\s+closures?|stores?\s+closed|clubs?\s+closed|warehouses?\s+closed)\b/i.test(lClean)) {
      return { key: "STORE_CLOSURES", priority: prio };
    }
    if (/\b(?:(?:stores?|clubs?|warehouses?)\s+(?:acquired|disposed|transferred|relocated)|(?:store|club|warehouse)\s+(?:acquisitions?|dispositions?|transfers?|net\s+other))\b/i.test(lClean)) {
      return { key: "STORE_NET_OTHER", priority: prio };
    }
    if (/\b(?:(?:ending|end\.?|total)\s+(?:retail\s+)?(?:stores?|clubs?|warehouses?|locations?)|(?:store|club|warehouse)\s+count)\b/i.test(lClean) && !/\b(?:beginning|opening|beg\.?|openings?|closures?|per\s+store|per\s+club|per\s+warehouse)\b/i.test(lClean)) {
      return { key: "END_STORES", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
    }
    if (/\b(?:(?:total\s+)?paid\s+(?:household\s+)?members?(?:hips?)?|paid\s+cardholders?|club\s+members?)\b/i.test(lClean)) {
      return { key: "PAID_MEMBERS", priority: prio };
    }
    if (/\b(?:(?:retail\s+|road\s+transportation\s+)?fuel\s+(?:gallons?|liters?|litres?|volume)(?:\s+sold)?|(?:gallons?|liters?|litres?)\s+(?:of\s+fuel\s+)?sold)\b/i.test(lClean)) {
      return { key: "FUEL_GALLONS", priority: prio, isLiter: /lit(?:er|re)/i.test(l) };
    }
    if (/\b(?:(?:pharmacy\s+)?(?:prescriptions?|scripts?)\s+(?:filled|dispensed|volume)|30[- ]day\s+equivalent\s+prescriptions?)\b/i.test(lClean)) {
      return { key: "PHARMACY_SCRIPTS", priority: prio };
    }
  }

  // 3. COGS (matched before revenue!)
  if (/\b(?:cost\s+of\s+(?:net\s+sales?|sales?|revenues?|merchandise(?:\s+sold)?|goods\s+sold|products?\s+sold)|\bcogs\b|merchandise\s+costs?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "COGS", priority: isNonGaap ? 1 : isTotal ? 3 : 2 };
  }

  // 4. Retail Revenue Mix, Net Sales & Total Revenue
  const isNonRevGuard = /\b(?:cost\s+of|profit|margin|income|ebit|ebitda|expense|sg&a|inventory|per\s+store|per\s+club|per\s+warehouse|per\s+gal|per\s+lit(?:er|re)|per\s+script|per\s+member|arpu|gallons?|liters?|litres?|scripts?|prescriptions?|renewal|same[- ]store|comparable|comp\b|identical)\b/i.test(lClean);
  if (!isNonRevGuard && !hasPctMarker && !isGrowthOrChange) {
    if (
      /\b(?:total\s+(?:consolidated\s+)?(?:net\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|^total\s+(?:net\s+)?revenues?$|^total\s+sales$|^revenues?$)\b/i.test(lClean) &&
      !/\b(?:grocery|merchandise|inside|pharmacy|fuel|membership|other)\b/i.test(l)
    ) {
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
    if (/^(?:total\s+)?net\s+(?:merchandise\s+)?sales$/i.test(lClean)) {
      return { key: "NET_SALES", priority: isNonGaap ? 1 : 3 };
    }
    if (/^sales$/i.test(lClean)) {
      return { key: "NET_SALES", priority: isNonGaap ? 1 : 1 };
    }
    if (/\b(?:(?:retail\s+)?pharmacy(?:\s*(?:&|and)\s*(?:consumer\s+)?wellness)?\s+(?:revenues?|sales)|pharmacy\s*(?:&|and)\s*(?:consumer\s+)?wellness|prescription\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "PHARMACY_SALES", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:retail\s+|road\s+transportation\s+)?(?:fuel|gasoline|motor\s+fuel)\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "FUEL_SALES", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:grocery|supermarket|inside(?:\s+store)?|front[- ]of[- ]store|consumables?|merchandise\s+and\s+service)\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "GROCERY_MERCH_SALES", priority: prio, additive: !isTotal, isGenericMerch: false };
    }
    if (/\b(?:(?:general\s+merchandise|merchandise|seasonal|home\s+products?|apparel)\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "GROCERY_MERCH_SALES", priority: prio, additive: !isTotal, isGenericMerch: true };
    }
    if (/\b(?:other\s+(?:retail\s+|store\s+|operating\s+)?revenues?|advertising\s+and\s+other\s+revenues?)\b/i.test(lClean)) {
      return { key: "OTHER_RETAIL_REV", priority: prio, additive: !isTotal };
    }
  }
  // Membership fee / Walmart "Membership and other income" (allow "income" even though isNonRevGuard excludes generic income!)
  if (
    /\b(?:membership\s+(?:and\s+other\s+)?(?:fee\s+)?(?:revenues?|fees?|income))\b/i.test(lClean) &&
    !/\b(?:per\s+member|arpu|renewal|cost|expense)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange
  ) {
    return { key: "MEMBERSHIP_FEE_REV", priority: prio };
  }

  // 5. Gross Profit, SG&A, D&A, Other OpEx, EBIT, Adjusted EBITDA, Inventory, Cash Flow & Net Debt
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !/\bfuel\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\bmargin\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio };
  }
  if (/\b(?:(?:sg&a|selling,?\s+general\s+and\s+administrative|operating,?\s+(?:selling,?\s+)?general\s+and\s+administrative|operating\s+and\s+administrative)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%)\b/i.test(l)) {
    return { key: "SGA_EXPENSE", priority: prio };
  }
  if (/\b(?:depreciation(?:\s+and\s+amortization)?|\bd&a\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:accumulated|ebitda)\b/i.test(l)) {
    return { key: "DA_EXPENSE", priority: prio };
  }
  if (/\b(?:pre[- ]?opening\s+(?:costs?|expenses?)|restructuring(?:\s+(?:costs?|charges?|expenses?))?|other\s+operating\s+(?:expenses?|costs?|charges?)|^rent(?:\s+expense)?$|lifo\s+(?:charge|credit|expense))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "OTHER_OPEX", priority: prio, additive: !isTotal };
  }
  if (/\b(?:(?:consolidated\s+|adjusted\s+|adj\.?\s+)?operating\s+(?:income|profit)|\bebit\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|cash\s+flow|activities|ebitda)\b/i.test(l)) {
    const isAdjEbit = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "EBIT", priority: isNonGaap || isAdjEbit ? 1 : prio };
  }
  if (/\b(?:(?:adjusted|adj\.?|consolidated|total)?\s*ebitda)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|leverage|debt|multiple|ratio)\b/i.test(l)) {
    const isAdj = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "ADJ_EBITDA", priority: isNonGaap ? 1 : isAdj ? 3 : prio };
  }
  if (/\b(?:(?:ending\s+|merchandise\s+|total\s+)?inventor(?:y|ies))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:turnover|turns?|days?|dio|write|provision|impairment|change\s+in)\b/i.test(l)) {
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

const PCT_KEYS = new Set<GrocKey>([
  "COMP_SALES_PCT",
  "COMP_TRAFFIC_PCT",
  "COMP_BASKET_PCT",
  "RENEWAL_RATE_PCT",
  "GROSS_MARGIN_PCT",
  "SGA_PCT",
  "EBIT_MARGIN_PCT",
  "FCF_MARGIN_PCT",
]);
const MONEY_KEYS = new Set<GrocKey>([
  "GROCERY_MERCH_SALES",
  "PHARMACY_SALES",
  "FUEL_SALES",
  "MEMBERSHIP_FEE_REV",
  "OTHER_RETAIL_REV",
  "NET_SALES",
  "TOTAL_REVENUE",
  "FUEL_GROSS_PROFIT",
  "COGS",
  "GROSS_PROFIT",
  "SGA_EXPENSE",
  "DA_EXPENSE",
  "OTHER_OPEX",
  "EBIT",
  "ADJ_EBITDA",
  "INVENTORY",
  "OCF",
  "CAPEX",
  "FCF",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
]);
const COUNT_KEYS = new Set<GrocKey>([
  "BEG_STORES",
  "STORE_OPENINGS",
  "STORE_CLOSURES",
  "STORE_NET_OTHER",
  "END_STORES",
  "PAID_MEMBERS",
  "FUEL_GALLONS",
  "PHARMACY_SCRIPTS",
]);
const CORE_GROC_KEYS = new Set<GrocKey>([
  "GROCERY_MERCH_SALES",
  "PHARMACY_SALES",
  "FUEL_SALES",
  "MEMBERSHIP_FEE_REV",
  "PAID_MEMBERS",
  "MEMBERSHIP_ARPU",
  "RENEWAL_RATE_PCT",
  "FUEL_GALLONS",
  "FUEL_MARGIN_PER_GAL",
  "FUEL_GROSS_PROFIT",
  "PHARMACY_SCRIPTS",
  "REV_PER_SCRIPT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedGrocRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonGroceryPharmacySheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitGrocBanner =
    /\b(?:walmart|costco|kroger|albertsons|target\s+corp|target\b|cvs\s+health|cvs\b|walgreens|couche[- ]tard|circle\s+k|casey'?s|dollar\s+general|dollar\s+tree|sprouts\s+farmers|ahold\s+delhaize|tesco\b|bj'?s\s+wholesale|sam'?s\s+club|murphy\s+usa|grocery|supermarket|warehouse\s+club|convenience\s+store|drugstore|pharmacy\s+chain|mass\s+merchant|discount\s+retail|food\s+retail)\b/i.test(
      combined,
    );
  const distinctCoreKeys = new Set(
    rows
      .filter((r) => CORE_GROC_KEYS.has(r.classified.key) && !r.classified.isGenericMerch)
      .map((r) => r.classified.key),
  );
  const hasTrueGrocKey = distinctCoreKeys.size >= 1;
  const isHardOtherSector =
    /\b(?:revpar\b|hotel\s+adr\b|\badr\s*(?:\(|\/|per\s+room)|average\s+daily\s+rate\b|available\s+room|\bffo\b|\baffo\b|same[- ]store\s+noi|homes?\s+delivered|optioned\s+lots?|active\s+selling\s+communities|containerboard|mill\s+operating\s+rate|occ\s+fiber|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|bioreactor|pull[- ]through|gross[- ]to[- ]net|\bgtn\b|rnpv\b|\bndr\b|\bgrr\b|crpo\b|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|combined\s+ratio|tvpi\b|moic\b|(?:wireless|mobile|postpaid|prepaid|telecom|broadband|subscriber)\s+arpu\b|lvmh|herm[eè]s|richemont|kering|lululemon|nike\b|dtc\s+penetration|mcdonald'?s|starbucks|chipotle|domino'?s|yum!\s+brands|systemwide\s+sales|average\s+unit\s+volume|\bauv\b|franchise\s+royalt|restaurant[- ]level|new\s+vehicles?\s+retailed|sysco|us\s+foods|foodservice\s+distribut)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  const isSoftMarketplaceOrSaas = /\b(?:\bgmv\b|gross\s+merchandise\s+value|take\s+rate|\barr\b)\b/i.test(allDataText);
  if (isSoftMarketplaceOrSaas && !hasExplicitGrocBanner && !hasTrueGrocKey) return true;
  if (!hasExplicitGrocBanner && !hasTrueGrocKey) return true;
  if (!hasTrueGrocKey && !(hasExplicitGrocBanner && rows.length >= 2)) return true;
  return false;
}

export function runGroceryPharmacyAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: GrocAuditOptions,
): GrocAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: GrocAuditCheck[] = [];
  const schedule: GrocPeriodSchedule[] = [];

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
        standardLabel: "Institutional Grocery, Warehouse Clubs, Pharmacy Chains & Convenience Retail",
        periodCount: 0,
        latestCurrency: workbookCurrency,
      },
      schedule: [],
      checks: [],
      warnings: ["No spreadsheet workbook provided for Grocery, Warehouse Clubs, Pharmacy & Convenience Retail audit."],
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
      const classified = classifyGrocRow(label);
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
    if (isNonGroceryPharmacySheet(sheet.name, bannerText, extractedRows, numericDataLabelParts.join(" "))) continue;

    const ccyVotes = new Map<string, number>();
    for (const er of extractedRows) {
      if (!MONEY_KEYS.has(er.classified.key) && er.classified.key !== "SALES_PER_STORE" && er.classified.key !== "MEMBERSHIP_ARPU" && er.classified.key !== "REV_PER_SCRIPT") continue;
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
    const sheetHeaderText = `${sheet.name} ${bannerText}`;
    const isWarehouseClubPeer = /\b(?:costco|bj'?s\s+wholesale|sam'?s\s+club|warehouse\s+club)\b/i.test(sheetHeaderText);
    const isCStoreBanner = /\b(?:couche[- ]tard|circle\s+k|casey'?s|murphy\s+usa|convenience\s+store|c[- ]store)\b/i.test(sheetHeaderText);

    const keyUsesWholePct = new Map<GrocKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      for (const pc of periodCols) {
        for (const er of extractedRows) {
          if (er.classified.key !== pk) continue;
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          if (!cell || cellHasRealPercentFmt(cell)) continue;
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
    const prevSeriesEndStores = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: GrocCellRef }>();
    const prevSeriesEndInv = new Map<string, { value: number; ccy: string; period: string; pInfo: PeriodKindInfo; ref: GrocCellRef }>();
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
        ref: GrocCellRef;
        extraRefs?: GrocCellRef[];
        priority: number;
        scale: number;
        ccy: string;
        additive?: boolean;
        isLiter?: boolean;
      }

      const vals = new Map<GrocKey, ValEntry>();
      const errKeys = new Map<GrocKey, { code: string; ref: GrocCellRef; priority: number }>();
      const additiveCcyMismatches: Array<{ key: GrocKey; refs: GrocCellRef[]; ccys: Set<string> }> = [];

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: GrocCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          const prevErr = errKeys.get(er.classified.key);
          if (!prevErr || er.classified.priority > prevErr.priority) {
            errKeys.set(er.classified.key, { code: ec, ref, priority: er.classified.priority });
          }
          continue;
        }
        const key = er.classified.key;
        const useEuForKey =
          isEuLocale &&
          !PCT_KEYS.has(key) &&
          !COUNT_KEYS.has(key) &&
          key !== "SALES_PER_STORE" &&
          key !== "NET_LEVERAGE_X" &&
          key !== "INV_TURNOVER" &&
          key !== "DIO_DAYS" &&
          key !== "FUEL_MARGIN_PER_GAL" &&
          key !== "MEMBERSHIP_ARPU" &&
          key !== "REV_PER_SCRIPT";
        const parsed = parseNumericWithCurrency(cell, useEuForKey);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) v = v / 10000;
          else if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && keyUsesWholePct.get(key)) v = v / 100;
        } else if (key === "FUEL_MARGIN_PER_GAL") {
          if (parsed.hadCents || (!parsed.currency && /(?:¢|\bcents?\b|\bcpg\b|\bcpl\b)/i.test(er.label))) v = v / 100;
        } else if (key === "SALES_PER_STORE") {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const rowScale = inferPerStoreScaleFromText(er.label);
            if (rowScale !== undefined) {
              usedScale = rowScale;
              v = v * usedScale;
            }
          }
        } else if (key === "MEMBERSHIP_ARPU" || key === "REV_PER_SCRIPT") {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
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
        } else if (COUNT_KEYS.has(key)) {
          usedScale = parsed.inlineScale !== undefined ? parsed.inlineScale : inferCountScaleFromText(er.label);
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
            isLiter: er.classified.isLiter,
          });
        } else if (er.classified.additive && existing.additive && er.classified.priority === existing.priority) {
          if (existing.ccy === resolvedCcy) {
            existing.value += v;
            existing.scale = Math.max(existing.scale, usedScale);
            existing.extraRefs = [...(existing.extraRefs ?? []), ref];
          } else {
            let mm = additiveCcyMismatches.find((x) => x.key === key);
            if (!mm) {
              mm = { key, refs: [existing.ref, ...(existing.extraRefs ?? [])], ccys: new Set([existing.ccy]) };
              additiveCcyMismatches.push(mm);
            }
            mm.refs.push(ref);
            mm.ccys.add(resolvedCcy);
          }
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set(
        [...vals.entries()]
          .filter(([k]) => MONEY_KEYS.has(k) || k === "SALES_PER_STORE" || k === "MEMBERSHIP_ARPU" || k === "REV_PER_SCRIPT" || k === "FUEL_MARGIN_PER_GAL")
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: GrocCheckUnit,
        status: GrocCheckStatus,
        detail: string,
        refs: GrocCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `GROC-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: GrocCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "GROC_CURRENCY_MISMATCH",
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
          `GROC_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const entryRefs = (e: ValEntry): GrocCellRef[] => [e.ref, ...(e.extraRefs ?? [])];
      const additiveMismatchKeys = new Set<GrocKey>();
      for (const mm of additiveCcyMismatches) {
        additiveMismatchKeys.add(mm.key);
        const ccyList = [...mm.ccys].join(" vs ");
        pushCheck(
          "GROC_CURRENCY_MISMATCH",
          `Currency Mismatch in ${mm.key.replace(/_/g, " ")} (${pc.label})`,
          "Single currency",
          ccyList,
          "CURRENCY",
          "FAIL",
          `Cannot sum additive ${mm.key.replace(/_/g, " ")} rows across mismatched currencies (${ccyList}) without explicit FX conversion.`,
          mm.refs,
        );
      }

      const begStoresE = vals.get("BEG_STORES");
      const openStoresE = vals.get("STORE_OPENINGS");
      const closeStoresE = vals.get("STORE_CLOSURES");
      const otherStoresE = vals.get("STORE_NET_OTHER");
      const endStoresE = vals.get("END_STORES");
      const grocSalesE = vals.get("GROCERY_MERCH_SALES");
      const pharmSalesE = vals.get("PHARMACY_SALES");
      const fuelSalesE = vals.get("FUEL_SALES");
      const memFeeE = vals.get("MEMBERSHIP_FEE_REV");
      const otherRevE = vals.get("OTHER_RETAIL_REV");
      const netSalesE = vals.get("NET_SALES");
      const explicitTotRevE = vals.get("TOTAL_REVENUE");
      const totRevE = explicitTotRevE ?? netSalesE;
      const salesStoreE = vals.get("SALES_PER_STORE");
      const compSalesE = vals.get("COMP_SALES_PCT");
      const compTrafE = vals.get("COMP_TRAFFIC_PCT");
      const compBaskE = vals.get("COMP_BASKET_PCT");
      const paidMemE = vals.get("PAID_MEMBERS");
      const memArpuE = vals.get("MEMBERSHIP_ARPU");
      const renewE = vals.get("RENEWAL_RATE_PCT");
      const fuelGalE = vals.get("FUEL_GALLONS");
      const fuelMgnGalE = vals.get("FUEL_MARGIN_PER_GAL");
      const fuelGpE = vals.get("FUEL_GROSS_PROFIT");
      const scriptsE = vals.get("PHARMACY_SCRIPTS");
      const revScriptE = vals.get("REV_PER_SCRIPT");
      const cogsE = vals.get("COGS");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN_PCT");
      const sgaE = vals.get("SGA_EXPENSE");
      const sgaPctE = vals.get("SGA_PCT");
      const daE = vals.get("DA_EXPENSE");
      const otherOpexE = vals.get("OTHER_OPEX");
      const ebitE = vals.get("EBIT");
      const ebitMgnE = vals.get("EBIT_MARGIN_PCT");
      const ebitdaE = vals.get("ADJ_EBITDA");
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
      const compPctTol = 0.0025;
      const marginPctTol = 0.001;
      const tightMarginPctTol = 0.0005;
      const isAmbiguousYtd = pInfo.kind === "YTD" && pInfo.months === 0;
      const annFactor = pInfo.months > 0 && pInfo.months < 12 ? 12 / pInfo.months : pInfo.weeks === 53 ? 52 / 53 : 1;
      const annFactors = pInfo.months > 0 && pInfo.months < 12 ? [12 / pInfo.months] : pInfo.weeks === 53 ? [52 / 53, 1] : [1];
      const exFeeRevE = isWarehouseClubPeer && memFeeE && explicitTotRevE ? (netSalesE ?? grocSalesE) : undefined;

      // Domain guards
      let begStoresInv = false;
      let openStoresInv = false;
      let endStoresInv = false;
      let totRevInv = false;
      let gmInv = false;
      let renewInv = false;
      let invInv = false;
      let debtInv = false;
      let cashInv = false;

      if (begStoresE && begStoresE.value < 0) {
        begStoresInv = true;
        pushCheck("GROC_BEG_STORES_DOMAIN_ERR", `Negative Beginning Store Count (${pc.label})`, ">= 0 stores", begStoresE.value, "STORES", "FAIL", `Beginning store/club count cannot be negative.`, [begStoresE.ref]);
      }
      if (openStoresE && openStoresE.value < 0) {
        openStoresInv = true;
        pushCheck("GROC_OPENINGS_DOMAIN_ERR", `Negative Store Openings (${pc.label})`, ">= 0 stores", openStoresE.value, "STORES", "FAIL", `New store/club openings cannot be negative.`, [openStoresE.ref]);
      }
      if (endStoresE && endStoresE.value < 0) {
        endStoresInv = true;
        pushCheck("GROC_STORES_DOMAIN_ERR", `Negative Ending Store Count (${pc.label})`, ">= 0 stores", endStoresE.value, "STORES", "FAIL", `Ending store/club count cannot be negative.`, [endStoresE.ref]);
      }
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("GROC_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Retail Revenue must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("GROC_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(1)}%) cannot exceed 100.0%.`, [gmE.ref]);
      }
      if (renewE && (renewE.value < 0 || renewE.value > 1.0)) {
        renewInv = true;
        pushCheck("GROC_RENEWAL_DOMAIN_ERR", `Member Renewal Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", renewE.value, "PERCENT", "FAIL", `Member Renewal Rate (${(renewE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [renewE.ref]);
      }
      if (invE && invE.value <= 0) {
        invInv = true;
        pushCheck("GROC_INV_DOMAIN_ERR", `Non-Positive Merchandise Inventory (${pc.label})`, "> 0", invE.value, "CURRENCY", "FAIL", `Merchandise inventory must be positive.`, [invE.ref], undefined, invE.ccy);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("GROC_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("GROC_CASH_DOMAIN_ERR", `Negative Cash / Bank Overdraft (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash (${formatGrocMoney(cashE.value, cashE.ccy)}) is negative (bank overdraft).`, [cashE.ref], undefined, cashE.ccy);
      }
      if (ebitdaE && ebitdaE.value <= 0 && netLevE && netLevE.value !== 0) {
        pushCheck("GROC_NET_LEVERAGE_DOMAIN_ERR", `Net Leverage Reported on Non-Positive EBITDA (${pc.label})`, "N/M (EBITDA <= 0)", netLevE.value, "MULTIPLE", "FAIL", `Reported Net Leverage (${netLevE.value.toFixed(2)}x) is economically meaningless (N/M) when Adjusted EBITDA is non-positive.`, [ebitdaE.ref, netLevE.ref]);
      }

      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? pInfo.kind : undefined;

      // 1. Store / Warehouse / Club Rollforward & Strict-Adjacency Carryforward
      if (begStoresE && !begStoresInv && openStoresE && !openStoresInv && closeStoresE && endStoresE && !endStoresInv) {
        const netOtherVal = otherStoresE ? otherStoresE.value : 0;
        const expEnd = begStoresE.value + openStoresE.value - Math.abs(closeStoresE.value) + netOtherVal;
        const diff = endStoresE.value - expEnd;
        const otherPart = otherStoresE ? ` + Other/Acq (${netOtherVal >= 0 ? "+" : ""}${netOtherVal.toFixed(0)})` : "";
        pushCheck(
          "GROC_STORE_ROLLFORWARD",
          `Store / Warehouse Count Rollforward (Beg + Openings − Closures${otherStoresE ? " + Other" : ""}) (${pc.label})`,
          expEnd,
          endStoresE.value,
          "STORES",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `Beg Stores (${begStoresE.value.toFixed(0)}) + Openings (${openStoresE.value.toFixed(0)}) − Closures (${Math.abs(closeStoresE.value).toFixed(0)})${otherPart} = ${expEnd.toFixed(0)} vs Ending Stores ${endStoresE.value.toFixed(0)}.`,
          [begStoresE.ref, openStoresE.ref, closeStoresE.ref, ...(otherStoresE ? [otherStoresE.ref] : []), endStoresE.ref],
          diff,
        );
      }
      const prevSt = seriesKey ? prevSeriesEndStores.get(seriesKey) : undefined;
      if (prevSt && begStoresE && !begStoresInv && isConsecutivePeriod(prevSt.pInfo, pInfo)) {
        const diff = begStoresE.value - prevSt.value;
        pushCheck(
          "GROC_STORE_CARRYFORWARD",
          `Store / Warehouse Carryforward (${prevSt.period} End → ${pc.label} Beg)`,
          prevSt.value,
          begStoresE.value,
          "STORES",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `${prevSt.period} Ending Stores (${prevSt.value.toFixed(0)}) vs ${pc.label} Beginning Stores (${begStoresE.value.toFixed(0)}).`,
          [prevSt.ref, begStoresE.ref],
          diff,
        );
      }
      if (seriesKey && endStoresE && !endStoresInv) {
        prevSeriesEndStores.set(seriesKey, { value: endStoresE.value, period: pc.label, pInfo, ref: endStoresE.ref });
      }

      // 2. Retail Revenue Mix Bridge (Grocery/Merch or Net Sales + Pharmacy + Fuel + Membership Fees + Other = Total Revenue)
      const revBaseTargetE = explicitTotRevE ?? netSalesE;
      const revParts: ValEntry[] = explicitTotRevE
        ? (grocSalesE
            ? [grocSalesE, pharmSalesE, fuelSalesE, memFeeE, otherRevE]
            : [netSalesE, pharmSalesE, fuelSalesE, memFeeE, otherRevE]
          ).filter((x): x is ValEntry => Boolean(x))
        : netSalesE
          ? [grocSalesE, pharmSalesE, fuelSalesE, memFeeE, otherRevE].filter((x): x is ValEntry => Boolean(x))
          : [];
      const revStreamLineCount = revParts.reduce((n, e) => n + 1 + (e.extraRefs?.length ?? 0), 0);
      const hasAdditiveRevCcyMismatch =
        additiveMismatchKeys.has("GROCERY_MERCH_SALES") ||
        additiveMismatchKeys.has("PHARMACY_SALES") ||
        additiveMismatchKeys.has("FUEL_SALES") ||
        additiveMismatchKeys.has("OTHER_RETAIL_REV");
      if (revBaseTargetE && !totRevInv && revStreamLineCount >= 2 && !hasAdditiveRevCcyMismatch) {
        if (!hasCurrencyMismatch("Retail Revenue Mix", "CURRENCY", [...revParts, revBaseTargetE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = revBaseTargetE.value - expRev;
          const tol = localMoneyTol(...revParts, revBaseTargetE);
          pushCheck(
            "GROC_REV_MIX_PROOF",
            `Retail Revenue Mix Bridge (${pc.label})`,
            expRev,
            revBaseTargetE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of retail revenue streams = ${formatGrocMoney(expRev, revBaseTargetE.ccy)} vs ${explicitTotRevE ? "Total Revenue" : "Net Sales"} ${formatGrocMoney(revBaseTargetE.value, revBaseTargetE.ccy)}.`,
            [...revParts.flatMap((e) => entryRefs(e)), revBaseTargetE.ref],
            diff,
            revBaseTargetE.ccy,
          );
        }
      }

      // 3. Comparable / Identical Store Sales Decomposition (Traffic + Basket)
      if (compSalesE && compTrafE && compBaskE) {
        const expAdd = compTrafE.value + compBaskE.value;
        const expMult = (1 + compTrafE.value) * (1 + compBaskE.value) - 1;
        const useMult = Math.abs(compSalesE.value - expMult) < Math.abs(compSalesE.value - expAdd);
        const expComp = useMult ? expMult : expAdd;
        const diff = compSalesE.value - expComp;
        pushCheck(
          "GROC_COMP_SALES_DECOMP_PROOF",
          `Identical / Comp Sales Decomposition (${useMult ? "(1+Traffic)(1+Basket)−1" : "Traffic + Basket"}) (${pc.label})`,
          expComp,
          compSalesE.value,
          "PERCENT",
          Math.abs(diff) <= compPctTol ? "PASS" : "FAIL",
          `Traffic (${(compTrafE.value * 100).toFixed(2)}%) & Basket (${(compBaskE.value * 100).toFixed(2)}%) → ${(expComp * 100).toFixed(2)}% vs reported Comp Sales ${(compSalesE.value * 100).toFixed(2)}%.`,
          [compTrafE.ref, compBaskE.ref, compSalesE.ref],
          diff,
        );
      }

      // 4. Average Sales per Store / Club Proof
      const storeSalesBaseE = totRevE && !totRevInv ? totRevE : grocSalesE;
      if (!isAmbiguousYtd && storeSalesBaseE && endStoresE && !endStoresInv && endStoresE.value > 0 && salesStoreE) {
        if (!hasCurrencyMismatch("Sales per Store", "CURRENCY", [storeSalesBaseE, salesStoreE])) {
          const avgSt = begStoresE && !begStoresInv && begStoresE.value > 0 ? (begStoresE.value + endStoresE.value) / 2 : undefined;
          const salesBases: Array<{ entry: ValEntry; label: string }> = [{ entry: storeSalesBaseE, label: "Sales" }];
          if (exFeeRevE && exFeeRevE !== storeSalesBaseE && exFeeRevE.ccy === salesStoreE.ccy) {
            salesBases.push({ entry: exFeeRevE, label: "Ex-Fee Net Sales" });
          }
          let bestStCand: { exp: number; useAvg: boolean; base: ValEntry; baseLabel: string; af: number } | undefined;
          for (const sb of salesBases) {
            for (const af of annFactors) {
              const cEnd = { exp: (sb.entry.value * af) / endStoresE.value, useAvg: false, base: sb.entry, baseLabel: sb.label, af };
              if (!bestStCand || Math.abs(salesStoreE.value - cEnd.exp) < Math.abs(salesStoreE.value - bestStCand.exp)) bestStCand = cEnd;
              if (avgSt) {
                const cAvg = { exp: (sb.entry.value * af) / avgSt, useAvg: true, base: sb.entry, baseLabel: sb.label, af };
                if (Math.abs(salesStoreE.value - cAvg.exp) < Math.abs(salesStoreE.value - bestStCand.exp)) bestStCand = cAvg;
              }
            }
          }
          const bestSt = bestStCand!;
          const diff = salesStoreE.value - bestSt.exp;
          const tol = Math.max(5000, 0.015 * Math.abs(bestSt.exp));
          pushCheck(
            "GROC_SALES_PER_STORE_PROOF",
            `Average Sales per Store / Club Proof (${pc.label})`,
            bestSt.exp,
            salesStoreE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${bestSt.af !== 1 ? "Annualized " : ""}${bestSt.baseLabel} (${formatGrocMoney(bestSt.base.value * bestSt.af, salesStoreE.ccy)}) / ${bestSt.useAvg ? `Avg Stores (${avgSt!.toFixed(1)})` : `End Stores (${endStoresE.value.toFixed(0)})`} = ${formatGrocMoney(bestSt.exp, salesStoreE.ccy)} vs reported ${formatGrocMoney(salesStoreE.value, salesStoreE.ccy)}.`,
            [bestSt.base.ref, ...(bestSt.useAvg && begStoresE ? [begStoresE.ref] : []), endStoresE.ref, salesStoreE.ref],
            diff,
            salesStoreE.ccy,
          );
        }
      }

      // 5. Warehouse Club Membership ARPU, C-Store Fuel Gross Profit & Pharmacy Rev/Script Proofs
      if (!isAmbiguousYtd && memFeeE && paidMemE && paidMemE.value > 0 && memArpuE) {
        if (!hasCurrencyMismatch("Membership Fee ARPU", "PER_UNIT", [memFeeE, memArpuE])) {
          let bestArpu = { exp: (memFeeE.value * annFactors[0]!) / paidMemE.value, af: annFactors[0]! };
          for (const af of annFactors) {
            const exp = (memFeeE.value * af) / paidMemE.value;
            if (Math.abs(memArpuE.value - exp) < Math.abs(memArpuE.value - bestArpu.exp)) bestArpu = { exp, af };
          }
          const diff = memArpuE.value - bestArpu.exp;
          const tol = Math.max(0.5, 0.015 * Math.abs(bestArpu.exp));
          pushCheck(
            "GROC_MEMBERSHIP_ARPU_PROOF",
            `Membership Fee Revenue per Paid Member Proof (${pc.label})`,
            bestArpu.exp,
            memArpuE.value,
            "PER_UNIT",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Membership Fees (${formatGrocMoney(memFeeE.value * bestArpu.af, memArpuE.ccy)}) / Paid Members (${paidMemE.value.toLocaleString("en-US")}) = ${formatGrocMoney(bestArpu.exp, memArpuE.ccy)} vs reported ${formatGrocMoney(memArpuE.value, memArpuE.ccy)}.`,
            [memFeeE.ref, paidMemE.ref, memArpuE.ref],
            diff,
            memArpuE.ccy,
          );
        }
      }
      if (fuelGalE && fuelGalE.value > 0 && fuelMgnGalE && fuelGpE && Boolean(fuelGalE.isLiter) === Boolean(fuelMgnGalE.isLiter)) {
        if (!hasCurrencyMismatch("Fuel Gross Profit", "CURRENCY", [fuelMgnGalE, fuelGpE])) {
          const volUnit = fuelGalE.isLiter ? "Liters" : "Gallons";
          const unitShort = fuelGalE.isLiter ? "L" : "gal";
          const expFuelGp = fuelGalE.value * fuelMgnGalE.value;
          const diff = fuelGpE.value - expFuelGp;
          const tol = localMoneyTol(fuelGpE);
          pushCheck(
            "GROC_FUEL_GROSS_PROFIT_PROOF",
            `Fuel Gross Profit Proof (Fuel ${volUnit} × Margin/${unitShort}) (${pc.label})`,
            expFuelGp,
            fuelGpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Fuel ${volUnit} (${fuelGalE.value.toLocaleString("en-US")}) × Margin (${formatGrocMoney(fuelMgnGalE.value, fuelGpE.ccy)}/${unitShort}) = ${formatGrocMoney(expFuelGp, fuelGpE.ccy)} vs Fuel Gross Profit ${formatGrocMoney(fuelGpE.value, fuelGpE.ccy)}.`,
            [fuelGalE.ref, fuelMgnGalE.ref, fuelGpE.ref],
            diff,
            fuelGpE.ccy,
          );
        }
      }
      if (pharmSalesE && scriptsE && scriptsE.value > 0 && revScriptE) {
        if (!hasCurrencyMismatch("Pharmacy Revenue per Script", "PER_UNIT", [pharmSalesE, revScriptE])) {
          const expRps = pharmSalesE.value / scriptsE.value;
          const diff = revScriptE.value - expRps;
          const tol = Math.max(0.5, 0.015 * Math.abs(expRps));
          pushCheck(
            "GROC_PHARMACY_REV_PER_SCRIPT_PROOF",
            `Pharmacy Revenue per Prescription Proof (${pc.label})`,
            expRps,
            revScriptE.value,
            "PER_UNIT",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Pharmacy Sales (${formatGrocMoney(pharmSalesE.value, revScriptE.ccy)}) / Prescriptions (${scriptsE.value.toLocaleString("en-US")}) = ${formatGrocMoney(expRps, revScriptE.ccy)} vs reported ${formatGrocMoney(revScriptE.value, revScriptE.ccy)}.`,
            [...entryRefs(pharmSalesE), scriptsE.ref, revScriptE.ref],
            diff,
            revScriptE.ccy,
          );
        }
      }

      // 6. Gross Profit Bridge & Gross Margin %, SG&A %, Operating Income Bridge & Margin %
      let gpUsesExFeeBase = false;
      if (totRevE && !totRevInv && cogsE && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, cogsE, gpE])) {
          const effCogs = expenseOutflow(cogsE);
          const expTot = totRevE.value - effCogs;
          const expExFee = exFeeRevE && exFeeRevE.ccy === totRevE.ccy ? exFeeRevE.value - effCogs : undefined;
          const useExFee = expExFee !== undefined && Math.abs(gpE.value - expExFee) < Math.abs(gpE.value - expTot);
          gpUsesExFeeBase = useExFee;
          const expGp = useExFee ? expExFee! : expTot;
          const revUsed = useExFee ? exFeeRevE! : totRevE;
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(revUsed, cogsE, gpE);
          pushCheck(
            "GROC_GROSS_PROFIT_PROOF",
            `Retail Gross Profit Bridge (${useExFee ? "Ex-Fee Net Sales" : "Total Revenue"} − COGS) (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${useExFee ? "Ex-Fee Net Sales" : "Total Revenue"} (${formatGrocMoney(revUsed.value, gpE.ccy)}) − COGS (${formatGrocMoney(effCogs, gpE.ccy)}) = ${formatGrocMoney(expGp, gpE.ccy)} vs Gross Profit ${formatGrocMoney(gpE.value, gpE.ccy)}.`,
            [revUsed.ref, cogsE.ref, gpE.ref],
            diff,
            gpE.ccy,
          );
        }
      }
      const effGpVal = gpE ? gpE.value : totRevE && cogsE && totRevE.ccy === cogsE.ccy ? totRevE.value - expenseOutflow(cogsE) : undefined;
      const gmDenomE = gpUsesExFeeBase && exFeeRevE ? exFeeRevE : totRevE;
      if (totRevE && !totRevInv && gmE && !gmInv && (gpE || cogsE)) {
        const gmEntries = [gmDenomE!, ...(gpE ? [gpE] : [cogsE!])];
        if (!hasCurrencyMismatch("Gross Margin", "PERCENT", gmEntries)) {
          const expGmMain = effGpVal! / gmDenomE!.value;
          const expGmAlt = !gpUsesExFeeBase && exFeeRevE && exFeeRevE.ccy === totRevE.ccy && gpE ? gpE.value / exFeeRevE.value : undefined;
          const useAltExFee = expGmAlt !== undefined && Math.abs(gmE.value - expGmAlt) < Math.abs(gmE.value - expGmMain);
          if (useAltExFee) gpUsesExFeeBase = true;
          const expGm = useAltExFee ? expGmAlt! : expGmMain;
          const usedDenom = useAltExFee ? exFeeRevE! : gmDenomE!;
          const diff = gmE.value - expGm;
          pushCheck(
            "GROC_GROSS_MARGIN_PROOF",
            `Retail Gross Margin Proof (Gross Profit ÷ ${useAltExFee || gpUsesExFeeBase ? "Ex-Fee Net Sales" : "Total Revenue"}) (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatGrocMoney(effGpVal!, usedDenom.ccy)}) / ${useAltExFee || gpUsesExFeeBase ? "Ex-Fee Net Sales" : "Total Revenue"} (${formatGrocMoney(usedDenom.value, usedDenom.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            [usedDenom.ref, ...(gpE ? [gpE.ref] : [cogsE!.ref]), gmE.ref],
            diff,
            usedDenom.ccy,
          );
        }
      }
      const sgaOutVal = sgaE ? expenseOutflow(sgaE) : undefined;
      const sgaSignedOutVal =
        sgaE && cogsE && cogsE.value !== 0 && sgaE.value !== 0 && Math.sign(cogsE.value) !== Math.sign(sgaE.value)
          ? (cogsE.value > 0 ? sgaE.value : -sgaE.value)
          : sgaOutVal;
      const daOutVal = daE ? expenseOutflow(daE) : undefined;
      const otherOpexOutVal = otherOpexE ? expenseOutflow(otherOpexE) : undefined;
      if (sgaE && totRevE && !totRevInv && sgaPctE) {
        if (!hasCurrencyMismatch("SG&A Ratio %", "PERCENT", [sgaE, totRevE])) {
          const expSgaPct = sgaOutVal! / totRevE.value;
          const diff = sgaPctE.value - expSgaPct;
          pushCheck(
            "GROC_SGA_PCT_PROOF",
            `SG&A Expense % of Revenue Proof (${pc.label})`,
            expSgaPct,
            sgaPctE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `SG&A Expense (${formatGrocMoney(sgaOutVal!, totRevE.ccy)}) / Total Revenue (${formatGrocMoney(totRevE.value, totRevE.ccy)}) = ${(expSgaPct * 100).toFixed(2)}% vs reported ${(sgaPctE.value * 100).toFixed(2)}%.`,
            [sgaE.ref, totRevE.ref, sgaPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if ((gpE || (totRevE && cogsE)) && sgaE && ebitE) {
        const ebEntries = [
          ...(gpE ? [gpE] : [totRevE!, cogsE!]),
          sgaE,
          ...(daE ? [daE] : []),
          ...(otherOpexE ? [otherOpexE] : []),
          ...(gpUsesExFeeBase && memFeeE ? [memFeeE] : []),
          ebitE,
        ];
        if (!hasCurrencyMismatch("Operating Income Bridge", "CURRENCY", ebEntries)) {
          const gpBaseRaw = gpE ? gpE.value : totRevE!.value - expenseOutflow(cogsE!);
          const gpBase = gpUsesExFeeBase && memFeeE && memFeeE.ccy === ebitE.ccy ? gpBaseRaw + memFeeE.value : gpBaseRaw;
          const othDed = otherOpexOutVal ?? 0;
          const othDesc = otherOpexOutVal !== undefined ? ` − Other OpEx (${formatGrocMoney(otherOpexOutVal, ebitE.ccy)})` : "";
          const othSuf = otherOpexOutVal !== undefined ? " − Other OpEx" : "";
          const gpLabelStr = gpUsesExFeeBase && memFeeE ? `Gross Profit + Membership Fees (${formatGrocMoney(gpBase, ebitE.ccy)})` : `Gross Profit (${formatGrocMoney(gpBase, ebitE.ccy)})`;
          const candidates: Array<{ exp: number; desc: string; suffix: string }> = [
            {
              exp: gpBase - sgaSignedOutVal! - othDed,
              desc: `${gpLabelStr} − SG&A (${formatGrocMoney(sgaSignedOutVal!, ebitE.ccy)})${othDesc}`,
              suffix: othSuf,
            },
          ];
          if (daOutVal !== undefined) {
            candidates.push({
              exp: gpBase - sgaSignedOutVal! - othDed - daOutVal,
              desc: `${gpLabelStr} − SG&A (${formatGrocMoney(sgaSignedOutVal!, ebitE.ccy)})${othDesc} − D&A (${formatGrocMoney(daOutVal, ebitE.ccy)})`,
              suffix: `${othSuf} − D&A`,
            });
          }
          let best = candidates[0]!;
          for (const c of candidates) {
            if (Math.abs(ebitE.value - c.exp) < Math.abs(ebitE.value - best.exp)) best = c;
          }
          const diff = ebitE.value - best.exp;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "GROC_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (GP − SG&A${best.suffix}) (${pc.label})`,
            best.exp,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${best.desc} = ${formatGrocMoney(best.exp, ebitE.ccy)} vs reported EBIT ${formatGrocMoney(ebitE.value, ebitE.ccy)}.`,
            ebEntries.flatMap((e) => entryRefs(e)),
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
            "GROC_EBIT_MARGIN_PROOF",
            `Operating (EBIT) Margin Proof (${pc.label})`,
            expEbitMgn,
            ebitMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `Operating Income (${formatGrocMoney(ebitE.value, totRevE.ccy)}) / Total Revenue (${formatGrocMoney(totRevE.value, totRevE.ccy)}) = ${(expEbitMgn * 100).toFixed(2)}% vs reported ${(ebitMgnE.value * 100).toFixed(2)}%.`,
            [ebitE.ref, totRevE.ref, ebitMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 7. Inventory Turnover & DIO (Ending or Avg Inventory, 365 or 360 days, 53-week dual-candidate)
      const prevInv = seriesKey ? prevSeriesEndInv.get(seriesKey) : undefined;
      const avgInvVal =
        invE && !invInv && prevInv && prevInv.ccy === invE.ccy && isConsecutivePeriod(prevInv.pInfo, pInfo) && prevInv.value > 0
          ? (prevInv.value + invE.value) / 2
          : undefined;
      if (!isAmbiguousYtd && cogsE && invE && !invInv && invTurnE) {
        if (!hasCurrencyMismatch("Inventory Turnover", "TURNS", [cogsE, invE])) {
          let bestTurn: { exp: number; useAvg: boolean; annCogs: number } | undefined;
          for (const af of annFactors) {
            const annCogs = expenseOutflow(cogsE) * af;
            const cEnd = { exp: annCogs / invE.value, useAvg: false, annCogs };
            if (!bestTurn || Math.abs(invTurnE.value - cEnd.exp) < Math.abs(invTurnE.value - bestTurn.exp)) bestTurn = cEnd;
            if (avgInvVal !== undefined) {
              const cAvg = { exp: annCogs / avgInvVal, useAvg: true, annCogs };
              if (Math.abs(invTurnE.value - cAvg.exp) < Math.abs(invTurnE.value - bestTurn.exp)) bestTurn = cAvg;
            }
          }
          const bt = bestTurn!;
          const diff = invTurnE.value - bt.exp;
          const turnTol = Math.max(0.08, 0.015 * Math.abs(bt.exp));
          pushCheck(
            "GROC_INV_TURNOVER_PROOF",
            `Merchandise Inventory Turnover Proof (Annualized COGS ÷ ${bt.useAvg ? "Avg " : ""}Inventory) (${pc.label})`,
            bt.exp,
            invTurnE.value,
            "TURNS",
            Math.abs(diff) <= turnTol ? "PASS" : "FAIL",
            `COGS (${formatGrocMoney(bt.annCogs, cogsE.ccy)}) / ${bt.useAvg ? `Avg Inventory (${formatGrocMoney(avgInvVal!, invE.ccy)})` : `Inventory (${formatGrocMoney(invE.value, invE.ccy)})`} = ${bt.exp.toFixed(2)}x vs reported ${invTurnE.value.toFixed(2)}x.`,
            [cogsE.ref, ...(bt.useAvg && prevInv ? [prevInv.ref] : []), invE.ref, invTurnE.ref],
            diff,
          );
        }
      }
      if (!isAmbiguousYtd && cogsE && expenseOutflow(cogsE) > 0 && invE && !invInv && dioE) {
        if (!hasCurrencyMismatch("Days Inventory Outstanding", "DAYS", [cogsE, invE])) {
          const dioCands: Array<{ exp: number; days: number; useAvg: boolean; annCogs: number }> = [];
          for (const af of annFactors) {
            const annCogs = expenseOutflow(cogsE) * af;
            dioCands.push({ exp: (invE.value / annCogs) * 365, days: 365, useAvg: false, annCogs });
            dioCands.push({ exp: (invE.value / annCogs) * 360, days: 360, useAvg: false, annCogs });
            if (avgInvVal !== undefined) {
              dioCands.push({ exp: (avgInvVal / annCogs) * 365, days: 365, useAvg: true, annCogs });
              dioCands.push({ exp: (avgInvVal / annCogs) * 360, days: 360, useAvg: true, annCogs });
            }
          }
          let best = dioCands[0]!;
          for (const c of dioCands) if (Math.abs(dioE.value - c.exp) < Math.abs(dioE.value - best.exp)) best = c;
          const diff = dioE.value - best.exp;
          const dioTol = Math.max(1.0, 0.015 * Math.abs(best.exp));
          pushCheck(
            "GROC_DIO_PROOF",
            `Days Inventory Outstanding (DIO) Proof (${best.useAvg ? "Avg " : ""}Inventory ÷ COGS × ${best.days}) (${pc.label})`,
            best.exp,
            dioE.value,
            "DAYS",
            Math.abs(diff) <= dioTol ? "PASS" : "FAIL",
            `${best.useAvg ? `Avg Inventory (${formatGrocMoney(avgInvVal!, invE.ccy)})` : `Inventory (${formatGrocMoney(invE.value, invE.ccy)})`} / Annualized COGS (${formatGrocMoney(best.annCogs, cogsE.ccy)}) × ${best.days} = ${best.exp.toFixed(1)} days vs reported ${dioE.value.toFixed(1)} days.`,
            [...(best.useAvg && prevInv ? [prevInv.ref] : []), invE.ref, cogsE.ref, dioE.ref],
            diff,
          );
        }
      }
      if (seriesKey && invE && !invInv) {
        prevSeriesEndInv.set(seriesKey, { value: invE.value, ccy: invE.ccy, period: pc.label, pInfo, ref: invE.ref });
      }

      // 8. FCF Bridge, FCF Margin %, Net Debt Bridge & Net Leverage
      if (ocfE && capexE && fcfE) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "GROC_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatGrocMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatGrocMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatGrocMoney(expFcf, fcfE.ccy)} vs FCF ${formatGrocMoney(fcfE.value, fcfE.ccy)}.`,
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
            "GROC_FCF_MARGIN_PROOF",
            `Free Cash Flow Margin Proof (FCF ÷ Total Revenue) (${pc.label})`,
            expFm,
            fcfMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `FCF (${formatGrocMoney(effFcfE.value, totRevE.ccy)}) / Total Revenue (${formatGrocMoney(totRevE.value, totRevE.ccy)}) = ${(expFm * 100).toFixed(2)}% vs reported ${(fcfMgnE.value * 100).toFixed(2)}%.`,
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
            "GROC_NET_DEBT_PROOF",
            `Net Debt Bridge Proof (Total Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatGrocMoney(debtE.value, netDebtE.ccy)}) − Cash (${formatGrocMoney(cashE.value, netDebtE.ccy)}) = ${formatGrocMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatGrocMoney(netDebtE.value, netDebtE.ccy)}.`,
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
          let bestNl = { exp: effNetDebtE.value / (ebitdaE.value * annFactors[0]!), af: annFactors[0]! };
          for (const af of annFactors) {
            const exp = effNetDebtE.value / (ebitdaE.value * af);
            if (Math.abs(netLevE.value - exp) < Math.abs(netLevE.value - bestNl.exp)) bestNl = { exp, af };
          }
          const diff = netLevE.value - bestNl.exp;
          const levTol = Math.max(0.05, 0.015 * Math.abs(bestNl.exp));
          pushCheck(
            "GROC_NET_LEVERAGE_PROOF",
            `Net Leverage Proof (Net Debt ÷ Annualized Adj. EBITDA) (${pc.label})`,
            bestNl.exp,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= levTol ? "PASS" : "FAIL",
            `Net Debt (${formatGrocMoney(effNetDebtE.value, ebitdaE.ccy)}) / Annualized Adj. EBITDA (${formatGrocMoney(ebitdaE.value * bestNl.af, ebitdaE.ccy)}) = ${bestNl.exp.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [...nlEntries.map((e) => e.ref), netLevE.ref],
            diff,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      if (compSalesE && compSalesE.value < 0) {
        pushCheck(
          "GROC_WATCH_NEG_COMP_SALES",
          `Negative Identical / Comparable Store Sales Watch (< 0.0%) (${pc.label})`,
          ">= 0.00%",
          compSalesE.value,
          "PERCENT",
          "WARNING",
          `Identical / comparable store sales (${(compSalesE.value * 100).toFixed(1)}%) turned negative — watch volume deflation and trade-down pressure.`,
          [compSalesE.ref],
        );
      }
      if (renewE && !renewInv && renewE.value < 0.85) {
        pushCheck(
          "GROC_WATCH_LOW_RENEWAL_RATE",
          `Warehouse Club Member Renewal Rate Watch (< 85.0%) (${pc.label})`,
          ">= 85.00%",
          renewE.value,
          "PERCENT",
          "WARNING",
          `Member renewal rate (${(renewE.value * 100).toFixed(1)}%) fell below 85.0% — monitor membership fee recurring-revenue durability.`,
          [renewE.ref],
        );
      }

      const finalGmDenomE = gpUsesExFeeBase && exFeeRevE ? exFeeRevE : totRevE;
      const repGm = gmE && !gmInv ? gmE.value : undefined;
      const compGm = effGpVal !== undefined && finalGmDenomE && !totRevInv && (!gpE || gpE.ccy === finalGmDenomE.ccy) ? effGpVal / finalGmDenomE.value : undefined;
      const effGm = repGm ?? compGm;
      const watchGm = repGm !== undefined && compGm !== undefined ? Math.min(repGm, compGm) : effGm;
      const fuelShare = fuelSalesE && totRevE && !totRevInv && totRevE.value > 0 && fuelSalesE.ccy === totRevE.ccy ? fuelSalesE.value / totRevE.value : 0;
      const gmThreshold = isWarehouseClubPeer ? 0.11 : fuelShare >= 0.70 ? 0.10 : isCStoreBanner || fuelShare >= 0.40 ? 0.15 : 0.20;
      if (watchGm !== undefined && watchGm < gmThreshold) {
        const refs = compGm !== undefined && (repGm === undefined || compGm < repGm)
          ? [...(gmE ? [gmE.ref] : []), ...(gpE ? [gpE.ref] : [totRevE!.ref, cogsE!.ref]), finalGmDenomE!.ref]
          : [gmE!.ref];
        const gmPctStr = `${(gmThreshold * 100).toFixed(1)}%`;
        pushCheck(
          "GROC_WATCH_LOW_GROSS_MARGIN",
          `Compressed Retail Gross Margin Watch (< ${gmPctStr}) (${pc.label})`,
          `>= ${(gmThreshold * 100).toFixed(2)}%`,
          watchGm,
          "PERCENT",
          "WARNING",
          `Retail Gross Margin (${(watchGm * 100).toFixed(1)}%) is below ${gmPctStr} — watch shrink, pharmacy reimbursement pressure, and grocery price investment.`,
          refs,
        );
      }

      const repEbitMgn = ebitMgnE?.value;
      const compEbitMgn = ebitE && totRevE && !totRevInv && ebitE.ccy === totRevE.ccy ? ebitE.value / totRevE.value : undefined;
      const effEbitMgn = repEbitMgn ?? compEbitMgn;
      const watchEbitMgn = repEbitMgn !== undefined && compEbitMgn !== undefined ? Math.min(repEbitMgn, compEbitMgn) : effEbitMgn;
      if (watchEbitMgn !== undefined && watchEbitMgn < 0.025) {
        const refs = compEbitMgn !== undefined && (repEbitMgn === undefined || compEbitMgn < repEbitMgn)
          ? [...(ebitMgnE ? [ebitMgnE.ref] : []), ebitE!.ref, totRevE!.ref]
          : [ebitMgnE!.ref];
        pushCheck(
          "GROC_WATCH_LOW_EBIT_MARGIN",
          `Thin Operating (EBIT) Margin Watch (< 2.5%) (${pc.label})`,
          ">= 2.50%",
          watchEbitMgn,
          "PERCENT",
          "WARNING",
          `Operating Margin (${(watchEbitMgn * 100).toFixed(2)}%) is below 2.5% — thin retail cushion against store labor inflation and shrink.`,
          refs,
        );
      }

      const repLev = netLevE?.value;
      const compLev = !isAmbiguousYtd && effNetDebtE && ebitdaE && ebitdaE.value > 0 && effNetDebtE.ccy === ebitdaE.ccy ? effNetDebtE.value / (ebitdaE.value * annFactor) : undefined;
      const effLev = repLev ?? compLev;
      const watchLev = repLev !== undefined && compLev !== undefined ? Math.max(repLev, compLev) : effLev;
      if (watchLev !== undefined && watchLev > 3.5) {
        const refs = compLev !== undefined && (repLev === undefined || compLev > repLev)
          ? [...(netLevE ? [netLevE.ref] : []), ...(netDebtE ? [netDebtE.ref] : [debtE!.ref, cashE!.ref]), ebitdaE!.ref]
          : [netLevE!.ref];
        pushCheck(
          "GROC_WATCH_HIGH_NET_LEVERAGE",
          `Elevated Net Leverage Watch (> 3.5x) (${pc.label})`,
          "<= 3.50x",
          watchLev,
          "MULTIPLE",
          "WARNING",
          `Net Leverage (${watchLev.toFixed(2)}x) exceeds 3.5x investment-grade retail threshold.`,
          refs,
        );
      }

      const effSalesStore = salesStoreE?.value ?? (!isAmbiguousYtd && storeSalesBaseE && endStoresE && !endStoresInv && endStoresE.value > 0 ? (storeSalesBaseE.value * annFactor) / endStoresE.value : undefined);
      const effInvTurn = invTurnE?.value ?? (!isAmbiguousYtd && cogsE && invE && !invInv && cogsE.ccy === invE.ccy ? (expenseOutflow(cogsE) * annFactor) / invE.value : undefined);
      const effDio = dioE?.value ?? (!isAmbiguousYtd && cogsE && expenseOutflow(cogsE) > 0 && invE && !invInv && cogsE.ccy === invE.ccy ? (invE.value / (expenseOutflow(cogsE) * annFactor)) * 365 : undefined);
      const effFcfMgn = fcfMgnE?.value ?? (effFcfE && totRevE && !totRevInv && effFcfE.ccy === totRevE.ccy ? effFcfE.value / totRevE.value : undefined);

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        weeksInPeriod: pInfo.weeks,
        begStores: begStoresE?.value,
        storeOpenings: openStoresE?.value,
        storeClosures: closeStoresE?.value,
        storeNetOther: otherStoresE?.value,
        endStores: endStoresE?.value,
        groceryMerchSales: grocSalesE?.value,
        groceryMerchSalesCcy: grocSalesE?.ccy,
        pharmacySales: pharmSalesE?.value,
        pharmacySalesCcy: pharmSalesE?.ccy,
        fuelSales: fuelSalesE?.value,
        fuelSalesCcy: fuelSalesE?.ccy,
        membershipFeeRev: memFeeE?.value,
        membershipFeeRevCcy: memFeeE?.ccy,
        otherRetailRev: otherRevE?.value,
        otherRetailRevCcy: otherRevE?.ccy,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        salesPerStore: effSalesStore,
        salesPerStoreCcy: salesStoreE?.ccy ?? storeSalesBaseE?.ccy,
        compSalesPct: compSalesE?.value,
        compTrafficPct: compTrafE?.value,
        compBasketPct: compBaskE?.value,
        paidMembers: paidMemE?.value,
        membershipArpu: memArpuE?.value,
        membershipArpuCcy: memArpuE?.ccy,
        renewalRatePct: renewE?.value,
        fuelGallons: fuelGalE?.value,
        fuelMarginPerGal: fuelMgnGalE?.value,
        fuelMarginPerGalCcy: fuelMgnGalE?.ccy,
        fuelGrossProfit: fuelGpE?.value,
        fuelGrossProfitCcy: fuelGpE?.ccy,
        pharmacyScripts: scriptsE?.value,
        revPerScript: revScriptE?.value,
        revPerScriptCcy: revScriptE?.ccy,
        cogs: cogsE?.value,
        cogsCcy: cogsE?.ccy,
        grossProfit: effGpVal,
        grossProfitCcy: gpE?.ccy ?? totRevE?.ccy,
        grossProfitWasDerived: !gpE,
        grossMarginPct: effGm,
        sgaExpense: sgaE?.value,
        sgaExpenseCcy: sgaE?.ccy,
        sgaOutflow: sgaOutVal,
        sgaPct: sgaPctE?.value,
        daExpense: daE?.value,
        otherOpex: otherOpexE?.value,
        ebit: ebitE?.value,
        ebitCcy: ebitE?.ccy,
        ebitMarginPct: effEbitMgn,
        adjEbitda: ebitdaE?.value,
        adjEbitdaCcy: ebitdaE?.ccy,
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

  const overallStatus: GrocAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof GrocPeriodSchedule>(k: K): GrocPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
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
      standardLabel: "Institutional Grocery, Warehouse Clubs, Pharmacy Chains & Convenience Retail",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestEndStores: pickLatest("endStores")?.endStores,
      latestTotalRevenue: revRow?.totalRevenue,
      latestTotalRevenueCurrency: revRow?.totalRevenueCcy ?? revRow?.currency,
      latestCompSalesPct: pickLatest("compSalesPct")?.compSalesPct,
      latestRenewalRatePct: pickLatest("renewalRatePct")?.renewalRatePct,
      latestGrossMarginPct: pickLatest("grossMarginPct")?.grossMarginPct,
      latestEbitMarginPct: pickLatest("ebitMarginPct")?.ebitMarginPct,
      latestInvTurnover: pickLatest("invTurnover")?.invTurnover,
      latestDioDays: pickLatest("dioDays")?.dioDays,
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

export function buildGroceryPharmacyAuditMemoMarkdown(
  report: GrocAuditReport,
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
  const fmtVal = (v: number | string, u: GrocCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "STORES") return `${Math.round(v).toLocaleString("en-US")} stores`;
    if (u === "DAYS") return `${v.toFixed(1)} days`;
    if (u === "TURNS") return `${v.toFixed(2)}x`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    return formatGrocMoney(v, ccy);
  };
  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Grocery, Warehouse Clubs, Pharmacy Chains & Convenience Retail Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestEndStores !== undefined) lines.push(`- **Stores / Warehouses / Clubs:** ${Math.round(m.latestEndStores).toLocaleString("en-US")}`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Retail Revenue:** ${formatGrocMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? mCcy)}`);
  if (m.latestCompSalesPct !== undefined) lines.push(`- **Identical / Comp Store Sales:** ${(m.latestCompSalesPct * 100).toFixed(1)}%`);
  if (m.latestRenewalRatePct !== undefined) lines.push(`- **Member Renewal Rate:** ${(m.latestRenewalRatePct * 100).toFixed(1)}%`);
  if (m.latestGrossMarginPct !== undefined) lines.push(`- **Gross Margin:** ${(m.latestGrossMarginPct * 100).toFixed(1)}%`);
  if (m.latestEbitMarginPct !== undefined) lines.push(`- **Operating (EBIT) Margin:** ${(m.latestEbitMarginPct * 100).toFixed(2)}%`);
  if (m.latestInvTurnover !== undefined) lines.push(`- **Inventory Turnover:** ${m.latestInvTurnover.toFixed(2)}x`);
  if (m.latestDioDays !== undefined) lines.push(`- **Days Inventory Outstanding (DIO):** ${m.latestDioDays.toFixed(1)} days`);
  if (m.latestFcf !== undefined) lines.push(`- **Free Cash Flow:** ${formatGrocMoney(m.latestFcf, m.latestFcfCurrency ?? mCcy)}`);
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

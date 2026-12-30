import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";

export interface LifeSciCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type LifeSciCheckStatus = "PASS" | "WARNING" | "FAIL";
export type LifeSciCheckUnit = "CURRENCY" | "PERCENT" | "MULTIPLE" | "UNITS" | "KL" | "PER_UNIT";

export interface LifeSciAuditCheck {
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
  unit: LifeSciCheckUnit;
  status: LifeSciCheckStatus;
  detail: string;
  refs: LifeSciCellRef[];
}

export interface LifeSciPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // CRO / CDMO Contract Backlog & Book-to-Bill
  begBacklog?: number;
  begBacklogCcy?: string;
  netNewAwards?: number;
  netNewAwardsCcy?: string;
  backlogRevRecog?: number;
  backlogRevRecogCcy?: string;
  backlogFxAdj?: number;
  backlogFxAdjCcy?: string;
  endBacklog?: number;
  endBacklogCcy?: string;
  bookToBill?: number;
  backlogConvPct?: number;
  cancellationRatePct?: number;
  // Razor-and-Blade Tools & CDMO Bioreactor Capacity
  installedBaseUnits?: number;
  pullThroughPerInst?: number;
  pullThroughCcy?: string;
  instrumentsRev?: number;
  instrumentsRevCcy?: string;
  consumablesRev?: number;
  consumablesRevCcy?: string;
  servicesRev?: number;
  servicesRevCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  recurringMixPct?: number;
  bioreactorUtilKl?: number;
  bioreactorCapKl?: number;
  bioreactorUtilPct?: number;
  // Profitability, R&D Intensity & FCF Conversion
  cogs?: number;
  cogsCcy?: string;
  grossProfit?: number;
  grossProfitCcy?: string;
  grossMarginPct?: number;
  rdExpense?: number;
  rdExpenseCcy?: string;
  rdIntensityPct?: number;
  sgaExpense?: number;
  sgaExpenseCcy?: string;
  daExpense?: number;
  daExpenseCcy?: string;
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
  moneyTol: number;
}

export interface LifeSciAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndBacklog?: number;
  latestEndBacklogCurrency?: string;
  latestBookToBill?: number;
  latestBacklogConvPct?: number;
  latestCancellationRatePct?: number;
  latestInstalledBaseUnits?: number;
  latestPullThroughPerInst?: number;
  latestPullThroughCurrency?: string;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestRecurringMixPct?: number;
  latestBioreactorUtilPct?: number;
  latestGrossMarginPct?: number;
  latestRdIntensityPct?: number;
  latestAdjEbitda?: number;
  latestAdjEbitdaCurrency?: string;
  latestAdjEbitdaMarginPct?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestFcfConversionPct?: number;
  latestCurrency?: string;
}

export interface LifeSciAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LifeSciAuditMetrics;
  schedule: LifeSciPeriodSchedule[];
  checks: LifeSciAuditCheck[];
  warnings: string[];
}

export interface LifeSciAuditOptions {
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

export function formatLifeSciMoney(val: number, ccy = "USD"): string {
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

export function formatLifeSciPerUnit(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K/inst`;
  return `${sign}${sym}${abs.toFixed(0)}/inst`;
}

export function formatLifeSciKl(val: number): string {
  return `${val.toLocaleString("en-US", { maximumFractionDigits: 1 })} kL`;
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

function cellEffectiveValue(cell?: XlsxCellModel): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.evaluatedValue !== undefined && cell.evaluatedValue !== null) return cell.evaluatedValue;
  return cell.cachedValue;
}

function cellErrorCode(cell?: XlsxCellModel): string | undefined {
  if (!cell) return undefined;
  const check = (v: unknown) =>
    typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!)$/i.test(v.trim())
      ? v.trim().toUpperCase()
      : undefined;
  return check(cell.evaluatedValue) ?? check(cell.cachedValue);
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  if (!cell?.numFmt) return false;
  const cleaned = cell.numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function inferCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const bracket = numFmt.match(/\[\$([^\]-]+)(?:-[0-9A-Fa-f]+)?\]/);
  if (bracket) {
    const sym = bracket[1]!.trim();
    if (sym === "€" || sym === "EUR") return "EUR";
    if (sym === "£" || sym === "GBP") return "GBP";
    if (sym === "¥" || sym === "JPY") return "JPY";
    if (sym === "₩" || sym === "KRW") return "KRW";
    if (sym === "₹" || sym === "INR") return "INR";
    if (sym === "CN¥" || sym === "CNY" || sym === "RMB") return "CNY";
    if (sym === "C$" || sym === "CAD") return "CAD";
    if (sym === "A$" || sym === "AUD") return "AUD";
    if (sym === "S$" || sym === "SGD") return "SGD";
    if (sym === "HK$" || sym === "HKD") return "HKD";
    if (sym === "CHF") return "CHF";
    if (sym === "$" || sym === "US$" || sym === "USD") return "USD";
  }
  const stripped = numFmt.replace(/"[^"]*"/g, "");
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
  if (parsedCcy === "GENERIC_DOLLAR") {
    if (rowLabelCcy && DOLLAR_CCYS.has(rowLabelCcy)) return rowLabelCcy;
    if (DOLLAR_CCYS.has(sectionCcy)) return sectionCcy;
    return "USD";
  }
  return parsedCcy ?? rowLabelCcy ?? sectionCcy;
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
  if (/\bUSD\b|(?<![A-Za-z])US\$|\$/i.test(s)) return "USD";
  return undefined;
}

interface ParsedCellNum {
  value?: number;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  hadMultipleX?: boolean;
  inlineScale?: number;
  inlineKlScale?: number;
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
      .replace(/\/\s*(?:inst(?:rument)?|unit|sys(?:tem)?|kl|yr|year|annum)\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/[$€£¥₹₩]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1");
    let inlineKlScale: number | undefined;
    if (/(?<=\d)\s*(?:kL|m³|m3)\s*$/i.test(s)) {
      inlineKlScale = 1;
      s = s.replace(/\s*(?:kL|m³|m3)\s*$/i, "");
    } else if (/(?<=[\dKkMmBbTt])\s+(?:liters?|litres?|L)\s*$/i.test(s) || /(?<=\d)(?:liters?|litres?|L)\s*$/i.test(s)) {
      inlineKlScale = 0.001;
      s = s.replace(/\s*(?:liters?|litres?|L)\s*$/i, "");
    }
    s = s.replace(/(?<=[\dKkMmBbTt])\s*(?:[x×]|units?|systems?|instruments?)\s*$/i, "").replace(/[,%\s]/g, "");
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
          value: n,
          hadPercentSign,
          hadBps,
          hadMultipleX,
          inlineScale,
          inlineKlScale,
          currency: strCcy,
        };
      }
    }
  }
  return {};
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferKlScaleFromText(label: string): number {
  if (
    /(?:\(\s*(?:liters?|litres?|L)\s*\)|\bin\s+(?:liters?|litres?)\b|(?:[-–—,]|\s)\s*(?:liters?|litres?|L)\s*$)/i.test(label) &&
    !/\b(?:kL|m³|m3)\b/i.test(label)
  ) {
    return 0.001;
  }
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
    return { kind: "Q", year, sub: dp ? Math.ceil(dp.m / 3) : 1, months: 3 };
  }
  const mEnded = s.match(/\b(three|3|six|6|nine|9|twelve|12)\s*months?\s+ended\b.*?((?:19|20)\d{2})\b/i);
  if (mEnded) {
    const tok = mEnded[1]!.toLowerCase();
    const mos = tok === "three" || tok === "3" ? 3 : tok === "six" || tok === "6" ? 6 : tok === "nine" || tok === "9" ? 9 : 12;
    const dp = parseExplicitDateParts(s);
    const year = dp ? dp.y : Number(mEnded[2]);
    const sub = mos === 12 ? 0 : mos === 3 ? (dp ? Math.ceil(dp.m / 3) : 1) : mos === 6 ? (dp ? (dp.m <= 6 ? 1 : 2) : 1) : dp ? dp.m : 1;
    return { kind: mos === 3 ? "Q" : mos === 6 ? "H" : mos === 9 ? "YTD" : "FY", year, sub, months: mos };
  }
  const mShort = s.match(/\b(3M|6M|9M|YTD)\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (mShort) {
    const tok = mShort[1]!.toUpperCase();
    const yRaw = Number(mShort[2]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    if (tok === "YTD") {
      const dp = parseExplicitDateParts(s);
      return dp ? { kind: "YTD", year: dp.y, sub: dp.m, months: dp.m } : { kind: "YTD", year, sub: 1, months: 0 };
    }
    const mos = tok === "3M" ? 3 : tok === "6M" ? 6 : 9;
    return { kind: mos === 3 ? "Q" : mos === 6 ? "H" : "YTD", year, sub: 1, months: mos };
  }
  const ltm = s.match(/\b(?:LTM|TTM)\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (ltm) {
    const yRaw = Number(ltm[1]);
    return { kind: "LTM", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 12 };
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
  if (/^(?:FY|CY|LTM|TTM|3M|6M|9M|YTD)\s*['’]?\d{2,4}[AEFP]?$/i.test(t)) return true;
  if (/^(?:Q[1-4]|[1-4]Q|[12]H|H[12])\s*['’]?(?:FY\s*)?\d{2,4}[AEFP]?$/i.test(t)) return true;
  if (/^(?:19|20)\d{2}[AEFP]?$/i.test(t)) return true;
  if (/^(?:FY|CY)?\s*\d{2,4}\s*[-/ ]?\s*(?:Q[1-4]|[12]H|H[12])[AEFP]?$/i.test(t)) return true;
  if (/^(?:(?:fiscal\s+)?year|three\s+months|six\s+months|nine\s+months|twelve\s+months|quarter)\s+ended\b/i.test(t)) return true;
  const strippedDate = t.replace(/^(?:as\s+of\s+|ended\s+)/i, "").trim();
  if (
    /^(?:(?:19|20)\d{2}-\d{1,2}-\d{1,2}|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2})$/i.test(
      strippedDate,
    )
  ) {
    return parseExplicitDateParts(strippedDate) !== null;
  }
  return false;
}

function areConsecutivePeriods(a: PeriodKindInfo, b: PeriodKindInfo): boolean {
  if (a.kind !== b.kind) return false;
  if (a.kind === "FY") return b.year === a.year + 1;
  if (a.kind === "Q") return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 4 && b.sub === 1);
  if (a.kind === "H") return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 2 && b.sub === 1);
  return false;
}

type LifeSciKey =
  | "BEG_BACKLOG"
  | "GROSS_NEW_AWARDS"
  | "BACKLOG_CANCELLATIONS"
  | "NET_NEW_AWARDS"
  | "BACKLOG_REV_RECOG"
  | "BACKLOG_FX_ADJ"
  | "END_BACKLOG"
  | "BOOK_TO_BILL"
  | "BACKLOG_CONV_PCT"
  | "CANCELLATION_RATE_PCT"
  | "INSTALL_BASE_UNITS"
  | "PULL_THROUGH_PER_INST"
  | "INSTRUMENTS_REV"
  | "CONSUMABLES_REV"
  | "SERVICES_REV"
  | "PASS_THROUGH_REV"
  | "TOTAL_REVENUE"
  | "RECURRING_MIX_PCT"
  | "BIOREACTOR_UTIL_KL"
  | "BIOREACTOR_CAP_KL"
  | "BIOREACTOR_UTIL_PCT"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "RD_EXPENSE"
  | "RD_INTENSITY_PCT"
  | "SGA_EXPENSE"
  | "DA_EXPENSE"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_CONVERSION_PCT";

interface ClassifiedLifeSciRow {
  key: LifeSciKey;
  priority: number;
}

function classifyLifeSciRow(rawLabel: string): ClassifiedLifeSciRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 160) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const hasPerUnitRateMarker =
    /(?:^|[\s($€£¥₹₩]|(?<=[A-Z]{3}))\/\s*(?:instrument|inst|unit|system|kl|liter|litre|test|sample|share)\b|\bper\s+(?:instrument|unit|system|kl|liter|litre|test|sample|share)\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|illustrative|run[- ]rate)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);
  const hasLargeMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|tn|bn|mm|mn|[TBM])\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:trillions?|millions?|billions?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|kL|m³|m3|L|liters?|litres?|units?|instruments?|systems?|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Ratios, Rates, Utilization & Per-Instrument Pull-Through (match BEFORE dollar totals!)
  if (/\b(?:(?:net\s+)?book[- ]to[- ]bill(?:\s+ratio)?|b2b\s+ratio)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:target|growth|change)\b/i.test(l)) {
    return { key: "BOOK_TO_BILL", priority: prio };
  }
  if (/\b(?:backlog\s+conversion(?:\s+rate)?|backlog\s+burn\s+rate|burn\s+rate\s+of\s+backlog)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "BACKLOG_CONV_PCT", priority: prio };
  }
  if (/\b(?:(?:backlog|award|study|trial)\s+cancellation\s+rate|cancellation\s+rate)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "CANCELLATION_RATE_PCT", priority: prio };
  }
  if (/\b(?:(?:consumables?\s+|reagents?\s+|annual(?:ized)?\s+|quarterly\s+)?pull[- ]through(?:\s+(?:per|\/)\s*(?:instrument|system|unit))?|consumables?\s+(?:revenue\s+)?(?:per|\/)\s*(?:instrument|system))\b/i.test(l) && !hasPctMarker && !hasLargeMoneyScaleMarker) {
    return { key: "PULL_THROUGH_PER_INST", priority: prio };
  }
  if (/\b(?:recurring\s+(?:revenue\s+)?(?:mix|share|%)|consumables?\s+(?:and|&)\s+services?\s+(?:mix|share|%))\b/i.test(l) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "RECURRING_MIX_PCT", priority: prio };
  }
  if (/\b(?:(?:cdmo\s+|biologics?\s+|mammalian\s+)?bioreactor\s+(?:capacity\s+)?utilization|suite\s+utilization)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "BIOREACTOR_UTIL_PCT", priority: prio };
  }
  if (/\b(?:gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "GROSS_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:(?:r&d|research\s+and\s+development)\s+(?:intensity|%\s*of\s*rev(?:enue)?|ratio))\b/i.test(l) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "RD_INTENSITY_PCT", priority: prio };
  }
  if (/\b(?:(?:adj\.?|adjusted)?\s*ebitda\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:fcf\s+conversion(?:\s+rate|\s*%|\s*of\s*ebitda)?|free\s+cash\s+flow\s+conversion)\b/i.test(l) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "FCF_CONVERSION_PCT", priority: prio };
  }

  // 2. Installed Instrument Base & CDMO Bioreactor Volume (kL)
  if (/\b(?:(?:active\s+|total\s+|cumulative\s+)?installed\s+(?:instrument\s+|system\s+)?base|active\s+instruments?\s+installed)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "INSTALL_BASE_UNITS", priority: prio };
  }
  if (/\b(?:utilized\s+bioreactor\s+(?:volume|capacity)|active\s+bioreactor\s+volume)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "BIOREACTOR_UTIL_KL", priority: prio };
  }
  if (/\b(?:(?:total\s+|installed\s+|cdmo\s+|mammalian\s+)?bioreactor\s+(?:volume|capacity))\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker && !/\b(?:utilized|active|utilization)\b/i.test(l)) {
    return { key: "BIOREACTOR_CAP_KL", priority: isTotal ? 3 : prio };
  }

  // 3. CRO / CDMO Backlog Rollforward
  if (/\b(?:beginning|opening|starting)\s+(?:contracted\s+|clinical(?:\s+research)?\s+|cro\s+|cdmo\s+)?backlog\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker) {
    return { key: "BEG_BACKLOG", priority: prio };
  }
  if (/\b(?:gross\s+new\s+(?:business\s+)?awards?|gross\s+(?:cro|cdmo|contract)?\s*bookings?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "GROSS_NEW_AWARDS", priority: prio };
  }
  if (/\b(?:(?:backlog|contract|award|study|trial)\s+cancellations?|cancellations?\s+from\s+backlog)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:rate|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "BACKLOG_CANCELLATIONS", priority: prio };
  }
  if (/\b(?:net\s+new\s+business(?:\s+awards?)?|net\s+new\s+awards?|net\s+(?:(?:cro|cdmo|contract)\s+)?bookings?|new\s+business\s+awards?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:gross|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "NET_NEW_AWARDS", priority: /\bnet\b/i.test(lClean) ? 3 : prio };
  }
  if (/\b(?:backlog\s+revenue\s+recognized|revenue\s+recognized\s+from\s+backlog|backlog\s+burn)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\brate\b/i.test(l)) {
    return { key: "BACKLOG_REV_RECOG", priority: prio };
  }
  if (/\b(?:backlog\s+(?:fx|foreign\s+exchange|scope)\s+(?:and\s+scope\s+)?adjustments?|fx\s+impact\s+on\s+backlog)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker) {
    return { key: "BACKLOG_FX_ADJ", priority: prio };
  }
  if (/\b(?:(?:ending|closing|total)?\s*(?:contracted\s+|clinical(?:\s+research)?\s+|cro\s+|cdmo\s+)?backlog)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:beginning|opening|starting|conversion|cancellation|recognized|burn|fx|adjustment|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "END_BACKLOG", priority: /\b(?:ending|closing|total)\b/i.test(lClean) ? 3 : prio };
  }

  // 4. COGS matched BEFORE Revenue lines so "Cost of consumables/instruments/services revenue" never misclassifies as Revenue!
  if (/\b(?:cost\s+of\s+(?:revenues?|sales?|goods\s+sold|services?|products?|consumables?|instruments?|reagents?|equipment)|\bcogs\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    const isTotalCogs = isTotal || /\b(?:cost\s+of\s+(?:revenues?|sales?|goods\s+sold)|\bcogs\b)\b/i.test(lClean);
    return { key: "COGS", priority: isTotalCogs ? 3 : prio };
  }

  // 5. Revenue Mix (Instruments, Consumables/Reagents, CRO/CDMO Services, Reimbursed Pass-Through, Total Revenue)
  const isNonRevGuard = /\b(?:cost\s+of|deferred|unearned)\b/i.test(lClean);
  if (!isNonRevGuard) {
    if (/\b(?:total\s+(?:life\s+sciences\s+|operating\s+)?revenues?|consolidated\s+revenues?|net\s+revenues?|^revenues?$)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:instrument|consumable|reagent|service|product|pass[- ]through|reimbursed|backlog|growth|yoy|qoq)\b/i.test(l)) {
      return { key: "TOTAL_REVENUE", priority: isTotal ? 3 : prio };
    }
    if (/\b(?:reimbursed\s+(?:out[- ]of[- ]pocket|investigator|pass[- ]through)|pass[- ]through|investigator\s+fee)\s+revenues?\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
      return { key: "PASS_THROUGH_REV", priority: prio };
    }
    if (/\b(?:(?:analytical\s+|diagnostic\s+|sequencing\s+)?instruments?(?:\s+(?:and|&)\s+systems?)?\s+revenues?|equipment\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:consumable|reagent|growth|yoy|qoq)\b/i.test(l)) {
      return { key: "INSTRUMENTS_REV", priority: 3 };
    }
    if (/\b(?:products?\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:consumable|reagent|growth|yoy|qoq)\b/i.test(l)) {
      return { key: "INSTRUMENTS_REV", priority: isNonGaap ? 1 : 2 };
    }
    if (/\b(?:(?:consumables?|reagents?|assays?|kits?)(?:\s+(?:and|&)\s+(?:reagents?|consumables?|assays?|kits?))?\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:instruments?\s+(?:and|&)\s+consumables?|pull[- ]through|mix|share|growth|yoy|qoq)\b/i.test(l)) {
      return { key: "CONSUMABLES_REV", priority: prio };
    }
    if (/\b(?:(?:cro|cdmo|clinical|laboratory|contract\s+research|biomanufacturing|recurring)?\s*services?\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:consumable|pass[- ]through|reimbursed|mix|share|growth|yoy|qoq)\b/i.test(l)) {
      return { key: "SERVICES_REV", priority: prio };
    }
  }

  // 6. Gross Profit, R&D, SG&A, D&A, Adjusted EBITDA, OCF, CapEx & FCF
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:margin|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio };
  }
  if (/\b(?:(?:research\s+(?:and|&)\s+development|\br&d\b)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:intensity|ratio|%|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "RD_EXPENSE", priority: prio };
  }
  if (/\b(?:(?:sg&a|selling,?\s+general\s+and\s+administrative|general\s+and\s+administrative)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:ratio|%|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "SGA_EXPENSE", priority: prio };
  }
  if (/\b(?:depreciation\s+(?:and|&)\s+amortization|\bd&a\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "DA_EXPENSE", priority: prio };
  }
  if (/\b(?:(?:adjusted|adj\.?)\s+ebitda|\bebitda\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:margin|conversion|debt|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "ADJ_EBITDA", priority: /\b(?:adjusted|adj\.?)\b/i.test(lClean) ? 3 : prio };
  }
  if (/\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:provided\s+by|generated\s+(?:by|from))\s+operating\s+activities|cash\s+(?:flow\s+)?from\s+operations?|\bocf\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "OCF", priority: prio };
  }
  if (/\b(?:capital\s+expenditures?|\bcapex\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:intensity|%|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "CAPEX", priority: prio };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:conversion|margin|yield|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "FCF", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<LifeSciKey>([
  "BACKLOG_CONV_PCT",
  "CANCELLATION_RATE_PCT",
  "RECURRING_MIX_PCT",
  "BIOREACTOR_UTIL_PCT",
  "GROSS_MARGIN_PCT",
  "RD_INTENSITY_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "FCF_CONVERSION_PCT",
]);
const MONEY_KEYS = new Set<LifeSciKey>([
  "BEG_BACKLOG",
  "GROSS_NEW_AWARDS",
  "BACKLOG_CANCELLATIONS",
  "NET_NEW_AWARDS",
  "BACKLOG_REV_RECOG",
  "BACKLOG_FX_ADJ",
  "END_BACKLOG",
  "INSTRUMENTS_REV",
  "CONSUMABLES_REV",
  "SERVICES_REV",
  "PASS_THROUGH_REV",
  "TOTAL_REVENUE",
  "COGS",
  "GROSS_PROFIT",
  "RD_EXPENSE",
  "SGA_EXPENSE",
  "DA_EXPENSE",
  "ADJ_EBITDA",
  "OCF",
  "CAPEX",
  "FCF",
]);
const KL_KEYS = new Set<LifeSciKey>(["BIOREACTOR_UTIL_KL", "BIOREACTOR_CAP_KL"]);

const CORE_LS_KEYS = new Set<LifeSciKey>([
  "BEG_BACKLOG",
  "GROSS_NEW_AWARDS",
  "NET_NEW_AWARDS",
  "END_BACKLOG",
  "BOOK_TO_BILL",
  "BACKLOG_CONV_PCT",
  "CANCELLATION_RATE_PCT",
  "INSTALL_BASE_UNITS",
  "PULL_THROUGH_PER_INST",
  "CONSUMABLES_REV",
  "BIOREACTOR_CAP_KL",
  "BIOREACTOR_UTIL_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedLifeSciRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonLifeSciencesSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitLsBanner =
    /\b(?:iqvia|icon\s+plc|medpace|\bmedp\b|danaher|\bdhr\b|thermo\s+fisher|\btmo\b|agilent|waters\s+corp|lonza|wuxi\s+biologics|catalent|charles\s+river|\bcrl\b|illumina|\bilmn\b|exact\s+sciences|guardant|bio[- ]techne|life\s+sciences?|contract\s+research|\bcro\b|\bcdmo\b|biomanufacturing|bioprocessing|molecular\s+diagnostics?)\b/i.test(
      combined,
    );
  const hasTrueLsKey = rows.some((r) =>
    ["PULL_THROUGH_PER_INST", "CONSUMABLES_REV", "BIOREACTOR_CAP_KL", "BIOREACTOR_UTIL_PCT"].includes(
      r.classified.key,
    ),
  );
  // Strictly reject Pharma Drug Pipeline / GTN / rNPV, Industrial OEM, IT Consulting, Defense/Aero, Hospitals, SaaS, Clean Energy, BDCs, Data Centers, Banks, REITs
  const isHardOtherSector =
    /\b(?:gross[- ]to[- ]net|\bgtn\b|rnpv\b|patent\s+cliff|loss\s+of\s+exclusivity|\bloe\b|phase\s+iii\s+pos|therapeutics\b|clinical\s+development|milestone\s+payments?|royalt(?:y|ies)|elevator|hvac|industrial\s+equipment|it\s+consulting|it\s+services|management\s+consulting|staffing|systems?\s+integrator|aerospace|defense\s+systems?|defense\s+contractor|missile|\bdod\b|funded\s+backlog|unfunded\s+backlog|estimate\s+at\s+completion|\beac\b|medical\s+loss\s+ratio|\bmlr\b|bed\s+occupancy|case\s+mix\s+index|\barr\b|\bndr\b|\bgrr\b|crpo\b|capacity\s+factor|\bcafd\b|\bbess\b|production\s+tax\s+credit|1940\s+act|pik\s+interest|non[- ]accrual|pue\b|critical\s+it\s+load|colocation|cet1\b|basel\s*iii|\bffo\b|\baffo\b|rate\s+base|proved\s+reserves|tvpi\b|moic\b|combined\s+ratio|prasm\b|revpar\b|30\+?\s*dpd|wafer\s+asp)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  if (!hasExplicitLsBanner && !hasTrueLsKey) return true;
  if (!rows.some((r) => CORE_LS_KEYS.has(r.classified.key))) return true;
  return false;
}

export function runLifeSciencesCroAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: LifeSciAuditOptions,
): LifeSciAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: LifeSciAuditCheck[] = [];
  const schedule: LifeSciPeriodSchedule[] = [];

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? opts.materiality
      : undefined;
  const userCcy = opts?.currency && /^[A-Z]{3}$/.test(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : undefined;
  let workbookCurrency = userCcy ?? "USD";
  let currencyDetected = Boolean(userCcy);

  const wb = input.xlsxModel;
  if (!wb || wb.sheets.length === 0) {
    return {
      sourceName,
      currency: workbookCurrency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional Life Sciences Tools, CROs, CDMOs & Molecular Diagnostics",
        periodCount: 0,
        latestCurrency: workbookCurrency,
      },
      schedule: [],
      checks: [],
      warnings: [],
    };
  }

  let checkCounter = 0;

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot")) continue;
    const maxRow = Math.min(sheet.rowCount, 400);
    const maxCol = Math.min(sheet.colCount, 40);

    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];
    let fallbackHeader: { row: number; labelCol: number; cols: Array<{ col: number; label: string }> } | null = null;

    for (let r = 1; r <= Math.min(maxRow, 30); r++) {
      const found: Array<{ col: number; label: string }> = [];
      let firstTextCol = 1;
      for (let c = 1; c <= maxCol; c++) {
        const txt = getRowString(sheet, r, c);
        if (!txt) continue;
        if (isPeriodHeader(txt)) {
          found.push({ col: c, label: txt });
        } else if (found.length === 0 && firstTextCol === 1 && c <= 3) {
          firstTextCol = c;
        }
      }
      if (found.length >= 2) {
        headerRow = r;
        labelCol = firstTextCol;
        periodCols = found;
        break;
      }
      if (found.length === 1 && !fallbackHeader) {
        fallbackHeader = { row: r, labelCol: firstTextCol, cols: found };
      }
    }
    if (headerRow < 0 && fallbackHeader) {
      headerRow = fallbackHeader.row;
      labelCol = fallbackHeader.labelCol;
      periodCols = fallbackHeader.cols;
    }
    if (headerRow < 0 || periodCols.length === 0) continue;

    let bannerText = "";
    for (let r = 1; r <= Math.min(headerRow + 1, 10); r++) {
      for (let c = 1; c <= Math.min(maxCol, 8); c++) {
        const s = getRowString(sheet, r, c);
        if (s) bannerText += ` ${s}`;
      }
    }

    const baseMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const sheetCcy = userCcy ?? inferCurrencyFromText(bannerText);

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabelList: string[] = [];
    let currentSectionMoneyScale = baseMoneyScale;
    let currentSectionCcy = sheetCcy ?? "USD";

    for (let r = headerRow + 1; r <= maxRow; r++) {
      let label = getRowString(sheet, r, labelCol);
      if (!label && labelCol === 1) label = getRowString(sheet, r, 2);
      if (!label) continue;

      let hasAnyDataCell = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (cellErrorCode(cell) || parseNumericWithCurrency(cell).value !== undefined) {
          hasAnyDataCell = true;
          break;
        }
      }

      if (!hasAnyDataCell) {
        const secScale = inferMoneyScaleFromText(label);
        if (secScale !== undefined) currentSectionMoneyScale = secScale;
        const secCcy = !userCcy ? inferCurrencyFromText(label) : undefined;
        if (secCcy) currentSectionCcy = secCcy;
        continue;
      }

      numericDataLabelList.push(label);
      const classified = classifyLifeSciRow(label);
      if (classified) {
        extractedRows.push({
          row: r,
          label,
          classified,
          sectionMoneyScale: currentSectionMoneyScale,
          sectionCcy: currentSectionCcy,
        });
      }
    }

    if (extractedRows.length === 0) continue;
    if (isNonLifeSciencesSheet(sheet.name, bannerText, extractedRows, numericDataLabelList.join(" "))) continue;

    // Consensus currency
    const cellCcyCounts = new Map<string, number>();
    for (const er of extractedRows) {
      const labelCcy = inferCurrencyFromText(er.label);
      if (labelCcy) cellCcyCounts.set(labelCcy, (cellCcyCounts.get(labelCcy) ?? 0) + 1);
      for (const pc of periodCols) {
        const p = parseNumericWithCurrency(sheet.cells.get(`${colToLetter(pc.col)}${er.row}`));
        if (p.currency && p.currency !== "GENERIC_DOLLAR") cellCcyCounts.set(p.currency, (cellCcyCounts.get(p.currency) ?? 0) + 1);
      }
    }
    let consensusCcy: string | undefined;
    let bestCcyCount = 0;
    for (const [k, cnt] of cellCcyCounts) {
      if (cnt > bestCcyCount) {
        bestCcyCount = cnt;
        consensusCcy = k;
      }
    }
    const finalSheetCcy = userCcy ?? sheetCcy ?? consensusCcy ?? "USD";
    if (!currencyDetected && (sheetCcy || finalSheetCcy !== "USD")) {
      workbookCurrency = finalSheetCcy;
      currencyDetected = true;
    }

    // Per-key whole-percent vs decimal voting
    const keyUsesWholePct = new Map<LifeSciKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      const wholeLo = pk === "FCF_CONVERSION_PCT" ? 2.5 : 1.0;
      const wholeHi = pk === "FCF_CONVERSION_PCT" ? 300 : 100;
      for (const pc of periodCols) {
        for (const er of extractedRows) {
          if (er.classified.key !== pk) continue;
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          if (!cell || cellHasRealPercentFmt(cell)) continue;
          const parsed = parseNumericWithCurrency(cell);
          if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || parsed.hadMultipleX || /\bbps\b/i.test(er.label)) continue;
          const av = Math.abs(parsed.value);
          if (av > wholeLo && av <= wholeHi) wVotes += 1;
          else if (av > 0 && av <= wholeLo) dVotes += 1;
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

    const priorEndBacklogBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: LifeSciCellRef; scale: number; ccy: string }>();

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
        ref: LifeSciCellRef;
        priority: number;
        scale: number;
        ccy: string;
      }

      const vals = new Map<LifeSciKey, ValEntry>();
      const errKeys = new Map<LifeSciKey, { code: string; ref: LifeSciCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: LifeSciCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
        } else if (key === "BOOK_TO_BILL") {
          if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && /\(\s*%\s*\)|%/.test(er.label) && Math.abs(v) > 10) v = v / 100;
        } else if (MONEY_KEYS.has(key)) {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? er.sectionMoneyScale;
            v = v * usedScale;
          }
        } else if (key === "PULL_THROUGH_PER_INST") {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else if (/\(\s*(?:(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF)?\s*(?:000s?|thousands?|K)\s*\)/i.test(er.label)) {
            usedScale = 1e3;
            v = v * 1e3;
          }
        } else if (KL_KEYS.has(key)) {
          const baseKlScale = parsed.inlineKlScale ?? inferKlScaleFromText(er.label);
          usedScale = baseKlScale * (parsed.inlineScale ?? 1);
          v = v * usedScale;
        } else if (key === "INSTALL_BASE_UNITS") {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else if (/\(\s*(?:000s?|thousands?|K)\s*\)/i.test(er.label)) {
            usedScale = 1e3;
            v = v * 1e3;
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
          .filter(([k]) => MONEY_KEYS.has(k) || k === "PULL_THROUGH_PER_INST")
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: LifeSciCheckUnit,
        status: LifeSciCheckStatus,
        detail: string,
        refs: LifeSciCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `LS-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: LifeSciCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy).filter(Boolean));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "LS_CURRENCY_MISMATCH",
          `${contextLabel} Cross-Currency Mismatch (${pc.label})`,
          "Single consistent currency",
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
          `LS_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const begBlE = vals.get("BEG_BACKLOG");
      const grossAwardsE = vals.get("GROSS_NEW_AWARDS");
      const cancelAmtE = vals.get("BACKLOG_CANCELLATIONS");
      const rawAwardsE = vals.get("NET_NEW_AWARDS");
      let awardsE: ValEntry | undefined = rawAwardsE;
      let awardsRefs: LifeSciCellRef[] = rawAwardsE ? [rawAwardsE.ref] : [];
      if (!rawAwardsE && grossAwardsE && cancelAmtE) {
        if (!hasCurrencyMismatch("Net New Business Awards Bridge", "CURRENCY", [grossAwardsE, cancelAmtE])) {
          awardsE = {
            value: grossAwardsE.value - Math.abs(cancelAmtE.value),
            ref: grossAwardsE.ref,
            priority: grossAwardsE.priority,
            scale: Math.max(grossAwardsE.scale, cancelAmtE.scale),
            ccy: grossAwardsE.ccy,
          };
          awardsRefs = [grossAwardsE.ref, cancelAmtE.ref];
        }
      }
      const blRevE = vals.get("BACKLOG_REV_RECOG");
      const blFxE = vals.get("BACKLOG_FX_ADJ");
      const endBlE = vals.get("END_BACKLOG");
      const btbE = vals.get("BOOK_TO_BILL");
      const blConvE = vals.get("BACKLOG_CONV_PCT");
      const cancelE = vals.get("CANCELLATION_RATE_PCT");
      const instBaseE = vals.get("INSTALL_BASE_UNITS");
      const pullThruE = vals.get("PULL_THROUGH_PER_INST");
      const instRevE = vals.get("INSTRUMENTS_REV");
      const consRevE = vals.get("CONSUMABLES_REV");
      const svcRevE = vals.get("SERVICES_REV");
      const passThruRevE = vals.get("PASS_THROUGH_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const recMixE = vals.get("RECURRING_MIX_PCT");
      const bioUtilKlE = vals.get("BIOREACTOR_UTIL_KL");
      const bioCapKlE = vals.get("BIOREACTOR_CAP_KL");
      const bioUtilPctE = vals.get("BIOREACTOR_UTIL_PCT");
      const cogsE = vals.get("COGS");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN_PCT");
      const rdE = vals.get("RD_EXPENSE");
      const rdIntE = vals.get("RD_INTENSITY_PCT");
      const sgaE = vals.get("SGA_EXPENSE");
      const daE = vals.get("DA_EXPENSE");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebMgnE = vals.get("ADJ_EBITDA_MARGIN_PCT");
      const ocfE = vals.get("OCF");
      const capexE = vals.get("CAPEX");
      const fcfE = vals.get("FCF");
      const fcfConvE = vals.get("FCF_CONVERSION_PCT");

      // Preserve net R&D tax credits / SG&A gains by detecting primary expense sign convention
      const primaryExpE = cogsE ?? sgaE ?? rdE;
      const negExpenseConvention = Boolean(primaryExpE && primaryExpE.value < 0);
      const expenseOutflow = (e: ValEntry) => (negExpenseConvention ? -e.value : e.value);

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

      // Domain guards
      let begBlInv = false;
      let endBlInv = false;
      let btbInv = false;
      let blConvInv = false;
      let instBaseInv = false;
      let pullThruInv = false;
      let totRevInv = false;
      let recMixInv = false;
      let bioCapInv = false;
      let bioUtilKlInv = false;
      let bioUtilPctInv = false;
      let cancelInv = false;
      let gmInv = false;
      let rdIntInv = false;

      if (begBlE && begBlE.value < 0) {
        begBlInv = true;
        pushCheck("LS_BEG_BL_DOMAIN_ERR", `Negative Beginning Backlog (${pc.label})`, ">= 0", begBlE.value, "CURRENCY", "FAIL", `Beginning Backlog cannot be negative.`, [begBlE.ref], undefined, begBlE.ccy);
      }
      if (endBlE && endBlE.value < 0) {
        endBlInv = true;
        pushCheck("LS_END_BL_DOMAIN_ERR", `Negative Ending Backlog (${pc.label})`, ">= 0", endBlE.value, "CURRENCY", "FAIL", `Ending Backlog cannot be negative.`, [endBlE.ref], undefined, endBlE.ccy);
      }
      if (btbE && btbE.value < 0 && !(awardsE && awardsE.value < 0)) {
        btbInv = true;
        pushCheck("LS_BTB_DOMAIN_ERR", `Negative Book-to-Bill Ratio (${pc.label})`, ">= 0.00x", btbE.value, "MULTIPLE", "FAIL", `Book-to-Bill (${btbE.value.toFixed(2)}x) cannot be negative without negative net new awards.`, [btbE.ref]);
      }
      if (blConvE && blConvE.value < 0) {
        blConvInv = true;
        pushCheck("LS_BL_CONV_DOMAIN_ERR", `Negative Backlog Conversion Rate (${pc.label})`, ">= 0.00%", blConvE.value, "PERCENT", "FAIL", `Backlog Conversion Rate (${(blConvE.value * 100).toFixed(1)}%) cannot be negative.`, [blConvE.ref]);
      }
      if (instBaseE && instBaseE.value <= 0) {
        instBaseInv = true;
        pushCheck("LS_INST_BASE_DOMAIN_ERR", `Non-Positive Installed Instrument Base (${pc.label})`, "> 0", instBaseE.value, "UNITS", "FAIL", `Installed Instrument Base must be positive.`, [instBaseE.ref]);
      }
      if (pullThruE && pullThruE.value < 0) {
        pullThruInv = true;
        pushCheck("LS_PULL_THRU_DOMAIN_ERR", `Negative Consumables Pull-Through (${pc.label})`, ">= $0/inst", pullThruE.value, "PER_UNIT", "FAIL", `Consumables Pull-Through per Instrument cannot be negative.`, [pullThruE.ref], undefined, pullThruE.ccy);
      }
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("LS_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (recMixE && (recMixE.value < 0 || recMixE.value > 1.0)) {
        recMixInv = true;
        pushCheck("LS_REC_MIX_DOMAIN_ERR", `Recurring Revenue Mix Out of Bounds (${pc.label})`, "0.00% .. 100.00%", recMixE.value, "PERCENT", "FAIL", `Recurring Revenue Mix (${(recMixE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [recMixE.ref]);
      }
      if (bioCapKlE && bioCapKlE.value <= 0) {
        bioCapInv = true;
        pushCheck("LS_BIO_CAP_DOMAIN_ERR", `Non-Positive Bioreactor Capacity (${pc.label})`, "> 0 kL", bioCapKlE.value, "KL", "FAIL", `Bioreactor Capacity must be positive.`, [bioCapKlE.ref]);
      }
      if (bioUtilKlE && bioUtilKlE.value < 0) {
        bioUtilKlInv = true;
        pushCheck("LS_BIO_UTIL_KL_DOMAIN_ERR", `Negative Utilized Bioreactor Volume (${pc.label})`, ">= 0 kL", bioUtilKlE.value, "KL", "FAIL", `Utilized Bioreactor Volume cannot be negative.`, [bioUtilKlE.ref]);
      }
      if (bioUtilKlE && !bioUtilKlInv && bioCapKlE && !bioCapInv && bioUtilKlE.value > bioCapKlE.value * 1.01) {
        bioUtilKlInv = true;
        pushCheck("LS_BIO_UTIL_EXCEEDS_CAP_ERR", `Utilized Bioreactor Volume Exceeds Capacity (${pc.label})`, `<= ${formatLifeSciKl(bioCapKlE.value)}`, bioUtilKlE.value, "KL", "FAIL", `Utilized Bioreactor Volume (${formatLifeSciKl(bioUtilKlE.value)}) exceeds Total Capacity (${formatLifeSciKl(bioCapKlE.value)}).`, [bioUtilKlE.ref, bioCapKlE.ref]);
      }
      if (bioUtilPctE && (bioUtilPctE.value < 0 || bioUtilPctE.value > 1.0)) {
        bioUtilPctInv = true;
        pushCheck("LS_BIO_UTIL_PCT_DOMAIN_ERR", `Bioreactor Utilization Out of Bounds (${pc.label})`, "0.00% .. 100.00%", bioUtilPctE.value, "PERCENT", "FAIL", `Bioreactor Utilization (${(bioUtilPctE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [bioUtilPctE.ref]);
      }
      if (cancelE && (cancelE.value < 0 || cancelE.value > 1.0)) {
        cancelInv = true;
        pushCheck("LS_CANCEL_DOMAIN_ERR", `Backlog Cancellation Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", cancelE.value, "PERCENT", "FAIL", `Backlog Cancellation Rate (${(cancelE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [cancelE.ref]);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("LS_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(1)}%) cannot exceed 100.0%.`, [gmE.ref]);
      }
      if (rdIntE && rdIntE.value < 0) {
        rdIntInv = true;
        pushCheck("LS_RD_INT_DOMAIN_ERR", `Negative R&D Intensity (${pc.label})`, ">= 0.00%", rdIntE.value, "PERCENT", "FAIL", `R&D Intensity (${(rdIntE.value * 100).toFixed(1)}%) cannot be negative.`, [rdIntE.ref]);
      }

      // 1. Contract Backlog Rollforward Proof (strictly uses BACKLOG_REV_RECOG; never conflates with Services Revenue!)
      const blBurnE = blRevE;
      if (begBlE && !begBlInv && awardsE && blBurnE && endBlE && !endBlInv) {
        const blEntries = [begBlE, awardsE, blBurnE, ...(blFxE ? [blFxE] : []), endBlE];
        if (!hasCurrencyMismatch("Contract Backlog Rollforward", "CURRENCY", blEntries)) {
          const expEndBl = begBlE.value + awardsE.value - Math.abs(blBurnE.value) + (blFxE?.value ?? 0);
          const diff = endBlE.value - expEndBl;
          const tol = localMoneyTol(...blEntries);
          const refs: LifeSciCellRef[] = [begBlE.ref, ...awardsRefs, blBurnE.ref, ...(blFxE ? [blFxE.ref] : []), endBlE.ref];
          pushCheck(
            "LS_BACKLOG_ROLLFORWARD_PROOF",
            `CRO / CDMO Contract Backlog Rollforward Proof (${pc.label})`,
            expEndBl,
            endBlE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Beg Backlog (${formatLifeSciMoney(begBlE.value, endBlE.ccy)}) + Net New Awards (${formatLifeSciMoney(awardsE.value, endBlE.ccy)}) − Backlog Burn (${formatLifeSciMoney(Math.abs(blBurnE.value), endBlE.ccy)})${blFxE ? ` + FX/Scope (${formatLifeSciMoney(blFxE.value, endBlE.ccy)})` : ""} = ${formatLifeSciMoney(expEndBl, endBlE.ccy)} vs Ending Backlog ${formatLifeSciMoney(endBlE.value, endBlE.ccy)}.`,
            refs,
            diff,
            endBlE.ccy,
          );
        }
      }

      // 2. Series-Grouped Backlog Carryforward Proof
      const seriesKey = pInfo.kind;
      const priorBl = priorEndBacklogBySeries.get(seriesKey);
      if (begBlE && !begBlInv && priorBl && areConsecutivePeriods(priorBl.pInfo, pInfo)) {
        if (priorBl.ccy !== begBlE.ccy) {
          pushCheck(
            "LS_CURRENCY_MISMATCH",
            `Backlog Carryforward Cross-Currency Mismatch (${priorBl.period} -> ${pc.label})`,
            "Single consistent currency",
            `${priorBl.ccy} vs ${begBlE.ccy}`,
            "CURRENCY",
            "FAIL",
            `Cannot reconcile Backlog Carryforward across mismatched currencies (${priorBl.ccy} vs ${begBlE.ccy}).`,
            [priorBl.ref, begBlE.ref],
          );
        } else {
          const diff = begBlE.value - priorBl.val;
          const tol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, Math.max(priorBl.scale, begBlE.scale) * 0.015);
          pushCheck(
            "LS_BACKLOG_CARRYFORWARD_PROOF",
            `Contract Backlog Carryforward (${priorBl.period} -> ${pc.label})`,
            priorBl.val,
            begBlE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${priorBl.period} Ending Backlog (${formatLifeSciMoney(priorBl.val, begBlE.ccy)}) vs ${pc.label} Beginning Backlog (${formatLifeSciMoney(begBlE.value, begBlE.ccy)}).`,
            [priorBl.ref, begBlE.ref],
            diff,
            begBlE.ccy,
          );
        }
      }
      if (endBlE && !endBlInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndBacklogBySeries.set(seriesKey, { period: pc.label, pInfo, val: endBlE.value, ref: endBlE.ref, scale: endBlE.scale, ccy: endBlE.ccy });
      }

      // 3. Net Book-to-Bill Ratio Proof (Net New Business Awards / Service or Backlog Revenue — fallback Total Revenue)
      const btbDenomE = blRevE ?? svcRevE ?? (totRevE && !totRevInv ? totRevE : undefined);
      let btbCcyMismatch = false;
      if (awardsE && btbDenomE && btbDenomE.value > 0 && btbE && !btbInv) {
        if (hasCurrencyMismatch("Book-to-Bill Ratio", "MULTIPLE", [awardsE, btbDenomE])) {
          btbCcyMismatch = true;
        } else {
          const expBtb = awardsE.value / btbDenomE.value;
          const diff = btbE.value - expBtb;
          pushCheck(
            "LS_BOOK_TO_BILL_PROOF",
            `Net Book-to-Bill Ratio Proof (Awards ÷ Revenue) (${pc.label})`,
            expBtb,
            btbE.value,
            "MULTIPLE",
            Math.abs(diff) <= 0.025 ? "PASS" : "FAIL",
            `Net New Awards (${formatLifeSciMoney(awardsE.value, awardsE.ccy)}) / Revenue (${formatLifeSciMoney(btbDenomE.value, btbDenomE.ccy)}) = ${expBtb.toFixed(2)}x vs reported ${btbE.value.toFixed(2)}x.`,
            [...awardsRefs, btbDenomE.ref, btbE.ref],
            diff,
            awardsE.ccy,
          );
        }
      }

      // 4. Backlog Conversion Rate Proof (Backlog Rev Recognized / Beginning Backlog)
      if (blBurnE && begBlE && !begBlInv && begBlE.value > 0 && blConvE && !blConvInv) {
        if (!hasCurrencyMismatch("Backlog Conversion Rate", "PERCENT", [blBurnE, begBlE])) {
          const expConv = Math.abs(blBurnE.value) / begBlE.value;
          const diff = blConvE.value - expConv;
          pushCheck(
            "LS_BACKLOG_CONV_PROOF",
            `Backlog Conversion Rate Proof (Burn ÷ Beg Backlog) (${pc.label})`,
            expConv,
            blConvE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Backlog Burn (${formatLifeSciMoney(Math.abs(blBurnE.value), begBlE.ccy)}) / Beginning Backlog (${formatLifeSciMoney(begBlE.value, begBlE.ccy)}) = ${(expConv * 100).toFixed(2)}% vs reported ${(blConvE.value * 100).toFixed(2)}%.`,
            [blBurnE.ref, begBlE.ref, blConvE.ref],
            diff,
            begBlE.ccy,
          );
        }
      }

      // 5. Razor-and-Blade Consumables Pull-Through Proof (Installed Base × Pull-Through/Instrument = Consumables Revenue)
      if (instBaseE && !instBaseInv && pullThruE && !pullThruInv && consRevE) {
        if (!hasCurrencyMismatch("Consumables Pull-Through", "CURRENCY", [pullThruE, consRevE])) {
          const annFactor = pInfo.months > 0 && pInfo.months < 12 ? pInfo.months / 12 : 1;
          const expFull = instBaseE.value * pullThruE.value;
          const expProrated = expFull * annFactor;
          const ptLabel = pullThruE.ref.label ?? "";
          const isLabeledAnnual = /\b(?:annual(?:ized)?|per\s+year|\/yr|\/year|\/annum)\b/i.test(ptLabel);
          const isLabeledPeriodic = /\b(?:quarterly|semi[- ]annual|monthly|per\s+quarter|\/qtr|\/quarter)\b/i.test(ptLabel);
          let useProrated = false;
          if (annFactor < 1) {
            if (isLabeledAnnual) {
              useProrated = true;
            } else if (isLabeledPeriodic) {
              useProrated = false;
            } else {
              useProrated = Math.abs(consRevE.value - expProrated) < Math.abs(consRevE.value - expFull);
              warnings.push(
                `Sub-annual period ${pc.label} (${pInfo.months}M) has unlabeled Pull-Through row "${ptLabel}"; inferred ${useProrated ? "annualized (prorated)" : "period-basis"} convention. Label row explicitly as "Annual" or "Quarterly" for strict proration.`,
              );
            }
          }
          const expCons = useProrated ? expProrated : expFull;
          const diff = consRevE.value - expCons;
          const tol = Math.max(localMoneyTol(consRevE), 0.005 * Math.max(expCons, Math.abs(consRevE.value)));
          pushCheck(
            "LS_PULL_THROUGH_PROOF",
            `Consumables Pull-Through Proof (Installed Base × $/Instrument) (${pc.label})`,
            expCons,
            consRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Installed Base (${instBaseE.value.toLocaleString("en-US")}) × Pull-Through (${formatLifeSciPerUnit(pullThruE.value, pullThruE.ccy)})${useProrated ? ` × ${pInfo.months}/12` : ""} = ${formatLifeSciMoney(expCons, consRevE.ccy)} vs Consumables Rev ${formatLifeSciMoney(consRevE.value, consRevE.ccy)}.`,
            [instBaseE.ref, pullThruE.ref, consRevE.ref],
            diff,
            consRevE.ccy,
          );
        }
      }

      // 6. Total Life Sciences Revenue Mix Bridge (Instruments + Consumables + Services [+ Pass-Through] = Total Revenue)
      const revParts = [instRevE, consRevE, svcRevE, passThruRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && revParts.length >= 2) {
        if (!hasCurrencyMismatch("Life Sciences Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          const partLabels = [
            instRevE ? `Instruments (${formatLifeSciMoney(instRevE.value, totRevE.ccy)})` : "",
            consRevE ? `Consumables (${formatLifeSciMoney(consRevE.value, totRevE.ccy)})` : "",
            svcRevE ? `Services (${formatLifeSciMoney(svcRevE.value, totRevE.ccy)})` : "",
            passThruRevE ? `Pass-Through (${formatLifeSciMoney(passThruRevE.value, totRevE.ccy)})` : "",
          ].filter(Boolean);
          pushCheck(
            "LS_REVENUE_MIX_PROOF",
            `Life Sciences Revenue Mix Bridge (Instruments + Consumables + Services) (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${partLabels.join(" + ")} = ${formatLifeSciMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatLifeSciMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.map((r) => r.ref), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 7. Recurring Revenue Mix % Proof ((Consumables + Services) / Total Revenue)
      const recParts = [consRevE, svcRevE].filter((x): x is ValEntry => Boolean(x));
      let recCcyMismatch = false;
      if (recParts.length > 0 && totRevE && !totRevInv && recMixE && !recMixInv) {
        if (hasCurrencyMismatch("Recurring Revenue Mix", "PERCENT", [...recParts, totRevE])) {
          recCcyMismatch = true;
        } else {
          const expRecMix = recParts.reduce((s, e) => s + e.value, 0) / totRevE.value;
          const diff = recMixE.value - expRecMix;
          pushCheck(
            "LS_RECURRING_MIX_PROOF",
            `Recurring Revenue Mix % Proof ((Consumables + Services) ÷ Rev) (${pc.label})`,
            expRecMix,
            recMixE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Recurring Revenue (${formatLifeSciMoney(recParts.reduce((s, e) => s + e.value, 0), totRevE.ccy)}) / Total Revenue (${formatLifeSciMoney(totRevE.value, totRevE.ccy)}) = ${(expRecMix * 100).toFixed(2)}% vs reported ${(recMixE.value * 100).toFixed(2)}%.`,
            [...recParts.map((r) => r.ref), totRevE.ref, recMixE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 8. CDMO Bioreactor Capacity Utilization Proof (Utilized kL / Total Capacity kL)
      if (bioUtilKlE && !bioUtilKlInv && bioCapKlE && !bioCapInv && bioUtilPctE && !bioUtilPctInv) {
        const expUtil = bioUtilKlE.value / bioCapKlE.value;
        const diff = bioUtilPctE.value - expUtil;
        pushCheck(
          "LS_BIOREACTOR_UTIL_PROOF",
          `CDMO Bioreactor Capacity Utilization Proof (Utilized kL ÷ Capacity kL) (${pc.label})`,
          expUtil,
          bioUtilPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Utilized (${formatLifeSciKl(bioUtilKlE.value)}) / Total Capacity (${formatLifeSciKl(bioCapKlE.value)}) = ${(expUtil * 100).toFixed(2)}% vs reported ${(bioUtilPctE.value * 100).toFixed(2)}%.`,
          [bioUtilKlE.ref, bioCapKlE.ref, bioUtilPctE.ref],
          diff,
        );
      }

      // 9a. Gross Profit Bridge Proof (Total Revenue - COGS = Gross Profit)
      if (totRevE && !totRevInv && cogsE && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, cogsE, gpE])) {
          const effCogs = expenseOutflow(cogsE);
          const expGp = totRevE.value - effCogs;
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, cogsE, gpE);
          pushCheck(
            "LS_GROSS_PROFIT_PROOF",
            `Gross Profit Bridge Proof (Total Revenue − COGS) (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatLifeSciMoney(totRevE.value, gpE.ccy)}) − COGS (${formatLifeSciMoney(effCogs, gpE.ccy)}) = ${formatLifeSciMoney(expGp, gpE.ccy)} vs reported Gross Profit ${formatLifeSciMoney(gpE.value, gpE.ccy)}.`,
            [totRevE.ref, cogsE.ref, gpE.ref],
            diff,
            gpE.ccy,
          );
        }
      }

      // 9b. Gross Margin Proof (Gross Profit / Total Revenue, or (Total Revenue - COGS) / Total Revenue)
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
            "LS_GROSS_MARGIN_PROOF",
            `Gross Margin Proof (Gross Profit ÷ Total Revenue) (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatLifeSciMoney(effGpVal!, totRevE.ccy)}) / Total Revenue (${formatLifeSciMoney(totRevE.value, totRevE.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            refs,
            diff,
            totRevE.ccy,
          );
        }
      }

      // 10. R&D Intensity % Proof (R&D Expense / Total Revenue)
      if (rdE && totRevE && !totRevInv && rdIntE && !rdIntInv) {
        if (!hasCurrencyMismatch("R&D Intensity", "PERCENT", [rdE, totRevE])) {
          const expRdInt = expenseOutflow(rdE) / totRevE.value;
          const diff = rdIntE.value - expRdInt;
          pushCheck(
            "LS_RD_INTENSITY_PROOF",
            `R&D Intensity Proof (R&D Expense ÷ Total Revenue) (${pc.label})`,
            expRdInt,
            rdIntE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `R&D Expense (${formatLifeSciMoney(expenseOutflow(rdE), totRevE.ccy)}) / Total Revenue (${formatLifeSciMoney(totRevE.value, totRevE.ccy)}) = ${(expRdInt * 100).toFixed(2)}% vs reported ${(rdIntE.value * 100).toFixed(2)}%.`,
            [rdE.ref, totRevE.ref, rdIntE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 11. Adjusted EBITDA Bridge Proof (GP - R&D - SG&A + D&A = Adj EBITDA; requires D&A so EBIT isn't false-FAILED against EBITDA!)
      if ((gpE || (totRevE && cogsE)) && (rdE || sgaE) && daE && ebitdaE) {
        const ebEntries = [
          ...(gpE ? [gpE] : [totRevE!, cogsE!]),
          ...(rdE ? [rdE] : []),
          ...(sgaE ? [sgaE] : []),
          daE,
          ebitdaE,
        ];
        if (!hasCurrencyMismatch("Adjusted EBITDA Bridge", "CURRENCY", ebEntries)) {
          const gpBase = gpE ? gpE.value : totRevE!.value - expenseOutflow(cogsE!);
          const rdOut = rdE ? expenseOutflow(rdE) : 0;
          const sgaOut = sgaE ? expenseOutflow(sgaE) : 0;
          const daAdd = Math.abs(daE.value);
          const expEb = gpBase - rdOut - sgaOut + daAdd;
          const diff = ebitdaE.value - expEb;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "LS_EBITDA_BRIDGE_PROOF",
            `Adjusted EBITDA Bridge Proof (GP − R&D − SG&A + D&A) (${pc.label})`,
            expEb,
            ebitdaE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Gross Profit (${formatLifeSciMoney(gpBase, ebitdaE.ccy)})${rdE ? ` − R&D (${formatLifeSciMoney(rdOut, ebitdaE.ccy)})` : ""}${sgaE ? ` − SG&A (${formatLifeSciMoney(sgaOut, ebitdaE.ccy)})` : ""} + D&A (${formatLifeSciMoney(daAdd, ebitdaE.ccy)}) = ${formatLifeSciMoney(expEb, ebitdaE.ccy)} vs reported Adj EBITDA ${formatLifeSciMoney(ebitdaE.value, ebitdaE.ccy)}.`,
            ebEntries.map((e) => e.ref),
            diff,
            ebitdaE.ccy,
          );
        }
      }

      // 12. Adjusted EBITDA Margin Proof
      if (ebitdaE && totRevE && !totRevInv && ebMgnE) {
        if (!hasCurrencyMismatch("Adjusted EBITDA Margin", "PERCENT", [ebitdaE, totRevE])) {
          const expEbMgn = ebitdaE.value / totRevE.value;
          const diff = ebMgnE.value - expEbMgn;
          pushCheck(
            "LS_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin Proof (${pc.label})`,
            expEbMgn,
            ebMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Adjusted EBITDA (${formatLifeSciMoney(ebitdaE.value, totRevE.ccy)}) / Total Revenue (${formatLifeSciMoney(totRevE.value, totRevE.ccy)}) = ${(expEbMgn * 100).toFixed(2)}% vs reported ${(ebMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totRevE.ref, ebMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 13a. Free Cash Flow Bridge Proof (OCF - |CapEx| = FCF)
      let fcfCcyMismatch = false;
      if (ocfE && capexE && fcfE) {
        if (hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          fcfCcyMismatch = true;
        } else {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "LS_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Operating Cash Flow (${formatLifeSciMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatLifeSciMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatLifeSciMoney(expFcf, fcfE.ccy)} vs reported FCF ${formatLifeSciMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, capexE.ref, fcfE.ref],
            diff,
            fcfE.ccy,
          );
        }
      } else if (!fcfE && ocfE && capexE && ocfE.ccy !== capexE.ccy && (fcfConvE || ebitdaE)) {
        hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE]);
        fcfCcyMismatch = true;
      }

      // 13b. Free Cash Flow / Adjusted EBITDA Conversion Proof
      const effFcfE =
        fcfE ??
        (ocfE && capexE && ocfE.ccy === capexE.ccy
          ? { value: ocfE.value - Math.abs(capexE.value), ref: ocfE.ref, priority: ocfE.priority, scale: ocfE.scale, ccy: ocfE.ccy }
          : undefined);
      if (effFcfE && ebitdaE && ebitdaE.value > 0 && fcfConvE) {
        const convEntries = [...(fcfE ? [fcfE] : [ocfE!, capexE!]), ebitdaE];
        if (hasCurrencyMismatch("FCF Conversion", "PERCENT", convEntries)) {
          fcfCcyMismatch = true;
        } else {
          const expFcfConv = effFcfE.value / ebitdaE.value;
          const diff = fcfConvE.value - expFcfConv;
          pushCheck(
            "LS_FCF_CONVERSION_PROOF",
            `FCF / Adjusted EBITDA Conversion Proof (${pc.label})`,
            expFcfConv,
            fcfConvE.value,
            "PERCENT",
            Math.abs(diff) <= 0.005 ? "PASS" : "FAIL",
            `FCF (${formatLifeSciMoney(effFcfE.value, effFcfE.ccy)}) / Adjusted EBITDA (${formatLifeSciMoney(ebitdaE.value, ebitdaE.ccy)}) = ${(expFcfConv * 100).toFixed(1)}% vs reported ${(fcfConvE.value * 100).toFixed(1)}%.`,
            [...convEntries.map((e) => e.ref), fcfConvE.ref],
            diff,
            effFcfE.ccy,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      if (!btbCcyMismatch && awardsE && btbDenomE && awardsE.ccy !== btbDenomE.ccy) {
        hasCurrencyMismatch("Book-to-Bill Ratio", "MULTIPLE", [awardsE, btbDenomE]);
      }
      const repBtb = btbE && !btbInv ? btbE.value : undefined;
      const compBtb = awardsE && btbDenomE && btbDenomE.value > 0 && awardsE.ccy === btbDenomE.ccy ? awardsE.value / btbDenomE.value : undefined;
      const effBtb = repBtb ?? compBtb;
      const watchBtb = repBtb !== undefined && compBtb !== undefined ? Math.min(repBtb, compBtb) : effBtb;
      if (watchBtb !== undefined && watchBtb < 1.05) {
        const refs = compBtb !== undefined && (repBtb === undefined || compBtb < repBtb)
          ? [...(btbE && !btbInv ? [btbE.ref] : []), ...awardsRefs, btbDenomE!.ref]
          : [btbE!.ref];
        pushCheck(
          "LS_WATCH_WEAK_BOOK_TO_BILL",
          `Weak CRO / CDMO Book-to-Bill Ratio Watch (< 1.05x) (${pc.label})`,
          ">= 1.05x",
          watchBtb,
          "MULTIPLE",
          "WARNING",
          `Net Book-to-Bill (${watchBtb.toFixed(2)}x) is below 1.05x — signals biotech RFP slowdown or clinical backlog erosion.`,
          refs,
        );
      }

      if (cancelE && !cancelInv && cancelE.value > 0.15) {
        pushCheck(
          "LS_WATCH_ELEVATED_CANCELLATION",
          `Elevated Clinical Backlog Cancellation Rate Watch (> 15.0%) (${pc.label})`,
          "<= 15.00%",
          cancelE.value,
          "PERCENT",
          "WARNING",
          `Backlog Cancellation Rate (${(cancelE.value * 100).toFixed(1)}%) exceeds 15.0% — elevated Phase II/III clinical trial terminations.`,
          [cancelE.ref],
        );
      }

      if (!recCcyMismatch && recParts.length > 0 && totRevE && !totRevInv && new Set([...recParts, totRevE].map((e) => e.ccy)).size > 1) {
        hasCurrencyMismatch("Recurring Revenue Mix", "PERCENT", [...recParts, totRevE]);
      }
      const repRecMix = recMixE && !recMixInv ? recMixE.value : undefined;
      const compRecMix =
        recParts.length > 0 && totRevE && !totRevInv && recParts.every((p) => p.ccy === totRevE.ccy)
          ? recParts.reduce((s, e) => s + e.value, 0) / totRevE.value
          : undefined;
      const effRecMix = repRecMix ?? compRecMix;
      const watchRecMix = repRecMix !== undefined && compRecMix !== undefined ? Math.min(repRecMix, compRecMix) : effRecMix;
      if (watchRecMix !== undefined && watchRecMix < 0.60) {
        const refs = compRecMix !== undefined && (repRecMix === undefined || compRecMix < repRecMix)
          ? [...(recMixE && !recMixInv ? [recMixE.ref] : []), ...recParts.map((p) => p.ref), totRevE!.ref]
          : [recMixE!.ref];
        pushCheck(
          "LS_WATCH_LOW_RECURRING_MIX",
          `Low Recurring Consumables & Services Mix Watch (< 60.0%) (${pc.label})`,
          ">= 60.00%",
          watchRecMix,
          "PERCENT",
          "WARNING",
          `Recurring Revenue Mix (${(watchRecMix * 100).toFixed(1)}%) is below 60.0% — higher exposure to lumpy capital-equipment budget cycles.`,
          refs,
        );
      }

      const repBioUtil = bioUtilPctE && !bioUtilPctInv ? bioUtilPctE.value : undefined;
      const compBioUtil = bioUtilKlE && !bioUtilKlInv && bioCapKlE && !bioCapInv ? bioUtilKlE.value / bioCapKlE.value : undefined;
      const effBioUtil = repBioUtil ?? compBioUtil;
      const watchBioUtil = repBioUtil !== undefined && compBioUtil !== undefined ? Math.min(repBioUtil, compBioUtil) : effBioUtil;
      if (watchBioUtil !== undefined && watchBioUtil < 0.70) {
        const refs = compBioUtil !== undefined && (repBioUtil === undefined || compBioUtil < repBioUtil)
          ? [...(bioUtilPctE && !bioUtilPctInv ? [bioUtilPctE.ref] : []), bioUtilKlE!.ref, bioCapKlE!.ref]
          : [bioUtilPctE!.ref];
        pushCheck(
          "LS_WATCH_LOW_BIOREACTOR_UTIL",
          `Underutilized CDMO Bioreactor Capacity Watch (< 70.0%) (${pc.label})`,
          ">= 70.00%",
          watchBioUtil,
          "PERCENT",
          "WARNING",
          `Bioreactor Capacity Utilization (${(watchBioUtil * 100).toFixed(1)}%) is below 70.0% — fixed cleanroom overhead drag on CDMO gross margins.`,
          refs,
        );
      }

      if (!fcfCcyMismatch && effFcfE && ebitdaE && effFcfE.ccy !== ebitdaE.ccy) {
        hasCurrencyMismatch("FCF Conversion", "PERCENT", [effFcfE, ebitdaE]);
      }
      const repFcfConv = fcfConvE ? fcfConvE.value : undefined;
      const compFcfConv = effFcfE && ebitdaE && ebitdaE.value > 0 && effFcfE.ccy === ebitdaE.ccy ? effFcfE.value / ebitdaE.value : undefined;
      const effFcfConv = repFcfConv ?? compFcfConv;
      const watchFcfConv = repFcfConv !== undefined && compFcfConv !== undefined ? Math.min(repFcfConv, compFcfConv) : effFcfConv;
      if (watchFcfConv !== undefined && watchFcfConv < 0.50 && !(ebitdaE && ebitdaE.value <= 0)) {
        const refs = compFcfConv !== undefined && (repFcfConv === undefined || compFcfConv < repFcfConv)
          ? [...(fcfConvE ? [fcfConvE.ref] : []), ...(fcfE ? [fcfE.ref] : [ocfE!.ref, capexE!.ref]), ebitdaE!.ref]
          : [fcfConvE!.ref];
        pushCheck(
          "LS_WATCH_WEAK_FCF_CONVERSION",
          `Weak FCF / Adjusted EBITDA Conversion Watch (< 50.0%) (${pc.label})`,
          ">= 50.00%",
          watchFcfConv,
          "PERCENT",
          "WARNING",
          `FCF Conversion (${(watchFcfConv * 100).toFixed(1)}%) is below 50.0% — inspect investigator pass-through DSOs and CDMO expansion CapEx.`,
          refs,
        );
      }

      const effGm = gmE && !gmInv ? gmE.value : effGpVal !== undefined && totRevE && !totRevInv ? effGpVal / totRevE.value : undefined;
      const effRdInt = rdIntE && !rdIntInv ? rdIntE.value : rdE && totRevE && !totRevInv && rdE.ccy === totRevE.ccy ? expenseOutflow(rdE) / totRevE.value : undefined;
      const effEbMgn = ebMgnE ? ebMgnE.value : ebitdaE && totRevE && !totRevInv && ebitdaE.ccy === totRevE.ccy ? ebitdaE.value / totRevE.value : undefined;
      const effBlConv = blConvE && !blConvInv ? blConvE.value : blBurnE && begBlE && !begBlInv && begBlE.value > 0 && blBurnE.ccy === begBlE.ccy ? Math.abs(blBurnE.value) / begBlE.value : undefined;

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        begBacklog: begBlE?.value,
        begBacklogCcy: begBlE?.ccy,
        netNewAwards: awardsE?.value,
        netNewAwardsCcy: awardsE?.ccy,
        backlogRevRecog: blBurnE?.value,
        backlogRevRecogCcy: blBurnE?.ccy,
        backlogFxAdj: blFxE?.value,
        backlogFxAdjCcy: blFxE?.ccy,
        endBacklog: endBlE?.value,
        endBacklogCcy: endBlE?.ccy,
        bookToBill: effBtb,
        backlogConvPct: effBlConv,
        cancellationRatePct: cancelE?.value,
        installedBaseUnits: instBaseE?.value,
        pullThroughPerInst: pullThruE?.value,
        pullThroughCcy: pullThruE?.ccy,
        instrumentsRev: instRevE?.value,
        instrumentsRevCcy: instRevE?.ccy,
        consumablesRev: consRevE?.value,
        consumablesRevCcy: consRevE?.ccy,
        servicesRev: svcRevE?.value,
        servicesRevCcy: svcRevE?.ccy,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        recurringMixPct: effRecMix,
        bioreactorUtilKl: bioUtilKlE?.value,
        bioreactorCapKl: bioCapKlE?.value,
        bioreactorUtilPct: effBioUtil,
        cogs: cogsE?.value,
        cogsCcy: cogsE?.ccy,
        grossProfit: effGpVal,
        grossProfitCcy: gpE?.ccy ?? totRevE?.ccy,
        grossMarginPct: effGm,
        rdExpense: rdE?.value,
        rdExpenseCcy: rdE?.ccy,
        rdIntensityPct: effRdInt,
        sgaExpense: sgaE?.value,
        sgaExpenseCcy: sgaE?.ccy,
        daExpense: daE?.value,
        daExpenseCcy: daE?.ccy,
        adjEbitda: ebitdaE?.value,
        adjEbitdaCcy: ebitdaE?.ccy,
        adjEbitdaMarginPct: effEbMgn,
        ocf: ocfE?.value,
        ocfCcy: ocfE?.ccy,
        capex: capexE?.value,
        capexCcy: capexE?.ccy,
        fcf: effFcfE?.value,
        fcfCcy: effFcfE?.ccy,
        fcfConversionPct: effFcfConv,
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

  const overallStatus: LifeSciAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof LifeSciPeriodSchedule>(k: K): LifeSciPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const blRow = pickLatest("endBacklog");
  const ptRow = pickLatest("pullThroughPerInst");
  const revRow = pickLatest("totalRevenue");
  const ebRow = pickLatest("adjEbitda");
  const fcfRow = pickLatest("fcf");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Life Sciences Tools, CROs, CDMOs & Molecular Diagnostics",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestEndBacklog: blRow?.endBacklog,
      latestEndBacklogCurrency: blRow?.endBacklogCcy ?? blRow?.currency,
      latestBookToBill: pickLatest("bookToBill")?.bookToBill,
      latestBacklogConvPct: pickLatest("backlogConvPct")?.backlogConvPct,
      latestCancellationRatePct: pickLatest("cancellationRatePct")?.cancellationRatePct,
      latestInstalledBaseUnits: pickLatest("installedBaseUnits")?.installedBaseUnits,
      latestPullThroughPerInst: ptRow?.pullThroughPerInst,
      latestPullThroughCurrency: ptRow?.pullThroughCcy ?? ptRow?.currency,
      latestTotalRevenue: revRow?.totalRevenue,
      latestTotalRevenueCurrency: revRow?.totalRevenueCcy ?? revRow?.currency,
      latestRecurringMixPct: pickLatest("recurringMixPct")?.recurringMixPct,
      latestBioreactorUtilPct: pickLatest("bioreactorUtilPct")?.bioreactorUtilPct,
      latestGrossMarginPct: pickLatest("grossMarginPct")?.grossMarginPct,
      latestRdIntensityPct: pickLatest("rdIntensityPct")?.rdIntensityPct,
      latestAdjEbitda: ebRow?.adjEbitda,
      latestAdjEbitdaCurrency: ebRow?.adjEbitdaCcy ?? ebRow?.currency,
      latestAdjEbitdaMarginPct: pickLatest("adjEbitdaMarginPct")?.adjEbitdaMarginPct,
      latestFcf: fcfRow?.fcf,
      latestFcfCurrency: fcfRow?.fcfCcy ?? fcfRow?.currency,
      latestFcfConversionPct: pickLatest("fcfConversionPct")?.fcfConversionPct,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildLifeSciencesCroAuditMemoMarkdown(
  report: LifeSciAuditReport,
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
  const fmtVal = (v: number | string, u: LifeSciCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "UNITS") return v.toLocaleString("en-US", { maximumFractionDigits: 0 });
    if (u === "KL") return formatLifeSciKl(v);
    if (u === "PER_UNIT") return formatLifeSciPerUnit(v, ccy);
    return formatLifeSciMoney(v, ccy);
  };
  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Life Sciences Tools, CRO, CDMO & Diagnostics Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestEndBacklog !== undefined) lines.push(`- **Ending Contract Backlog:** ${formatLifeSciMoney(m.latestEndBacklog, m.latestEndBacklogCurrency ?? mCcy)}`);
  if (m.latestBookToBill !== undefined) lines.push(`- **Net Book-to-Bill Ratio:** ${m.latestBookToBill.toFixed(2)}x`);
  if (m.latestBacklogConvPct !== undefined) lines.push(`- **Backlog Conversion Rate:** ${(m.latestBacklogConvPct * 100).toFixed(1)}%`);
  if (m.latestCancellationRatePct !== undefined) lines.push(`- **Backlog Cancellation Rate:** ${(m.latestCancellationRatePct * 100).toFixed(1)}%`);
  if (m.latestInstalledBaseUnits !== undefined) lines.push(`- **Installed Instrument Base:** ${m.latestInstalledBaseUnits.toLocaleString("en-US", { maximumFractionDigits: 0 })} units`);
  if (m.latestPullThroughPerInst !== undefined) lines.push(`- **Consumables Pull-Through:** ${formatLifeSciPerUnit(m.latestPullThroughPerInst, m.latestPullThroughCurrency ?? mCcy)}`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatLifeSciMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? mCcy)}`);
  if (m.latestRecurringMixPct !== undefined) lines.push(`- **Recurring Consumables & Services Mix:** ${(m.latestRecurringMixPct * 100).toFixed(1)}%`);
  if (m.latestBioreactorUtilPct !== undefined) lines.push(`- **CDMO Bioreactor Utilization:** ${(m.latestBioreactorUtilPct * 100).toFixed(1)}%`);
  if (m.latestGrossMarginPct !== undefined) lines.push(`- **Gross Margin:** ${(m.latestGrossMarginPct * 100).toFixed(1)}%`);
  if (m.latestRdIntensityPct !== undefined) lines.push(`- **R&D Intensity:** ${(m.latestRdIntensityPct * 100).toFixed(1)}%`);
  if (m.latestAdjEbitda !== undefined) lines.push(`- **Adjusted EBITDA:** ${formatLifeSciMoney(m.latestAdjEbitda, m.latestAdjEbitdaCurrency ?? mCcy)}${m.latestAdjEbitdaMarginPct !== undefined ? ` (${(m.latestAdjEbitdaMarginPct * 100).toFixed(1)}% margin)` : ""}`);
  if (m.latestFcf !== undefined) lines.push(`- **Free Cash Flow:** ${formatLifeSciMoney(m.latestFcf, m.latestFcfCurrency ?? mCcy)}${m.latestFcfConversionPct !== undefined ? ` (${(m.latestFcfConversionPct * 100).toFixed(1)}% EBITDA conversion)` : ""}`);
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
  lines.push("", "_Generated locally by Crossfoot (zero-upload institutional Life Sciences Tools, CRO, CDMO & Diagnostics verifier)._");
  return lines.join("\n");
}

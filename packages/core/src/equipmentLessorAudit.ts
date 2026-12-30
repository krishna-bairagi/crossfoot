import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";

export interface LessorCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type LessorCheckStatus = "PASS" | "WARNING" | "FAIL";
export type LessorCheckUnit = "CURRENCY" | "PERCENT" | "MULTIPLE" | "UNITS" | "YEARS";

export interface LessorAuditCheck {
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
  unit: LessorCheckUnit;
  status: LessorCheckStatus;
  detail: string;
  refs: LessorCellRef[];
}

export interface LessorPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Fleet Equipment NBV Rollforward
  begFleetNbv?: number;
  begFleetNbvCcy?: string;
  begFleetNbvValid?: boolean;
  fleetAdditions?: number;
  fleetAdditionsCcy?: string;
  fleetDepreciation?: number;
  fleetDepreciationCcy?: string;
  fleetDisposalsNbv?: number;
  fleetDisposalsNbvCcy?: string;
  fleetImpairments?: number;
  fleetImpairmentsCcy?: string;
  endFleetNbv?: number;
  endFleetNbvCcy?: string;
  // Owned Fleet Count, Utilization & Remaining Term
  begFleetUnits?: number;
  unitsDelivered?: number;
  unitsSold?: number;
  endFleetUnits?: number;
  leasedUnits?: number;
  fleetUtilPct?: number;
  avgRemLeaseTermYrs?: number;
  // Lease Revenue, Maintenance Reserves & Gain on Sale
  basicLeaseRents?: number;
  basicLeaseRentsCcy?: string;
  maintReserveRev?: number;
  maintReserveRevCcy?: string;
  salesProceeds?: number;
  salesProceedsCcy?: string;
  gainOnSale?: number;
  gainOnSaleCcy?: string;
  gainOnSaleMarginPct?: number;
  gainOnSaleMarginDenom?: "NBV" | "PROCEEDS";
  otherLeaseRev?: number;
  otherLeaseRevCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  // Lease Yield, Funding Cost, Net Spread, Profitability & Balance Sheet
  leaseYieldPct?: number;
  interestExpense?: number;
  interestExpenseCcy?: string;
  costOfDebtPct?: number;
  avgDebtForCod?: number;
  netSpreadPct?: number;
  sgaLeasingExp?: number;
  sgaLeasingExpCcy?: string;
  sgaOutflow?: number;
  pretaxIncome?: number;
  pretaxIncomeCcy?: string;
  adjEbitda?: number;
  adjEbitdaCcy?: string;
  usedImpliedEbitda?: boolean;
  totalDebt?: number;
  totalDebtCcy?: string;
  unsecuredDebt?: number;
  unsecuredDebtCcy?: string;
  unencumberedAssets?: number;
  unencumberedAssetsCcy?: string;
  totalEquity?: number;
  totalEquityCcy?: string;
  debtToEquity?: number;
  unencumberedCov?: number;
  interestCoverage?: number;
  moneyTol: number;
}

export interface LessorAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndFleetNbv?: number;
  latestEndFleetNbvCurrency?: string;
  latestEndFleetUnits?: number;
  latestFleetUtilPct?: number;
  latestAvgRemLeaseTermYrs?: number;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestLeaseYieldPct?: number;
  latestCostOfDebtPct?: number;
  latestNetSpreadPct?: number;
  latestGainOnSale?: number;
  latestGainOnSaleCurrency?: string;
  latestGainOnSaleMarginPct?: number;
  latestPretaxIncome?: number;
  latestPretaxIncomeCurrency?: string;
  latestDebtToEquity?: number;
  latestUnencumberedCov?: number;
  latestInterestCoverage?: number;
  latestCurrency?: string;
}

export interface LessorAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LessorAuditMetrics;
  schedule: LessorPeriodSchedule[];
  checks: LessorAuditCheck[];
  warnings: string[];
}

export interface LessorAuditOptions {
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

export function formatLessorMoney(val: number, ccy = "USD"): string {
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
    rowLabelCcy === "GENERIC_DOLLAR"
      ? DOLLAR_CCYS.has(sectionCcy)
        ? sectionCcy
        : "USD"
      : rowLabelCcy;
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
  hadMonths?: boolean;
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
    const hadMonths = /(?<=\d)\s*(?:months?|mos?\.?)\s*$/i.test(trimmed);
    const strCcy = inferCurrencyFromText(trimmed) ?? nfCcy;
    let s = trimmed
      .replace(/CN¥/g, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/g, "")
      .replace(/(?:\b|(?<=\d))bps\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/[$€£¥₹₩]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1");
    s = s
      .replace(/(?<=[\dKkMmBbTt])\s*(?:[x×]|years?|yrs?\.?|months?|mos?\.?|aircraft|planes?|engines?|railcars?|containers?|units?|ceu|teu)\s*$/i, "")
      .replace(/[,%\s]/g, "");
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
        return { value: n, hadPercentSign, hadBps, hadMultipleX, hadMonths, inlineScale, currency: strCcy };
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

type LessorKey =
  | "BEG_FLEET_NBV"
  | "FLEET_ADDITIONS"
  | "FLEET_DEPRECIATION"
  | "FLEET_DISPOSALS_NBV"
  | "FLEET_IMPAIRMENTS"
  | "FLEET_FX_TRANSFERS"
  | "END_FLEET_NBV"
  | "BEG_FLEET_UNITS"
  | "UNITS_DELIVERED"
  | "UNITS_SOLD"
  | "END_FLEET_UNITS"
  | "LEASED_UNITS"
  | "FLEET_UTIL_PCT"
  | "AVG_REM_LEASE_TERM_YRS"
  | "BASIC_LEASE_RENTS"
  | "MAINT_RESERVE_REV"
  | "SALES_PROCEEDS"
  | "GAIN_ON_SALE"
  | "GAIN_ON_SALE_MARGIN_PCT"
  | "OTHER_LEASE_REV"
  | "TOTAL_REVENUE"
  | "LEASE_YIELD_PCT"
  | "INTEREST_EXPENSE"
  | "COST_OF_DEBT_PCT"
  | "NET_SPREAD_PCT"
  | "LEASING_EXPENSES"
  | "SGA_EXPENSES"
  | "SGA_LEASING_EXP"
  | "PRETAX_INCOME"
  | "ADJ_EBITDA"
  | "BEG_TOTAL_DEBT"
  | "TOTAL_DEBT"
  | "UNSECURED_DEBT"
  | "UNENCUMBERED_ASSETS"
  | "TOTAL_EQUITY"
  | "DEBT_TO_EQUITY"
  | "UNENCUMBERED_COV"
  | "INTEREST_COVERAGE";

interface ClassifiedLessorRow {
  key: LessorKey;
  priority: number;
}

function classifyLessorRow(rawLabel: string, sectionMoneyScale = 1): ClassifiedLessorRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 160) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?|order\s+book|commitments?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const hasPerUnitRateMarker =
    /(?:^|[\s($€£¥₹₩]|(?<=[A-Z]{3}))\/\s*(?:aircraft|plane|engine|railcar|container|unit|teu|ceu|day|month|share)\b|\bper\s+(?:aircraft|plane|engine|railcar|container|unit|teu|ceu|day|month|share)\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|illustrative|run[- ]rate)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);
  const hasExplicitUnitCue = /\b(?:units?|count|number\s+of)\b|#/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|years?|yrs?|months?|mos?|units?|aircraft|railcars?|containers?|engines?|teu|ceu|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Ratios, Yields, Spreads, Multiples & Term (match BEFORE dollar amounts!)
  if (/\b(?:(?:owned\s+)?(?:fleet|aircraft|railcar|container|engine|equipment)\s+utilization(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:dollar|financial|time|growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "FLEET_UTIL_PCT", priority: prio };
  }
  if (/\b(?:(?:weighted[- ]average|avg\.?|average)\s+remaining\s+lease\s+term|remaining\s+lease\s+term)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "AVG_REM_LEASE_TERM_YRS", priority: prio };
  }
  if (/\b(?:(?:portfolio\s+|annualized\s+|gross\s+)?lease\s+(?:yield|rate\s+factor)|basic\s+lease\s+yield)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:net|spread|growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "LEASE_YIELD_PCT", priority: prio };
  }
  if (/\b(?:(?:weighted[- ]average|avg\.?|average|composite)?\s*cost\s+of\s+(?:debt|funds|funding)|average\s+interest\s+rate)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "COST_OF_DEBT_PCT", priority: prio };
  }
  if (/\b(?:net\s+(?:lease\s+|interest\s+)?spread|lease\s+spread)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "NET_SPREAD_PCT", priority: prio };
  }
  if (/\b(?:gain[- ]on[- ]sale\s+margin|asset\s+sale\s+margin|sales?\s+margin\s+on\s+(?:proceeds|nbv|book|carrying))\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "GAIN_ON_SALE_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:debt[- ]to[- ]equity(?:\s+ratio)?|adjusted\s+debt[- ]to[- ]equity|debt\s*\/\s*equity)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "DEBT_TO_EQUITY", priority: prio };
  }
  if (/\b(?:unencumbered\s+(?:asset(?:s)?\s+)?coverage|unencumbered\s+assets?\s*(?:to|\/)\s*unsecured\s+debt)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "UNENCUMBERED_COV", priority: prio };
  }
  if (/\b(?:(?:ebitda\s+)?interest\s+coverage(?:\s+ratio)?|ebitda\s*\/\s*interest)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "INTEREST_COVERAGE", priority: prio };
  }

  // 2. Sales Proceeds, Gain on Sale & Fleet Impairments (matched BEFORE Fleet NBV so "Proceeds/Gain/Impairment of flight equipment held for operating leases" NEVER hijacks END_FLEET_NBV!)
  if (/\b(?:(?:gross\s+|net\s+)?(?:asset\s+)?sales?\s+proceeds|proceeds\s+from\s+(?:the\s+)?sale\s+of\s+(?:assets?|aircraft|flight\s+equipment|railcars?|containers?|engines?|equipment))\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker) {
    return { key: "SALES_PROCEEDS", priority: prio };
  }
  const isNonRevGuard = /\b(?:deferred|unearned|unamortized|cost\s+of|liability|payable)\b/i.test(lClean);
  if (!isNonRevGuard && /\b(?:(?:net\s+)?gain(?:\s*\(loss\))?\s+on\s+sale\s+of\s+(?:assets?|aircraft|flight\s+equipment|railcars?|containers?|engines?|equipment)|net\s+gain\s+on\s+asset\s+sales?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:margin|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "GAIN_ON_SALE", priority: prio };
  }
  if (/\b(?:(?:asset|fleet|aircraft|flight\s+equipment|railcar|container|engine)\s+impairments?|impairment\s+of\s+(?:flight|fleet|aircraft|railcar|container|engine|leasing)\s+equipment)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker) {
    return { key: "FLEET_IMPAIRMENTS", priority: prio };
  }

  // 3. Fleet Unit Rollforward & Leased Units (non-money counts; never hijack dollar-denominated "Aircraft additions" or "Aircraft sales" under $M banners!)
  if (/\b(?:beginning|opening|starting)\s+(?:owned\s+)?(?:fleet|aircraft|railcars?|containers?|engines?)(?:\s+(?:units?|count|fleet))?\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !/\b(?:nbv|book\s+value|carrying|value|equipment)\b/i.test(lClean)) {
    return { key: "BEG_FLEET_UNITS", priority: prio };
  }
  if (
    (/\b(?:(?:new\s+)?(?:aircraft|railcars?|containers?|engines?|fleet)\s+(?:deliveries|acquisitions?)|units?\s+(?:delivered|acquired|added))\b/i.test(lClean) ||
      (sectionMoneyScale <= 1 && hasExplicitUnitCue && /\b(?:aircraft|railcars?|containers?|engines?|fleet)\s+additions?\b/i.test(lClean))) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !/\b(?:nbv|capex|capital|cost|value|spend|equipment)\b/i.test(lClean)
  ) {
    return { key: "UNITS_DELIVERED", priority: prio };
  }
  if (
    (/\b(?:(?:aircraft|railcars?|containers?|engines?|fleet)\s+(?:disposals?|part[- ]outs?|retirements?)|units?\s+(?:sold|disposed|retired)|(?:aircraft|railcars?|containers?|engines?)\s+sold)\b/i.test(lClean) ||
      ((sectionMoneyScale <= 1 || hasExplicitUnitCue) && /\b(?:aircraft|railcars?|containers?|engines?|fleet)\s+sales?\b/i.test(lClean))) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !/\b(?:nbv|proceeds|gain|loss|book|carrying|value|equipment|margin)\b/i.test(lClean)
  ) {
    return { key: "UNITS_SOLD", priority: prio };
  }
  if (/\b(?:(?:on[- ]lease|leased|active|utilized)\s+(?:fleet|aircraft|railcars?|containers?|engines?|units?)|(?:fleet|aircraft|railcars?|containers?|engines?|units?)\s+on\s+lease)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !/\b(?:nbv|utilization|term|rate|revenue|rent|value)\b/i.test(lClean)) {
    return { key: "LEASED_UNITS", priority: prio };
  }
  if (/\b(?:(?:ending|closing|total)?\s*(?:owned\s+)?(?:fleet|aircraft|railcars?|containers?|engines?)\s+(?:units?|count)|(?:ending|closing|total)\s+(?:owned\s+)?(?:fleet|aircraft|railcars?|containers?|engines?))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !/\b(?:beginning|opening|nbv|book\s+value|carrying|utilization|age|term|on\s+lease|leased|equipment|additions?|deliveries|disposals?|sales?|sold|impairment)\b/i.test(lClean)) {
    return { key: "END_FLEET_UNITS", priority: /\b(?:ending|closing|total)\b/i.test(lClean) ? 3 : prio };
  }

  // 4. Flight / Railcar / Container Fleet Equipment NBV Rollforward
  if (/\b(?:beginning|opening|starting)\s+(?:flight|aircraft|railcar|container|engine|leasing|fleet)?\s*(?:equipment\s+)?(?:nbv|net\s+book\s+value|carrying\s+value|held\s+for\s+(?:operating\s+)?leases?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker) {
    return { key: "BEG_FLEET_NBV", priority: prio };
  }
  if (/\b(?:(?:flight|aircraft|railcar|container|engine|fleet)\s+(?:equipment\s+)?(?:additions?|capex|capital\s+expenditures?|deliveries|purchases?)|purchases?\s+of\s+(?:flight|leasing|railcar|container|engine)\s+equipment)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker) {
    return { key: "FLEET_ADDITIONS", priority: prio };
  }
  if (/\b(?:(?:nbv|net\s+book\s+value|carrying\s+value)\s+of\s+(?:assets?|aircraft|railcars?|containers?|engines?|equipment|fleet)\s+(?:sold|disposed)|(?:flight|fleet|equipment)\s+(?:disposals?|sales?)\s+(?:nbv|carrying\s+value|and\s+impairments?)|book\s+value\s+of\s+assets?\s+sold)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker) {
    return { key: "FLEET_DISPOSALS_NBV", priority: prio };
  }
  if (/\b(?:(?:fleet|flight\s+equipment)\s+(?:fx|foreign\s+exchange|hfs|held[- ]for[- ]sale)\s+(?:and\s+other\s+)?(?:adjustments?|transfers?)|transfers?\s+to\s+held\s+for\s+sale)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker) {
    return { key: "FLEET_FX_TRANSFERS", priority: prio };
  }
  if (/\b(?:(?:ending|closing|total)?\s*(?:flight|aircraft|railcar|container|engine|leasing|fleet)\s+(?:equipment\s+)?(?:nbv|net\s+book\s+value|held\s+for\s+(?:operating\s+)?leases?)|(?:ending|closing)\s+fleet\s+nbv)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:beginning|opening|starting|unencumbered|disposal|sold|addition|capex|depreciation|average|avg|proceeds|sale|sales|gain|loss|impairment|write[- ]?down|pledged|restricted|encumbered|held\s+for\s+sale)\b/i.test(lClean)) {
    return { key: "END_FLEET_NBV", priority: /\b(?:ending|closing|total)\b/i.test(lClean) ? 3 : prio };
  }

  // 5. Lease Revenue, Maintenance Reserves & Total Revenue (AerCap "Total revenues and other income" supported!)
  if (!isNonRevGuard) {
    if (
      (/\b(?:total\s+(?:leasing\s+|lease\s+and\s+asset\s+|operating\s+)?revenues?(?:\s+and\s+other\s+income)?|consolidated\s+revenues?)\b/i.test(lClean) ||
        /^revenues?(?:\s+and\s+other\s+income)?$/i.test(lClean)) &&
      !hasPctMarker &&
      !hasPerUnitRateMarker &&
      !/\b(?:basic|maintenance|gain|growth|yoy|qoq)\b/i.test(l) &&
      !/^\s*other\b/i.test(lClean)
    ) {
      return { key: "TOTAL_REVENUE", priority: isTotal ? 3 : prio };
    }
    if (/\b(?:basic\s+lease\s+rents?|operating\s+lease\s+revenues?|base\s+lease\s+revenues?|flight\s+equipment\s+lease\s+revenues?|rental\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:maintenance|yield|spread|growth|yoy|qoq)\b/i.test(l)) {
      return { key: "BASIC_LEASE_RENTS", priority: /\bbasic\b/i.test(lClean) ? 3 : prio };
    }
    if (/\b(?:maintenance\s+(?:rents?|reserves?\s+revenues?|and\s+other\s+receipts?)|end[- ]of[- ]lease\s+(?:compensation|revenues?|income))\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
      return { key: "MAINT_RESERVE_REV", priority: prio };
    }
    if (/\b(?:other\s+(?:lease\s+|leasing\s+|operating\s+)?(?:revenues?|income))\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:total|maintenance|growth|yoy|qoq)\b/i.test(l)) {
      return { key: "OTHER_LEASE_REV", priority: prio };
    }
  }

  // 6. Depreciation, Interest Expense, Separate Leasing vs SG&A Expenses, Pre-Tax Income, EBITDA & Balance Sheet
  if (/\b(?:depreciation(?:\s+and\s+amortization)?(?:\s+of\s+(?:flight|leasing|railcar|container|engine|fleet)\s+equipment)?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:accumulated|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "FLEET_DEPRECIATION", priority: /\b(?:flight|leasing|fleet|equipment)\b/i.test(lClean) ? 3 : prio };
  }
  if (/\b(?:interest\s+expense(?:\s+and\s+debt\s+costs?)?|finance\s+costs?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:deferred|unamortized|capitalized|coverage|rate|net\s+interest|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "INTEREST_EXPENSE", priority: prio };
  }
  if (/\b(?:leasing\s+and\s+sg&a|sg&a\s+and\s+leasing|operating\s+and\s+sg&a)(?:\s+(?:expenses?|costs?))?\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "SGA_LEASING_EXP", priority: prio };
  }
  if (/\b(?:leasing\s+(?:and\s+operating\s+)?expenses?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:sg&a|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "LEASING_EXPENSES", priority: prio };
  }
  if (/\b(?:(?:sg&a|selling,?\s+general\s+and\s+administrative|general\s+and\s+administrative)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "SGA_EXPENSES", priority: prio };
  }
  if (/\b(?:(?:pre[- ]tax\s+income|income\s+before\s+(?:income\s+)?tax(?:es)?|\bebt\b))\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:margin|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "PRETAX_INCOME", priority: prio };
  }
  if (/\b(?:(?:adjusted|adj\.?)\s+ebitda|\bebitda\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:margin|coverage|interest|debt|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "ADJ_EBITDA", priority: /\b(?:adjusted|adj\.?)\b/i.test(lClean) ? 3 : prio };
  }
  if (/\b(?:unencumbered\s+(?:flight\s+|fleet\s+)?(?:assets?|equipment|aircraft|railcars?|containers?|engines?))\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:coverage|ratio|%|to\s+unsecured)\b/i.test(l)) {
    return { key: "UNENCUMBERED_ASSETS", priority: prio };
  }
  if (/\b(?:(?:total\s+)?unsecured\s+debt|senior\s+unsecured\s+(?:notes?|debt))\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:coverage|ratio|%)\b/i.test(l)) {
    return { key: "UNSECURED_DEBT", priority: prio };
  }
  if (/\b(?:beginning|opening)\s+(?:total\s+|adjusted\s+)?debt\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker) {
    return { key: "BEG_TOTAL_DEBT", priority: prio };
  }
  if (/\b(?:(?:total|adjusted)\s+debt|debt\s+obligations?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:beginning|opening|unsecured|cost\s+of|equity|ebitda|service|coverage|ratio|issuance|repayment|due\s+in|maturit(?:y|ies)|current\s+portion|short[- ]term|scheduled)\b/i.test(l)) {
    return { key: "TOTAL_DEBT", priority: isTotal ? 3 : prio };
  }
  if (/\b(?:(?:total\s+)?(?:shareholders?'?|stockholders?'?|book)\s+equity|total\s+equity)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:debt|return\s+on|roe|ratio|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "TOTAL_EQUITY", priority: isTotal ? 3 : prio };
  }

  return null;
}

const PCT_KEYS = new Set<LessorKey>([
  "FLEET_UTIL_PCT",
  "GAIN_ON_SALE_MARGIN_PCT",
  "LEASE_YIELD_PCT",
  "COST_OF_DEBT_PCT",
  "NET_SPREAD_PCT",
]);
const MONEY_KEYS = new Set<LessorKey>([
  "BEG_FLEET_NBV",
  "FLEET_ADDITIONS",
  "FLEET_DEPRECIATION",
  "FLEET_DISPOSALS_NBV",
  "FLEET_IMPAIRMENTS",
  "FLEET_FX_TRANSFERS",
  "END_FLEET_NBV",
  "BASIC_LEASE_RENTS",
  "MAINT_RESERVE_REV",
  "SALES_PROCEEDS",
  "GAIN_ON_SALE",
  "OTHER_LEASE_REV",
  "TOTAL_REVENUE",
  "INTEREST_EXPENSE",
  "LEASING_EXPENSES",
  "SGA_EXPENSES",
  "SGA_LEASING_EXP",
  "PRETAX_INCOME",
  "ADJ_EBITDA",
  "BEG_TOTAL_DEBT",
  "TOTAL_DEBT",
  "UNSECURED_DEBT",
  "UNENCUMBERED_ASSETS",
  "TOTAL_EQUITY",
]);
const UNIT_KEYS = new Set<LessorKey>([
  "BEG_FLEET_UNITS",
  "UNITS_DELIVERED",
  "UNITS_SOLD",
  "END_FLEET_UNITS",
  "LEASED_UNITS",
]);
const CORE_LESSOR_KEYS = new Set<LessorKey>([
  "BEG_FLEET_NBV",
  "END_FLEET_NBV",
  "BASIC_LEASE_RENTS",
  "MAINT_RESERVE_REV",
  "LEASE_YIELD_PCT",
  "NET_SPREAD_PCT",
  "FLEET_UTIL_PCT",
  "AVG_REM_LEASE_TERM_YRS",
  "UNENCUMBERED_ASSETS",
  "UNENCUMBERED_COV",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedLessorRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonLessorSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitLessorBanner =
    /\b(?:aercap|\baer\b|air\s+lease\s+corp|boc\s+aviation|smbc\s+aviation|avolon|gatx|trinityrail|ftai\s+aviation|triton\s+international|textainer|aircraft\s+lessor|aviation\s+lessor|railcar\s+lessor|container\s+lessor|equipment\s+lessor|flight\s+equipment\s+held\s+for\s+(?:operating\s+)?leases?)\b/i.test(
      combined,
    );
  const hasTrueLessorKey = rows.some((r) => {
    if (r.classified.key === "BASIC_LEASE_RENTS") {
      // Do NOT let standalone generic "Rental revenues" satisfy hasTrueLessorKey without lessor-specific wording!
      return /\b(?:basic\s+lease|flight\s+equipment|operating\s+lease|base\s+lease)\b/i.test(r.label);
    }
    return ["MAINT_RESERVE_REV", "LEASE_YIELD_PCT", "NET_SPREAD_PCT", "UNENCUMBERED_COV", "AVG_REM_LEASE_TERM_YRS", "END_FLEET_NBV"].includes(
      r.classified.key,
    );
  });
  // Strictly reject Operating Airlines, Class I Railroads, Maritime Carriers, Industrial Equipment Rentals (URI), Auto/Captive Finance, Equipment Dealers/OEMs, REITs, Banks, BDCs, Clean Energy, Life Sciences, Pharma, SaaS
  const isHardOtherSector =
    /\b(?:prasm\b|rasm\b|casm\b|available\s+seat\s+miles|\basms?\b|revenue\s+passenger\s+miles|\brpms?\b|passenger\s+load\s+factor|passenger\s+revenues?|jet\s+fuel|carloads?\b|revenue\s+ton[- ]miles|freight\s+revenues?|locomotives?|time\s+charter\s+equivalent|\btce\b|voyage\s+revenues?|bunker\s+fuel|dollar\s+utilization|original\s+equipment\s+cost|\boec\b|united\s+rentals|industrial\s+equipment\s+rental|auto\s+loans?|floorplan|\bf&i\b|net\s+charge[- ]offs?|\bnco\b|delinquenc(?:y|ies)|ally\s+financial|santander\s+consumer|\bdealer(?:ship)?s?\b|new\s+equipment\s+sales|parts\s+and\s+service|\boem\b|\breit\b|triple[- ]net|\bnnn\b|\bwalt\b|\bnoi\b|\bgla\b|sq\.?\s*ft|cap\s+rate|\bltv\b|\bdscr\b|\baffo\b|same[- ]store\s+noi|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|bioreactor|pull[- ]through|consumables?\s+revenues?|gross[- ]to[- ]net|\bgtn\b|rnpv\b|\bndr\b|\bgrr\b|crpo\b|pue\b|critical\s+it\s+load|proved\s+reserves|combined\s+ratio|tvpi\b|moic\b)\b/i.test(
      allDataText,
    );
  // Ambiguous credit-metric acronyms (FFO/Debt, Operating Ratio, ARR) reject only when NOT an explicit lessor banner!
  const isAmbiguousOtherSector =
    !hasExplicitLessorBanner && /\b(?:\bffo\b|operating\s+ratio|\barr\b)\b/i.test(allDataText);
  if (isHardOtherSector || isAmbiguousOtherSector) return true;
  if (!hasExplicitLessorBanner && !hasTrueLessorKey) return true;
  if (!rows.some((r) => CORE_LESSOR_KEYS.has(r.classified.key))) return true;
  return false;
}

export function runEquipmentLessorAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: LessorAuditOptions,
): LessorAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: LessorAuditCheck[] = [];
  const schedule: LessorPeriodSchedule[] = [];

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
        standardLabel: "Institutional Aviation, Railcar & Container Equipment Lessors (ASC 842 / IFRS 16 Lessor)",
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
    const rawSheetCcy = userCcy ?? inferCurrencyFromText(bannerText);
    const sheetCcy = rawSheetCcy === "GENERIC_DOLLAR" ? "USD" : rawSheetCcy;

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
        if (secCcy && secCcy !== "GENERIC_DOLLAR") currentSectionCcy = secCcy;
        continue;
      }

      numericDataLabelList.push(label);
      const classified = classifyLessorRow(label, currentSectionMoneyScale);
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
    if (isNonLessorSheet(sheet.name, bannerText, extractedRows, numericDataLabelList.join(" "))) continue;

    // Consensus currency (exclude GENERIC_DOLLAR so explicit CAD/AUD/HKD/SGD win cleanly!)
    const cellCcyCounts = new Map<string, number>();
    for (const er of extractedRows) {
      const labelCcy = inferCurrencyFromText(er.label);
      if (labelCcy && labelCcy !== "GENERIC_DOLLAR") cellCcyCounts.set(labelCcy, (cellCcyCounts.get(labelCcy) ?? 0) + 1);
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
    const keyUsesWholePct = new Map<LessorKey, boolean>();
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
          if (av > 1.0 && av <= 100) wVotes += 1;
          else if (av > 0 && av <= 1.0) dVotes += 1;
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

    const priorEndNbvBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: LessorCellRef; scale: number; ccy: string }>();
    const priorEndUnitsBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: LessorCellRef; scale: number }>();
    const priorEndDebtBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: LessorCellRef; scale: number; ccy: string }>();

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
        ref: LessorCellRef;
        priority: number;
        scale: number;
        ccy: string;
      }

      const vals = new Map<LessorKey, ValEntry>();
      const errKeys = new Map<LessorKey, { code: string; ref: LessorCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: LessorCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
        } else if (key === "AVG_REM_LEASE_TERM_YRS") {
          if (
            parsed.hadMonths ||
            /(?:\(\s*(?:in\s+)?(?:months?|mos?\.?)\s*\)|(?:—|–|-|,)\s*(?:months?|mos?\.?)\b|\bin\s+(?:months?|mos?\.?)\b)/i.test(er.label)
          ) {
            v = v / 12;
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
          .filter(([k]) => MONEY_KEYS.has(k))
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: LessorCheckUnit,
        status: LessorCheckStatus,
        detail: string,
        refs: LessorCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `LSR-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: LessorCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy).filter(Boolean));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "LESSOR_CURRENCY_MISMATCH",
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
          `LESSOR_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const begNbvE = vals.get("BEG_FLEET_NBV");
      const addNbvE = vals.get("FLEET_ADDITIONS");
      const depE = vals.get("FLEET_DEPRECIATION");
      const dispNbvE = vals.get("FLEET_DISPOSALS_NBV");
      const impairE = vals.get("FLEET_IMPAIRMENTS");
      const fxTransE = vals.get("FLEET_FX_TRANSFERS");
      const endNbvE = vals.get("END_FLEET_NBV");
      const begUnitsE = vals.get("BEG_FLEET_UNITS");
      const delivUnitsE = vals.get("UNITS_DELIVERED");
      const soldUnitsE = vals.get("UNITS_SOLD");
      const endUnitsE = vals.get("END_FLEET_UNITS");
      const leasedUnitsE = vals.get("LEASED_UNITS");
      const utilPctE = vals.get("FLEET_UTIL_PCT");
      const remTermE = vals.get("AVG_REM_LEASE_TERM_YRS");
      const basicRentE = vals.get("BASIC_LEASE_RENTS");
      const maintRevE = vals.get("MAINT_RESERVE_REV");
      const proceedsE = vals.get("SALES_PROCEEDS");
      const gainSaleE = vals.get("GAIN_ON_SALE");
      const gainMgnE = vals.get("GAIN_ON_SALE_MARGIN_PCT");
      const otherRevE = vals.get("OTHER_LEASE_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const yieldE = vals.get("LEASE_YIELD_PCT");
      const intExpE = vals.get("INTEREST_EXPENSE");
      const codE = vals.get("COST_OF_DEBT_PCT");
      const spreadE = vals.get("NET_SPREAD_PCT");
      const leasingOnlyE = vals.get("LEASING_EXPENSES");
      const sgaOnlyE = vals.get("SGA_EXPENSES");
      const sgaCombinedE = vals.get("SGA_LEASING_EXP");
      const ebtE = vals.get("PRETAX_INCOME");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const begDebtE = vals.get("BEG_TOTAL_DEBT");
      const debtE = vals.get("TOTAL_DEBT");
      const unsecDebtE = vals.get("UNSECURED_DEBT");
      const unencAssetsE = vals.get("UNENCUMBERED_ASSETS");
      const equityE = vals.get("TOTAL_EQUITY");
      const deE = vals.get("DEBT_TO_EQUITY");
      const unencCovE = vals.get("UNENCUMBERED_COV");
      const intCovE = vals.get("INTEREST_COVERAGE");

      // Combine separate Leasing Expenses + SG&A rows cleanly when combined SGA_LEASING_EXP is absent!
      const sgaPartEntries: ValEntry[] = sgaCombinedE
        ? [sgaCombinedE]
        : [leasingOnlyE, sgaOnlyE].filter((x): x is ValEntry => Boolean(x));
      const allNegPrimary = Boolean(depE && depE.value < 0 && (!intExpE || intExpE.value < 0));
      const opexOutflow = (e: ValEntry) => {
        if (allNegPrimary) {
          // Under negative-expense convention, negative rows are outflows; positive rows stay positive outflows in mixed-sign sheets unless labeled credit/benefit/gain!
          if (e.value < 0) return -e.value;
          return /\b(?:credit|benefit|gain|recovery)\b/i.test(e.ref.label ?? "") ? -e.value : e.value;
        }
        return e.value;
      };
      const hasSgaPartsCcyConflict = sgaPartEntries.length > 1 && new Set(sgaPartEntries.map((e) => e.ccy)).size > 1;
      const sgaCombinedOutflow =
        sgaPartEntries.length > 0 && !hasSgaPartsCcyConflict
          ? sgaPartEntries.reduce((s, e) => s + opexOutflow(e), 0)
          : undefined;
      const sgaDisplayVal =
        sgaPartEntries.length > 0 && !hasSgaPartsCcyConflict
          ? sgaPartEntries.reduce((s, e) => s + e.value, 0)
          : undefined;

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
      const multTol = 0.03;
      const isAmbiguousYtd = pInfo.kind === "YTD" && pInfo.months === 0;
      if (isAmbiguousYtd && (yieldE || codE)) {
        warnings.push(
          `Period "${pc.label}" has ambiguous YTD month count (months=0); skipping annualization-dependent Lease Yield & Cost of Debt proofs.`,
        );
      }
      const annFactor = pInfo.months > 0 && pInfo.months < 12 ? 12 / pInfo.months : 1;

      // Domain guards
      let begNbvInv = false;
      let endNbvInv = false;
      let begUnitsInv = false;
      let endUnitsInv = false;
      let leasedUnitsInv = false;
      let utilPctInv = false;
      let remTermInv = false;
      let proceedsInv = false;
      let yieldInv = false;
      let codInv = false;
      let equityInv = false;
      let debtInv = false;
      let unsecDebtInv = false;
      let unencAssetsInv = false;
      let deInv = false;
      let unencCovInv = false;
      let intCovInv = false;

      if (begNbvE && begNbvE.value < 0) {
        begNbvInv = true;
        pushCheck("LESSOR_BEG_NBV_DOMAIN_ERR", `Negative Beginning Fleet NBV (${pc.label})`, ">= 0", begNbvE.value, "CURRENCY", "FAIL", `Beginning Fleet Equipment NBV cannot be negative.`, [begNbvE.ref], undefined, begNbvE.ccy);
      }
      if (endNbvE && endNbvE.value <= 0) {
        endNbvInv = true;
        pushCheck("LESSOR_END_NBV_DOMAIN_ERR", `Non-Positive Ending Fleet NBV (${pc.label})`, "> 0", endNbvE.value, "CURRENCY", "FAIL", `Ending Fleet Equipment NBV must be positive.`, [endNbvE.ref], undefined, endNbvE.ccy);
      }
      if (begUnitsE && begUnitsE.value < 0) {
        begUnitsInv = true;
        pushCheck("LESSOR_BEG_UNITS_DOMAIN_ERR", `Negative Beginning Fleet Units (${pc.label})`, ">= 0", begUnitsE.value, "UNITS", "FAIL", `Beginning Fleet Units cannot be negative.`, [begUnitsE.ref]);
      }
      if (endUnitsE && endUnitsE.value <= 0) {
        endUnitsInv = true;
        pushCheck("LESSOR_UNITS_DOMAIN_ERR", `Non-Positive Owned Fleet Units (${pc.label})`, "> 0", endUnitsE.value, "UNITS", "FAIL", `Owned Fleet Units must be positive.`, [endUnitsE.ref]);
      }
      if (leasedUnitsE && leasedUnitsE.value < 0) {
        leasedUnitsInv = true;
        pushCheck("LESSOR_LEASED_UNITS_DOMAIN_ERR", `Negative Leased Fleet Units (${pc.label})`, ">= 0", leasedUnitsE.value, "UNITS", "FAIL", `Leased Fleet Units cannot be negative.`, [leasedUnitsE.ref]);
      }
      if (leasedUnitsE && !leasedUnitsInv && endUnitsE && !endUnitsInv && leasedUnitsE.value > endUnitsE.value * 1.005) {
        leasedUnitsInv = true;
        pushCheck("LESSOR_LEASED_EXCEEDS_OWNED_ERR", `Leased Units Exceed Owned Fleet (${pc.label})`, `<= ${endUnitsE.value.toLocaleString("en-US")}`, leasedUnitsE.value, "UNITS", "FAIL", `Leased Units (${leasedUnitsE.value.toLocaleString("en-US")}) exceed Owned Fleet Units (${endUnitsE.value.toLocaleString("en-US")}).`, [leasedUnitsE.ref, endUnitsE.ref]);
      }
      if (utilPctE && (utilPctE.value < 0 || utilPctE.value > 1.0)) {
        utilPctInv = true;
        pushCheck("LESSOR_UTIL_DOMAIN_ERR", `Fleet Utilization Out of Bounds (${pc.label})`, "0.00% .. 100.00%", utilPctE.value, "PERCENT", "FAIL", `Fleet Utilization (${(utilPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [utilPctE.ref]);
      }
      if (remTermE && remTermE.value < 0) {
        remTermInv = true;
        pushCheck("LESSOR_TERM_DOMAIN_ERR", `Negative Remaining Lease Term (${pc.label})`, ">= 0.0 yrs", remTermE.value, "YEARS", "FAIL", `Remaining Lease Term (${remTermE.value.toFixed(1)} yrs) cannot be negative.`, [remTermE.ref]);
      }
      if (proceedsE && proceedsE.value < 0) {
        proceedsInv = true;
        pushCheck("LESSOR_PROCEEDS_DOMAIN_ERR", `Negative Sales Proceeds (${pc.label})`, ">= 0", proceedsE.value, "CURRENCY", "FAIL", `Asset Sales Proceeds cannot be negative.`, [proceedsE.ref], undefined, proceedsE.ccy);
      }
      if (yieldE && yieldE.value < 0) {
        yieldInv = true;
        pushCheck("LESSOR_YIELD_DOMAIN_ERR", `Negative Portfolio Lease Yield (${pc.label})`, ">= 0.00%", yieldE.value, "PERCENT", "FAIL", `Portfolio Lease Yield (${(yieldE.value * 100).toFixed(2)}%) cannot be negative.`, [yieldE.ref]);
      }
      if (codE && codE.value < 0) {
        codInv = true;
        pushCheck("LESSOR_COD_DOMAIN_ERR", `Negative Cost of Debt (${pc.label})`, ">= 0.00%", codE.value, "PERCENT", "FAIL", `Weighted-Average Cost of Debt (${(codE.value * 100).toFixed(2)}%) cannot be negative.`, [codE.ref]);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("LESSOR_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (unsecDebtE && unsecDebtE.value < 0) {
        unsecDebtInv = true;
        pushCheck("LESSOR_UNSEC_DEBT_DOMAIN_ERR", `Negative Unsecured Debt (${pc.label})`, ">= 0", unsecDebtE.value, "CURRENCY", "FAIL", `Unsecured Debt cannot be negative.`, [unsecDebtE.ref], undefined, unsecDebtE.ccy);
      }
      if (unsecDebtE && !unsecDebtInv && debtE && !debtInv && unsecDebtE.ccy === debtE.ccy && unsecDebtE.value > debtE.value * 1.001) {
        unsecDebtInv = true;
        pushCheck("LESSOR_UNSEC_EXCEEDS_TOTAL_DEBT_ERR", `Unsecured Debt Exceeds Total Debt (${pc.label})`, `<= ${formatLessorMoney(debtE.value, debtE.ccy)}`, unsecDebtE.value, "CURRENCY", "FAIL", `Unsecured Debt (${formatLessorMoney(unsecDebtE.value, unsecDebtE.ccy)}) cannot exceed Total Debt (${formatLessorMoney(debtE.value, debtE.ccy)}).`, [unsecDebtE.ref, debtE.ref], undefined, debtE.ccy);
      }
      if (unencAssetsE && unencAssetsE.value < 0) {
        unencAssetsInv = true;
        pushCheck("LESSOR_UNENC_ASSETS_DOMAIN_ERR", `Negative Unencumbered Assets (${pc.label})`, ">= 0", unencAssetsE.value, "CURRENCY", "FAIL", `Unencumbered Fleet Assets cannot be negative.`, [unencAssetsE.ref], undefined, unencAssetsE.ccy);
      }
      if (equityE && equityE.value <= 0) {
        equityInv = true;
        pushCheck("LESSOR_EQUITY_DOMAIN_ERR", `Non-Positive Shareholders' Equity (${pc.label})`, "> 0", equityE.value, "CURRENCY", "FAIL", `Shareholders' Equity must be positive for Debt/Equity leverage.`, [equityE.ref], undefined, equityE.ccy);
      }
      if (deE && deE.value < 0) {
        deInv = true;
        pushCheck("LESSOR_DE_DOMAIN_ERR", `Negative Debt-to-Equity Ratio (${pc.label})`, ">= 0.00x", deE.value, "MULTIPLE", "FAIL", `Debt-to-Equity (${deE.value.toFixed(2)}x) cannot be negative.`, [deE.ref]);
      }
      if (unencCovE && unencCovE.value < 0) {
        unencCovInv = true;
        pushCheck("LESSOR_UNENC_COV_DOMAIN_ERR", `Negative Unencumbered Coverage (${pc.label})`, ">= 0.00x", unencCovE.value, "MULTIPLE", "FAIL", `Unencumbered Asset Coverage (${unencCovE.value.toFixed(2)}x) cannot be negative.`, [unencCovE.ref]);
      }
      if (intCovE && intCovE.value < 0 && !(ebitdaE && ebitdaE.value < 0)) {
        intCovInv = true;
        pushCheck("LESSOR_INT_COV_DOMAIN_ERR", `Negative Interest Coverage (${pc.label})`, ">= 0.00x", intCovE.value, "MULTIPLE", "FAIL", `EBITDA Interest Coverage (${intCovE.value.toFixed(2)}x) cannot be negative without negative EBITDA.`, [intCovE.ref]);
      }

      // 1. Flight / Railcar / Container Fleet NBV Rollforward Proof (preserves signed additions/credits + optional impairments & HFS/FX transfers!)
      if (begNbvE && !begNbvInv && endNbvE && !endNbvInv && (addNbvE || depE || dispNbvE || impairE || fxTransE)) {
        const nbvEntries = [
          begNbvE,
          ...(addNbvE ? [addNbvE] : []),
          ...(depE ? [depE] : []),
          ...(dispNbvE ? [dispNbvE] : []),
          ...(impairE ? [impairE] : []),
          ...(fxTransE ? [fxTransE] : []),
          endNbvE,
        ];
        if (!hasCurrencyMismatch("Fleet Equipment NBV Rollforward", "CURRENCY", nbvEntries)) {
          const expEndNbv =
            begNbvE.value +
            (addNbvE ? addNbvE.value : 0) -
            (depE ? Math.abs(depE.value) : 0) -
            (dispNbvE ? Math.abs(dispNbvE.value) : 0) -
            (impairE ? Math.abs(impairE.value) : 0) +
            (fxTransE ? fxTransE.value : 0);
          const diff = endNbvE.value - expEndNbv;
          const tol = localMoneyTol(...nbvEntries);
          pushCheck(
            "LESSOR_FLEET_NBV_ROLLFORWARD_PROOF",
            `Fleet Equipment NBV Rollforward Proof (${pc.label})`,
            expEndNbv,
            endNbvE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Beg Fleet NBV (${formatLessorMoney(begNbvE.value, endNbvE.ccy)})${addNbvE ? ` + Additions (${formatLessorMoney(addNbvE.value, endNbvE.ccy)})` : ""}${depE ? ` − Depreciation (${formatLessorMoney(Math.abs(depE.value), endNbvE.ccy)})` : ""}${dispNbvE ? ` − Disposals NBV (${formatLessorMoney(Math.abs(dispNbvE.value), endNbvE.ccy)})` : ""}${impairE ? ` − Impairments (${formatLessorMoney(Math.abs(impairE.value), endNbvE.ccy)})` : ""}${fxTransE ? ` + FX/HFS (${formatLessorMoney(fxTransE.value, endNbvE.ccy)})` : ""} = ${formatLessorMoney(expEndNbv, endNbvE.ccy)} vs Ending NBV ${formatLessorMoney(endNbvE.value, endNbvE.ccy)}.`,
            nbvEntries.map((e) => e.ref),
            diff,
            endNbvE.ccy,
          );
        }
      }

      // 2. Series-Grouped Fleet NBV Carryforward Proof
      const seriesKey = pInfo.kind;
      const priorNbv = priorEndNbvBySeries.get(seriesKey);
      if (begNbvE && !begNbvInv && priorNbv && areConsecutivePeriods(priorNbv.pInfo, pInfo)) {
        if (priorNbv.ccy !== begNbvE.ccy) {
          pushCheck(
            "LESSOR_CURRENCY_MISMATCH",
            `Fleet NBV Carryforward Cross-Currency Mismatch (${priorNbv.period} -> ${pc.label})`,
            "Single consistent currency",
            `${priorNbv.ccy} vs ${begNbvE.ccy}`,
            "CURRENCY",
            "FAIL",
            `Cannot reconcile Fleet NBV Carryforward across mismatched currencies (${priorNbv.ccy} vs ${begNbvE.ccy}).`,
            [priorNbv.ref, begNbvE.ref],
          );
        } else {
          const diff = begNbvE.value - priorNbv.val;
          const tol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, Math.max(priorNbv.scale, begNbvE.scale) * 0.015);
          pushCheck(
            "LESSOR_FLEET_NBV_CARRYFORWARD_PROOF",
            `Fleet Equipment NBV Carryforward (${priorNbv.period} -> ${pc.label})`,
            priorNbv.val,
            begNbvE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${priorNbv.period} Ending Fleet NBV (${formatLessorMoney(priorNbv.val, begNbvE.ccy)}) vs ${pc.label} Beginning Fleet NBV (${formatLessorMoney(begNbvE.value, begNbvE.ccy)}).`,
            [priorNbv.ref, begNbvE.ref],
            diff,
            begNbvE.ccy,
          );
        }
      }
      if (endNbvE && !endNbvInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndNbvBySeries.set(seriesKey, { period: pc.label, pInfo, val: endNbvE.value, ref: endNbvE.ref, scale: endNbvE.scale, ccy: endNbvE.ccy });
      }

      // 3a. Owned Fleet Unit Count Rollforward Proof
      if (begUnitsE && !begUnitsInv && endUnitsE && !endUnitsInv && (delivUnitsE || soldUnitsE)) {
        const expEndUnits =
          begUnitsE.value + (delivUnitsE ? Math.abs(delivUnitsE.value) : 0) - (soldUnitsE ? Math.abs(soldUnitsE.value) : 0);
        const diff = endUnitsE.value - expEndUnits;
        const unitTol = Math.max(0.5, Math.max(begUnitsE.scale, endUnitsE.scale) * 0.005);
        const refs = [begUnitsE.ref, ...(delivUnitsE ? [delivUnitsE.ref] : []), ...(soldUnitsE ? [soldUnitsE.ref] : []), endUnitsE.ref];
        pushCheck(
          "LESSOR_FLEET_COUNT_ROLLFORWARD_PROOF",
          `Owned Fleet Unit Count Rollforward Proof (${pc.label})`,
          expEndUnits,
          endUnitsE.value,
          "UNITS",
          Math.abs(diff) <= unitTol ? "PASS" : "FAIL",
          `Beg Units (${begUnitsE.value.toLocaleString("en-US")})${delivUnitsE ? ` + Deliveries (${Math.abs(delivUnitsE.value).toLocaleString("en-US")})` : ""}${soldUnitsE ? ` − Sales/Disposals (${Math.abs(soldUnitsE.value).toLocaleString("en-US")})` : ""} = ${expEndUnits.toLocaleString("en-US")} vs Ending Units ${endUnitsE.value.toLocaleString("en-US")}.`,
          refs,
          diff,
        );
      }

      // 3b. Series-Grouped Fleet Unit Count Carryforward Proof
      const priorUnits = priorEndUnitsBySeries.get(seriesKey);
      if (begUnitsE && !begUnitsInv && priorUnits && areConsecutivePeriods(priorUnits.pInfo, pInfo)) {
        const diff = begUnitsE.value - priorUnits.val;
        const unitTol = Math.max(0.5, Math.max(priorUnits.scale, begUnitsE.scale) * 0.005);
        pushCheck(
          "LESSOR_FLEET_COUNT_CARRYFORWARD_PROOF",
          `Owned Fleet Unit Count Carryforward (${priorUnits.period} -> ${pc.label})`,
          priorUnits.val,
          begUnitsE.value,
          "UNITS",
          Math.abs(diff) <= unitTol ? "PASS" : "FAIL",
          `${priorUnits.period} Ending Fleet Units (${priorUnits.val.toLocaleString("en-US")}) vs ${pc.label} Beginning Fleet Units (${begUnitsE.value.toLocaleString("en-US")}).`,
          [priorUnits.ref, begUnitsE.ref],
          diff,
        );
      }
      if (endUnitsE && !endUnitsInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndUnitsBySeries.set(seriesKey, { period: pc.label, pInfo, val: endUnitsE.value, ref: endUnitsE.ref, scale: endUnitsE.scale });
      }

      // 4. Fleet Utilization % Proof (Leased Units / Owned Fleet Units)
      if (leasedUnitsE && !leasedUnitsInv && endUnitsE && !endUnitsInv && utilPctE && !utilPctInv) {
        const expUtil = leasedUnitsE.value / endUnitsE.value;
        const diff = utilPctE.value - expUtil;
        pushCheck(
          "LESSOR_FLEET_UTIL_PROOF",
          `Fleet Utilization % Proof (Leased ÷ Owned Units) (${pc.label})`,
          expUtil,
          utilPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Leased Units (${leasedUnitsE.value.toLocaleString("en-US")}) / Owned Fleet (${endUnitsE.value.toLocaleString("en-US")}) = ${(expUtil * 100).toFixed(2)}% vs reported ${(utilPctE.value * 100).toFixed(2)}%.`,
          [leasedUnitsE.ref, endUnitsE.ref, utilPctE.ref],
          diff,
        );
      }

      // 5. Lease & Asset Revenue Mix Bridge Proof
      const revParts = [basicRentE, maintRevE, gainSaleE, otherRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && revParts.length >= 2) {
        if (!hasCurrencyMismatch("Lease Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          const partsDesc = [
            basicRentE ? `Basic Lease Rents (${formatLessorMoney(basicRentE.value, totRevE.ccy)})` : "",
            maintRevE ? `Maint/EOL Rev (${formatLessorMoney(maintRevE.value, totRevE.ccy)})` : "",
            gainSaleE ? `Gain on Sale (${formatLessorMoney(gainSaleE.value, totRevE.ccy)})` : "",
            otherRevE ? `Other Rev (${formatLessorMoney(otherRevE.value, totRevE.ccy)})` : "",
          ].filter(Boolean);
          pushCheck(
            "LESSOR_LEASE_REVENUE_MIX_PROOF",
            `Lease & Asset Revenue Mix Bridge (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${partsDesc.join(" + ")} = ${formatLessorMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatLessorMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.map((r) => r.ref), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 6. Gain on Sale Bridge Proof (Sales Proceeds - NBV Sold = Gain on Sale)
      if (proceedsE && !proceedsInv && dispNbvE && gainSaleE) {
        if (!hasCurrencyMismatch("Gain on Sale Bridge", "CURRENCY", [proceedsE, dispNbvE, gainSaleE])) {
          const expGain = proceedsE.value - Math.abs(dispNbvE.value);
          const diff = gainSaleE.value - expGain;
          const tol = localMoneyTol(proceedsE, dispNbvE, gainSaleE);
          pushCheck(
            "LESSOR_GAIN_ON_SALE_BRIDGE_PROOF",
            `Gain on Sale of Assets Bridge (Proceeds − NBV Sold) (${pc.label})`,
            expGain,
            gainSaleE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sales Proceeds (${formatLessorMoney(proceedsE.value, gainSaleE.ccy)}) − NBV Sold (${formatLessorMoney(Math.abs(dispNbvE.value), gainSaleE.ccy)}) = ${formatLessorMoney(expGain, gainSaleE.ccy)} vs reported Gain on Sale ${formatLessorMoney(gainSaleE.value, gainSaleE.ccy)}.`,
            [proceedsE.ref, dispNbvE.ref, gainSaleE.ref],
            diff,
            gainSaleE.ccy,
          );
        }
      }

      // 7. Gain-on-Sale Margin Proof (honors explicit NBV/Book vs Proceeds qualifier in label!)
      let gainMgnDenomKind: "NBV" | "PROCEEDS" | undefined;
      if (gainSaleE && gainMgnE && (proceedsE || dispNbvE)) {
        const mgnLabel = gainMgnE.ref.label ?? "";
        const wantsNbv = /\b(?:nbv|book|carrying)\b/i.test(mgnLabel);
        const wantsProceeds = /\bproceeds\b/i.test(mgnLabel);
        const baseE = wantsNbv
          ? dispNbvE
          : wantsProceeds
            ? proceedsE && !proceedsInv
              ? proceedsE
              : undefined
            : proceedsE && !proceedsInv
              ? proceedsE
              : dispNbvE;
        const useNbvBase = baseE === dispNbvE;
        if (baseE && Math.abs(baseE.value) > 0 && !hasCurrencyMismatch("Gain-on-Sale Margin", "PERCENT", [gainSaleE, baseE])) {
          gainMgnDenomKind = useNbvBase ? "NBV" : "PROCEEDS";
          const expMgn = gainSaleE.value / Math.abs(baseE.value);
          const diff = gainMgnE.value - expMgn;
          pushCheck(
            "LESSOR_GAIN_ON_SALE_MARGIN_PROOF",
            `Gain-on-Sale Margin Proof (${useNbvBase ? "Gain ÷ NBV Sold" : "Gain ÷ Proceeds"}) (${pc.label})`,
            expMgn,
            gainMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Gain on Sale (${formatLessorMoney(gainSaleE.value, gainSaleE.ccy)}) / ${useNbvBase ? "NBV Sold" : "Sales Proceeds"} (${formatLessorMoney(Math.abs(baseE.value), baseE.ccy)}) = ${(expMgn * 100).toFixed(2)}% vs reported ${(gainMgnE.value * 100).toFixed(2)}%.`,
            [gainSaleE.ref, baseE.ref, gainMgnE.ref],
            diff,
            gainSaleE.ccy,
          );
        }
      }

      // 8. Portfolio Lease Yield Proof (Annualized Basic Lease Rents / Avg Fleet NBV)
      const avgNbvEntries = begNbvE && !begNbvInv && endNbvE && !endNbvInv ? [begNbvE, endNbvE] : endNbvE && !endNbvInv ? [endNbvE] : [];
      const avgNbvSameCcy = avgNbvEntries.length === 1 || (avgNbvEntries.length === 2 && avgNbvEntries[0]!.ccy === avgNbvEntries[1]!.ccy);
      const avgNbvVal =
        avgNbvEntries.length === 2 && avgNbvSameCcy
          ? (avgNbvEntries[0]!.value + avgNbvEntries[1]!.value) / 2
          : avgNbvEntries.length === 1
            ? avgNbvEntries[0]!.value
            : undefined;
      if (!isAmbiguousYtd && basicRentE && avgNbvEntries.length > 0 && yieldE && !yieldInv) {
        if (!hasCurrencyMismatch("Portfolio Lease Yield", "PERCENT", [basicRentE, ...avgNbvEntries]) && avgNbvVal && avgNbvVal > 0) {
          const annRent = basicRentE.value * annFactor;
          const expYield = annRent / avgNbvVal;
          const diff = yieldE.value - expYield;
          pushCheck(
            "LESSOR_LEASE_YIELD_PROOF",
            `Portfolio Lease Yield Proof (Basic Lease Rents ÷ Avg Fleet NBV) (${pc.label})`,
            expYield,
            yieldE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `${annFactor > 1 ? `Annualized (${annFactor}×) ` : ""}Basic Lease Rents (${formatLessorMoney(annRent, basicRentE.ccy)}) / ${avgNbvEntries.length === 2 ? "Avg" : "Ending"} Fleet NBV (${formatLessorMoney(avgNbvVal, basicRentE.ccy)}) = ${(expYield * 100).toFixed(2)}% vs reported ${(yieldE.value * 100).toFixed(2)}%.`,
            [basicRentE.ref, ...avgNbvEntries.map((e) => e.ref), yieldE.ref],
            diff,
            basicRentE.ccy,
          );
        }
      }

      // 9. Weighted-Average Cost of Debt Proof (Annualized Interest Expense / Average Total Debt when prior period or Beg Debt exists!)
      const priorDebt = priorEndDebtBySeries.get(seriesKey);
      const begDebtBaseE: ValEntry | undefined =
        begDebtE && begDebtE.value >= 0
          ? begDebtE
          : priorDebt && areConsecutivePeriods(priorDebt.pInfo, pInfo)
            ? { value: priorDebt.val, ref: priorDebt.ref, priority: 2, scale: priorDebt.scale, ccy: priorDebt.ccy }
            : undefined;
      const avgDebtEntries = begDebtBaseE && debtE && !debtInv ? [begDebtBaseE, debtE] : debtE && !debtInv ? [debtE] : [];
      const avgDebtSameCcy = avgDebtEntries.length === 1 || (avgDebtEntries.length === 2 && avgDebtEntries[0]!.ccy === avgDebtEntries[1]!.ccy);
      const avgDebtVal =
        avgDebtEntries.length === 2 && avgDebtSameCcy
          ? (avgDebtEntries[0]!.value + avgDebtEntries[1]!.value) / 2
          : avgDebtEntries.length === 1
            ? avgDebtEntries[0]!.value
            : undefined;
      if (!isAmbiguousYtd && intExpE && avgDebtEntries.length > 0 && codE && !codInv) {
        if (!hasCurrencyMismatch("Cost of Debt", "PERCENT", [intExpE, ...avgDebtEntries]) && avgDebtVal && avgDebtVal > 0) {
          const annInt = Math.abs(intExpE.value) * annFactor;
          const expCod = annInt / avgDebtVal;
          const diff = codE.value - expCod;
          pushCheck(
            "LESSOR_COST_OF_DEBT_PROOF",
            `Cost of Debt Proof (Interest Expense ÷ ${avgDebtEntries.length === 2 ? "Avg" : "Total"} Debt) (${pc.label})`,
            expCod,
            codE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `${annFactor > 1 ? `Annualized (${annFactor}×) ` : ""}Interest Expense (${formatLessorMoney(annInt, debtE!.ccy)}) / ${avgDebtEntries.length === 2 ? "Avg" : "Ending"} Total Debt (${formatLessorMoney(avgDebtVal, debtE!.ccy)}) = ${(expCod * 100).toFixed(2)}% vs reported ${(codE.value * 100).toFixed(2)}%.`,
            [intExpE.ref, ...avgDebtEntries.map((e) => e.ref), codE.ref],
            diff,
            debtE!.ccy,
          );
        }
      }
      if (debtE && !debtInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndDebtBySeries.set(seriesKey, { period: pc.label, pInfo, val: debtE.value, ref: debtE.ref, scale: debtE.scale, ccy: debtE.ccy });
      }

      // 10. Net Lease Spread Proof (Lease Yield % - Cost of Debt %)
      if (yieldE && !yieldInv && codE && !codInv && spreadE) {
        const expSpread = yieldE.value - codE.value;
        const diff = spreadE.value - expSpread;
        pushCheck(
          "LESSOR_NET_SPREAD_PROOF",
          `Net Lease Spread Proof (Lease Yield − Cost of Debt) (${pc.label})`,
          expSpread,
          spreadE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Lease Yield (${(yieldE.value * 100).toFixed(2)}%) − Cost of Debt (${(codE.value * 100).toFixed(2)}%) = ${(expSpread * 100).toFixed(2)}% vs reported ${(spreadE.value * 100).toFixed(2)}%.`,
          [yieldE.ref, codE.ref, spreadE.ref],
          diff,
        );
      }

      // 11. Pre-Tax Income (EBT) Bridge Proof (requires SG&A/Leasing expenses so omitted OpEx NEVER false-FAILs!)
      if (totRevE && depE && intExpE && sgaPartEntries.length > 0 && ebtE) {
        const ebtEntries = [totRevE, depE, intExpE, ...sgaPartEntries, ...(impairE ? [impairE] : []), ebtE];
        if (!hasCurrencyMismatch("Pre-Tax Income Bridge", "CURRENCY", ebtEntries)) {
          const depOut = Math.abs(depE.value);
          const intOut = Math.abs(intExpE.value);
          const sgaOut = sgaCombinedOutflow ?? 0;
          const impOut = impairE ? Math.abs(impairE.value) : 0;
          const expEbt = totRevE.value - depOut - intOut - sgaOut - impOut;
          const diff = ebtE.value - expEbt;
          const tol = localMoneyTol(...ebtEntries);
          pushCheck(
            "LESSOR_PRETAX_INCOME_PROOF",
            `Pre-Tax Income Bridge Proof (Rev − Dep − Int − SG&A/Leasing) (${pc.label})`,
            expEbt,
            ebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Rev (${formatLessorMoney(totRevE.value, ebtE.ccy)}) − Dep (${formatLessorMoney(depOut, ebtE.ccy)}) − Interest (${formatLessorMoney(intOut, ebtE.ccy)}) − SG&A/Leasing (${formatLessorMoney(sgaOut, ebtE.ccy)})${impairE ? ` − Impairments (${formatLessorMoney(impOut, ebtE.ccy)})` : ""} = ${formatLessorMoney(expEbt, ebtE.ccy)} vs reported EBT ${formatLessorMoney(ebtE.value, ebtE.ccy)}.`,
            ebtEntries.map((e) => e.ref),
            diff,
            ebtE.ccy,
          );
        }
      }

      // 12. Debt-to-Equity Leverage Proof (Total Debt / Total Shareholders' Equity)
      let deCcyMismatch = false;
      if (debtE && !debtInv && equityE && !equityInv && deE && !deInv) {
        if (hasCurrencyMismatch("Debt-to-Equity Leverage", "MULTIPLE", [debtE, equityE])) {
          deCcyMismatch = true;
        } else {
          const expDe = debtE.value / equityE.value;
          const diff = deE.value - expDe;
          pushCheck(
            "LESSOR_DEBT_EQUITY_PROOF",
            `Debt-to-Equity Leverage Proof (Total Debt ÷ Equity) (${pc.label})`,
            expDe,
            deE.value,
            "MULTIPLE",
            Math.abs(diff) <= multTol ? "PASS" : "FAIL",
            `Total Debt (${formatLessorMoney(debtE.value, debtE.ccy)}) / Shareholders' Equity (${formatLessorMoney(equityE.value, equityE.ccy)}) = ${expDe.toFixed(2)}x vs reported ${deE.value.toFixed(2)}x.`,
            [debtE.ref, equityE.ref, deE.ref],
            diff,
            debtE.ccy,
          );
        }
      }

      // 13. Unencumbered Asset Coverage Proof (Unencumbered Fleet Assets / Unsecured Debt)
      let unencCcyMismatch = false;
      if (unencAssetsE && !unencAssetsInv && unsecDebtE && !unsecDebtInv && unsecDebtE.value > 0 && unencCovE && !unencCovInv) {
        if (hasCurrencyMismatch("Unencumbered Asset Coverage", "MULTIPLE", [unencAssetsE, unsecDebtE])) {
          unencCcyMismatch = true;
        } else {
          const expCov = unencAssetsE.value / unsecDebtE.value;
          const diff = unencCovE.value - expCov;
          pushCheck(
            "LESSOR_UNENCUMBERED_COV_PROOF",
            `Unencumbered Asset Coverage Proof (Unencumbered Assets ÷ Unsecured Debt) (${pc.label})`,
            expCov,
            unencCovE.value,
            "MULTIPLE",
            Math.abs(diff) <= multTol ? "PASS" : "FAIL",
            `Unencumbered Assets (${formatLessorMoney(unencAssetsE.value, unencAssetsE.ccy)}) / Unsecured Debt (${formatLessorMoney(unsecDebtE.value, unsecDebtE.ccy)}) = ${expCov.toFixed(2)}x vs reported ${unencCovE.value.toFixed(2)}x.`,
            [unencAssetsE.ref, unsecDebtE.ref, unencCovE.ref],
            diff,
            unencAssetsE.ccy,
          );
        }
      }

      // 14. EBITDA Interest Coverage Proof (EBITDA / Interest Expense; emits currency mismatch when implied EBITDA inputs conflict!)
      const usedImpliedEbitda = !ebitdaE && Boolean(ebtE && intExpE && depE);
      const effEbitdaE =
        ebitdaE ??
        (ebtE && intExpE && depE && ebtE.ccy === intExpE.ccy && ebtE.ccy === depE.ccy
          ? {
              value: ebtE.value + Math.abs(intExpE.value) + Math.abs(depE.value),
              ref: ebtE.ref,
              priority: ebtE.priority,
              scale: ebtE.scale,
              ccy: ebtE.ccy,
            }
          : undefined);
      if (intCovE && !intCovInv && intExpE && Math.abs(intExpE.value) > 0) {
        if (!ebitdaE && ebtE && depE && !effEbitdaE) {
          hasCurrencyMismatch("EBITDA Interest Coverage", "MULTIPLE", [ebtE, depE, intExpE]);
        } else if (effEbitdaE) {
          const covEntries = [...(ebitdaE ? [ebitdaE] : [ebtE!, depE!]), intExpE];
          if (!hasCurrencyMismatch("EBITDA Interest Coverage", "MULTIPLE", covEntries)) {
            const expIntCov = effEbitdaE.value / Math.abs(intExpE.value);
            const diff = intCovE.value - expIntCov;
            pushCheck(
              "LESSOR_INTEREST_COV_PROOF",
              `EBITDA Interest Coverage Proof (EBITDA ÷ Interest Expense) (${pc.label})`,
              expIntCov,
              intCovE.value,
              "MULTIPLE",
              Math.abs(diff) <= multTol ? "PASS" : "FAIL",
              `EBITDA (${formatLessorMoney(effEbitdaE.value, effEbitdaE.ccy)}) / Interest Expense (${formatLessorMoney(Math.abs(intExpE.value), intExpE.ccy)}) = ${expIntCov.toFixed(2)}x vs reported ${intCovE.value.toFixed(2)}x.`,
              [...covEntries.map((e) => e.ref), intCovE.ref],
              diff,
              effEbitdaE.ccy,
            );
          }
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      const repUtil = utilPctE && !utilPctInv ? utilPctE.value : undefined;
      const compUtil = leasedUnitsE && !leasedUnitsInv && endUnitsE && !endUnitsInv ? leasedUnitsE.value / endUnitsE.value : undefined;
      const effUtil = repUtil ?? compUtil;
      const watchUtil = repUtil !== undefined && compUtil !== undefined ? Math.min(repUtil, compUtil) : effUtil;
      if (watchUtil !== undefined && watchUtil < 0.95) {
        const refs = compUtil !== undefined && (repUtil === undefined || compUtil < repUtil)
          ? [...(utilPctE && !utilPctInv ? [utilPctE.ref] : []), leasedUnitsE!.ref, endUnitsE!.ref]
          : [utilPctE!.ref];
        pushCheck(
          "LESSOR_WATCH_LOW_UTILIZATION",
          `Fleet Utilization Below 95.0% Watch (${pc.label})`,
          ">= 95.00%",
          watchUtil,
          "PERCENT",
          "WARNING",
          `Fleet Utilization (${(watchUtil * 100).toFixed(2)}%) is below 95.0% — elevated AOG / unplaced aircraft or idle railcar/container remarketing drag.`,
          refs,
        );
      }

      const compYield =
        !isAmbiguousYtd && basicRentE && avgNbvVal && avgNbvVal > 0 && avgNbvEntries.every((e) => e.ccy === basicRentE.ccy)
          ? (basicRentE.value * annFactor) / avgNbvVal
          : undefined;
      const compCod =
        !isAmbiguousYtd && intExpE && avgDebtVal && avgDebtVal > 0 && avgDebtEntries.every((e) => e.ccy === intExpE.ccy)
          ? (Math.abs(intExpE.value) * annFactor) / avgDebtVal
          : undefined;
      const effYield = (yieldE && !yieldInv ? yieldE.value : undefined) ?? compYield;
      const effCod = (codE && !codInv ? codE.value : undefined) ?? compCod;
      const repSpread = spreadE ? spreadE.value : undefined;
      const compSpread = effYield !== undefined && effCod !== undefined ? effYield - effCod : undefined;
      const effSpread = repSpread ?? compSpread;
      const watchSpread = repSpread !== undefined && compSpread !== undefined ? Math.min(repSpread, compSpread) : effSpread;
      if (watchSpread !== undefined && watchSpread < 0.045) {
        const refs = compSpread !== undefined && (repSpread === undefined || compSpread < repSpread)
          ? [...(spreadE ? [spreadE.ref] : []), ...(yieldE ? [yieldE.ref] : []), ...(codE ? [codE.ref] : [])]
          : [spreadE!.ref];
        pushCheck(
          "LESSOR_WATCH_COMPRESSED_SPREAD",
          `Compressed Net Lease Spread Watch (< 4.50%) (${pc.label})`,
          ">= 4.50%",
          watchSpread,
          "PERCENT",
          "WARNING",
          `Net Lease Spread (${(watchSpread * 100).toFixed(2)}%) is below 4.50% — higher debt refinancing costs compressing fixed-rate lease margins.`,
          refs.length > 0 ? refs : [basicRentE?.ref ?? intExpE!.ref],
        );
      }

      if (!deCcyMismatch && debtE && !debtInv && equityE && !equityInv && debtE.ccy !== equityE.ccy) {
        hasCurrencyMismatch("Debt-to-Equity Leverage", "MULTIPLE", [debtE, equityE]);
      }
      const repDe = deE && !deInv ? deE.value : undefined;
      const compDe = debtE && !debtInv && equityE && !equityInv && debtE.ccy === equityE.ccy ? debtE.value / equityE.value : undefined;
      const effDe = repDe ?? compDe;
      const watchDe = repDe !== undefined && compDe !== undefined ? Math.max(repDe, compDe) : effDe;
      if (watchDe !== undefined && watchDe > 3.5) {
        const refs = compDe !== undefined && (repDe === undefined || compDe > repDe)
          ? [...(deE && !deInv ? [deE.ref] : []), debtE!.ref, equityE!.ref]
          : [deE!.ref];
        pushCheck(
          "LESSOR_WATCH_HIGH_LEVERAGE",
          `Elevated Lessor Debt-to-Equity Leverage Watch (> 3.50x) (${pc.label})`,
          "<= 3.50x",
          watchDe,
          "MULTIPLE",
          "WARNING",
          `Debt-to-Equity (${watchDe.toFixed(2)}x) exceeds 3.50x — watch investment-grade rating covenant headroom and unsecured refinancing capacity.`,
          refs,
        );
      }

      if (remTermE && !remTermInv && remTermE.value < 4.0) {
        pushCheck(
          "LESSOR_WATCH_SHORT_LEASE_TERM",
          `Short Remaining Lease Term Watch (< 4.0 yrs) (${pc.label})`,
          ">= 4.0 yrs",
          remTermE.value,
          "YEARS",
          "WARNING",
          `Weighted-Average Remaining Lease Term (${remTermE.value.toFixed(1)} yrs) is below 4.0 years — near-term fleet rollover and re-leasing exposure.`,
          [remTermE.ref],
        );
      }

      if (!unencCcyMismatch && unencAssetsE && !unencAssetsInv && unsecDebtE && !unsecDebtInv && unencAssetsE.ccy !== unsecDebtE.ccy) {
        hasCurrencyMismatch("Unencumbered Asset Coverage", "MULTIPLE", [unencAssetsE, unsecDebtE]);
      }
      const repUnenc = unencCovE && !unencCovInv ? unencCovE.value : undefined;
      const compUnenc =
        unencAssetsE && !unencAssetsInv && unsecDebtE && !unsecDebtInv && unsecDebtE.value > 0 && unencAssetsE.ccy === unsecDebtE.ccy
          ? unencAssetsE.value / unsecDebtE.value
          : undefined;
      const effUnenc = repUnenc ?? compUnenc;
      const watchUnenc = repUnenc !== undefined && compUnenc !== undefined ? Math.min(repUnenc, compUnenc) : effUnenc;
      if (watchUnenc !== undefined && watchUnenc < 1.5) {
        const refs = compUnenc !== undefined && (repUnenc === undefined || compUnenc < repUnenc)
          ? [...(unencCovE && !unencCovInv ? [unencCovE.ref] : []), unencAssetsE!.ref, unsecDebtE!.ref]
          : [unencCovE!.ref];
        pushCheck(
          "LESSOR_WATCH_THIN_UNENCUMBERED",
          `Thin Unencumbered Asset Coverage Watch (< 1.50x) (${pc.label})`,
          ">= 1.50x",
          watchUnenc,
          "MULTIPLE",
          "WARNING",
          `Unencumbered Assets / Unsecured Debt (${watchUnenc.toFixed(2)}x) is below 1.50x — watch senior unsecured bondholder collateral cushion.`,
          refs,
        );
      }

      const effIntCov =
        (intCovE && !intCovInv ? intCovE.value : undefined) ??
        (effEbitdaE && intExpE && Math.abs(intExpE.value) > 0 && effEbitdaE.ccy === intExpE.ccy
          ? effEbitdaE.value / Math.abs(intExpE.value)
          : undefined);
      const effGainMgn =
        gainMgnE?.value ??
        (gainSaleE && proceedsE && !proceedsInv && Math.abs(proceedsE.value) > 0 && gainSaleE.ccy === proceedsE.ccy
          ? gainSaleE.value / Math.abs(proceedsE.value)
          : undefined);

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        begFleetNbv: begNbvE?.value,
        begFleetNbvCcy: begNbvE?.ccy,
        begFleetNbvValid: Boolean(begNbvE && !begNbvInv),
        fleetAdditions: addNbvE?.value,
        fleetAdditionsCcy: addNbvE?.ccy,
        fleetDepreciation: depE?.value,
        fleetDepreciationCcy: depE?.ccy,
        fleetDisposalsNbv: dispNbvE?.value,
        fleetDisposalsNbvCcy: dispNbvE?.ccy,
        fleetImpairments: impairE?.value,
        fleetImpairmentsCcy: impairE?.ccy,
        endFleetNbv: endNbvE?.value,
        endFleetNbvCcy: endNbvE?.ccy,
        begFleetUnits: begUnitsE?.value,
        unitsDelivered: delivUnitsE?.value,
        unitsSold: soldUnitsE?.value,
        endFleetUnits: endUnitsE?.value,
        leasedUnits: leasedUnitsE?.value,
        fleetUtilPct: effUtil,
        avgRemLeaseTermYrs: remTermE?.value,
        basicLeaseRents: basicRentE?.value,
        basicLeaseRentsCcy: basicRentE?.ccy,
        maintReserveRev: maintRevE?.value,
        maintReserveRevCcy: maintRevE?.ccy,
        salesProceeds: proceedsE?.value,
        salesProceedsCcy: proceedsE?.ccy,
        gainOnSale: gainSaleE?.value,
        gainOnSaleCcy: gainSaleE?.ccy,
        gainOnSaleMarginPct: effGainMgn,
        gainOnSaleMarginDenom: gainMgnDenomKind,
        otherLeaseRev: otherRevE?.value,
        otherLeaseRevCcy: otherRevE?.ccy,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        leaseYieldPct: effYield,
        interestExpense: intExpE?.value,
        interestExpenseCcy: intExpE?.ccy,
        costOfDebtPct: effCod,
        avgDebtForCod: avgDebtVal,
        netSpreadPct: effSpread,
        sgaLeasingExp: sgaDisplayVal,
        sgaLeasingExpCcy: sgaPartEntries[0]?.ccy,
        sgaOutflow: sgaCombinedOutflow,
        pretaxIncome: ebtE?.value,
        pretaxIncomeCcy: ebtE?.ccy,
        adjEbitda: effEbitdaE?.value,
        adjEbitdaCcy: effEbitdaE?.ccy,
        usedImpliedEbitda,
        totalDebt: debtE?.value,
        totalDebtCcy: debtE?.ccy,
        unsecuredDebt: unsecDebtE?.value,
        unsecuredDebtCcy: unsecDebtE?.ccy,
        unencumberedAssets: unencAssetsE?.value,
        unencumberedAssetsCcy: unencAssetsE?.ccy,
        totalEquity: equityE?.value,
        totalEquityCcy: equityE?.ccy,
        debtToEquity: effDe,
        unencumberedCov: effUnenc,
        interestCoverage: effIntCov,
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

  const overallStatus: LessorAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof LessorPeriodSchedule>(k: K): LessorPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const nbvRow = pickLatest("endFleetNbv");
  const revRow = pickLatest("totalRevenue");
  const gainRow = pickLatest("gainOnSale");
  const ebtRow = pickLatest("pretaxIncome");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Aviation, Railcar & Container Equipment Lessors (ASC 842 / IFRS 16 Lessor)",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestEndFleetNbv: nbvRow?.endFleetNbv,
      latestEndFleetNbvCurrency: nbvRow?.endFleetNbvCcy ?? nbvRow?.currency,
      latestEndFleetUnits: pickLatest("endFleetUnits")?.endFleetUnits,
      latestFleetUtilPct: pickLatest("fleetUtilPct")?.fleetUtilPct,
      latestAvgRemLeaseTermYrs: pickLatest("avgRemLeaseTermYrs")?.avgRemLeaseTermYrs,
      latestTotalRevenue: revRow?.totalRevenue,
      latestTotalRevenueCurrency: revRow?.totalRevenueCcy ?? revRow?.currency,
      latestLeaseYieldPct: pickLatest("leaseYieldPct")?.leaseYieldPct,
      latestCostOfDebtPct: pickLatest("costOfDebtPct")?.costOfDebtPct,
      latestNetSpreadPct: pickLatest("netSpreadPct")?.netSpreadPct,
      latestGainOnSale: gainRow?.gainOnSale,
      latestGainOnSaleCurrency: gainRow?.gainOnSaleCcy ?? gainRow?.currency,
      latestGainOnSaleMarginPct: pickLatest("gainOnSaleMarginPct")?.gainOnSaleMarginPct,
      latestPretaxIncome: ebtRow?.pretaxIncome,
      latestPretaxIncomeCurrency: ebtRow?.pretaxIncomeCcy ?? ebtRow?.currency,
      latestDebtToEquity: pickLatest("debtToEquity")?.debtToEquity,
      latestUnencumberedCov: pickLatest("unencumberedCov")?.unencumberedCov,
      latestInterestCoverage: pickLatest("interestCoverage")?.interestCoverage,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildEquipmentLessorAuditMemoMarkdown(
  report: LessorAuditReport,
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
  const fmtVal = (v: number | string, u: LessorCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "UNITS") return v.toLocaleString("en-US", { maximumFractionDigits: 0 });
    if (u === "YEARS") return `${v.toFixed(1)} yrs`;
    return formatLessorMoney(v, ccy);
  };
  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Aviation, Railcar & Container Equipment Lessor Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestEndFleetNbv !== undefined) lines.push(`- **Ending Fleet Equipment NBV:** ${formatLessorMoney(m.latestEndFleetNbv, m.latestEndFleetNbvCurrency ?? mCcy)}`);
  if (m.latestEndFleetUnits !== undefined) lines.push(`- **Owned Fleet Units:** ${m.latestEndFleetUnits.toLocaleString("en-US", { maximumFractionDigits: 0 })}`);
  if (m.latestFleetUtilPct !== undefined) lines.push(`- **Fleet Utilization:** ${(m.latestFleetUtilPct * 100).toFixed(2)}%`);
  if (m.latestAvgRemLeaseTermYrs !== undefined) lines.push(`- **Avg Remaining Lease Term:** ${m.latestAvgRemLeaseTermYrs.toFixed(1)} yrs`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Lease & Asset Revenue:** ${formatLessorMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? mCcy)}`);
  if (m.latestLeaseYieldPct !== undefined) lines.push(`- **Portfolio Lease Yield:** ${(m.latestLeaseYieldPct * 100).toFixed(2)}%`);
  if (m.latestCostOfDebtPct !== undefined) lines.push(`- **Weighted-Avg Cost of Debt:** ${(m.latestCostOfDebtPct * 100).toFixed(2)}%`);
  if (m.latestNetSpreadPct !== undefined) lines.push(`- **Net Lease Spread:** ${(m.latestNetSpreadPct * 100).toFixed(2)}%`);
  if (m.latestGainOnSale !== undefined) lines.push(`- **Gain on Sale of Assets:** ${formatLessorMoney(m.latestGainOnSale, m.latestGainOnSaleCurrency ?? mCcy)}${m.latestGainOnSaleMarginPct !== undefined ? ` (${(m.latestGainOnSaleMarginPct * 100).toFixed(1)}% margin)` : ""}`);
  if (m.latestPretaxIncome !== undefined) lines.push(`- **Pre-Tax Income (EBT):** ${formatLessorMoney(m.latestPretaxIncome, m.latestPretaxIncomeCurrency ?? mCcy)}`);
  if (m.latestDebtToEquity !== undefined) lines.push(`- **Debt / Equity Leverage:** ${m.latestDebtToEquity.toFixed(2)}x`);
  if (m.latestUnencumberedCov !== undefined) lines.push(`- **Unencumbered Asset Coverage:** ${m.latestUnencumberedCov.toFixed(2)}x`);
  if (m.latestInterestCoverage !== undefined) lines.push(`- **EBITDA Interest Coverage:** ${m.latestInterestCoverage.toFixed(2)}x`);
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
  lines.push("", "_Generated locally by Crossfoot (zero-upload institutional Aviation, Railcar & Container Equipment Lessor verifier)._");
  return lines.join("\n");
}

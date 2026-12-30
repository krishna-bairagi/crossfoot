import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";

export interface DcCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type DcCheckStatus = "PASS" | "WARNING" | "FAIL";
export type DcCheckUnit = "CURRENCY" | "PERCENT" | "MULTIPLE" | "POWER_MW" | "POWER_MWH" | "UNIT_PRICE" | "RATIO";

export interface DcAuditCheck {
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
  unit: DcCheckUnit;
  status: DcCheckStatus;
  detail: string;
  refs: DcCellRef[];
}

export interface DcPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Capacity & Colocation Economics
  begOpMw?: number;
  newDeliveredMw?: number;
  decommMw?: number;
  endOpMw?: number;
  billedItLoadMw?: number;
  utilizationPct?: number;
  mrrPerKw?: number;
  mrrPerKwCcy?: string;
  coloRev?: number;
  coloRevCcy?: string;
  interconnectRev?: number;
  interconnectRevCcy?: string;
  powerManagedRev?: number;
  powerManagedRevCcy?: string;
  totalDcRev?: number;
  totalDcRevCcy?: string;
  interconnectMixPct?: number;
  // Power Efficiency (PUE) & Site NOI
  totalFacilityPower?: number;
  itLoadPower?: number;
  pue?: number;
  powerExpense?: number;
  powerExpenseCcy?: string;
  powerCostPct?: number;
  siteOpex?: number;
  siteOpexCcy?: string;
  usedBundledSiteOpex?: boolean;
  dcNoi?: number;
  dcNoiCcy?: string;
  noiMarginPct?: number;
  // Development Yield, AFFO & Leverage
  stabilizedDevNoi?: number;
  stabilizedDevNoiCcy?: string;
  devCapex?: number;
  devCapexCcy?: string;
  devYocPct?: number;
  affo?: number;
  affoCcy?: string;
  dilutedShares?: number;
  affoPerShare?: number;
  affoPerShareCcy?: string;
  netDebt?: number;
  netDebtCcy?: string;
  adjEbitda?: number;
  adjEbitdaCcy?: string;
  netLeverage?: number;
  moneyTol: number;
}

export interface DcAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndOpMw?: number;
  latestBilledMw?: number;
  latestUtilizationPct?: number;
  latestMrrPerKw?: number;
  latestMrrPerKwCurrency?: string;
  latestTotalDcRev?: number;
  latestTotalDcRevCurrency?: string;
  latestInterconnectMixPct?: number;
  latestPue?: number;
  latestPowerCostPct?: number;
  latestNoiMarginPct?: number;
  latestDevYocPct?: number;
  latestAffoPerShare?: number;
  latestAffoPerShareCurrency?: string;
  latestNetLeverage?: number;
  latestCurrency?: string;
}

export interface DcAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: DcAuditMetrics;
  schedule: DcPeriodSchedule[];
  checks: DcAuditCheck[];
  warnings: string[];
}

export interface DcAuditOptions {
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

export function formatDcMoney(val: number, ccy = "USD"): string {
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

export function formatDcUnitPrice(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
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
  inlineScale?: number;
  isZeroDash?: boolean;
  currency?: string;
  inlinePowerUnit?: "MW" | "KW" | "GW" | "MWH" | "KWH" | "GWH";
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
    const strCcy = inferCurrencyFromText(trimmed) ?? nfCcy;
    let inlinePowerUnit: ParsedCellNum["inlinePowerUnit"];
    if (/(?:\b|(?<=\d))gwh\b/i.test(trimmed)) inlinePowerUnit = "GWH";
    else if (/(?:\b|(?<=\d))mwh\b/i.test(trimmed)) inlinePowerUnit = "MWH";
    else if (/(?:\b|(?<=\d))kwh\b/i.test(trimmed)) inlinePowerUnit = "KWH";
    else if (/(?:\b|(?<=\d))gw\b/i.test(trimmed)) inlinePowerUnit = "GW";
    else if (/(?:\b|(?<=\d))mw\b/i.test(trimmed)) inlinePowerUnit = "MW";
    else if (!/\/\s*kw\b/i.test(trimmed) && /(?:\b|(?<=\d))kw\b/i.test(trimmed)) inlinePowerUnit = "KW";

    // RT78-10: Strip `/kW-mo` and `/ kW` BEFORE bare `kw` stripping so `"$225/kW-mo"` & `"$200 / kW"` parse cleanly; also support `GWh`!
    let s = trimmed
      .replace(/CN¥/g, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/g, "")
      .replace(/\/\s*kw(?:\s*[-/]?\s*(?:mo(?:nth)?|yr|year))?/gi, "")
      .replace(/(?:\b|(?<=\d))(?:bps|gwh|mwh|kwh|gw|mw|kw)\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/[$€£¥₹₩]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1")
      .replace(/(?<=\d)\s*[x×]\s*$/i, "")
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
        return {
          value: inlineScale !== undefined ? n * inlineScale : n,
          hadPercentSign,
          hadBps,
          inlineScale,
          currency: strCcy,
          inlinePowerUnit,
        };
      }
    }
  }
  return {};
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|T)\\b|\\bin\\s+trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|B)\\b|\\bin\\s+billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\b|\\bin\\s+millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\b|\\bin\\s+thousands?\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferShareScaleFromText(text: string): number | undefined {
  if (/\(\s*(?:in\s+)?(?:millions?|m|mm|mn)\s*\)|\bshares?\s+in\s+millions?\b/i.test(text)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'?000s?)\s*\)|\bshares?\s+in\s+thousands?\b/i.test(text)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)/i.test(text)) return 1;
  return undefined;
}

function inferPowerUnitFromText(text: string): "MW" | "KW" | "GW" | "MWH" | "KWH" | "GWH" | undefined {
  // RT78-09: Strip pricing markers like `$/kW-mo` / `per kW` so pricing notation never forces capacity rows into kW!
  const cleaned = text.replace(/(?:[$€£¥₹₩]|per|\/)\s*kw(?:\s*[-/]?\s*(?:mo(?:nth)?|yr|year))?/gi, " ");
  if (/\(\s*gwh\s*\)|\bin\s+gwh\b|\bgwh\b/i.test(cleaned)) return "GWH";
  if (/\(\s*mwh\s*\)|\bin\s+mwh\b|\bmwh\b/i.test(cleaned)) return "MWH";
  if (/\(\s*kwh\s*\)|\bin\s+kwh\b|\bkwh\b/i.test(cleaned)) return "KWH";
  if (/\(\s*gw\s*\)|\bin\s+gw\b|\bgigawatts?\b/i.test(cleaned)) return "GW";
  if (/\(\s*mw\s*\)|\bin\s+mw\b|\bmegawatts?\b|\bmw\b/i.test(cleaned)) return "MW";
  if (/\(\s*kw\s*\)|\bin\s+kw\b|\bkilowatts?\b|\bkw\b/i.test(cleaned)) return "KW";
  return undefined;
}

interface PeriodKindInfo {
  kind: "FY" | "LTM" | "Q" | "H" | "YTD" | "OTHER";
  year: number;
  sub: number;
  months: number;
  monthsAmbiguous?: boolean;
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
  // RT78-01: Accept `[AEFP]?` forecast/actual suffixes on Q/H/3M/6M/9M/YTD AND standard EQIX/DLR `1Q26`..`4Q26` notation!
  const q1 =
    s.match(/\bQ([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?\b/i) ??
    s.match(/\b([1-4])Q\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?\b/i) ??
    s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*Q([1-4])[AEFP]?\b/i);
  if (q1) {
    const isQFirst = /^(?:Q[1-4]|[1-4]Q)/i.test(q1[0]);
    const q = Number(isQFirst ? q1[1] : q1[2]);
    const yRaw = Number(isQFirst ? q1[2] : q1[1]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "Q", year, sub: q, months: 3 };
  }
  const hFirst = s.match(/\b(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?\b/i);
  if (hFirst) {
    const h = Number(hFirst[1] ?? hFirst[2]);
    const yRaw = Number(hFirst[3]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "H", year, sub: h, months: 6 };
  }
  const hSecond = s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*(?:([12])H|H([12]))[AEFP]?\b/i);
  if (hSecond) {
    const yRaw = Number(hSecond[1]);
    const h = Number(hSecond[2] ?? hSecond[3]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "H", year, sub: h, months: 6 };
  }
  const qEnded = s.match(/\bquarter\s+ended\b.*?((?:19|20)\d{2})\b/i);
  if (qEnded) {
    const dp = parseExplicitDateParts(s);
    const year = dp ? dp.y : Number(qEnded[1]);
    const sub = dp ? Math.ceil(dp.m / 3) : 1;
    return { kind: "Q", year, sub, months: 3 };
  }
  const mEnded = s.match(/\b(three|3|six|6|nine|9|twelve|12)\s*months?\s+ended\b.*?((?:19|20)\d{2})\b/i);
  if (mEnded) {
    const tok = mEnded[1]!.toLowerCase();
    const mos = tok === "three" || tok === "3" ? 3 : tok === "six" || tok === "6" ? 6 : tok === "nine" || tok === "9" ? 9 : 12;
    const dp = parseExplicitDateParts(s);
    const year = dp ? dp.y : Number(mEnded[2]);
    const sub =
      mos === 12
        ? 0
        : mos === 3
          ? dp
            ? Math.ceil(dp.m / 3)
            : 1
          : mos === 6
            ? dp
              ? dp.m <= 6
                ? 1
                : 2
              : 1
            : dp
              ? dp.m
              : 1;
    return { kind: mos === 3 ? "Q" : mos === 6 ? "H" : mos === 9 ? "YTD" : "FY", year, sub, months: mos };
  }
  const mShort = s.match(/\b(3M|6M|9M|YTD)\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (mShort) {
    const tok = mShort[1]!.toUpperCase();
    const yRaw = Number(mShort[2]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    if (tok === "YTD") {
      const dp = parseExplicitDateParts(s);
      if (dp) return { kind: "YTD", year: dp.y, sub: dp.m, months: dp.m };
      return { kind: "YTD", year, sub: 1, months: 0, monthsAmbiguous: true };
    }
    const mos = tok === "3M" ? 3 : tok === "6M" ? 6 : 9;
    return { kind: mos === 3 ? "Q" : mos === 6 ? "H" : "YTD", year, sub: 1, months: mos };
  }
  const ltm = s.match(/\b(?:LTM|TTM)\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (ltm) {
    const yRaw = Number(ltm[1]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "LTM", year, sub: 0, months: 12 };
  }
  const fy = s.match(/\b(?:FY|CY)\s*['’]?(\d{2,4})[AEFP]?\b/i) ?? s.match(/\b((?:19|20)\d{2})[AEFP]?\b/);
  if (fy) {
    const yRaw = Number(fy[1]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "FY", year, sub: 0, months: 12 };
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
  // RT78-14: Anchor explicit dates so a title banner like "Equinix Supplemental — May 15, 2026" never hijacks headerRow!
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

type DcKey =
  | "BEG_OP_MW"
  | "NEW_DELIVERED_MW"
  | "DECOMM_MW"
  | "END_OP_MW"
  | "BILLED_IT_LOAD"
  | "UTILIZATION_PCT"
  | "MRR_PER_KW"
  | "COLO_REV"
  | "INTERCONNECT_REV"
  | "POWER_MANAGED_REV"
  | "TOTAL_DC_REV"
  | "INTERCONNECT_MIX_PCT"
  | "TOTAL_FACILITY_POWER"
  | "IT_LOAD_POWER"
  | "PUE"
  | "POWER_EXPENSE"
  | "POWER_COST_PCT"
  | "SITE_OPEX"
  | "DC_NOI"
  | "NOI_MARGIN_PCT"
  | "STABILIZED_DEV_NOI"
  | "DEV_CAPEX"
  | "DEV_YOC_PCT"
  | "AFFO"
  | "DILUTED_SHARES"
  | "AFFO_PER_SHARE"
  | "NET_DEBT"
  | "ADJ_EBITDA"
  | "NET_LEVERAGE";

interface ClassifiedDcRow {
  key: DcKey;
  priority: number;
  isGeneric?: boolean;
}

function classifyDcRow(rawLabel: string): ClassifiedDcRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 135) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isNonGaap = /\b(?:adjusted|non[- ]gaap|pro\s+forma)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|MW|kW|GW|MWh|kWh|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. PUE & Facility Power
  if (/\b(?:power\s+usage\s+effectiveness|pue\b)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !/\b(?:target|goal|growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "PUE", priority: prio };
  }
  if (/\b(?:(?:total|gross)\s+facility\s+(?:power|energy|load))\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker && !/\b(?:cost|expense|revenue)\b/i.test(l)) {
    return { key: "TOTAL_FACILITY_POWER", priority: prio };
  }
  if (/\b(?:critical\s+it\s+load\s+(?:power|energy)|it\s+equipment\s+(?:power|energy))\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker && !/\b(?:cost|expense|revenue)\b/i.test(l)) {
    return { key: "IT_LOAD_POWER", priority: prio };
  }

  // 2. MRR per kW & Colocation / Interconnection / Power Revenue Mix (RT78-20: reject annual/yr MRR & combined Colo+Interconnect!)
  if (
    /\b(?:(?:monthly\s+recurring\s+revenue|mrr|avg\.?\s+monthly\s+rent|monthly\s+rent|colocation\s+(?:rate|price|pricing)|revenue)\s*(?:per|\/)\s*kw(?:\s*[-/]?\s*mo(?:nth)?)?|mrr\s*\/\s*kw)\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !/\b(?:annual|annualized|yearly|per\s+year|\/yr|growth|change|yoy|qoq|spread)\b/i.test(l)
  ) {
    return { key: "MRR_PER_KW", priority: prio };
  }
  if (
    /\b(?:interconnection\s+(?:mix|share|%\s*of\s*rev(?:enue)?|revenue\s+(?:mix|share|%))|interconnection\s*(?:%|pct\b))\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "INTERCONNECT_MIX_PCT", priority: prio };
  }
  if (
    /\b(?:interconnection|cross[- ]?connect)(?:\s+(?:and|&)\s+cloud\s+on[- ]?ramp)?\s+revenues?\b/i.test(lClean) &&
    !/\bcolocation\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:mix|share|growth|yoy|qoq|count)\b/i.test(l)
  ) {
    return { key: "INTERCONNECT_REV", priority: prio };
  }
  if (
    /\b(?:(?:recurring\s+|retail\s+|wholesale\s+|hyperscale\s+)?colocation(?:\s+recurring)?\s+revenues?)\b/i.test(lClean) &&
    !/\binterconnection\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:per\s+kw|\/kw|mix|share|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "COLO_REV", priority: prio };
  }
  if (
    /\b(?:power\s+pass[- ]?through\s+revenues?|power\s+(?:and|&)\s+utility\s+reimbursements?|managed\s+(?:infrastructure|services)(?:\s+(?:and|&)\s+other)?\s+revenues?|tenant\s+reimbursements?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:expense|cost|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "POWER_MANAGED_REV", priority: prio };
  }

  // 3. Critical IT Load Capacity Rollforward & Utilization (RT78-05: support Equinix Operating Capacity & Cabinet Billing Utilization!)
  const capNoun =
    "(?:operational\\s+(?:critical\\s+)?it\\s+load|critical\\s+it\\s+load|operational\\s+(?:data\\s+center\\s+)?capacity|operating\\s+(?:data\\s+center\\s+)?capacity|data\\s+center\\s+capacity|it\\s+load\\s+capacity|installed\\s+capacity|operational\\s+mw)";
  if (new RegExp(`\\b(?:beginning|opening|starting)\\s+${capNoun}\\b`, "i").test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "BEG_OP_MW", priority: prio };
  }
  if (
    /\b(?:(?:new\s+)?capacity\s+(?:delivered|commissioned|additions?)|commissioned\s+(?:critical\s+)?it\s+load|delivered\s+(?:critical\s+)?(?:it\s+)?load|new\s+mw\s+delivered|mw\s+commissioned)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker &&
    !/\b(?:pipeline|under\s+construction|backlog|cost|capex)\b/i.test(l)
  ) {
    return { key: "NEW_DELIVERED_MW", priority: prio };
  }
  if (
    /\b(?:(?:decommissioned|retired|divested)\s+(?:it\s+load|capacity|mw)|capacity\s+(?:decommissioned|dispositions?|retirements?))\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "DECOMM_MW", priority: prio };
  }
  if (
    /\b(?:(?:billed|leased|occupied|utilized)\s+(?:critical\s+)?(?:it\s+load|capacity|mw|kw))\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker &&
    !/\b(?:utilization|occupancy|rate|%|revenue|rent)\b/i.test(l)
  ) {
    return { key: "BILLED_IT_LOAD", priority: prio };
  }
  if (
    /\b(?:(?:capacity|power|it\s+load|cabinet(?:\s+billing)?|data\s+center)\s+(?:utilization|occupancy)|leased\s+occupancy(?:\s+rate)?)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq|bps)\b/i.test(l)
  ) {
    return { key: "UTILIZATION_PCT", priority: prio };
  }
  if (
    new RegExp(`\\b(?:(?:ending|closing|total)?\\s*${capNoun})\\b`, "i").test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker &&
    !/\b(?:beginning|opening|starting|billed|leased|occupied|utilized|delivered|commissioned|decommissioned|retired|divested|pipeline|under\s+construction|development|shell|land|facility\s+power|utilization|occupancy|cost|capex|revenue)\b/i.test(
      l,
    )
  ) {
    return { key: "END_OP_MW", priority: isNonGaap ? 1 : /\b(?:ending|closing|total)\b/i.test(lClean) ? 3 : prio };
  }

  // 4. Power Expense, Site OpEx & Data Center NOI (RT78-22: match "Power & Utility Expenses"!)
  if (
    /\b(?:(?:power|utility|electricity)\s+(?:expense|cost)\s*\(?\s*(?:%|pct\b|as\s*%\s*of\s*rev(?:enue)?|%\s*of\s*rev(?:enue)?))/i.test(l) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "POWER_COST_PCT", priority: prio };
  }
  if (
    /\b(?:(?:utility\s+(?:and|&)\s+)?power\s+(?:(?:and|&)\s+utility\s+)?(?:expenses?|costs?)|electricity\s+(?:and|&)\s+utility\s+(?:expenses?|costs?)|data\s+center\s+power\s+(?:expenses?|costs?))\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:revenue|reimbursement|pass[- ]?through|usage|effectiveness|pue|utilization|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "POWER_EXPENSE", priority: prio };
  }
  if (
    /\b(?:(?:other\s+|data\s+center\s+)?site\s+operating\s+(?:expenses?|costs?)|property\s+operating\s+(?:expenses?|costs?)|other\s+data\s+center\s+operating\s+(?:expenses?|costs?))\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:margin|%|ratio|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "SITE_OPEX", priority: prio, isGeneric: true };
  }
  if (
    /\b(?:(?:data\s+center\s+|cash\s+)?noi\s+margin|net\s+operating\s+income\s+margin)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "NOI_MARGIN_PCT", priority: prio };
  }
  if (
    /\b(?:(?:stabilized|annualized|expected\s+stabilized)\s+(?:development\s+)?noi)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:margin|yield|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "STABILIZED_DEV_NOI", priority: prio };
  }
  if (
    /\b(?:(?:data\s+center\s+|cash\s+)?net\s+operating\s+income|(?:data\s+center\s+|cash\s+)?noi)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:margin|yield|development|stabilized|same[- ]store|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "DC_NOI", priority: /\b(?:data\s+center)\b/i.test(lClean) ? 3 : prio };
  }

  // 5. Development Yield on Cost, AFFO per Share & Net Leverage
  if (
    /\b(?:(?:stabilized\s+|cash\s+)?development\s+yield(?:\s+on\s+cost)?|yield\s+on\s+cost)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "DEV_YOC_PCT", priority: prio };
  }
  if (
    /\b(?:(?:total\s+|stabilized\s+)?development\s+(?:cost|capex|investment)|data\s+center\s+development\s+capex)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:yield|noi|margin|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "DEV_CAPEX", priority: prio };
  }
  // RT78-03: Match "(AFFO) per Diluted/Common/Basic Share/Unit" cleanly and strictly exclude all per-share/per-unit rows from total AFFO!
  if (
    /\b(?:affo|adjusted\s+(?:ffo|funds\s+from\s+operations)(?:\s*\(\s*affo\s*\))?)\s*(?:per|\/)\s*(?:diluted\s+|basic\s+|common\s+|weighted[- ]average\s+)?(?:share|unit|lp\s+unit)s?\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "AFFO_PER_SHARE", priority: prio };
  }
  if (
    /\b(?:adjusted\s+funds\s+from\s+operations|\baffo\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\bper\s+(?:\w+\s+){0,2}(?:share|unit)s?\b|\/\s*(?:share|unit)s?\b|\b(?:payout|margin|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "AFFO", priority: prio, isGeneric: true };
  }
  if (
    /\b(?:(?:diluted\s+)?weighted\s+average\s+(?:diluted\s+)?shares?|diluted\s+shares?(?:\s+outstanding)?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "DILUTED_SHARES", priority: prio, isGeneric: true };
  }
  if (
    /\b(?:net\s+debt\s*(?:\/|to)\s*(?:annualized\s+|adjusted\s+)?ebitda(?:re)?|net\s+leverage(?:\s+ratio)?)\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !/\b(?:target|covenant|max|limit|growth|change)\b/i.test(l)
  ) {
    return { key: "NET_LEVERAGE", priority: prio, isGeneric: true };
  }
  if (/\b(?:total\s+)?net\s+debt\b/i.test(lClean) && !hasPctMarker && !/\b(?:ebitda|leverage|ratio|to\s+equity|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: prio, isGeneric: true };
  }
  // RT78-22: Match NAREIT "Adjusted EBITDAre" / "EBITDAre" (Digital Realty / Equinix)!
  if (
    /\b(?:(?:annualized\s+|ltm\s+|ttm\s+|lqa\s+)?(?:adjusted|data\s+center)\s+ebitda(?:re)?|(?:annualized\s+|ltm\s+|ttm\s+|lqa\s+)?ebitda(?:re)?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:margin|leverage|net\s+debt|multiple|ratio|coverage|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "ADJ_EBITDA", priority: /\b(?:adjusted|data\s+center|ebitdare)\b/i.test(lClean) ? 3 : 2, isGeneric: true };
  }

  // 6. Total Data Center Revenue (RT78-05: include Equinix "Recurring Revenues" at lower priority!)
  if (
    /\b(?:total\s+data\s+center\s+revenues?|data\s+center\s+revenues?|total\s+digital\s+infrastructure\s+revenues?|total\s+revenues?|recurring\s+revenues?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:colocation|interconnection|power|managed|per\s+kw|per\s+cabinet|mix|share|margin|growth|yoy|qoq)\b/i.test(l)
  ) {
    const isDcSpecific = /\b(?:data\s+center|digital\s+infrastructure)\b/i.test(lClean);
    const isRecurringOnly = /\brecurring\s+revenues?\b/i.test(lClean) && !isTotal && !isDcSpecific;
    return { key: "TOTAL_DC_REV", priority: isDcSpecific ? 4 : isRecurringOnly ? 1 : isTotal ? 3 : prio, isGeneric: !isDcSpecific };
  }

  return null;
}

const PCT_KEYS = new Set<DcKey>(["UTILIZATION_PCT", "INTERCONNECT_MIX_PCT", "POWER_COST_PCT", "NOI_MARGIN_PCT", "DEV_YOC_PCT"]);
const MONEY_KEYS = new Set<DcKey>([
  "COLO_REV",
  "INTERCONNECT_REV",
  "POWER_MANAGED_REV",
  "TOTAL_DC_REV",
  "POWER_EXPENSE",
  "SITE_OPEX",
  "DC_NOI",
  "STABILIZED_DEV_NOI",
  "DEV_CAPEX",
  "AFFO",
  "NET_DEBT",
  "ADJ_EBITDA",
]);
const POWER_MW_KEYS = new Set<DcKey>(["BEG_OP_MW", "NEW_DELIVERED_MW", "DECOMM_MW", "END_OP_MW", "BILLED_IT_LOAD"]);
const FACILITY_POWER_KEYS = new Set<DcKey>(["TOTAL_FACILITY_POWER", "IT_LOAD_POWER"]);

const CORE_DC_OPS_KEYS = new Set<DcKey>([
  "BEG_OP_MW",
  "NEW_DELIVERED_MW",
  "DECOMM_MW",
  "END_OP_MW",
  "BILLED_IT_LOAD",
  "MRR_PER_KW",
  "COLO_REV",
  "INTERCONNECT_REV",
  "INTERCONNECT_MIX_PCT",
  "TOTAL_FACILITY_POWER",
  "IT_LOAD_POWER",
  "PUE",
  "POWER_EXPENSE",
  "POWER_COST_PCT",
  "DEV_YOC_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedDcRow;
  sectionMoneyScale: number;
  sectionShareScale: number;
  sectionCcy: string;
  sectionPowerUnit: "MW" | "KW" | "GW" | "MWH" | "KWH" | "GWH";
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonDataCenterSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitDcBanner =
    /\b(?:equinix|digital\s+realty|iron\s+mountain|applied\s+digital|nextdc|keppel\s+dc|vantage\s+data|cyrusone|qts\b|coresite|data\s+center|hyperscale|digital\s+infrastructure)\b/i.test(
      combined,
    );
  // RT78-05: Distinguish truly Data-Center-exclusive keys/terms from ambiguous Tower/IPP terms ("Colocation Revenue", "Installed Capacity MW")!
  const hasDcExclusiveKey = rows.some((r) =>
    ["BILLED_IT_LOAD", "MRR_PER_KW", "INTERCONNECT_REV", "INTERCONNECT_MIX_PCT", "PUE", "TOTAL_FACILITY_POWER", "IT_LOAD_POWER"].includes(
      r.classified.key,
    ),
  );
  const hasDcExclusiveTerminology =
    hasExplicitDcBanner ||
    hasDcExclusiveKey ||
    /\b(?:data\s+center|it\s+load|pue\b|interconnection|cross[- ]?connect|kw[- ]?mo|\/kw|cabinet|hyperscale)\b/i.test(allDataText);

  // Hard other sectors that NEVER appear in a genuine DC sheet unless DC-exclusive keys are present (e.g. Iron Mountain consolidated or Applied Digital AI Cloud+Hosting)
  const isStrictOtherSector =
    /\b(?:rate\s+base|ferc\b|asc\s*980|regulated\s+utility|power\s+generation|solar\b|wind\s+farm|ipp\b|heat\s+rate|capacity\s+factor|macro\s+tower|cell\s+tower|tower\s+reit|tenancy\s+ratio|small\s+cell|bitcoin\b|hashrate|eh\/s|semiconductor|foundry\b|wafer\s+asp|multifamily|apartment|strip\s+center|shopping\s+mall|office\s+reit|residential\s+reit|loan\s+originations?|net\s+charge[- ]?offs?|30\+?\s*dpd|cet1\b|basel\s*iii|prasm\b|revpar\b|medical\s+loss\s+ratio|title\s*iv|tipping\s+fee|landfill|crack\s+spread|billable\s+hours?|tpv\b|interchange\s+fees?)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector && !hasDcExclusiveKey) return true;
  // Mixed-segment cloud/storage sectors (Self-Storage, Compute Credits, cRPO) only reject when NO DC-exclusive keys exist!
  const isMixedAdjacentSector = /\b(?:self[- ]storage|compute\s+credits?|crpo\b|1m\s+tokens?)\b/i.test(allDataText);
  if (isMixedAdjacentSector && !hasDcExclusiveKey) return true;
  // Generic real estate REIT sheets (Same-Store NOI / Cap Rate GAV / FFO) require DC-exclusive terminology!
  if (/\b(?:same[- ]store\s+noi|implied\s+cap\s+rate|gav\b|funds\s+from\s+operations|\bffo\b)\b/i.test(allDataText) && !hasDcExclusiveTerminology) {
    return true;
  }
  if (!hasDcExclusiveTerminology) return true;
  const hasAnyDcMetric = rows.some((r) => CORE_DC_OPS_KEYS.has(r.classified.key) || r.classified.key === "UTILIZATION_PCT" || r.classified.key === "AFFO_PER_SHARE");
  if (!hasAnyDcMetric) return true;
  return false;
}

export function runDataCenterInfraAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: DcAuditOptions,
): DcAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: DcAuditCheck[] = [];
  const schedule: DcPeriodSchedule[] = [];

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
        standardLabel: "Institutional Data Center, Colocation & Digital Infrastructure Economics",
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

    // RT78-14: Prefer rows with >= 2 period headers so a single date in a title banner never hijacks headerRow!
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
    // RT78-11: Default share scale matches 1e6/1e3 banners, while `$ in billions` defaults to 1 (unscaled actual shares)!
    const baseShareScale =
      inferShareScaleFromText(bannerText) ?? (baseMoneyScale === 1e6 ? 1e6 : baseMoneyScale === 1e3 ? 1e3 : 1);
    const basePowerUnit = inferPowerUnitFromText(bannerText) ?? "MW";
    const sheetCcy = userCcy ?? inferCurrencyFromText(bannerText);

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabelList: string[] = [];
    let currentSectionMoneyScale = baseMoneyScale;
    let currentSectionShareScale = baseShareScale;
    let currentSectionCcy = sheetCcy ?? "USD";
    let currentSectionPowerUnit: "MW" | "KW" | "GW" | "MWH" | "KWH" | "GWH" = basePowerUnit;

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
        const secSh = inferShareScaleFromText(label);
        if (secSh !== undefined) currentSectionShareScale = secSh;
        const secCcy = !userCcy ? inferCurrencyFromText(label) : undefined;
        if (secCcy) currentSectionCcy = secCcy;
        const secPw = inferPowerUnitFromText(label);
        if (secPw) currentSectionPowerUnit = secPw;
        else if (/\b(?:it\s+load|capacity|rollforward|colocation)\b/i.test(label)) currentSectionPowerUnit = basePowerUnit;
        continue;
      }

      numericDataLabelList.push(label);
      const classified = classifyDcRow(label);
      if (classified) {
        extractedRows.push({
          row: r,
          label,
          classified,
          sectionMoneyScale: currentSectionMoneyScale,
          sectionShareScale: currentSectionShareScale,
          sectionCcy: currentSectionCcy,
          sectionPowerUnit: currentSectionPowerUnit,
        });
      }
    }

    if (extractedRows.length === 0) continue;
    if (isNonDataCenterSheet(sheet.name, bannerText, extractedRows, numericDataLabelList.join(" "))) continue;

    // Consensus currency detection (RT78-21: never let generic `$#,##0` override explicit AUD/CAD/SGD/HKD banner!)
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

    // Domain-aware whole-percent voting (RT78-19: symmetric +1 vs +1 votes so 1 whole-pct cell never flips decimal cells!)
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
        if (av > 1.5 && av <= 150) sheetWholePctVotes += 1;
        else if (av > 0 && av <= 1.0) sheetDecPctVotes += 1;
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes > sheetDecPctVotes;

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

    const priorEndMwBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: DcCellRef }>();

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
        ref: DcCellRef;
        priority: number;
        scale: number;
        ccy: string;
        powerUnit?: "MW" | "MWH";
        isAnnualized?: boolean;
      }

      const vals = new Map<DcKey, ValEntry>();
      const errKeys = new Map<DcKey, { code: string; ref: DcCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: DcCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
        let pUnit: ValEntry["powerUnit"];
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
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? er.sectionMoneyScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (key === "DILUTED_SHARES") {
          if (parsed.inlineScale === undefined) {
            const rowShScale = inferShareScaleFromText(er.label);
            usedScale = rowShScale ?? er.sectionShareScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (POWER_MW_KEYS.has(key)) {
          // RT78-22: Never let energy units (MWh/kWh/GWh) from a Power section leak into MW capacity rows!
          const rawPw = parsed.inlinePowerUnit ?? inferPowerUnitFromText(er.label);
          const secCapPw = er.sectionPowerUnit === "KW" || er.sectionPowerUnit === "GW" || er.sectionPowerUnit === "MW" ? er.sectionPowerUnit : "MW";
          const rowPw = rawPw ?? secCapPw;
          pUnit = "MW";
          if (rowPw === "KW") v = v / 1000;
          else if (rowPw === "GW") v = v * 1000;
        } else if (FACILITY_POWER_KEYS.has(key)) {
          const rowPw = parsed.inlinePowerUnit ?? inferPowerUnitFromText(er.label) ?? er.sectionPowerUnit;
          if (rowPw === "GWH") {
            v = v * 1000;
            pUnit = "MWH";
          } else if (rowPw === "KWH") {
            v = v / 1000;
            pUnit = "MWH";
          } else if (rowPw === "MWH") {
            pUnit = "MWH";
          } else if (rowPw === "KW") {
            v = v / 1000;
            pUnit = "MW";
          } else if (rowPw === "GW") {
            v = v * 1000;
            pUnit = "MW";
          } else {
            pUnit = "MW";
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
            powerUnit: pUnit,
            isAnnualized: key === "ADJ_EBITDA" && /\b(?:ltm|ttm|annualized|lqa|run[- ]?rate)\b/i.test(er.label),
          });
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set([...vals.entries()].filter(([k]) => MONEY_KEYS.has(k) || k === "MRR_PER_KW" || k === "AFFO_PER_SHARE").map(([, ve]) => ve.ccy).filter(Boolean));
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: DcCheckUnit,
        status: DcCheckStatus,
        detail: string,
        refs: DcCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `DC-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: DcCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy).filter(Boolean));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "DC_CURRENCY_MISMATCH",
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
          `DC_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const begMwE = vals.get("BEG_OP_MW");
      const delivMwE = vals.get("NEW_DELIVERED_MW");
      const decommMwE = vals.get("DECOMM_MW");
      const endMwE = vals.get("END_OP_MW");
      const billedMwE = vals.get("BILLED_IT_LOAD");
      const utilE = vals.get("UTILIZATION_PCT");
      const mrrE = vals.get("MRR_PER_KW");
      const coloRevE = vals.get("COLO_REV");
      const icRevE = vals.get("INTERCONNECT_REV");
      const pwrManRevE = vals.get("POWER_MANAGED_REV");
      const totalRevE = vals.get("TOTAL_DC_REV");
      const icMixE = vals.get("INTERCONNECT_MIX_PCT");
      const facPwrE = vals.get("TOTAL_FACILITY_POWER");
      const itPwrE = vals.get("IT_LOAD_POWER");
      const pueE = vals.get("PUE");
      const pwrExpE = vals.get("POWER_EXPENSE");
      const pwrPctE = vals.get("POWER_COST_PCT");
      const siteOpexE = vals.get("SITE_OPEX");
      const noiE = vals.get("DC_NOI");
      const noiMarginE = vals.get("NOI_MARGIN_PCT");
      const devNoiE = vals.get("STABILIZED_DEV_NOI");
      const devCapexE = vals.get("DEV_CAPEX");
      const devYocE = vals.get("DEV_YOC_PCT");
      const affoE = vals.get("AFFO");
      const sharesE = vals.get("DILUTED_SHARES");
      const affoPsE = vals.get("AFFO_PER_SHARE");
      const netDebtE = vals.get("NET_DEBT");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const levE = vals.get("NET_LEVERAGE");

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
      const canAnnualize = !pInfo.monthsAmbiguous && pInfo.months > 0;
      const annFactor = canAnnualize ? 12 / pInfo.months : 1;
      if (pInfo.monthsAmbiguous) {
        warnings.push(
          `Ambiguous YTD duration on "${sheet.name}" period "${pc.label}" — skipped period-length/annualized colocation revenue & leverage proofs (specify 3M/6M/9M or explicit date).`,
        );
      }

      // Domain guards
      let begMwInv = false;
      let delivMwInv = false;
      let endMwInv = false;
      let billedMwInv = false;
      let utilInv = false;
      let mrrInv = false;
      let coloRevInv = false;
      let icRevInv = false;
      let totalRevInv = false;
      let icMixInv = false;
      let facPwrInv = false;
      let itPwrInv = false;
      let pueInv = false;
      let pwrPctInv = false;
      let noiMarginInv = false;
      let devCapexInv = false;
      let devYocInv = false;
      let sharesInv = false;
      let ebitdaInv = false;

      if (begMwE && begMwE.value < 0) {
        begMwInv = true;
        pushCheck("DC_BEG_MW_DOMAIN_ERR", `Negative Beginning Operational IT Load (${pc.label})`, ">= 0 MW", begMwE.value, "POWER_MW", "FAIL", `Beginning IT Load (${begMwE.value.toFixed(2)} MW) cannot be negative.`, [begMwE.ref]);
      }
      if (delivMwE && delivMwE.value < 0) {
        delivMwInv = true;
        pushCheck("DC_DELIV_MW_DOMAIN_ERR", `Negative Commissioned IT Load (${pc.label})`, ">= 0 MW", delivMwE.value, "POWER_MW", "FAIL", `New Capacity Delivered (${delivMwE.value.toFixed(2)} MW) cannot be negative.`, [delivMwE.ref]);
      }
      if (endMwE && endMwE.value < 0) {
        endMwInv = true;
        pushCheck("DC_END_MW_DOMAIN_ERR", `Negative Operational IT Load (${pc.label})`, ">= 0 MW", endMwE.value, "POWER_MW", "FAIL", `Ending Operational IT Load (${endMwE.value.toFixed(2)} MW) cannot be negative.`, [endMwE.ref]);
      }
      if (billedMwE && billedMwE.value < 0) {
        billedMwInv = true;
        pushCheck("DC_BILLED_MW_DOMAIN_ERR", `Negative Billed IT Load (${pc.label})`, ">= 0 MW", billedMwE.value, "POWER_MW", "FAIL", `Billed IT Load (${billedMwE.value.toFixed(2)} MW) cannot be negative.`, [billedMwE.ref]);
      }
      if (billedMwE && !billedMwInv && endMwE && !endMwInv && endMwE.value > 0 && billedMwE.value > endMwE.value * 1.0001) {
        billedMwInv = true;
        pushCheck("DC_BILLED_EXCEEDS_CAP_ERR", `Billed IT Load Exceeds Operational Capacity (${pc.label})`, `<= ${endMwE.value.toFixed(2)} MW`, billedMwE.value, "POWER_MW", "FAIL", `Billed IT Load (${billedMwE.value.toFixed(2)} MW) exceeds Operational Capacity (${endMwE.value.toFixed(2)} MW).`, [billedMwE.ref, endMwE.ref]);
      }
      if (utilE && (utilE.value < 0 || utilE.value > 1.0)) {
        utilInv = true;
        pushCheck("DC_UTIL_DOMAIN_ERR", `Capacity Utilization Out of Bounds (${pc.label})`, "0.00% .. 100.00%", utilE.value, "PERCENT", "FAIL", `Capacity Utilization (${(utilE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [utilE.ref]);
      }
      if (mrrE && mrrE.value < 0) {
        mrrInv = true;
        pushCheck("DC_MRR_DOMAIN_ERR", `Negative MRR per kW (${pc.label})`, ">= $0/kW-mo", mrrE.value, "UNIT_PRICE", "FAIL", `Monthly Recurring Revenue per kW (${formatDcUnitPrice(mrrE.value, mrrE.ccy)}) cannot be negative.`, [mrrE.ref], undefined, mrrE.ccy);
      }
      if (coloRevE && coloRevE.value < 0) {
        coloRevInv = true;
        pushCheck("DC_COLO_REV_DOMAIN_ERR", `Negative Colocation Revenue (${pc.label})`, ">= 0", coloRevE.value, "CURRENCY", "FAIL", `Colocation Revenue (${formatDcMoney(coloRevE.value, coloRevE.ccy)}) cannot be negative.`, [coloRevE.ref], undefined, coloRevE.ccy);
      }
      if (icRevE && icRevE.value < 0) {
        icRevInv = true;
        pushCheck("DC_IC_REV_DOMAIN_ERR", `Negative Interconnection Revenue (${pc.label})`, ">= 0", icRevE.value, "CURRENCY", "FAIL", `Interconnection Revenue (${formatDcMoney(icRevE.value, icRevE.ccy)}) cannot be negative.`, [icRevE.ref], undefined, icRevE.ccy);
      }
      if (totalRevE && totalRevE.value <= 0) {
        totalRevInv = true;
        pushCheck("DC_TOTAL_REV_DOMAIN_ERR", `Non-Positive Total Data Center Revenue (${pc.label})`, "> 0", totalRevE.value, "CURRENCY", "FAIL", `Total Data Center Revenue (${formatDcMoney(totalRevE.value, totalRevE.ccy)}) must be positive.`, [totalRevE.ref], undefined, totalRevE.ccy);
      }
      if (icMixE && (icMixE.value < 0 || icMixE.value > 1.0)) {
        icMixInv = true;
        pushCheck("DC_IC_MIX_DOMAIN_ERR", `Interconnection Mix Out of Bounds (${pc.label})`, "0.00% .. 100.00%", icMixE.value, "PERCENT", "FAIL", `Interconnection Mix (${(icMixE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [icMixE.ref]);
      }
      if (facPwrE && facPwrE.value <= 0) {
        facPwrInv = true;
        const fUnit: DcCheckUnit = facPwrE.powerUnit === "MWH" ? "POWER_MWH" : "POWER_MW";
        pushCheck("DC_FAC_PWR_DOMAIN_ERR", `Non-Positive Facility Power (${pc.label})`, "> 0", facPwrE.value, fUnit, "FAIL", `Total Facility Power (${facPwrE.value.toFixed(2)} ${facPwrE.powerUnit === "MWH" ? "MWh" : "MW"}) must be positive.`, [facPwrE.ref]);
      }
      if (itPwrE && itPwrE.value <= 0) {
        itPwrInv = true;
        const iUnit: DcCheckUnit = itPwrE.powerUnit === "MWH" ? "POWER_MWH" : "POWER_MW";
        pushCheck("DC_IT_PWR_DOMAIN_ERR", `Non-Positive Critical IT Load Power (${pc.label})`, "> 0", itPwrE.value, iUnit, "FAIL", `Critical IT Load Power (${itPwrE.value.toFixed(2)} ${itPwrE.powerUnit === "MWH" ? "MWh" : "MW"}) must be positive.`, [itPwrE.ref]);
      }
      if (pueE && (pueE.value < 1.0 || pueE.value > 4.0)) {
        pueInv = true;
        pushCheck("DC_PUE_DOMAIN_ERR", `Physically Invalid PUE (${pc.label})`, "1.00 .. 4.00", pueE.value, "RATIO", "FAIL", `Power Usage Effectiveness (${pueE.value.toFixed(2)}) must be >= 1.00 (thermodynamic minimum) and <= 4.00.`, [pueE.ref]);
      }
      if (pwrPctE && (pwrPctE.value < 0 || pwrPctE.value > 1.0)) {
        pwrPctInv = true;
        pushCheck("DC_PWR_PCT_DOMAIN_ERR", `Power Cost % of Revenue Out of Bounds (${pc.label})`, "0.00% .. 100.00%", pwrPctE.value, "PERCENT", "FAIL", `Power Expense % of Revenue (${(pwrPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [pwrPctE.ref]);
      }
      if (noiMarginE && (noiMarginE.value < -1.0 || noiMarginE.value > 1.0)) {
        noiMarginInv = true;
        pushCheck("DC_NOI_MARGIN_DOMAIN_ERR", `NOI Margin Out of Bounds (${pc.label})`, "-100.00% .. 100.00%", noiMarginE.value, "PERCENT", "FAIL", `NOI Margin (${(noiMarginE.value * 100).toFixed(2)}%) is outside [-100%, 100%].`, [noiMarginE.ref]);
      }
      if (devCapexE && devCapexE.value <= 0) {
        devCapexInv = true;
        pushCheck("DC_DEV_CAPEX_DOMAIN_ERR", `Non-Positive Development CapEx (${pc.label})`, "> 0", devCapexE.value, "CURRENCY", "FAIL", `Development CapEx (${formatDcMoney(devCapexE.value, devCapexE.ccy)}) must be positive.`, [devCapexE.ref], undefined, devCapexE.ccy);
      }
      if (devYocE && (devYocE.value < 0 || devYocE.value > 1.0)) {
        devYocInv = true;
        pushCheck("DC_DEV_YOC_DOMAIN_ERR", `Development Yield on Cost Out of Bounds (${pc.label})`, "0.00% .. 100.00%", devYocE.value, "PERCENT", "FAIL", `Development Yield on Cost (${(devYocE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [devYocE.ref]);
      }
      if (sharesE && sharesE.value <= 0) {
        sharesInv = true;
        pushCheck("DC_SHARES_DOMAIN_ERR", `Non-Positive Diluted Shares (${pc.label})`, "> 0", sharesE.value, "RATIO", "FAIL", `Diluted Shares (${sharesE.value.toLocaleString("en-US")}) must be positive.`, [sharesE.ref]);
      }
      if (ebitdaE && ebitdaE.value <= 0) {
        ebitdaInv = true;
        pushCheck("DC_EBITDA_DOMAIN_ERR", `Non-Positive Adjusted EBITDA (${pc.label})`, "> 0", ebitdaE.value, "CURRENCY", "FAIL", `Adjusted EBITDA (${formatDcMoney(ebitdaE.value, ebitdaE.ccy)}) must be positive for Net Leverage calculation.`, [ebitdaE.ref], undefined, ebitdaE.ccy);
      }

      // 1. Colocation Recurring Revenue Proof: Billed kW × $/kW-mo × months = Colocation Revenue
      if (canAnnualize && billedMwE && !billedMwInv && mrrE && !mrrInv && coloRevE && !coloRevInv) {
        if (!hasCurrencyMismatch("Colocation Recurring Revenue", "CURRENCY", [mrrE, coloRevE])) {
          const billedKw = billedMwE.value * 1000;
          const expColoRev = billedKw * mrrE.value * pInfo.months;
          const diff = coloRevE.value - expColoRev;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(coloRevE), 0.005 * Math.max(Math.abs(expColoRev), Math.abs(coloRevE.value)));
          pushCheck(
            "DC_COLO_REV_PROOF",
            `Colocation Recurring Revenue (Billed kW × $/kW-mo × ${pInfo.months}m) Proof (${pc.label})`,
            expColoRev,
            coloRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Billed Load (${billedMwE.value.toFixed(1)} MW = ${Math.round(billedKw).toLocaleString("en-US")} kW) × MRR (${formatDcUnitPrice(mrrE.value, mrrE.ccy)}/kW-mo) × ${pInfo.months} mo = ${formatDcMoney(expColoRev, coloRevE.ccy)} vs reported ${formatDcMoney(coloRevE.value, coloRevE.ccy)}.`,
            [billedMwE.ref, mrrE.ref, coloRevE.ref],
            diff,
            coloRevE.ccy,
          );
        }
      }

      // 2. Total Data Center Revenue Mix Bridge
      if (coloRevE && !coloRevInv && icRevE && !icRevInv && totalRevE && !totalRevInv) {
        const revEntries = [coloRevE, icRevE, ...(pwrManRevE ? [pwrManRevE] : []), totalRevE];
        if (!hasCurrencyMismatch("Total Data Center Revenue Mix", "CURRENCY", revEntries)) {
          const expTotalRev = coloRevE.value + icRevE.value + (pwrManRevE?.value ?? 0);
          const diff = totalRevE.value - expTotalRev;
          const tol = localMoneyTol(...revEntries);
          const refs: DcCellRef[] = [coloRevE.ref, icRevE.ref];
          if (pwrManRevE) refs.push(pwrManRevE.ref);
          refs.push(totalRevE.ref);
          pushCheck(
            "DC_REV_MIX_PROOF",
            `Total Data Center Revenue Mix Bridge Proof (${pc.label})`,
            expTotalRev,
            totalRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Colocation (${formatDcMoney(coloRevE.value, totalRevE.ccy)}) + Interconnection (${formatDcMoney(icRevE.value, totalRevE.ccy)})${pwrManRevE ? ` + Power/Managed (${formatDcMoney(pwrManRevE.value, totalRevE.ccy)})` : ""} = ${formatDcMoney(expTotalRev, totalRevE.ccy)} vs reported ${formatDcMoney(totalRevE.value, totalRevE.ccy)}.`,
            refs,
            diff,
            totalRevE.ccy,
          );
        }
      }

      // 3. Interconnection Revenue Mix % Proof
      if (icRevE && !icRevInv && totalRevE && !totalRevInv && icMixE && !icMixInv) {
        if (!hasCurrencyMismatch("Interconnection Revenue Mix", "PERCENT", [icRevE, totalRevE])) {
          const expIcMix = icRevE.value / totalRevE.value;
          const diff = icMixE.value - expIcMix;
          pushCheck(
            "DC_INTERCONNECT_PCT_PROOF",
            `Interconnection Revenue Mix (% of Total Revenue) Proof (${pc.label})`,
            expIcMix,
            icMixE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Interconnection (${formatDcMoney(icRevE.value, totalRevE.ccy)}) / Total Revenue (${formatDcMoney(totalRevE.value, totalRevE.ccy)}) = ${(expIcMix * 100).toFixed(2)}% vs reported ${(icMixE.value * 100).toFixed(2)}%.`,
            [icRevE.ref, totalRevE.ref, icMixE.ref],
            diff,
            totalRevE.ccy,
          );
        }
      }

      // 4. Critical IT Load Capacity Rollforward (MW)
      if (begMwE && !begMwInv && delivMwE && !delivMwInv && endMwE && !endMwInv) {
        const expEndMw = begMwE.value + delivMwE.value - (decommMwE ? Math.abs(decommMwE.value) : 0);
        const diff = endMwE.value - expEndMw;
        const mwTol = Math.max(0.1, 0.002 * Math.max(Math.abs(expEndMw), Math.abs(endMwE.value)));
        const refs: DcCellRef[] = [begMwE.ref, delivMwE.ref];
        if (decommMwE) refs.push(decommMwE.ref);
        refs.push(endMwE.ref);
        pushCheck(
          "DC_MW_ROLLFORWARD_PROOF",
          `Critical IT Load Capacity Rollforward (MW) Proof (${pc.label})`,
          expEndMw,
          endMwE.value,
          "POWER_MW",
          Math.abs(diff) <= mwTol ? "PASS" : "FAIL",
          `Beg (${begMwE.value.toFixed(1)} MW) + Delivered (${delivMwE.value.toFixed(1)} MW)${decommMwE ? ` − Decommissioned (${Math.abs(decommMwE.value).toFixed(1)} MW)` : ""} = ${expEndMw.toFixed(1)} MW vs Ending ${endMwE.value.toFixed(1)} MW.`,
          refs,
          diff,
        );
      }

      // 5. Series-Grouped IT Load Capacity Carryforward
      const seriesKey = pInfo.kind;
      const priorMw = priorEndMwBySeries.get(seriesKey);
      if (begMwE && !begMwInv && priorMw && areConsecutivePeriods(priorMw.pInfo, pInfo)) {
        const diff = begMwE.value - priorMw.val;
        const mwTol = Math.max(0.1, 0.002 * Math.max(Math.abs(priorMw.val), Math.abs(begMwE.value)));
        pushCheck(
          "DC_MW_CARRYFORWARD_PROOF",
          `Critical IT Load Carryforward (${priorMw.period} -> ${pc.label})`,
          priorMw.val,
          begMwE.value,
          "POWER_MW",
          Math.abs(diff) <= mwTol ? "PASS" : "FAIL",
          `${priorMw.period} Ending IT Load (${priorMw.val.toFixed(1)} MW) vs ${pc.label} Beginning IT Load (${begMwE.value.toFixed(1)} MW).`,
          [priorMw.ref, begMwE.ref],
          diff,
        );
      }
      if (endMwE && !endMwInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndMwBySeries.set(seriesKey, { period: pc.label, pInfo, val: endMwE.value, ref: endMwE.ref });
      }

      // 6. Capacity Utilization % Proof
      if (billedMwE && !billedMwInv && endMwE && !endMwInv && endMwE.value > 0 && utilE && !utilInv) {
        const expUtil = billedMwE.value / endMwE.value;
        const diff = utilE.value - expUtil;
        pushCheck(
          "DC_UTILIZATION_PROOF",
          `Critical IT Load Utilization (Billed / Operational MW) Proof (${pc.label})`,
          expUtil,
          utilE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Billed IT Load (${billedMwE.value.toFixed(1)} MW) / Operational Capacity (${endMwE.value.toFixed(1)} MW) = ${(expUtil * 100).toFixed(2)}% vs reported ${(utilE.value * 100).toFixed(2)}%.`,
          [billedMwE.ref, endMwE.ref, utilE.ref],
          diff,
        );
      }

      // 7. Power Usage Effectiveness (PUE) Proof (RT78-12: never substitute Billed MW for actual IT Load Power; RT78-22: flag MW vs MWh mismatch!)
      const pueDenomE = itPwrE && !itPwrInv ? itPwrE : undefined;
      if (facPwrE && !facPwrInv && pueDenomE && pueDenomE.value > 0) {
        if (facPwrE.powerUnit !== pueDenomE.powerUnit) {
          pushCheck(
            "DC_PUE_UNIT_MISMATCH",
            `Facility Power vs IT Load Power Unit Mismatch (${pc.label})`,
            "Consistent power/energy units",
            `${facPwrE.powerUnit} vs ${pueDenomE.powerUnit}`,
            "RATIO",
            "FAIL",
            `Cannot compute PUE across mismatched power/energy units (Facility ${facPwrE.powerUnit} vs IT Load ${pueDenomE.powerUnit}).`,
            [facPwrE.ref, pueDenomE.ref],
          );
        } else if (facPwrE.value < pueDenomE.value * 0.9999) {
          const pCheckUnit: DcCheckUnit = facPwrE.powerUnit === "MWH" ? "POWER_MWH" : "POWER_MW";
          pushCheck(
            "DC_PUE_PHYSICS_ERR",
            `Facility Power Below Critical IT Load (${pc.label})`,
            `>= ${pueDenomE.value.toFixed(2)}`,
            facPwrE.value,
            pCheckUnit,
            "FAIL",
            `Total Facility Power (${facPwrE.value.toFixed(2)} ${facPwrE.powerUnit}) cannot be less than Critical IT Load Power (${pueDenomE.value.toFixed(2)} ${pueDenomE.powerUnit}); PUE must be >= 1.00.`,
            [facPwrE.ref, pueDenomE.ref],
          );
        } else if (pueE && !pueInv) {
          const expPue = facPwrE.value / pueDenomE.value;
          const diff = pueE.value - expPue;
          pushCheck(
            "DC_PUE_PROOF",
            `Power Usage Effectiveness (PUE = Facility / IT Power) Proof (${pc.label})`,
            expPue,
            pueE.value,
            "RATIO",
            Math.abs(diff) <= 0.015 ? "PASS" : "FAIL",
            `Total Facility Power (${facPwrE.value.toFixed(1)} ${facPwrE.powerUnit}) / IT Load Power (${pueDenomE.value.toFixed(1)} ${pueDenomE.powerUnit}) = ${expPue.toFixed(2)} vs reported ${pueE.value.toFixed(2)}.`,
            [facPwrE.ref, pueDenomE.ref, pueE.ref],
            diff,
          );
        }
      }

      // 8. Power Expense % of Revenue Proof
      if (pwrExpE && totalRevE && !totalRevInv && pwrPctE && !pwrPctInv) {
        if (!hasCurrencyMismatch("Power Cost % of Revenue", "PERCENT", [pwrExpE, totalRevE])) {
          const expPwrPct = Math.abs(pwrExpE.value) / totalRevE.value;
          const diff = pwrPctE.value - expPwrPct;
          pushCheck(
            "DC_POWER_COST_PCT_PROOF",
            `Power & Utility Expense (% of Total Revenue) Proof (${pc.label})`,
            expPwrPct,
            pwrPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Power Expense (${formatDcMoney(Math.abs(pwrExpE.value), totalRevE.ccy)}) / Total Revenue (${formatDcMoney(totalRevE.value, totalRevE.ccy)}) = ${(expPwrPct * 100).toFixed(2)}% vs reported ${(pwrPctE.value * 100).toFixed(2)}%.`,
            [pwrExpE.ref, totalRevE.ref, pwrPctE.ref],
            diff,
            totalRevE.ccy,
          );
        }
      }

      // 9. Data Center NOI Bridge Proof (RT78-04: only treat siteOpex as bundling power when explicitly labeled incl. power; RT78-24: respect signed PPA rebate when mixed sign!)
      let usedBundledSiteOpex = false;
      if (totalRevE && !totalRevInv && noiE && (pwrExpE || siteOpexE)) {
        const noiEntries = [totalRevE, ...(pwrExpE ? [pwrExpE] : []), ...(siteOpexE ? [siteOpexE] : []), noiE];
        if (!hasCurrencyMismatch("Data Center NOI Bridge", "CURRENCY", noiEntries)) {
          const explicitBundlesPower = Boolean(
            pwrExpE &&
              siteOpexE &&
              /\b(?:incl(?:uding)?\.?\s*(?:power|utilit)|with\s+power|power\s+(?:and|&)\s+site)\b/i.test(siteOpexE.ref.label ?? ""),
          );
          usedBundledSiteOpex = explicitBundlesPower;
          // RT78-24: When Power Expense is negative (PPA rebate) while Site OpEx is positive, treat Power Expense as signed credit reducing net cost!
          const pwrDeduct =
            pwrExpE && !explicitBundlesPower
              ? pwrExpE.value < 0 && siteOpexE && siteOpexE.value > 0
                ? pwrExpE.value
                : Math.abs(pwrExpE.value)
              : 0;
          const siteDeduct = siteOpexE ? Math.abs(siteOpexE.value) : 0;
          const expNoi = totalRevE.value - pwrDeduct - siteDeduct;
          const diff = noiE.value - expNoi;
          const tol = localMoneyTol(...noiEntries);
          const refs: DcCellRef[] = [totalRevE.ref];
          if (pwrExpE && !explicitBundlesPower) refs.push(pwrExpE.ref);
          if (siteOpexE) refs.push(siteOpexE.ref);
          refs.push(noiE.ref);
          pushCheck(
            "DC_NOI_BRIDGE_PROOF",
            `Data Center Net Operating Income (NOI) Bridge Proof (${pc.label})`,
            expNoi,
            noiE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Revenue (${formatDcMoney(totalRevE.value, totalRevE.ccy)})${pwrExpE && !explicitBundlesPower ? ` ${pwrDeduct < 0 ? `+ PPA Credit (${formatDcMoney(-pwrDeduct, totalRevE.ccy)})` : `− Power (${formatDcMoney(pwrDeduct, totalRevE.ccy)})`}` : ""}${siteOpexE ? ` − Site OpEx (${formatDcMoney(siteDeduct, totalRevE.ccy)})` : ""} = ${formatDcMoney(expNoi, totalRevE.ccy)} vs reported NOI ${formatDcMoney(noiE.value, totalRevE.ccy)}.`,
            refs,
            diff,
            totalRevE.ccy,
          );
        }
      }

      // 10. Data Center NOI Margin % Proof
      if (noiE && totalRevE && !totalRevInv && noiMarginE && !noiMarginInv) {
        if (!hasCurrencyMismatch("Data Center NOI Margin", "PERCENT", [noiE, totalRevE])) {
          const expNoiM = noiE.value / totalRevE.value;
          const diff = noiMarginE.value - expNoiM;
          pushCheck(
            "DC_NOI_MARGIN_PROOF",
            `Data Center NOI Margin (NOI / Total Revenue) Proof (${pc.label})`,
            expNoiM,
            noiMarginE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `NOI (${formatDcMoney(noiE.value, totalRevE.ccy)}) / Total Revenue (${formatDcMoney(totalRevE.value, totalRevE.ccy)}) = ${(expNoiM * 100).toFixed(2)}% vs reported ${(noiMarginE.value * 100).toFixed(2)}%.`,
            [noiE.ref, totalRevE.ref, noiMarginE.ref],
            diff,
            totalRevE.ccy,
          );
        }
      }

      // 11. Development Yield on Cost Proof
      if (devNoiE && devCapexE && !devCapexInv && devYocE && !devYocInv) {
        if (!hasCurrencyMismatch("Development Yield on Cost", "PERCENT", [devNoiE, devCapexE])) {
          const expYoc = devNoiE.value / devCapexE.value;
          const diff = devYocE.value - expYoc;
          pushCheck(
            "DC_DEV_YOC_PROOF",
            `Development Yield on Cost (Stabilized NOI / Dev CapEx) Proof (${pc.label})`,
            expYoc,
            devYocE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Stabilized Dev NOI (${formatDcMoney(devNoiE.value, devCapexE.ccy)}) / Dev Cost (${formatDcMoney(devCapexE.value, devCapexE.ccy)}) = ${(expYoc * 100).toFixed(2)}% vs reported ${(devYocE.value * 100).toFixed(2)}%.`,
            [devNoiE.ref, devCapexE.ref, devYocE.ref],
            diff,
            devCapexE.ccy,
          );
        }
      }

      // 12. AFFO per Diluted Share Proof
      if (affoE && sharesE && !sharesInv && affoPsE) {
        if (!hasCurrencyMismatch("AFFO per Share", "UNIT_PRICE", [affoE, affoPsE])) {
          const expAffoPs = affoE.value / sharesE.value;
          const diff = affoPsE.value - expAffoPs;
          const psTol = Math.max(0.02, 0.005 * Math.max(Math.abs(expAffoPs), Math.abs(affoPsE.value)));
          pushCheck(
            "DC_AFFO_PS_PROOF",
            `AFFO per Diluted Share Proof (${pc.label})`,
            expAffoPs,
            affoPsE.value,
            "UNIT_PRICE",
            Math.abs(diff) <= psTol ? "PASS" : "FAIL",
            `AFFO (${formatDcMoney(affoE.value, affoE.ccy)}) / Diluted Shares (${(sharesE.value / 1e6).toFixed(2)}M) = ${formatDcUnitPrice(expAffoPs, affoE.ccy)} vs reported ${formatDcUnitPrice(affoPsE.value, affoPsE.ccy)}.`,
            [affoE.ref, sharesE.ref, affoPsE.ref],
            diff,
            affoE.ccy,
          );
        }
      }

      // 13. Net Debt / Annualized Adjusted EBITDA Leverage Proof (RT78-13: never double-annualize LTM/Annualized/LQA EBITDA!)
      const ebitdaAnnFactor = ebitdaE?.isAnnualized ? 1 : annFactor;
      if ((canAnnualize || ebitdaE?.isAnnualized) && netDebtE && ebitdaE && !ebitdaInv && levE) {
        if (!hasCurrencyMismatch("Net Debt / EBITDA", "MULTIPLE", [netDebtE, ebitdaE])) {
          const annEbitda = ebitdaE.value * ebitdaAnnFactor;
          const expLev = netDebtE.value / annEbitda;
          const diff = levE.value - expLev;
          pushCheck(
            "DC_NET_LEVERAGE_PROOF",
            `Net Debt / Annualized Adjusted EBITDA Proof (${pc.label})`,
            expLev,
            levE.value,
            "MULTIPLE",
            Math.abs(diff) <= 0.05 ? "PASS" : "FAIL",
            `Net Debt (${formatDcMoney(netDebtE.value, netDebtE.ccy)}) / Annualized EBITDA (${formatDcMoney(annEbitda, ebitdaE.ccy)}) = ${expLev.toFixed(2)}x vs reported ${levE.value.toFixed(2)}x.`,
            [netDebtE.ref, ebitdaE.ref, levE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      const effPue =
        pueE && !pueInv
          ? pueE.value
          : facPwrE && !facPwrInv && pueDenomE && pueDenomE.value > 0 && facPwrE.powerUnit === pueDenomE.powerUnit && facPwrE.value >= pueDenomE.value
            ? facPwrE.value / pueDenomE.value
            : undefined;
      if (effPue !== undefined && effPue > 1.50) {
        const refs = pueE && !pueInv ? [pueE.ref] : [facPwrE!.ref, pueDenomE!.ref];
        pushCheck(
          "DC_WATCH_HIGH_PUE",
          `Elevated Power Usage Effectiveness (PUE > 1.50) Watch (${pc.label})`,
          "<= 1.50",
          effPue,
          "RATIO",
          "WARNING",
          `Fleet PUE (${effPue.toFixed(2)}) exceeds 1.50 — elevated cooling overhead & ESG efficiency risk vs hyperscale peers.`,
          refs,
        );
      }

      const effUtil =
        utilE && !utilInv
          ? utilE.value
          : billedMwE && !billedMwInv && endMwE && !endMwInv && endMwE.value > 0
            ? billedMwE.value / endMwE.value
            : undefined;
      if (effUtil !== undefined && effUtil < 0.80) {
        const refs = utilE && !utilInv ? [utilE.ref] : [billedMwE!.ref, endMwE!.ref];
        pushCheck(
          "DC_WATCH_LOW_UTILIZATION",
          `Sub-80% Critical IT Load Utilization Watch (${pc.label})`,
          ">= 80.00%",
          effUtil,
          "PERCENT",
          "WARNING",
          `Capacity Utilization (${(effUtil * 100).toFixed(2)}%) is below 80.0% — monitor lease-up velocity and stranded megawatt carry cost.`,
          refs,
        );
      }

      const effPwrPct =
        pwrPctE && !pwrPctInv
          ? pwrPctE.value
          : pwrExpE && totalRevE && !totalRevInv && pwrExpE.ccy === totalRevE.ccy
            ? Math.abs(pwrExpE.value) / totalRevE.value
            : undefined;
      if (effPwrPct !== undefined && effPwrPct > 0.25) {
        const refs = pwrPctE && !pwrPctInv ? [pwrPctE.ref] : [pwrExpE!.ref, totalRevE!.ref];
        pushCheck(
          "DC_WATCH_HIGH_POWER_COST",
          `Elevated Power Expense Intensity (> 25.0% of Revenue) Watch (${pc.label})`,
          "<= 25.00%",
          effPwrPct,
          "PERCENT",
          "WARNING",
          `Power Expense (${(effPwrPct * 100).toFixed(2)}% of Revenue) exceeds 25.0% — inspect utility pass-through clauses and PPA hedges.`,
          refs,
        );
      }

      const effNoiMargin =
        noiMarginE && !noiMarginInv
          ? noiMarginE.value
          : noiE && totalRevE && !totalRevInv && noiE.ccy === totalRevE.ccy
            ? noiE.value / totalRevE.value
            : undefined;
      if (effNoiMargin !== undefined && effNoiMargin < 0.50) {
        const refs = noiMarginE && !noiMarginInv ? [noiMarginE.ref] : [noiE!.ref, totalRevE!.ref];
        pushCheck(
          "DC_WATCH_THIN_NOI_MARGIN",
          `Thin Data Center NOI Margin Watch (< 50.0%) (${pc.label})`,
          ">= 50.00%",
          effNoiMargin,
          "PERCENT",
          "WARNING",
          `Data Center NOI Margin (${(effNoiMargin * 100).toFixed(2)}%) is below 50.0% — monitor site OpEx and interconnection mix.`,
          refs,
        );
      }

      const effLev =
        levE
          ? levE.value
          : (canAnnualize || ebitdaE?.isAnnualized) && netDebtE && ebitdaE && !ebitdaInv && netDebtE.ccy === ebitdaE.ccy
            ? netDebtE.value / (ebitdaE.value * ebitdaAnnFactor)
            : undefined;
      if (effLev !== undefined && effLev > 6.5) {
        const refs = levE ? [levE.ref] : [netDebtE!.ref, ebitdaE!.ref];
        pushCheck(
          "DC_WATCH_HIGH_LEVERAGE",
          `Elevated Infrastructure Net Leverage Watch (> 6.50x EBITDA) (${pc.label})`,
          "<= 6.50x",
          effLev,
          "MULTIPLE",
          "WARNING",
          `Net Debt / Annualized EBITDA (${effLev.toFixed(2)}x) exceeds 6.50x — monitor development capex funding and credit rating headroom.`,
          refs,
        );
      }

      const effIcMix =
        icMixE && !icMixInv
          ? icMixE.value
          : icRevE && !icRevInv && totalRevE && !totalRevInv && icRevE.ccy === totalRevE.ccy
            ? icRevE.value / totalRevE.value
            : undefined;
      const effDevYoc =
        devYocE && !devYocInv
          ? devYocE.value
          : devNoiE && devCapexE && !devCapexInv && devNoiE.ccy === devCapexE.ccy
            ? devNoiE.value / devCapexE.value
            : undefined;
      const effAffoPs =
        affoPsE
          ? affoPsE.value
          : affoE && sharesE && !sharesInv
            ? affoE.value / sharesE.value
            : undefined;

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        begOpMw: begMwE?.value,
        newDeliveredMw: delivMwE?.value,
        decommMw: decommMwE?.value,
        endOpMw: endMwE?.value,
        billedItLoadMw: billedMwE?.value,
        utilizationPct: effUtil,
        mrrPerKw: mrrE?.value,
        mrrPerKwCcy: mrrE?.ccy,
        coloRev: coloRevE?.value,
        coloRevCcy: coloRevE?.ccy,
        interconnectRev: icRevE?.value,
        interconnectRevCcy: icRevE?.ccy,
        powerManagedRev: pwrManRevE?.value,
        powerManagedRevCcy: pwrManRevE?.ccy,
        totalDcRev: totalRevE?.value,
        totalDcRevCcy: totalRevE?.ccy,
        interconnectMixPct: effIcMix,
        totalFacilityPower: facPwrE?.value,
        itLoadPower: pueDenomE?.value,
        pue: effPue,
        powerExpense: pwrExpE?.value,
        powerExpenseCcy: pwrExpE?.ccy,
        powerCostPct: effPwrPct,
        siteOpex: siteOpexE?.value,
        siteOpexCcy: siteOpexE?.ccy,
        usedBundledSiteOpex,
        dcNoi: noiE?.value,
        dcNoiCcy: noiE?.ccy,
        noiMarginPct: effNoiMargin,
        stabilizedDevNoi: devNoiE?.value,
        stabilizedDevNoiCcy: devNoiE?.ccy,
        devCapex: devCapexE?.value,
        devCapexCcy: devCapexE?.ccy,
        devYocPct: effDevYoc,
        affo: affoE?.value,
        affoCcy: affoE?.ccy,
        dilutedShares: sharesE?.value,
        affoPerShare: effAffoPs,
        affoPerShareCcy: affoPsE?.ccy ?? affoE?.ccy,
        netDebt: netDebtE?.value,
        netDebtCcy: netDebtE?.ccy,
        adjEbitda: ebitdaE?.value,
        adjEbitdaCcy: ebitdaE?.ccy,
        netLeverage: effLev,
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

  const overallStatus: DcAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatestRow = <K extends keyof DcPeriodSchedule>(k: K): DcPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const revRow = pickLatestRow("totalDcRev");
  const mrrRow = pickLatestRow("mrrPerKw");
  const affoPsRow = pickLatestRow("affoPerShare");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Data Center, Colocation & Digital Infrastructure Economics",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestEndOpMw: pickLatestRow("endOpMw")?.endOpMw,
      latestBilledMw: pickLatestRow("billedItLoadMw")?.billedItLoadMw,
      latestUtilizationPct: pickLatestRow("utilizationPct")?.utilizationPct,
      latestMrrPerKw: mrrRow?.mrrPerKw,
      latestMrrPerKwCurrency: mrrRow?.mrrPerKwCcy ?? mrrRow?.currency,
      latestTotalDcRev: revRow?.totalDcRev,
      latestTotalDcRevCurrency: revRow?.totalDcRevCcy ?? revRow?.currency,
      latestInterconnectMixPct: pickLatestRow("interconnectMixPct")?.interconnectMixPct,
      latestPue: pickLatestRow("pue")?.pue,
      latestPowerCostPct: pickLatestRow("powerCostPct")?.powerCostPct,
      latestNoiMarginPct: pickLatestRow("noiMarginPct")?.noiMarginPct,
      latestDevYocPct: pickLatestRow("devYocPct")?.devYocPct,
      latestAffoPerShare: affoPsRow?.affoPerShare,
      latestAffoPerShareCurrency: affoPsRow?.affoPerShareCcy ?? affoPsRow?.currency,
      latestNetLeverage: pickLatestRow("netLeverage")?.netLeverage,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildDataCenterInfraAuditMemoMarkdown(
  report: DcAuditReport,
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
  const fmtVal = (v: number | string, u: DcCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "POWER_MW") return `${v.toFixed(1)} MW`;
    if (u === "POWER_MWH") return `${v.toFixed(1)} MWh`;
    if (u === "UNIT_PRICE") return formatDcUnitPrice(v, ccy);
    if (u === "RATIO") return v.toFixed(2);
    return formatDcMoney(v, ccy);
  };
  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Data Center, Colocation & Digital Infrastructure Economics Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestEndOpMw !== undefined) lines.push(`- **Operational Critical IT Load:** ${m.latestEndOpMw.toFixed(1)} MW`);
  if (m.latestUtilizationPct !== undefined) lines.push(`- **Capacity Utilization:** ${(m.latestUtilizationPct * 100).toFixed(2)}%`);
  if (m.latestMrrPerKw !== undefined) lines.push(`- **Monthly Recurring Revenue / kW:** ${formatDcUnitPrice(m.latestMrrPerKw, m.latestMrrPerKwCurrency ?? mCcy)}/kW-mo`);
  if (m.latestTotalDcRev !== undefined) lines.push(`- **Total Data Center Revenue:** ${formatDcMoney(m.latestTotalDcRev, m.latestTotalDcRevCurrency ?? mCcy)}`);
  if (m.latestInterconnectMixPct !== undefined) lines.push(`- **Interconnection Revenue Mix:** ${(m.latestInterconnectMixPct * 100).toFixed(2)}%`);
  if (m.latestPue !== undefined) lines.push(`- **Fleet PUE:** ${m.latestPue.toFixed(2)}`);
  if (m.latestNoiMarginPct !== undefined) lines.push(`- **Data Center NOI Margin:** ${(m.latestNoiMarginPct * 100).toFixed(2)}%`);
  if (m.latestDevYocPct !== undefined) lines.push(`- **Development Yield on Cost:** ${(m.latestDevYocPct * 100).toFixed(2)}%`);
  if (m.latestAffoPerShare !== undefined) lines.push(`- **AFFO per Diluted Share:** ${formatDcUnitPrice(m.latestAffoPerShare, m.latestAffoPerShareCurrency ?? mCcy)}`);
  if (m.latestNetLeverage !== undefined) lines.push(`- **Net Debt / Annualized EBITDA:** ${m.latestNetLeverage.toFixed(2)}x`);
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
  lines.push("", "_Generated locally by Crossfoot (zero-upload institutional Data Center, Colocation & Digital Infrastructure economics verifier)._");
  return lines.join("\n");
}

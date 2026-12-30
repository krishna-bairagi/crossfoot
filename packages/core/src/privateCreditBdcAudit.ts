import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";

export interface BdcCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type BdcCheckStatus = "PASS" | "WARNING" | "FAIL";
export type BdcCheckUnit = "CURRENCY" | "PERCENT" | "MULTIPLE" | "PER_SHARE";

export interface BdcAuditCheck {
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
  unit: BdcCheckUnit;
  status: BdcCheckStatus;
  detail: string;
  refs: BdcCellRef[];
}

export interface BdcPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Investment Portfolio & Rollforward
  begPortfolioFv?: number;
  begPortfolioFvCcy?: string;
  grossFundings?: number;
  grossFundingsCcy?: string;
  exitsRepayments?: number;
  exitsRepaymentsCcy?: string;
  netGainLoss?: number;
  netGainLossCcy?: string;
  endPortfolioFv?: number;
  endPortfolioFvCcy?: string;
  endPortfolioCost?: number;
  endPortfolioCostCcy?: string;
  fvToCostPct?: number;
  // Investment Income, PIK & NII Bridge
  cashInterestInc?: number;
  cashInterestIncCcy?: string;
  pikInterestInc?: number;
  pikInterestIncCcy?: string;
  divFeeInc?: number;
  divFeeIncCcy?: string;
  totalInvInc?: number;
  totalInvIncCcy?: string;
  pikSharePct?: number;
  interestFinancingExp?: number;
  interestFinancingExpCcy?: string;
  mgmtIncentiveFees?: number;
  mgmtIncentiveFeesCcy?: string;
  otherOpex?: number;
  otherOpexCcy?: string;
  effectiveTotalExpenses?: number;
  expenseSignMode?: "POSITIVE" | "NEGATIVE";
  nii?: number;
  niiCcy?: string;
  // Per-Share NII, Dividends & NAV
  weightedAvgShares?: number;
  endingShares?: number;
  niiPerShare?: number;
  niiPerShareCcy?: string;
  divPerShare?: number;
  divPerShareCcy?: string;
  divCoveragePct?: number;
  totalNav?: number;
  totalNavCcy?: string;
  navPerShare?: number;
  navPerShareCcy?: string;
  // Credit Quality (Non-Accruals) & 1940 Act Statutory Leverage
  nonAccrualCost?: number;
  nonAccrualCostCcy?: string;
  nonAccrualCostPct?: number;
  nonAccrualFv?: number;
  nonAccrualFvCcy?: string;
  nonAccrualFvPct?: number;
  totalDebt?: number;
  totalDebtCcy?: string;
  debtToEquity?: number;
  assetCoveragePct?: number;
  moneyTol: number;
}

export interface BdcAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestPortfolioFv?: number;
  latestPortfolioFvCurrency?: string;
  latestFvToCostPct?: number;
  latestTotalInvInc?: number;
  latestTotalInvIncCurrency?: string;
  latestPikSharePct?: number;
  latestNiiPerShare?: number;
  latestNiiPerShareCurrency?: string;
  latestDivCoveragePct?: number;
  latestNavPerShare?: number;
  latestNavPerShareCurrency?: string;
  latestNonAccrualCostPct?: number;
  latestNonAccrualFvPct?: number;
  latestDebtToEquity?: number;
  latestAssetCoveragePct?: number;
  latestCurrency?: string;
}

export interface BdcAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: BdcAuditMetrics;
  schedule: BdcPeriodSchedule[];
  checks: BdcAuditCheck[];
  warnings: string[];
}

export interface BdcAuditOptions {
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

export function formatBdcMoney(val: number, ccy = "USD"): string {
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

export function formatBdcPerShare(val: number, ccy = "USD"): string {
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
          hadMultipleX,
          inlineScale,
          currency: strCcy,
        };
      }
    }
  }
  return {};
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferShareScaleFromText(text: string): number | undefined {
  if (/\(\s*(?:in\s+)?(?:millions?|m|mm|mn)\s*\)|\bshares?\s+in\s+millions?\b/i.test(text)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'?000s?)\s*\)|\bshares?\s+in\s+thousands?\b/i.test(text)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)/i.test(text)) return 1;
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

type BdcKey =
  | "BEG_PORTFOLIO_FV"
  | "GROSS_FUNDINGS"
  | "EXITS_REPAYMENTS"
  | "NET_GAIN_LOSS"
  | "REALIZED_GAIN_LOSS"
  | "UNREALIZED_GAIN_LOSS"
  | "END_PORTFOLIO_FV"
  | "END_PORTFOLIO_COST"
  | "FV_TO_COST_PCT"
  | "CASH_INT_INC"
  | "PIK_INT_INC"
  | "TOTAL_INT_INC"
  | "DIV_FEE_INC"
  | "DIVIDEND_INC"
  | "FEE_OTHER_INC"
  | "TOTAL_INV_INC"
  | "PIK_SHARE_PCT"
  | "INT_FINANCING_EXP"
  | "MGMT_INCENTIVE_FEES"
  | "BASE_MGMT_FEES"
  | "INCOME_INCENTIVE_FEES"
  | "CAP_GAINS_INCENTIVE_FEES"
  | "ADMIN_FEES"
  | "EXCISE_TAX_EXP"
  | "OTHER_OPEX"
  | "TOTAL_OPEX"
  | "NII"
  | "WEIGHTED_AVG_SHARES"
  | "ENDING_SHARES"
  | "NII_PER_SHARE"
  | "DIV_PER_SHARE"
  | "DIV_COVERAGE_PCT"
  | "TOTAL_NAV"
  | "NAV_PER_SHARE"
  | "NON_ACCRUAL_COST"
  | "NON_ACCRUAL_COST_PCT"
  | "NON_ACCRUAL_FV"
  | "NON_ACCRUAL_FV_PCT"
  | "TOTAL_DEBT"
  | "DEBT_TO_EQUITY"
  | "ASSET_COVERAGE_PCT";

interface ClassifiedBdcRow {
  key: BdcKey;
  priority: number;
  isNonGaap?: boolean;
}

function classifyBdcRow(rawLabel: string): ClassifiedBdcRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 160) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isNonGaap = /\b(?:core|adjusted|non[- ]gaap|pro\s+forma)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. 1940 Act Asset Coverage & Debt-to-Equity Leverage
  if (
    /\b(?:(?:1940\s+act\s+|statutory\s+|regulatory\s+)?asset\s+coverage(?:\s+ratio)?)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !/\b(?:minimum|floor|covenant|cushion|growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "ASSET_COVERAGE_PCT", priority: prio };
  }
  if (
    /\b(?:(?:regulatory\s+|statutory\s+|gross\s+)?debt[- ]to[- ]equity(?:\s+ratio)?|debt\s*\/\s*(?:equity|nav))\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !/\b(?:net\s+debt|net\s+of\s+cash|target|covenant|max|limit|growth|change)\b/i.test(l)
  ) {
    return { key: "DEBT_TO_EQUITY", priority: prio };
  }

  // 2. Non-Accrual Loans (% and $ at Cost & Fair Value) — RT79-05: support parenthetical & "% of total investments/portfolio" labels
  if (/\bnon[- ]accrual(?:s|\s+loans?|\s+investments?)?\b/i.test(l) && /\b(?:amortized\s+)?cost\b/i.test(l) && hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "NON_ACCRUAL_COST_PCT", priority: prio };
  }
  if (/\bnon[- ]accrual(?:s|\s+loans?|\s+investments?)?\b/i.test(l) && /\b(?:fair\s+value|\bfv\b)\b/i.test(l) && hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "NON_ACCRUAL_FV_PCT", priority: prio };
  }
  if (/\bnon[- ]accrual(?:s|\s+loans?|\s+investments?)?\b/i.test(lClean) && /\b(?:cost|amortized\s+cost)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "NON_ACCRUAL_COST", priority: prio };
  }
  if (/\bnon[- ]accrual(?:s|\s+loans?|\s+investments?)?\b/i.test(lClean) && /\b(?:fair\s+value|\bfv\b)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "NON_ACCRUAL_FV", priority: prio };
  }

  // 3. Per-Share NII, Dividends, Dividend Coverage & NAV per Share (match BEFORE dollar totals!)
  if (
    /\b(?:(?:nii|net\s+investment\s+income)\s+dividend\s+coverage|dividend\s+coverage(?:\s+ratio)?|distribution\s+coverage(?:\s+ratio)?)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "DIV_COVERAGE_PCT", priority: prio };
  }
  if (
    /\b(?:(?:net\s+investment\s+income(?:\s*\(\s*nii\s*\))?|\bnii\b)\s*(?:per|\/)\s*(?:diluted\s+|basic\s+|common\s+|weighted[- ]average\s+)?share)\b/i.test(l) &&
    !/\bnet\s+interest\s+income\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "NII_PER_SHARE", priority: prio, isNonGaap };
  }
  // RT79-08: Rank Regular/Base (4) > plain Dividends/sh (3) > Total Dividends/sh (2); exclude Supplemental/Special
  if (
    /\b(?:(?:regular\s+|base\s+|cash\s+|total\s+)?(?:dividends?|distributions?)(?:\s+declared)?\s*(?:per|\/)\s*(?:common\s+|diluted\s+)?share)\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !/\b(?:supplemental|special|extraordinary|coverage|yield|payout|growth|change|yoy|qoq)\b/i.test(l)
  ) {
    const divPrio = isNonGaap ? 1 : /\b(?:regular|base)\b/i.test(l) ? 4 : /\btotal\b/i.test(l) ? 2 : 3;
    return { key: "DIV_PER_SHARE", priority: divPrio };
  }
  if (
    /\b(?:(?:ending\s+)?(?:net\s+asset\s+value(?:\s*\(\s*nav\s*\))?|\bnav\b)\s*(?:per|\/)\s*(?:common\s+|diluted\s+)?share)\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !/\b(?:beginning|opening|change|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "NAV_PER_SHARE", priority: prio };
  }

  // 4. Portfolio Fair Value & Cost Rollforward — RT79-04: support SEC 10-K commas, parenthetical cost annotations, split realized/unrealized gains, exits/repayments
  if (
    /\b(?:(?:portfolio\s+)?(?:fair\s+value|fv)\s*(?:%|to|\/|as\s*%\s*of)\s*(?:amortized\s+)?cost|fv\s*\/\s*cost)\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "FV_TO_COST_PCT", priority: prio };
  }
  const lNoCostParen = lClean.replace(/\(\s*(?:amortized\s+)?cost\b[^)]*\)/gi, " ").replace(/\s+/g, " ").trim();
  const portNoun = "(?:investment\\s+portfolio|portfolio\\s+investments?|investments?,?\\s+at\\s+fair\\s+value|portfolio\\s+fair\\s+value|portfolio\\s+fv)";
  if (new RegExp(`\\b(?:beginning|opening|starting)\\s+${portNoun}\\b`, "i").test(lNoCostParen) && !hasPctMarker) {
    return { key: "BEG_PORTFOLIO_FV", priority: prio };
  }
  if (
    /\b(?:(?:gross\s+|new\s+)?(?:investment\s+)?fundings?|new\s+(?:investment\s+)?commitments?\s+funded|purchases?\s+(?:and|&)\s+fundings?|investments?\s+funded)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:unfunded|rate|yield|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "GROSS_FUNDINGS", priority: prio };
  }
  if (
    /\b(?:(?:sales?,?\s*)?(?:sales?|exits?|repayments?|paydowns?)\s*(?:and|&|\/)\s*(?:repayments?|sales?|exits?|paydowns?)|investments?\s+sold\s+(?:and|&)\s+repaid|portfolio\s+(?:repayments?|exits?|sales?)|principal\s+repayments?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:rate|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "EXITS_REPAYMENTS", priority: prio };
  }
  if (
    /\b(?:net\s+realized\s*(?:and|&|\/)\s*unrealized\s+(?:gains?|losses?|appreciation|depreciation)|net\s+(?:portfolio\s+)?(?:gains?|losses?)\s*(?:\/\s*\(losses?\))?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:per\s+share|\/share)\b/i.test(l)
  ) {
    return { key: "NET_GAIN_LOSS", priority: prio };
  }
  if (
    /\bnet\s+realized\s+(?:gains?|losses?)\b/i.test(lClean) &&
    !/\bunrealized\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:per\s+share|\/share)\b/i.test(l)
  ) {
    return { key: "REALIZED_GAIN_LOSS", priority: prio };
  }
  if (
    /\bnet\s+(?:change\s+in\s+)?unrealized\s+(?:appreciation|depreciation|gains?|losses?)\b/i.test(lClean) &&
    !/\brealized\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:per\s+share|\/share)\b/i.test(l)
  ) {
    return { key: "UNREALIZED_GAIN_LOSS", priority: prio };
  }
  if (
    /\b(?:(?:ending|closing|total)?\s*(?:investment\s+)?portfolio\s+(?:at\s+)?(?:amortized\s+)?cost|(?:ending|closing|total)?\s*investments?,?\s+at\s+(?:amortized\s+)?cost)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:non[- ]accrual|beginning|opening|fair\s+value|fv\b)\b/i.test(l)
  ) {
    return { key: "END_PORTFOLIO_COST", priority: /\b(?:ending|total)\b/i.test(lClean) ? 3 : prio };
  }
  if (
    new RegExp(`\\b(?:(?:ending|closing|total)?\\s*${portNoun})\\b`, "i").test(lNoCostParen) &&
    !hasPctMarker &&
    !/\b(?:beginning|opening|starting|non[- ]accrual|yield|return|growth|yoy|qoq)\b/i.test(lNoCostParen) &&
    !/\bcost\b/i.test(lNoCostParen)
  ) {
    return { key: "END_PORTFOLIO_FV", priority: isNonGaap ? 1 : /\b(?:ending|closing|total)\b/i.test(lNoCostParen) ? 3 : prio };
  }

  // 5. Investment Income, PIK Share & NII Bridge — RT79-01 & RT79-18: support split income & split fee/opex rows
  if (
    /\b(?:pik\s+(?:interest\s+)?(?:income\s+)?(?:share|mix|%|pct\b|%\s*of\s*(?:total\s+)?(?:investment\s+)?income)|payment[- ]in[- ]kind\s+(?:income\s+)?(?:share|mix|%))\b/i.test(l) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "PIK_SHARE_PCT", priority: prio };
  }
  if (/\b(?:(?:pik|payment[- ]in[- ]kind)\s+(?:interest\s+|dividend\s+)?income|\bpik\s+interest\b)\b/i.test(lClean) && !hasPctMarker && !/\b(?:share|mix|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "PIK_INT_INC", priority: prio };
  }
  if (/\b(?:cash\s+interest\s+income|interest\s+income\s*\(?cash\)?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:pik|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "CASH_INT_INC", priority: prio };
  }
  if (
    /\b(?:total\s+interest\s+income|interest\s+income\s+from\s+investments?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:cash|pik|net\s+interest|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "TOTAL_INT_INC", priority: prio };
  }
  if (/\b(?:(?:dividend|fee)\s+(?:and|&)\s+(?:fee|other|dividend)\s+income|other\s+investment\s+income)\b/i.test(lClean) && !hasPctMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "DIV_FEE_INC", priority: prio };
  }
  if (/\bdividend\s+income\b/i.test(lClean) && !hasPctMarker && !/\b(?:pik|fee|other|per\s+share|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "DIVIDEND_INC", priority: prio };
  }
  if (/\b(?:(?:structuring|capital\s+structuring|loan\s+origination|commitment|prepayment)?\s*fee\s+income|other\s+income)\b/i.test(lClean) && !hasPctMarker && !/\b(?:dividend|management|incentive|admin|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "FEE_OTHER_INC", priority: prio };
  }
  if (/\b(?:total\s+investment\s+income|gross\s+investment\s+income)\b/i.test(lClean) && !hasPctMarker && !/\b(?:net\s+investment|per\s+share|\/share|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "TOTAL_INV_INC", priority: isTotal ? 3 : prio };
  }
  if (
    /\b(?:total\s+(?:operating\s+)?expenses?|net\s+(?:operating\s+)?expenses?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:ratio|%|before|interest|management|incentive|growth|yoy|qoq)\b/i.test(lClean)
  ) {
    return { key: "TOTAL_OPEX", priority: /\bnet\b/i.test(lClean) ? 4 : isTotal ? 3 : prio };
  }
  if (
    /\b(?:interest\s+(?:and|&)\s+(?:debt\s+)?(?:financing|credit\s+facility)\s+expenses?|interest\s+expense(?:\s+and\s+financing\s+costs?)?)\b/i.test(lClean) &&
    !/\bnon[- ]interest\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:rate|%|coverage|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "INT_FINANCING_EXP", priority: prio };
  }
  if (
    /\b(?:(?:base\s+)?management\s+(?:and|&)\s+incentive\s+fees?|(?:total\s+)?advisory\s+(?:and|&)\s+incentive\s+fees?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:rate|%|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "MGMT_INCENTIVE_FEES", priority: prio };
  }
  if (
    /\b(?:(?:capital\s+gains?|part\s*(?:ii|2))\s+incentive\s+fees?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:rate|%|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "CAP_GAINS_INCENTIVE_FEES", priority: prio };
  }
  if (
    /\b(?:(?:income[- ]based|part\s*(?:i|1)|investment\s+income)\s+incentive\s+fees?|incentive\s+fees?)\b/i.test(lClean) &&
    !/\b(?:capital\s+gains?|part\s*(?:ii|2)|management\s+(?:and|&))\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:rate|%|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "INCOME_INCENTIVE_FEES", priority: /\b(?:income[- ]based|part\s*(?:i|1))\b/i.test(lClean) ? 3 : prio };
  }
  if (
    /\b(?:base\s+management\s+fees?|management\s+fees?|(?:base\s+)?advisory\s+fees?)\b/i.test(lClean) &&
    !/\bincentive\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:rate|%|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "BASE_MGMT_FEES", priority: prio };
  }
  if (
    /\b(?:administration|administrative)\s+fees?\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:general|professional|ratio|%|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "ADMIN_FEES", priority: prio };
  }
  if (
    /\b(?:excise\s+tax(?:\s+expense)?|income\s+and\s+excise\s+tax(?:es)?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:rate|%|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "EXCISE_TAX_EXP", priority: prio };
  }
  if (
    /\b(?:other\s+(?:operating|g&a|general\s+and\s+administrative)\s+expenses?|general\s+and\s+administrative(?:\s+expenses?)?|professional\s+(?:fees?|and\s+administrative\s+expenses?))\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:ratio|%|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "OTHER_OPEX", priority: prio };
  }
  if (
    /\b(?:net\s+investment\s+income|\bnii\b)\b/i.test(lClean) &&
    !/\bnet\s+interest\s+income\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:per\s+(?:\w+\s+){0,2}share|\/share|dividend\s+coverage|coverage|margin|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "NII", priority: prio, isNonGaap };
  }

  // 6. Net Assets (NAV), Debt & Share Counts
  if (
    /\b(?:(?:total\s+)?net\s+assets(?:\s*\(\s*nav\s*\))?|total\s+nav|stockholders['’]?\s+equity(?:\s*\(\s*nav\s*\))?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:per\s+(?:\w+\s+){0,2}share|\/share|debt\s*\/|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "TOTAL_NAV", priority: /\b(?:net\s+assets|total\s+nav)\b/i.test(lClean) ? 3 : prio };
  }
  // RT79-06: strip ", net of unamortized debt issuance/deferred financing costs" before checking !/issuance|cost/
  const lDebtClean = lClean
    .replace(/,?\s*net\s+of\s+(?:unamortized\s+)?(?:debt\s+)?(?:issuance|deferred\s+financing)\s+costs?/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (
    /\b(?:(?:total\s+|principal\s+)?debt(?:\s+outstanding)?|total\s+borrowings?)\b/i.test(lDebtClean) &&
    !hasPctMarker &&
    !/\b(?:net\s+debt|to[- ]equity|\/equity|\/nav|\/ebitda|financing\s+expense|interest|coverage|issuance|cost|growth|yoy|qoq)\b/i.test(lDebtClean)
  ) {
    return { key: "TOTAL_DEBT", priority: isTotal ? 3 : prio };
  }
  if (
    /\b(?:(?:ending|period[- ]end)\s+(?:common\s+)?shares?(?:\s+outstanding)?|common\s+shares?\s+outstanding)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker &&
    !/\bweighted\b/i.test(lClean)
  ) {
    return { key: "ENDING_SHARES", priority: prio };
  }
  if (
    /\b(?:(?:diluted\s+)?weighted\s+average\s+(?:diluted\s+|common\s+)?shares?(?:\s+outstanding)?|diluted\s+shares?(?:\s+outstanding)?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "WEIGHTED_AVG_SHARES", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<BdcKey>(["FV_TO_COST_PCT", "PIK_SHARE_PCT", "DIV_COVERAGE_PCT", "NON_ACCRUAL_COST_PCT", "NON_ACCRUAL_FV_PCT", "ASSET_COVERAGE_PCT"]);
const SUB_100_PCT_KEYS = new Set<BdcKey>(["PIK_SHARE_PCT", "NON_ACCRUAL_COST_PCT", "NON_ACCRUAL_FV_PCT"]);
const MONEY_KEYS = new Set<BdcKey>([
  "BEG_PORTFOLIO_FV",
  "GROSS_FUNDINGS",
  "EXITS_REPAYMENTS",
  "NET_GAIN_LOSS",
  "REALIZED_GAIN_LOSS",
  "UNREALIZED_GAIN_LOSS",
  "END_PORTFOLIO_FV",
  "END_PORTFOLIO_COST",
  "CASH_INT_INC",
  "PIK_INT_INC",
  "TOTAL_INT_INC",
  "DIV_FEE_INC",
  "DIVIDEND_INC",
  "FEE_OTHER_INC",
  "TOTAL_INV_INC",
  "INT_FINANCING_EXP",
  "MGMT_INCENTIVE_FEES",
  "BASE_MGMT_FEES",
  "INCOME_INCENTIVE_FEES",
  "CAP_GAINS_INCENTIVE_FEES",
  "ADMIN_FEES",
  "EXCISE_TAX_EXP",
  "OTHER_OPEX",
  "TOTAL_OPEX",
  "NII",
  "TOTAL_NAV",
  "NON_ACCRUAL_COST",
  "NON_ACCRUAL_FV",
  "TOTAL_DEBT",
]);
const SHARE_KEYS = new Set<BdcKey>(["WEIGHTED_AVG_SHARES", "ENDING_SHARES"]);

const CORE_BDC_KEYS = new Set<BdcKey>([
  "BEG_PORTFOLIO_FV",
  "GROSS_FUNDINGS",
  "END_PORTFOLIO_FV",
  "END_PORTFOLIO_COST",
  "FV_TO_COST_PCT",
  "PIK_INT_INC",
  "PIK_SHARE_PCT",
  "TOTAL_INV_INC",
  "NII",
  "NII_PER_SHARE",
  "DIV_COVERAGE_PCT",
  "NON_ACCRUAL_COST",
  "NON_ACCRUAL_COST_PCT",
  "NON_ACCRUAL_FV",
  "NON_ACCRUAL_FV_PCT",
  "ASSET_COVERAGE_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedBdcRow;
  sectionMoneyScale: number;
  sectionShareScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonBdcSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitBdcBanner =
    /\b(?:ares\s+capital|\barcc\b|blue\s+owl|\bobdc\b|blackstone\s+secured|\bbxsl\b|fs\s+kkr|\bfsk\b|main\s+street\s+capital|golub\s+capital|\bgbdc\b|sixth\s+street|\btslx\b|hercules\s+capital|\bhtgc\b|oaktree\s+specialty|apollo\s+debt|private\s+credit|direct\s+lending|\bbdc\b|business\s+development\s+compan|1940\s+act)\b/i.test(
      combined,
    );
  // RT79-02: Restrict BDC-exclusive keys strictly to genuinely BDC-specific signals (NOT generic NII/Total Inv Inc/Non-Accrual that appear on Banks, PE/VC, Insurance, mREITs, CEFs!)
  const hasTrueBdcKey = rows.some((r) =>
    ["PIK_INT_INC", "PIK_SHARE_PCT", "ASSET_COVERAGE_PCT", "FV_TO_COST_PCT"].includes(r.classified.key),
  );
  // Strictly reject PE/VC/Hedge Fund LP Waterfall (TVPI/DPI/MOIC/Carried Interest), Banks (CET1/NIM/Net Interest Income), Consumer Cards (30+ DPD/MDR), REITs/mREITs (FFO/AFFO), Closed-End Equity Funds (CEF), Data Centers (MW/PUE), Insurance (Combined Ratio/CSM), etc.
  const isStrictOtherSector =
    /\b(?:tvpi\b|dpi\b|rvpi\b|moic\b|carried\s+interest|gp\s+catch[- ]?up|preferred\s+return\s+hurdle|cet1\b|basel\s*iii|lcr\b|nsfr\b|net\s+interest\s+income|net\s+interest\s+margin|\bnim\b|closed[- ]end\s+(?:equity\s+)?fund|\bcef\b|mortgage\s+reit|\bmreit\b|merchant\s+discount\s+rate|\bmdr\b|30\+?\s*dpd|pue\b|critical\s+it\s+load|colocation|same[- ]store\s+noi|\bffo\b|\baffo\b|contractual\s+service\s+margin|combined\s+ratio|wafer\s+asp|prasm\b|revpar\b|medical\s+loss\s+ratio|title\s*iv|tipping\s+fee|landfill|crack\s+spread|compute\s+credits?|crpo\b)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector && !hasExplicitBdcBanner) return true;
  if (!hasExplicitBdcBanner && !hasTrueBdcKey) return true;
  const hasAnyCore = rows.some((r) => CORE_BDC_KEYS.has(r.classified.key));
  if (!hasAnyCore) return true;
  return false;
}

export function runPrivateCreditBdcAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: BdcAuditOptions,
): BdcAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: BdcAuditCheck[] = [];
  const schedule: BdcPeriodSchedule[] = [];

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
        standardLabel: "Institutional Private Credit, 1940 Act BDC & Direct Lending Economics",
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
    const baseShareScale =
      inferShareScaleFromText(bannerText) ?? (baseMoneyScale === 1e6 ? 1e6 : baseMoneyScale === 1e3 ? 1e3 : 1);
    const sheetCcy = userCcy ?? inferCurrencyFromText(bannerText);

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabelList: string[] = [];
    let currentSectionMoneyScale = baseMoneyScale;
    let currentSectionShareScale = baseShareScale;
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
        const secSh = inferShareScaleFromText(label);
        if (secSh !== undefined) currentSectionShareScale = secSh;
        const secCcy = !userCcy ? inferCurrencyFromText(label) : undefined;
        if (secCcy) currentSectionCcy = secCcy;
        continue;
      }

      numericDataLabelList.push(label);
      const classified = classifyBdcRow(label);
      if (classified) {
        extractedRows.push({
          row: r,
          label,
          classified,
          sectionMoneyScale: currentSectionMoneyScale,
          sectionShareScale: currentSectionShareScale,
          sectionCcy: currentSectionCcy,
        });
      }
    }

    if (extractedRows.length === 0) continue;
    if (isNonBdcSheet(sheet.name, bannerText, extractedRows, numericDataLabelList.join(" "))) continue;

    // Consensus currency detection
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

    // RT79-03: Separate sub-100% voting (PIK %, Non-Accrual %) from >100%-capable ratios (AssetCov, DivCov, FV/Cost), close (1.0, 1.5] dead zone, and exclude x-multiples!
    let subWholePctVotes = 0;
    let subDecPctVotes = 0;
    for (const pc of periodCols) {
      for (const er of extractedRows) {
        if (!SUB_100_PCT_KEYS.has(er.classified.key)) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || parsed.hadMultipleX || /\bbps\b/i.test(er.label)) continue;
        const av = Math.abs(parsed.value);
        if (av > 1.0 && av <= 100) subWholePctVotes += 1;
        else if (av > 0 && av <= 0.5) subDecPctVotes += 1;
      }
    }
    const sub100UsesWholePct = subWholePctVotes > 0 && subWholePctVotes >= subDecPctVotes;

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

    const priorEndFvBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: BdcCellRef; scale: number; ccy: string }>();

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
        ref: BdcCellRef;
        priority: number;
        scale: number;
        ccy: string;
        isNonGaap?: boolean;
      }

      const vals = new Map<BdcKey, ValEntry>();
      const errKeys = new Map<BdcKey, { code: string; ref: BdcCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: BdcCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) {
            v = v / 10000;
          } else if (parsed.hadPercentSign) {
            v = v / 100;
          } else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell)) {
            if (SUB_100_PCT_KEYS.has(key)) {
              if (sub100UsesWholePct) v = v / 100;
            } else if (key === "FV_TO_COST_PCT") {
              if (Math.abs(v) > 5) v = v / 100;
            } else {
              // ASSET_COVERAGE_PCT & DIV_COVERAGE_PCT: >10 unambiguously whole-percent points (e.g. 185 -> 1.85, 115 -> 1.15)
              if (Math.abs(v) > 10) v = v / 100;
            }
          }
        } else if (MONEY_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? er.sectionMoneyScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        } else if (SHARE_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowSh = inferShareScaleFromText(er.label);
            usedScale = rowSh ?? er.sectionShareScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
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
            isNonGaap: er.classified.isNonGaap,
          });
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set(
        [...vals.entries()]
          .filter(([k]) => MONEY_KEYS.has(k) || k === "NII_PER_SHARE" || k === "DIV_PER_SHARE" || k === "NAV_PER_SHARE")
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: BdcCheckUnit,
        status: BdcCheckStatus,
        detail: string,
        refs: BdcCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `BDC-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: BdcCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy).filter(Boolean));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "BDC_CURRENCY_MISMATCH",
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
          `BDC_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const begFvE = vals.get("BEG_PORTFOLIO_FV");
      const fundE = vals.get("GROSS_FUNDINGS");
      const exitsE = vals.get("EXITS_REPAYMENTS");
      const combinedGainE = vals.get("NET_GAIN_LOSS");
      const realizedGainE = vals.get("REALIZED_GAIN_LOSS");
      const unrealizedGainE = vals.get("UNREALIZED_GAIN_LOSS");
      const gainParts = combinedGainE ? [combinedGainE] : [realizedGainE, unrealizedGainE].filter((x): x is ValEntry => Boolean(x));
      const gainE: ValEntry | undefined = combinedGainE
        ? combinedGainE
        : gainParts.length > 0
          ? {
              value: gainParts.reduce((s, e) => s + e.value, 0),
              ref: gainParts[0]!.ref,
              priority: gainParts[0]!.priority,
              scale: Math.max(...gainParts.map((e) => e.scale)),
              ccy: gainParts[0]!.ccy,
            }
          : undefined;
      const endFvE = vals.get("END_PORTFOLIO_FV");
      const endCostE = vals.get("END_PORTFOLIO_COST");
      const fvCostPctE = vals.get("FV_TO_COST_PCT");
      const cashIntE = vals.get("CASH_INT_INC");
      const pikIntE = vals.get("PIK_INT_INC");
      const totalIntIncE = vals.get("TOTAL_INT_INC");
      const combinedDivFeeE = vals.get("DIV_FEE_INC");
      const dividendIncE = vals.get("DIVIDEND_INC");
      const feeOtherIncE = vals.get("FEE_OTHER_INC");
      const divFeeParts = combinedDivFeeE ? [combinedDivFeeE] : [dividendIncE, feeOtherIncE].filter((x): x is ValEntry => Boolean(x));
      const divFeeE: ValEntry | undefined = combinedDivFeeE
        ? combinedDivFeeE
        : divFeeParts.length > 0
          ? {
              value: divFeeParts.reduce((s, e) => s + e.value, 0),
              ref: divFeeParts[0]!.ref,
              priority: divFeeParts[0]!.priority,
              scale: Math.max(...divFeeParts.map((e) => e.scale)),
              ccy: divFeeParts[0]!.ccy,
            }
          : undefined;
      const totalIncE = vals.get("TOTAL_INV_INC");
      const pikPctE = vals.get("PIK_SHARE_PCT");
      const intExpE = vals.get("INT_FINANCING_EXP");
      const combinedMgmtFeeE = vals.get("MGMT_INCENTIVE_FEES");
      const baseMgmtFeeE = vals.get("BASE_MGMT_FEES");
      const incIncentiveFeeE = vals.get("INCOME_INCENTIVE_FEES");
      const capGainIncentiveFeeE = vals.get("CAP_GAINS_INCENTIVE_FEES");
      const mgmtFeeParts = combinedMgmtFeeE
        ? [combinedMgmtFeeE]
        : [baseMgmtFeeE, incIncentiveFeeE, capGainIncentiveFeeE].filter((x): x is ValEntry => Boolean(x));
      const adminFeeE = vals.get("ADMIN_FEES");
      const exciseTaxE = vals.get("EXCISE_TAX_EXP");
      const rawOtherOpexE = vals.get("OTHER_OPEX");
      const otherOpexParts = [adminFeeE, rawOtherOpexE, exciseTaxE].filter((x): x is ValEntry => Boolean(x));
      const totalOpexE = vals.get("TOTAL_OPEX");
      const niiE = vals.get("NII");
      const waSharesE = vals.get("WEIGHTED_AVG_SHARES");
      const endSharesE = vals.get("ENDING_SHARES");
      const niiPsE = vals.get("NII_PER_SHARE");
      const divPsE = vals.get("DIV_PER_SHARE");
      const divCovE = vals.get("DIV_COVERAGE_PCT");
      const totalNavE = vals.get("TOTAL_NAV");
      const navPsE = vals.get("NAV_PER_SHARE");
      const naCostE = vals.get("NON_ACCRUAL_COST");
      const naCostPctE = vals.get("NON_ACCRUAL_COST_PCT");
      const naFvE = vals.get("NON_ACCRUAL_FV");
      const naFvPctE = vals.get("NON_ACCRUAL_FV_PCT");
      const debtE = vals.get("TOTAL_DEBT");
      const dteE = vals.get("DEBT_TO_EQUITY");
      const assetCovE = vals.get("ASSET_COVERAGE_PCT");

      // RT79-07: Determine signed expense convention per period so negative fee waivers / capital-gains fee reversals credit NII instead of being Math.abs-flipped!
      const detailedExpParts: ValEntry[] = [
        ...(intExpE ? [intExpE] : []),
        ...mgmtFeeParts,
        ...otherOpexParts,
      ];
      const useTotalOpexSummary = Boolean(totalOpexE && detailedExpParts.length === 0);
      const activeExpParts: ValEntry[] = useTotalOpexSummary ? [totalOpexE!] : detailedExpParts;
      const nonZeroExpVals = activeExpParts.map((e) => e.value).filter((v) => v !== 0);
      const expenseSignMode: "POSITIVE" | "NEGATIVE" =
        nonZeroExpVals.length > 0 && nonZeroExpVals.every((v) => v < 0) ? "NEGATIVE" : "POSITIVE";
      const toSignedExpense = (v: number): number => (expenseSignMode === "NEGATIVE" ? -v : v);
      const mgmtFeeE: ValEntry | undefined = combinedMgmtFeeE
        ? { ...combinedMgmtFeeE, value: toSignedExpense(combinedMgmtFeeE.value) }
        : mgmtFeeParts.length > 0
          ? {
              value: mgmtFeeParts.reduce((s, e) => s + toSignedExpense(e.value), 0),
              ref: mgmtFeeParts[0]!.ref,
              priority: mgmtFeeParts[0]!.priority,
              scale: Math.max(...mgmtFeeParts.map((e) => e.scale)),
              ccy: mgmtFeeParts[0]!.ccy,
            }
          : undefined;
      const otherOpexE: ValEntry | undefined =
        otherOpexParts.length > 0
          ? {
              value: otherOpexParts.reduce((s, e) => s + toSignedExpense(e.value), 0),
              ref: otherOpexParts[0]!.ref,
              priority: otherOpexParts[0]!.priority,
              scale: Math.max(...otherOpexParts.map((e) => e.scale)),
              ccy: otherOpexParts[0]!.ccy,
            }
          : undefined;
      const effectiveTotalExpenses =
        activeExpParts.length > 0 ? activeExpParts.reduce((s, e) => s + toSignedExpense(e.value), 0) : undefined;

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
      let begFvInv = false;
      let fundInv = false;
      let endFvInv = false;
      let endCostInv = false;
      let totalIncInv = false;
      let pikInv = false;
      let pikPctInv = false;
      let waShInv = false;
      let endShInv = false;
      let divPsInv = false;
      let navInv = false;
      let naCostInv = false;
      let naCostPctInv = false;
      let naFvInv = false;
      let naFvPctInv = false;
      let debtInv = false;
      let dteInv = false;
      let assetCovInv = false;

      if (begFvE && begFvE.value < 0) {
        begFvInv = true;
        pushCheck("BDC_BEG_FV_DOMAIN_ERR", `Negative Beginning Portfolio FV (${pc.label})`, ">= 0", begFvE.value, "CURRENCY", "FAIL", `Beginning Portfolio Fair Value (${formatBdcMoney(begFvE.value, begFvE.ccy)}) cannot be negative.`, [begFvE.ref], undefined, begFvE.ccy);
      }
      if (fundE && fundE.value < 0) {
        fundInv = true;
        pushCheck("BDC_FUNDINGS_DOMAIN_ERR", `Negative Gross Fundings (${pc.label})`, ">= 0", fundE.value, "CURRENCY", "FAIL", `Gross Investment Fundings (${formatBdcMoney(fundE.value, fundE.ccy)}) cannot be negative.`, [fundE.ref], undefined, fundE.ccy);
      }
      if (endFvE && endFvE.value <= 0) {
        endFvInv = true;
        pushCheck("BDC_END_FV_DOMAIN_ERR", `Non-Positive Ending Portfolio FV (${pc.label})`, "> 0", endFvE.value, "CURRENCY", "FAIL", `Ending Portfolio Fair Value (${formatBdcMoney(endFvE.value, endFvE.ccy)}) must be positive.`, [endFvE.ref], undefined, endFvE.ccy);
      }
      if (endCostE && endCostE.value <= 0) {
        endCostInv = true;
        pushCheck("BDC_END_COST_DOMAIN_ERR", `Non-Positive Portfolio Amortized Cost (${pc.label})`, "> 0", endCostE.value, "CURRENCY", "FAIL", `Portfolio Amortized Cost (${formatBdcMoney(endCostE.value, endCostE.ccy)}) must be positive.`, [endCostE.ref], undefined, endCostE.ccy);
      }
      if (totalIncE && totalIncE.value <= 0) {
        totalIncInv = true;
        pushCheck("BDC_TOTAL_INC_DOMAIN_ERR", `Non-Positive Total Investment Income (${pc.label})`, "> 0", totalIncE.value, "CURRENCY", "FAIL", `Total Investment Income (${formatBdcMoney(totalIncE.value, totalIncE.ccy)}) must be positive.`, [totalIncE.ref], undefined, totalIncE.ccy);
      }
      if (pikIntE && pikIntE.value < 0) {
        pikInv = true;
        pushCheck("BDC_PIK_DOMAIN_ERR", `Negative PIK Interest Income (${pc.label})`, ">= 0", pikIntE.value, "CURRENCY", "FAIL", `PIK Interest Income (${formatBdcMoney(pikIntE.value, pikIntE.ccy)}) cannot be negative.`, [pikIntE.ref], undefined, pikIntE.ccy);
      }
      if (pikPctE && (pikPctE.value < 0 || pikPctE.value > 1.0)) {
        pikPctInv = true;
        pushCheck("BDC_PIK_PCT_DOMAIN_ERR", `PIK Share Out of Bounds (${pc.label})`, "0.00% .. 100.00%", pikPctE.value, "PERCENT", "FAIL", `PIK Income Share (${(pikPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [pikPctE.ref]);
      }
      if (waSharesE && waSharesE.value <= 0) {
        waShInv = true;
        pushCheck("BDC_WA_SHARES_DOMAIN_ERR", `Non-Positive Weighted Avg Shares (${pc.label})`, "> 0", waSharesE.value, "MULTIPLE", "FAIL", `Weighted Average Diluted Shares must be positive.`, [waSharesE.ref]);
      }
      if (endSharesE && endSharesE.value <= 0) {
        endShInv = true;
        pushCheck("BDC_END_SHARES_DOMAIN_ERR", `Non-Positive Ending Shares (${pc.label})`, "> 0", endSharesE.value, "MULTIPLE", "FAIL", `Ending Common Shares Outstanding must be positive.`, [endSharesE.ref]);
      }
      if (divPsE && divPsE.value < 0) {
        divPsInv = true;
        pushCheck("BDC_DIV_PS_DOMAIN_ERR", `Negative Dividends per Share (${pc.label})`, ">= 0", divPsE.value, "PER_SHARE", "FAIL", `Dividends Declared per Share (${formatBdcPerShare(divPsE.value, divPsE.ccy)}) cannot be negative.`, [divPsE.ref], undefined, divPsE.ccy);
      }
      if (totalNavE && totalNavE.value <= 0) {
        navInv = true;
        pushCheck("BDC_NAV_DOMAIN_ERR", `Non-Positive Total Net Assets / NAV (${pc.label})`, "> 0", totalNavE.value, "CURRENCY", "FAIL", `Total Net Assets / NAV (${formatBdcMoney(totalNavE.value, totalNavE.ccy)}) must be positive.`, [totalNavE.ref], undefined, totalNavE.ccy);
      }
      if (naCostE && naCostE.value < 0) {
        naCostInv = true;
        pushCheck("BDC_NA_COST_DOMAIN_ERR", `Negative Non-Accrual Loans at Cost (${pc.label})`, ">= 0", naCostE.value, "CURRENCY", "FAIL", `Non-Accrual Loans at Cost (${formatBdcMoney(naCostE.value, naCostE.ccy)}) cannot be negative.`, [naCostE.ref], undefined, naCostE.ccy);
      }
      if (naCostE && !naCostInv && endCostE && !endCostInv && naCostE.ccy === endCostE.ccy && naCostE.value > endCostE.value * 1.0001) {
        naCostInv = true;
        pushCheck("BDC_NA_EXCEEDS_COST_ERR", `Non-Accrual Loans Exceed Portfolio Cost (${pc.label})`, `<= ${formatBdcMoney(endCostE.value, endCostE.ccy)}`, naCostE.value, "CURRENCY", "FAIL", `Non-Accrual Loans at Cost exceed Total Portfolio Amortized Cost.`, [naCostE.ref, endCostE.ref], undefined, endCostE.ccy);
      }
      if (naCostPctE && (naCostPctE.value < 0 || naCostPctE.value > 1.0)) {
        naCostPctInv = true;
        pushCheck("BDC_NA_COST_PCT_DOMAIN_ERR", `Non-Accrual % (Cost) Out of Bounds (${pc.label})`, "0.00% .. 100.00%", naCostPctE.value, "PERCENT", "FAIL", `Non-Accrual % at Cost (${(naCostPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [naCostPctE.ref]);
      }
      if (naFvE && naFvE.value < 0) {
        naFvInv = true;
        pushCheck("BDC_NA_FV_DOMAIN_ERR", `Negative Non-Accrual Loans at FV (${pc.label})`, ">= 0", naFvE.value, "CURRENCY", "FAIL", `Non-Accrual Loans at Fair Value (${formatBdcMoney(naFvE.value, naFvE.ccy)}) cannot be negative.`, [naFvE.ref], undefined, naFvE.ccy);
      }
      if (naFvE && !naFvInv && endFvE && !endFvInv && naFvE.ccy === endFvE.ccy && naFvE.value > endFvE.value * 1.0001) {
        naFvInv = true;
        pushCheck("BDC_NA_EXCEEDS_FV_ERR", `Non-Accrual Loans Exceed Portfolio FV (${pc.label})`, `<= ${formatBdcMoney(endFvE.value, endFvE.ccy)}`, naFvE.value, "CURRENCY", "FAIL", `Non-Accrual Loans at FV exceed Total Portfolio Fair Value.`, [naFvE.ref, endFvE.ref], undefined, endFvE.ccy);
      }
      if (naFvPctE && (naFvPctE.value < 0 || naFvPctE.value > 1.0)) {
        naFvPctInv = true;
        pushCheck("BDC_NA_FV_PCT_DOMAIN_ERR", `Non-Accrual % (FV) Out of Bounds (${pc.label})`, "0.00% .. 100.00%", naFvPctE.value, "PERCENT", "FAIL", `Non-Accrual % at Fair Value (${(naFvPctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [naFvPctE.ref]);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("BDC_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt (${formatBdcMoney(debtE.value, debtE.ccy)}) cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (dteE && dteE.value < 0) {
        dteInv = true;
        pushCheck("BDC_DTE_DOMAIN_ERR", `Negative Debt-to-Equity (${pc.label})`, ">= 0.00x", dteE.value, "MULTIPLE", "FAIL", `Debt-to-Equity (${dteE.value.toFixed(2)}x) cannot be negative.`, [dteE.ref]);
      }
      if (assetCovE && assetCovE.value < 1.0) {
        assetCovInv = true;
        pushCheck("BDC_ASSET_COV_DOMAIN_ERR", `1940 Act Asset Coverage Below 100% (${pc.label})`, ">= 150.00%", assetCovE.value, "PERCENT", "FAIL", `1940 Act Asset Coverage (${(assetCovE.value * 100).toFixed(1)}%) is below 100% (insolvent / statutory breach).`, [assetCovE.ref]);
      }

      // 1. Portfolio Fair Value Rollforward Proof
      if (begFvE && !begFvInv && fundE && !fundInv && exitsE && endFvE && !endFvInv) {
        const rollEntries = [begFvE, fundE, exitsE, ...gainParts, endFvE];
        if (!hasCurrencyMismatch("Portfolio Fair Value Rollforward", "CURRENCY", rollEntries)) {
          const expEndFv = begFvE.value + fundE.value - Math.abs(exitsE.value) + (gainE?.value ?? 0);
          const diff = endFvE.value - expEndFv;
          const tol = localMoneyTol(...rollEntries);
          if (!gainE && Math.abs(diff) > tol) {
            // RT79-15: Do not silently assume $0 realized/unrealized gains when omitted and variance is non-zero
            warnings.push(
              `[${sheet.name} ${pc.label}] Skipped Portfolio FV Rollforward proof: Net Realized/Unrealized Gains (Losses) row is missing (implied gain/loss = ${formatBdcMoney(diff, endFvE.ccy)}).`,
            );
          } else {
            const refs: BdcCellRef[] = [begFvE.ref, fundE.ref, exitsE.ref, ...gainParts.map((g) => g.ref), endFvE.ref];
            pushCheck(
              "BDC_PORTFOLIO_ROLLFORWARD_PROOF",
              `Investment Portfolio Fair Value Rollforward Proof (${pc.label})`,
              expEndFv,
              endFvE.value,
              "CURRENCY",
              Math.abs(diff) <= tol ? "PASS" : "FAIL",
              `Beg FV (${formatBdcMoney(begFvE.value, endFvE.ccy)}) + Fundings (${formatBdcMoney(fundE.value, endFvE.ccy)}) − Exits/Repayments (${formatBdcMoney(Math.abs(exitsE.value), endFvE.ccy)})${gainE ? ` + Net Gain/(Loss) (${formatBdcMoney(gainE.value, endFvE.ccy)})` : ""} = ${formatBdcMoney(expEndFv, endFvE.ccy)} vs Ending FV ${formatBdcMoney(endFvE.value, endFvE.ccy)}.`,
              refs,
              diff,
              endFvE.ccy,
            );
          }
        }
      }

      // 2. Series-Grouped Portfolio Carryforward Proof
      const seriesKey = pInfo.kind;
      const priorFv = priorEndFvBySeries.get(seriesKey);
      if (begFvE && !begFvInv && priorFv && areConsecutivePeriods(priorFv.pInfo, pInfo)) {
        if (priorFv.ccy !== begFvE.ccy) {
          pushCheck(
            "BDC_CURRENCY_MISMATCH",
            `Portfolio Carryforward Cross-Currency Mismatch (${priorFv.period} -> ${pc.label})`,
            "Single consistent currency",
            `${priorFv.ccy} vs ${begFvE.ccy}`,
            "CURRENCY",
            "FAIL",
            `Cannot reconcile Portfolio Carryforward across mismatched currencies (${priorFv.ccy} vs ${begFvE.ccy}).`,
            [priorFv.ref, begFvE.ref],
          );
        } else {
          const diff = begFvE.value - priorFv.val;
          const tol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, Math.max(priorFv.scale, begFvE.scale) * 0.015);
          pushCheck(
            "BDC_PORTFOLIO_CARRYFORWARD_PROOF",
            `Portfolio Fair Value Carryforward (${priorFv.period} -> ${pc.label})`,
            priorFv.val,
            begFvE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${priorFv.period} Ending FV (${formatBdcMoney(priorFv.val, begFvE.ccy)}) vs ${pc.label} Beginning FV (${formatBdcMoney(begFvE.value, begFvE.ccy)}).`,
            [priorFv.ref, begFvE.ref],
            diff,
            begFvE.ccy,
          );
        }
      }
      if (endFvE && !endFvInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndFvBySeries.set(seriesKey, { period: pc.label, pInfo, val: endFvE.value, ref: endFvE.ref, scale: endFvE.scale, ccy: endFvE.ccy });
      }

      // 3. Portfolio Fair Value % of Amortized Cost Proof
      if (endFvE && !endFvInv && endCostE && !endCostInv && fvCostPctE) {
        if (!hasCurrencyMismatch("Portfolio FV / Cost", "PERCENT", [endFvE, endCostE])) {
          const expMark = endFvE.value / endCostE.value;
          const diff = fvCostPctE.value - expMark;
          pushCheck(
            "BDC_FV_TO_COST_PROOF",
            `Portfolio Fair Value % of Amortized Cost Proof (${pc.label})`,
            expMark,
            fvCostPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Portfolio FV (${formatBdcMoney(endFvE.value, endFvE.ccy)}) / Amortized Cost (${formatBdcMoney(endCostE.value, endCostE.ccy)}) = ${(expMark * 100).toFixed(2)}% vs reported ${(fvCostPctE.value * 100).toFixed(2)}%.`,
            [endFvE.ref, endCostE.ref, fvCostPctE.ref],
            diff,
            endFvE.ccy,
          );
        }
      }

      // 4. Total Investment Income Mix Bridge (Cash Interest + PIK Interest + Dividend/Fee Income = Total Investment Income; or Total Interest + Div/Fee)
      if (cashIntE && pikIntE && !pikInv && totalIncE && !totalIncInv) {
        const incEntries = [cashIntE, pikIntE, ...divFeeParts, totalIncE];
        if (!hasCurrencyMismatch("Total Investment Income Mix", "CURRENCY", incEntries)) {
          const expInc = cashIntE.value + pikIntE.value + (divFeeE?.value ?? 0);
          const diff = totalIncE.value - expInc;
          const tol = localMoneyTol(...incEntries);
          const refs: BdcCellRef[] = [cashIntE.ref, pikIntE.ref, ...divFeeParts.map((d) => d.ref), totalIncE.ref];
          pushCheck(
            "BDC_INCOME_MIX_PROOF",
            `Total Investment Income Mix (Cash + PIK + Div/Fee) Proof (${pc.label})`,
            expInc,
            totalIncE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Cash Interest (${formatBdcMoney(cashIntE.value, totalIncE.ccy)}) + PIK (${formatBdcMoney(pikIntE.value, totalIncE.ccy)})${divFeeE ? ` + Div/Fee (${formatBdcMoney(divFeeE.value, totalIncE.ccy)})` : ""} = ${formatBdcMoney(expInc, totalIncE.ccy)} vs Total Investment Income ${formatBdcMoney(totalIncE.value, totalIncE.ccy)}.`,
            refs,
            diff,
            totalIncE.ccy,
          );
        }
      } else if (totalIntIncE && divFeeE && totalIncE && !totalIncInv) {
        const incEntries = [totalIntIncE, ...divFeeParts, totalIncE];
        if (!hasCurrencyMismatch("Total Investment Income Mix", "CURRENCY", incEntries)) {
          const expInc = totalIntIncE.value + divFeeE.value;
          const diff = totalIncE.value - expInc;
          const tol = localMoneyTol(...incEntries);
          const refs: BdcCellRef[] = [totalIntIncE.ref, ...divFeeParts.map((d) => d.ref), totalIncE.ref];
          pushCheck(
            "BDC_INCOME_MIX_PROOF",
            `Total Investment Income Mix (Interest + Div/Fee) Proof (${pc.label})`,
            expInc,
            totalIncE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Interest (${formatBdcMoney(totalIntIncE.value, totalIncE.ccy)}) + Div/Fee (${formatBdcMoney(divFeeE.value, totalIncE.ccy)}) = ${formatBdcMoney(expInc, totalIncE.ccy)} vs Total Investment Income ${formatBdcMoney(totalIncE.value, totalIncE.ccy)}.`,
            refs,
            diff,
            totalIncE.ccy,
          );
        }
      }

      // 5. PIK Income Share % of Total Investment Income Proof
      if (pikIntE && !pikInv && totalIncE && !totalIncInv && pikPctE && !pikPctInv) {
        if (!hasCurrencyMismatch("PIK Income Share", "PERCENT", [pikIntE, totalIncE])) {
          const expPik = pikIntE.value / totalIncE.value;
          const diff = pikPctE.value - expPik;
          pushCheck(
            "BDC_PIK_PCT_PROOF",
            `PIK Interest Income (% of Total Investment Income) Proof (${pc.label})`,
            expPik,
            pikPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `PIK Interest (${formatBdcMoney(pikIntE.value, totalIncE.ccy)}) / Total Investment Income (${formatBdcMoney(totalIncE.value, totalIncE.ccy)}) = ${(expPik * 100).toFixed(2)}% vs reported ${(pikPctE.value * 100).toFixed(2)}%.`,
            [pikIntE.ref, totalIncE.ref, pikPctE.ref],
            diff,
            totalIncE.ccy,
          );
        }
      }

      // 6. Net Investment Income (NII) Bridge Proof — RT79-01, RT79-07 & RT79-15
      if (totalIncE && !totalIncInv && niiE && activeExpParts.length > 0 && effectiveTotalExpenses !== undefined) {
        const niiEntries = [totalIncE, ...activeExpParts, niiE];
        if (!hasCurrencyMismatch("Net Investment Income Bridge", "CURRENCY", niiEntries)) {
          if (niiE.isNonGaap) {
            warnings.push(
              `[${sheet.name} ${pc.label}] Non-GAAP/Core NII row ("${niiE.ref.label ?? "NII"}") bridged against GAAP investment income & operating expense lines; verify non-GAAP adjustments.`,
            );
          }
          const expNii = totalIncE.value - effectiveTotalExpenses;
          const diff = niiE.value - expNii;
          const tol = localMoneyTol(...niiEntries);
          const refs: BdcCellRef[] = [totalIncE.ref, ...activeExpParts.map((e) => e.ref), niiE.ref];
          const expDetail = useTotalOpexSummary
            ? ` − Total Expenses (${formatBdcMoney(effectiveTotalExpenses, totalIncE.ccy)})`
            : `${intExpE ? ` − Interest (${formatBdcMoney(toSignedExpense(intExpE.value), totalIncE.ccy)})` : ""}${mgmtFeeE ? ` − Mgmt/Incentive Fees (${formatBdcMoney(mgmtFeeE.value, totalIncE.ccy)})` : ""}${otherOpexE ? ` − Other OpEx (${formatBdcMoney(otherOpexE.value, totalIncE.ccy)})` : ""}`;
          pushCheck(
            "BDC_NII_BRIDGE_PROOF",
            `Net Investment Income (NII) Bridge Proof (${pc.label})`,
            expNii,
            niiE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Investment Income (${formatBdcMoney(totalIncE.value, totalIncE.ccy)})${expDetail} = ${formatBdcMoney(expNii, totalIncE.ccy)} vs reported NII ${formatBdcMoney(niiE.value, totalIncE.ccy)}.`,
            refs,
            diff,
            totalIncE.ccy,
          );
        }
      }

      // 7. NII per Diluted Share Proof
      const niiDenomSh = waSharesE && !waShInv ? waSharesE : endSharesE && !endShInv ? endSharesE : undefined;
      if (niiE && niiDenomSh && niiPsE) {
        if (!hasCurrencyMismatch("NII per Share", "PER_SHARE", [niiE, niiPsE])) {
          const expNiiPs = niiE.value / niiDenomSh.value;
          const diff = niiPsE.value - expNiiPs;
          const psTol = Math.max(0.015, 0.005 * Math.max(Math.abs(expNiiPs), Math.abs(niiPsE.value)));
          pushCheck(
            "BDC_NII_PS_PROOF",
            `NII per Diluted Share Proof (${pc.label})`,
            expNiiPs,
            niiPsE.value,
            "PER_SHARE",
            Math.abs(diff) <= psTol ? "PASS" : "FAIL",
            `NII (${formatBdcMoney(niiE.value, niiE.ccy)}) / Shares (${(niiDenomSh.value / 1e6).toFixed(2)}M) = ${formatBdcPerShare(expNiiPs, niiE.ccy)} vs reported ${formatBdcPerShare(niiPsE.value, niiPsE.ccy)}.`,
            [niiE.ref, niiDenomSh.ref, niiPsE.ref],
            diff,
            niiE.ccy,
          );
        }
      }

      // 8. NII Dividend Coverage Ratio Proof — RT79-10: enforce currency match between NII/sh (or NII) and Div/sh!
      const niiPsSourceEntry = niiPsE ?? (niiE && niiDenomSh ? niiE : undefined);
      const effNiiPs = niiPsE ? niiPsE.value : niiE && niiDenomSh ? niiE.value / niiDenomSh.value : undefined;
      if (effNiiPs !== undefined && niiPsSourceEntry && divPsE && !divPsInv && divPsE.value > 0 && divCovE) {
        if (!hasCurrencyMismatch("NII Dividend Coverage", "PERCENT", [niiPsSourceEntry, divPsE])) {
          const expCov = effNiiPs / divPsE.value;
          const diff = divCovE.value - expCov;
          const refs = [...(niiPsE ? [niiPsE.ref] : [niiE!.ref, niiDenomSh!.ref]), divPsE.ref, divCovE.ref];
          pushCheck(
            "BDC_DIV_COVERAGE_PROOF",
            `NII Dividend Coverage Ratio (NII/sh ÷ Div/sh) Proof (${pc.label})`,
            expCov,
            divCovE.value,
            "PERCENT",
            Math.abs(diff) <= 0.005 ? "PASS" : "FAIL",
            `NII/sh (${formatBdcPerShare(effNiiPs, divPsE.ccy)}) / Dividends/sh (${formatBdcPerShare(divPsE.value, divPsE.ccy)}) = ${(expCov * 100).toFixed(1)}% vs reported ${(divCovE.value * 100).toFixed(1)}%.`,
            refs,
            diff,
            divPsE.ccy,
          );
        }
      }

      // 9. NAV per Share Proof
      const navDenomSh = endSharesE && !endShInv ? endSharesE : waSharesE && !waShInv ? waSharesE : undefined;
      if (totalNavE && !navInv && navDenomSh && navPsE) {
        if (!hasCurrencyMismatch("NAV per Share", "PER_SHARE", [totalNavE, navPsE])) {
          const expNavPs = totalNavE.value / navDenomSh.value;
          const diff = navPsE.value - expNavPs;
          const psTol = Math.max(0.02, 0.005 * Math.max(Math.abs(expNavPs), Math.abs(navPsE.value)));
          pushCheck(
            "BDC_NAV_PS_PROOF",
            `Net Asset Value (NAV) per Share Proof (${pc.label})`,
            expNavPs,
            navPsE.value,
            "PER_SHARE",
            Math.abs(diff) <= psTol ? "PASS" : "FAIL",
            `Total NAV (${formatBdcMoney(totalNavE.value, totalNavE.ccy)}) / Ending Shares (${(navDenomSh.value / 1e6).toFixed(2)}M) = ${formatBdcPerShare(expNavPs, totalNavE.ccy)} vs reported ${formatBdcPerShare(navPsE.value, navPsE.ccy)}.`,
            [totalNavE.ref, navDenomSh.ref, navPsE.ref],
            diff,
            totalNavE.ccy,
          );
        }
      }

      // 10. Non-Accrual % at Amortized Cost Proof
      if (naCostE && !naCostInv && endCostE && !endCostInv && naCostPctE && !naCostPctInv) {
        if (!hasCurrencyMismatch("Non-Accrual % (Cost)", "PERCENT", [naCostE, endCostE])) {
          const expNaC = naCostE.value / endCostE.value;
          const diff = naCostPctE.value - expNaC;
          pushCheck(
            "BDC_NON_ACCRUAL_COST_PROOF",
            `Non-Accrual Loans (% of Portfolio at Cost) Proof (${pc.label})`,
            expNaC,
            naCostPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Non-Accrual Cost (${formatBdcMoney(naCostE.value, endCostE.ccy)}) / Portfolio Cost (${formatBdcMoney(endCostE.value, endCostE.ccy)}) = ${(expNaC * 100).toFixed(2)}% vs reported ${(naCostPctE.value * 100).toFixed(2)}%.`,
            [naCostE.ref, endCostE.ref, naCostPctE.ref],
            diff,
            endCostE.ccy,
          );
        }
      }

      // 11. Non-Accrual % at Fair Value Proof
      if (naFvE && !naFvInv && endFvE && !endFvInv && naFvPctE && !naFvPctInv) {
        if (!hasCurrencyMismatch("Non-Accrual % (Fair Value)", "PERCENT", [naFvE, endFvE])) {
          const expNaFv = naFvE.value / endFvE.value;
          const diff = naFvPctE.value - expNaFv;
          pushCheck(
            "BDC_NON_ACCRUAL_FV_PROOF",
            `Non-Accrual Loans (% of Portfolio at Fair Value) Proof (${pc.label})`,
            expNaFv,
            naFvPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Non-Accrual FV (${formatBdcMoney(naFvE.value, endFvE.ccy)}) / Portfolio FV (${formatBdcMoney(endFvE.value, endFvE.ccy)}) = ${(expNaFv * 100).toFixed(2)}% vs reported ${(naFvPctE.value * 100).toFixed(2)}%.`,
            [naFvE.ref, endFvE.ref, naFvPctE.ref],
            diff,
            endFvE.ccy,
          );
        }
      }

      // 12. Debt-to-Equity Leverage Proof
      if (debtE && !debtInv && totalNavE && !navInv && dteE && !dteInv) {
        if (!hasCurrencyMismatch("Debt-to-Equity", "MULTIPLE", [debtE, totalNavE])) {
          const expDte = debtE.value / totalNavE.value;
          const diff = dteE.value - expDte;
          pushCheck(
            "BDC_DEBT_TO_EQUITY_PROOF",
            `Regulatory Debt-to-Equity Leverage Proof (${pc.label})`,
            expDte,
            dteE.value,
            "MULTIPLE",
            Math.abs(diff) <= 0.02 ? "PASS" : "FAIL",
            `Total Debt (${formatBdcMoney(debtE.value, debtE.ccy)}) / Total NAV (${formatBdcMoney(totalNavE.value, totalNavE.ccy)}) = ${expDte.toFixed(2)}x vs reported ${dteE.value.toFixed(2)}x.`,
            [debtE.ref, totalNavE.ref, dteE.ref],
            diff,
            debtE.ccy,
          );
        }
      }

      // 13. Investment Company Act of 1940 Sec. 61(a) Statutory Asset Coverage Ratio Proof: (Total NAV + Total Debt) / Total Debt
      if (debtE && !debtInv && debtE.value > 0 && totalNavE && !navInv && assetCovE && !assetCovInv) {
        if (!hasCurrencyMismatch("1940 Act Asset Coverage", "PERCENT", [debtE, totalNavE])) {
          const expAc = (totalNavE.value + debtE.value) / debtE.value;
          const diff = assetCovE.value - expAc;
          pushCheck(
            "BDC_ASSET_COVERAGE_PROOF",
            `1940 Act Sec. 61(a) Statutory Asset Coverage Ratio Proof (${pc.label})`,
            expAc,
            assetCovE.value,
            "PERCENT",
            Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
            `(NAV ${formatBdcMoney(totalNavE.value, totalNavE.ccy)} + Debt ${formatBdcMoney(debtE.value, debtE.ccy)}) / Debt = ${(expAc * 100).toFixed(1)}% vs reported ${(assetCovE.value * 100).toFixed(1)}%.`,
            [totalNavE.ref, debtE.ref, assetCovE.ref],
            diff,
            debtE.ccy,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches — RT79-14 & RT79-16 ──
      const repPikPct = pikPctE && !pikPctInv ? pikPctE.value : undefined;
      const compPikPct =
        pikIntE && !pikInv && totalIncE && !totalIncInv && pikIntE.ccy === totalIncE.ccy
          ? pikIntE.value / totalIncE.value
          : undefined;
      const effPikPct = repPikPct ?? compPikPct;
      const watchPikPct =
        repPikPct !== undefined && compPikPct !== undefined
          ? Math.max(repPikPct, compPikPct)
          : (repPikPct ?? compPikPct);
      if (watchPikPct !== undefined && watchPikPct > 0.10) {
        const refs =
          compPikPct !== undefined && (repPikPct === undefined || compPikPct > repPikPct)
            ? [...(pikPctE && !pikPctInv ? [pikPctE.ref] : []), pikIntE!.ref, totalIncE!.ref]
            : [pikPctE!.ref];
        pushCheck(
          "BDC_WATCH_HIGH_PIK",
          `Elevated PIK (Payment-in-Kind) Income Share Watch (> 10.0%) (${pc.label})`,
          "<= 10.00%",
          watchPikPct,
          "PERCENT",
          "WARNING",
          `PIK Income (${(watchPikPct * 100).toFixed(2)}% of Total Investment Income) exceeds 10.0% — monitor borrower cash-flow stress and non-cash NII quality.`,
          refs,
        );
      }

      const repNaCostPct = naCostPctE && !naCostPctInv ? naCostPctE.value : undefined;
      const compNaCostPct =
        naCostE && !naCostInv && endCostE && !endCostInv && naCostE.ccy === endCostE.ccy
          ? naCostE.value / endCostE.value
          : undefined;
      const effNaCostPct = repNaCostPct ?? compNaCostPct;
      const watchNaCostPct =
        repNaCostPct !== undefined && compNaCostPct !== undefined
          ? Math.max(repNaCostPct, compNaCostPct)
          : (repNaCostPct ?? compNaCostPct);

      const repNaFvPct = naFvPctE && !naFvPctInv ? naFvPctE.value : undefined;
      const compNaFvPct =
        naFvE && !naFvInv && endFvE && !endFvInv && naFvE.ccy === endFvE.ccy
          ? naFvE.value / endFvE.value
          : undefined;
      const effNaFvPct = repNaFvPct ?? compNaFvPct;
      const watchNaFvPct =
        repNaFvPct !== undefined && compNaFvPct !== undefined
          ? Math.max(repNaFvPct, compNaFvPct)
          : (repNaFvPct ?? compNaFvPct);

      if ((watchNaCostPct !== undefined && watchNaCostPct > 0.03) || (watchNaFvPct !== undefined && watchNaFvPct > 0.02)) {
        const triggerCost = watchNaCostPct !== undefined && watchNaCostPct > 0.03;
        const refs = triggerCost
          ? compNaCostPct !== undefined && (repNaCostPct === undefined || compNaCostPct > repNaCostPct)
            ? [...(naCostPctE && !naCostPctInv ? [naCostPctE.ref] : []), naCostE!.ref, endCostE!.ref]
            : [naCostPctE!.ref]
          : compNaFvPct !== undefined && (repNaFvPct === undefined || compNaFvPct > repNaFvPct)
            ? [...(naFvPctE && !naFvPctInv ? [naFvPctE.ref] : []), naFvE!.ref, endFvE!.ref]
            : [naFvPctE!.ref];
        pushCheck(
          "BDC_WATCH_HIGH_NON_ACCRUAL",
          `Elevated Non-Accrual Loans Watch (> 3.0% Cost / > 2.0% FV) (${pc.label})`,
          "<= 3.00% Cost / <= 2.00% FV",
          triggerCost ? watchNaCostPct! : watchNaFvPct!,
          "PERCENT",
          "WARNING",
          `Non-accrual rate (${watchNaCostPct !== undefined ? `Cost ${(watchNaCostPct * 100).toFixed(2)}%` : ""}${watchNaCostPct !== undefined && watchNaFvPct !== undefined ? " · " : ""}${watchNaFvPct !== undefined ? `FV ${(watchNaFvPct * 100).toFixed(2)}%` : ""}) exceeds institutional threshold — inspect workout recoveries.`,
          refs,
        );
      }

      const divCovCcyOk = Boolean(niiPsSourceEntry && divPsE && niiPsSourceEntry.ccy === divPsE.ccy);
      const effDivCov =
        divCovE
          ? divCovE.value
          : effNiiPs !== undefined && divPsE && !divPsInv && divPsE.value > 0 && divCovCcyOk
            ? effNiiPs / divPsE.value
            : undefined;
      if (effDivCov !== undefined && effDivCov < 1.0 && !(divPsE && divPsE.value === 0)) {
        const refs = divCovE
          ? [divCovE.ref]
          : [...(niiPsE ? [niiPsE.ref] : [niiE!.ref, niiDenomSh!.ref]), divPsE!.ref];
        pushCheck(
          "BDC_WATCH_WEAK_DIV_COVERAGE",
          `Uncovered BDC Dividend Watch (NII Coverage < 100.0%) (${pc.label})`,
          ">= 100.00%",
          effDivCov,
          "PERCENT",
          "WARNING",
          `NII Dividend Coverage (${(effDivCov * 100).toFixed(1)}%) is below 100.0% — regular dividend exceeds cash/NII earnings (NAV erosion risk).`,
          refs,
        );
      }

      const effDte =
        dteE && !dteInv
          ? dteE.value
          : debtE && !debtInv && totalNavE && !navInv && debtE.ccy === totalNavE.ccy
            ? debtE.value / totalNavE.value
            : undefined;
      if (effDte !== undefined && effDte > 1.25) {
        const refs = dteE && !dteInv ? [dteE.ref] : [debtE!.ref, totalNavE!.ref];
        pushCheck(
          "BDC_WATCH_HIGH_LEVERAGE",
          `Elevated BDC Regulatory Debt-to-Equity Watch (> 1.25x) (${pc.label})`,
          "<= 1.25x",
          effDte,
          "MULTIPLE",
          "WARNING",
          `Regulatory Debt-to-Equity (${effDte.toFixed(2)}x) exceeds 1.25x — tightening headroom toward 1940 Act 2.0x statutory cap.`,
          refs,
        );
      }

      const effAssetCov =
        assetCovE && !assetCovInv
          ? assetCovE.value
          : debtE && !debtInv && debtE.value > 0 && totalNavE && !navInv && debtE.ccy === totalNavE.ccy
            ? (totalNavE.value + debtE.value) / debtE.value
            : undefined;
      if (effAssetCov !== undefined && effAssetCov < 1.65) {
        const refs = assetCovE && !assetCovInv ? [assetCovE.ref] : [totalNavE!.ref, debtE!.ref];
        pushCheck(
          "BDC_WATCH_LOW_ASSET_COVERAGE",
          `Thin 1940 Act Asset Coverage Cushion Watch (< 165.0%) (${pc.label})`,
          ">= 165.00%",
          effAssetCov,
          "PERCENT",
          "WARNING",
          `1940 Act Asset Coverage (${(effAssetCov * 100).toFixed(1)}%) is within 15pp of the 150.0% statutory minimum — dividend and borrowing restrictions apply below 150%.`,
          refs,
        );
      }

      const effFvToCost =
        fvCostPctE
          ? fvCostPctE.value
          : endFvE && !endFvInv && endCostE && !endCostInv && endFvE.ccy === endCostE.ccy
            ? endFvE.value / endCostE.value
            : undefined;
      const effNavPs = navPsE ? navPsE.value : totalNavE && !navInv && navDenomSh ? totalNavE.value / navDenomSh.value : undefined;

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        begPortfolioFv: begFvE?.value,
        begPortfolioFvCcy: begFvE?.ccy,
        grossFundings: fundE?.value,
        grossFundingsCcy: fundE?.ccy,
        exitsRepayments: exitsE?.value,
        exitsRepaymentsCcy: exitsE?.ccy,
        netGainLoss: gainE?.value,
        netGainLossCcy: gainE?.ccy,
        endPortfolioFv: endFvE?.value,
        endPortfolioFvCcy: endFvE?.ccy,
        endPortfolioCost: endCostE?.value,
        endPortfolioCostCcy: endCostE?.ccy,
        fvToCostPct: effFvToCost,
        cashInterestInc: cashIntE?.value,
        cashInterestIncCcy: cashIntE?.ccy,
        pikInterestInc: pikIntE?.value,
        pikInterestIncCcy: pikIntE?.ccy,
        divFeeInc: divFeeE?.value,
        divFeeIncCcy: divFeeE?.ccy,
        totalInvInc: totalIncE?.value,
        totalInvIncCcy: totalIncE?.ccy,
        pikSharePct: effPikPct,
        interestFinancingExp: intExpE ? toSignedExpense(intExpE.value) : undefined,
        interestFinancingExpCcy: intExpE?.ccy,
        mgmtIncentiveFees: mgmtFeeE?.value,
        mgmtIncentiveFeesCcy: mgmtFeeE?.ccy,
        otherOpex: otherOpexE?.value,
        otherOpexCcy: otherOpexE?.ccy,
        effectiveTotalExpenses,
        expenseSignMode,
        nii: niiE?.value,
        niiCcy: niiE?.ccy,
        weightedAvgShares: waSharesE?.value,
        endingShares: endSharesE?.value,
        niiPerShare: effNiiPs,
        niiPerShareCcy: niiPsE?.ccy ?? niiE?.ccy,
        divPerShare: divPsE?.value,
        divPerShareCcy: divPsE?.ccy,
        divCoveragePct: effDivCov,
        totalNav: totalNavE?.value,
        totalNavCcy: totalNavE?.ccy,
        navPerShare: effNavPs,
        navPerShareCcy: navPsE?.ccy ?? totalNavE?.ccy,
        nonAccrualCost: naCostE?.value,
        nonAccrualCostCcy: naCostE?.ccy,
        nonAccrualCostPct: effNaCostPct,
        nonAccrualFv: naFvE?.value,
        nonAccrualFvCcy: naFvE?.ccy,
        nonAccrualFvPct: effNaFvPct,
        totalDebt: debtE?.value,
        totalDebtCcy: debtE?.ccy,
        debtToEquity: effDte,
        assetCoveragePct: effAssetCov,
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

  const overallStatus: BdcAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatestRow = <K extends keyof BdcPeriodSchedule>(k: K): BdcPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const fvRow = pickLatestRow("endPortfolioFv");
  const incRow = pickLatestRow("totalInvInc");
  const niiPsRow = pickLatestRow("niiPerShare");
  const navPsRow = pickLatestRow("navPerShare");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Private Credit, 1940 Act BDC & Direct Lending Economics",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestPortfolioFv: fvRow?.endPortfolioFv,
      latestPortfolioFvCurrency: fvRow?.endPortfolioFvCcy ?? fvRow?.currency,
      latestFvToCostPct: pickLatestRow("fvToCostPct")?.fvToCostPct,
      latestTotalInvInc: incRow?.totalInvInc,
      latestTotalInvIncCurrency: incRow?.totalInvIncCcy ?? incRow?.currency,
      latestPikSharePct: pickLatestRow("pikSharePct")?.pikSharePct,
      latestNiiPerShare: niiPsRow?.niiPerShare,
      latestNiiPerShareCurrency: niiPsRow?.niiPerShareCcy ?? niiPsRow?.currency,
      latestDivCoveragePct: pickLatestRow("divCoveragePct")?.divCoveragePct,
      latestNavPerShare: navPsRow?.navPerShare,
      latestNavPerShareCurrency: navPsRow?.navPerShareCcy ?? navPsRow?.currency,
      latestNonAccrualCostPct: pickLatestRow("nonAccrualCostPct")?.nonAccrualCostPct,
      latestNonAccrualFvPct: pickLatestRow("nonAccrualFvPct")?.nonAccrualFvPct,
      latestDebtToEquity: pickLatestRow("debtToEquity")?.debtToEquity,
      latestAssetCoveragePct: pickLatestRow("assetCoveragePct")?.assetCoveragePct,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildPrivateCreditBdcAuditMemoMarkdown(
  report: BdcAuditReport,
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
  const fmtVal = (v: number | string, u: BdcCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "PER_SHARE") return formatBdcPerShare(v, ccy);
    return formatBdcMoney(v, ccy);
  };
  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Private Credit, 1940 Act BDC & Direct Lending Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestPortfolioFv !== undefined) lines.push(`- **Ending Portfolio Fair Value:** ${formatBdcMoney(m.latestPortfolioFv, m.latestPortfolioFvCurrency ?? mCcy)}`);
  if (m.latestFvToCostPct !== undefined) lines.push(`- **Portfolio FV / Cost Mark:** ${(m.latestFvToCostPct * 100).toFixed(2)}%`);
  if (m.latestTotalInvInc !== undefined) lines.push(`- **Total Investment Income:** ${formatBdcMoney(m.latestTotalInvInc, m.latestTotalInvIncCurrency ?? mCcy)}`);
  if (m.latestPikSharePct !== undefined) lines.push(`- **PIK Income Share:** ${(m.latestPikSharePct * 100).toFixed(2)}%`);
  if (m.latestNiiPerShare !== undefined) lines.push(`- **NII per Diluted Share:** ${formatBdcPerShare(m.latestNiiPerShare, m.latestNiiPerShareCurrency ?? mCcy)}`);
  if (m.latestDivCoveragePct !== undefined) lines.push(`- **NII Dividend Coverage:** ${(m.latestDivCoveragePct * 100).toFixed(1)}%`);
  if (m.latestNavPerShare !== undefined) lines.push(`- **NAV per Share:** ${formatBdcPerShare(m.latestNavPerShare, m.latestNavPerShareCurrency ?? mCcy)}`);
  if (m.latestNonAccrualCostPct !== undefined) lines.push(`- **Non-Accrual % (Cost):** ${(m.latestNonAccrualCostPct * 100).toFixed(2)}%`);
  if (m.latestNonAccrualFvPct !== undefined) lines.push(`- **Non-Accrual % (Fair Value):** ${(m.latestNonAccrualFvPct * 100).toFixed(2)}%`);
  if (m.latestDebtToEquity !== undefined) lines.push(`- **Regulatory Debt-to-Equity:** ${m.latestDebtToEquity.toFixed(2)}x`);
  if (m.latestAssetCoveragePct !== undefined) lines.push(`- **1940 Act Asset Coverage:** ${(m.latestAssetCoveragePct * 100).toFixed(1)}%`);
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
  lines.push("", "_Generated locally by Crossfoot (zero-upload institutional Private Credit, 1940 Act BDC & Direct Lending verifier)._");
  return lines.join("\n");
}

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";

export interface CleanEnergyCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type CleanEnergyCheckStatus = "PASS" | "WARNING" | "FAIL";
export type CleanEnergyCheckUnit = "CURRENCY" | "PERCENT" | "MULTIPLE" | "MW" | "MWH" | "HOURS" | "YEARS" | "PER_MWH";

export interface CleanEnergyAuditCheck {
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
  unit: CleanEnergyCheckUnit;
  status: CleanEnergyCheckStatus;
  detail: string;
  refs: CleanEnergyCellRef[];
}

export interface CleanEnergyPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  periodHours: number;
  // Operating Capacity & Generation Physics
  begCapacityMw?: number;
  codAdditionsMw?: number;
  retirementsMw?: number;
  endCapacityMw?: number;
  capacityFactorPct?: number;
  generationMwh?: number;
  ptcEligibleMwh?: number;
  // BESS Battery Storage
  bessPowerMw?: number;
  bessEnergyMwh?: number;
  bessDurationHours?: number;
  // PPA Revenue, Storage, RECs & IRA PTC/ITC Tax Credits
  avgPpaPricePerMwh?: number;
  avgPpaPriceCcy?: string;
  ppaEnergyRev?: number;
  ppaEnergyRevCcy?: string;
  storageCapacityRev?: number;
  storageCapacityRevCcy?: string;
  recCarbonRev?: number;
  recCarbonRevCcy?: string;
  ptcRatePerMwh?: number;
  ptcRateCcy?: string;
  ptcCredits?: number;
  ptcCreditsCcy?: string;
  itcCredits?: number;
  itcCreditsCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  // O&M, Adjusted EBITDA, CAFD, Project DSCR & Leverage
  omExpense?: number;
  omExpenseCcy?: string;
  sgaOtherOpex?: number;
  sgaOtherOpexCcy?: string;
  effectiveTotalOpex?: number;
  adjEbitda?: number;
  adjEbitdaCcy?: string;
  adjEbitdaMarginPct?: number;
  debtService?: number;
  debtServiceCcy?: string;
  maintCapex?: number;
  maintCapexCcy?: string;
  taxEquityDist?: number;
  taxEquityDistCcy?: string;
  effectiveDebtService?: number;
  effectiveMaintCapex?: number;
  effectiveTaxEqDist?: number;
  cfads?: number;
  cfadsCcy?: string;
  cafd?: number;
  cafdCcy?: string;
  distributionsPaid?: number;
  distributionsPaidCcy?: string;
  cafdPayoutPct?: number;
  projectDscr?: number;
  netDebt?: number;
  netDebtCcy?: string;
  netDebtToEbitda?: number;
  remainingPpaYears?: number;
  moneyTol: number;
}

export interface CleanEnergyAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestCapacityMw?: number;
  latestGenerationMwh?: number;
  latestCapacityFactorPct?: number;
  latestBessEnergyMwh?: number;
  latestBessDurationHours?: number;
  latestAvgPpaPrice?: number;
  latestAvgPpaPriceCurrency?: string;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestPtcCredits?: number;
  latestPtcCreditsCurrency?: string;
  latestAdjEbitda?: number;
  latestAdjEbitdaCurrency?: string;
  latestAdjEbitdaMarginPct?: number;
  latestCafd?: number;
  latestCafdCurrency?: string;
  latestCafdPayoutPct?: number;
  latestProjectDscr?: number;
  latestNetDebtToEbitda?: number;
  latestRemainingPpaYears?: number;
  latestCurrency?: string;
}

export interface CleanEnergyAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CleanEnergyAuditMetrics;
  schedule: CleanEnergyPeriodSchedule[];
  checks: CleanEnergyAuditCheck[];
  warnings: string[];
}

export interface CleanEnergyAuditOptions {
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

export function formatCleanEnergyMoney(val: number, ccy = "USD"): string {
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

export function formatCleanEnergyPrice(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  return `${sign}${sym}${abs.toFixed(2)}/MWh`;
}

export function formatCleanEnergyMw(val: number): string {
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 10000) return `${sign}${(abs / 1000).toFixed(2)} GW`;
  return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: 1 })} MW`;
}

export function formatCleanEnergyMwh(val: number): string {
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)} TWh`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)} GWh`;
  return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: 1 })} MWh`;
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
  inlinePowerToMw?: number;
  inlineEnergyToMwh?: number;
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
      .replace(/\/\s*MWh\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/[$€£¥₹₩]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1");
    // RT80-04: Parse explicit power/energy unit suffixes BEFORE money T/B/M/K suffix matching!
    let inlinePowerToMw: number | undefined;
    let inlineEnergyToMwh: number | undefined;
    if (/(?<=\d)\s*TWh\s*$/i.test(s)) {
      inlineEnergyToMwh = 1e6;
      s = s.replace(/\s*TWh\s*$/i, "");
    } else if (/(?<=\d)\s*GWh\s*$/i.test(s)) {
      inlineEnergyToMwh = 1000;
      s = s.replace(/\s*GWh\s*$/i, "");
    } else if (/(?<=\d)\s*MWh\s*$/i.test(s)) {
      inlineEnergyToMwh = 1;
      s = s.replace(/\s*MWh\s*$/i, "");
    } else if (/(?<=\d)\s*kWh\s*$/i.test(s)) {
      inlineEnergyToMwh = 0.001;
      s = s.replace(/\s*kWh\s*$/i, "");
    } else if (/(?<=\d)\s*GW\s*$/i.test(s)) {
      inlinePowerToMw = 1000;
      s = s.replace(/\s*GW\s*$/i, "");
    } else if (/(?<=\d)\s*MW\s*$/i.test(s)) {
      inlinePowerToMw = 1;
      s = s.replace(/\s*MW\s*$/i, "");
    } else if (/(?<=\d)\s*kW\s*$/i.test(s)) {
      inlinePowerToMw = 0.001;
      s = s.replace(/\s*kW\s*$/i, "");
    }
    s = s
      .replace(/(?<=\d)\s*(?:[x×]|hrs?|hours?|mins?|minutes?|mos?|months?|yrs?|years?)\s*$/i, "")
      .replace(/[,%\s]/g, "");
    let inlineScale: number | undefined;
    if (inlinePowerToMw === undefined && inlineEnergyToMwh === undefined) {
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
          inlinePowerToMw,
          inlineEnergyToMwh,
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

function inferPowerUnitToMw(label: string): number {
  if (/\(\s*GW\s*\)|\bin\s+GW\b|\bgigawatts?\b/i.test(label)) return 1000;
  if (/\(\s*kW\s*\)|\bin\s+kW\b|\bkilowatts?\b/i.test(label)) return 0.001;
  return 1;
}

function inferEnergyUnitToMwh(label: string): number {
  if (/\(\s*TWh\s*\)|\bin\s+TWh\b|\bterawatt[- ]hours?\b/i.test(label)) return 1e6;
  if (/\(\s*GWh\s*\)|\bin\s+GWh\b|\bgigawatt[- ]hours?\b/i.test(label)) return 1000;
  if (/\(\s*000s?\s*MWh\s*\)|\bthousands?\s+(?:of\s+)?MWh\b/i.test(label)) return 1000;
  if (/\(\s*kWh\s*\)|\bin\s+kWh\b/i.test(label)) return 0.001;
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

function isLeapYear(y: number): boolean {
  return y > 0 && ((y % 4 === 0 && y % 100 !== 0) || y % 400 === 0);
}

// RT80-05: Exact calendar hours accounting for leap years and exact Q1/Q2/Q3/Q4 & H1/H2 day counts (0 when YTD months unknown!)
function computePeriodHours(p: PeriodKindInfo): number {
  if (p.months === 0) return 0;
  const leap = isLeapYear(p.year);
  if (p.kind === "Q" && p.sub >= 1 && p.sub <= 4) {
    const qDays = [leap ? 91 : 90, 91, 92, 92];
    return qDays[p.sub - 1]! * 24;
  }
  if (p.kind === "H" && (p.sub === 1 || p.sub === 2)) {
    return (p.sub === 1 ? (leap ? 182 : 181) : 184) * 24;
  }
  if (p.months === 12) return (leap ? 366 : 365) * 24;
  if (p.months === 9) return (leap ? 274 : 273) * 24;
  if (p.months === 6) return (leap ? 182 : 181) * 24;
  if (p.months === 3) return 90 * 24;
  return p.months * 730;
}

type CleanEnergyKey =
  | "BEG_CAPACITY_MW"
  | "COD_ADDITIONS_MW"
  | "RETIREMENTS_MW"
  | "END_CAPACITY_MW"
  | "CAPACITY_FACTOR_PCT"
  | "GENERATION_MWH"
  | "PTC_ELIGIBLE_MWH"
  | "BESS_POWER_MW"
  | "BESS_ENERGY_MWH"
  | "BESS_DURATION_HRS"
  | "AVG_PPA_PRICE"
  | "PPA_ENERGY_REV"
  | "STORAGE_CAP_REV"
  | "REC_CARBON_REV"
  | "PTC_RATE"
  | "PTC_CREDITS"
  | "ITC_CREDITS"
  | "TOTAL_REVENUE"
  | "OM_EXPENSE"
  | "SGA_OTHER_OPEX"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "DEBT_SERVICE"
  | "CASH_INTEREST_PAID"
  | "PRINCIPAL_REPAYMENTS"
  | "MAINT_CAPEX"
  | "TAX_EQUITY_DIST"
  | "CFADS"
  | "CAFD"
  | "DISTRIBUTIONS_PAID"
  | "CAFD_PAYOUT_PCT"
  | "PROJECT_DSCR"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA"
  | "REMAINING_PPA_YEARS";

interface ClassifiedCleanEnergyRow {
  key: CleanEnergyKey;
  priority: number;
}

function classifyCleanEnergyRow(rawLabel: string): ClassifiedCleanEnergyRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 160) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  // RT80-02: Never use `\b\/` (JS `/` is \W); guard all dollar totals against per-unit / per-MWh / per-kW rate rows!
  const hasPerUnitRateMarker =
    /(?:^|[\s($€£¥₹₩]|(?<=[A-Z]{3}))\/\s*(?:mwh|kwh|mw|gw|kw|unit|share)\b|\bper\s+(?:mwh|kwh|mw|gw|kw|unit|share)\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|illustrative|run[- ]rate)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|MW|GW|kW|MWh|GWh|TWh|hrs?|hours?|mins?|minutes?|mos?|months?|yrs?|years?|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. PPA Term, BESS Duration, DSCR, Leverage, Margins & Payout Ratios (match ratios/per-unit BEFORE dollar totals!)
  if (
    /\b(?:(?:weighted[- ]average\s+)?remaining\s+(?:ppa\s+)?(?:term|life|contract\s+(?:life|term))|ppa\s+remaining\s+(?:term|years?|months?)|avg\.?\s+ppa\s+term)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "REMAINING_PPA_YEARS", priority: prio };
  }
  if (/\b(?:(?:bess|battery|storage)\s+(?:storage\s+)?duration|average\s+storage\s+duration)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "BESS_DURATION_HRS", priority: prio };
  }
  if (/\b(?:(?:project(?:\s+finance)?|consolidated|debt\s+service)?\s*(?:coverage\s+ratio|\bdscr\b))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !/\b(?:minimum|covenant|lock[- ]?up|growth|change)\b/i.test(l)) {
    return { key: "PROJECT_DSCR", priority: prio };
  }
  if (/\b(?:net\s+debt\s*(?:\/|to)\s*(?:adj\.?|adjusted)?\s*ebitda|project\s+leverage(?:\s+ratio)?)\b/i.test(l) && !hasMoneyScaleMarker && !hasPctMarker && !/\b(?:covenant|max|target|growth|change)\b/i.test(l)) {
    return { key: "NET_DEBT_EBITDA", priority: prio };
  }
  if (/\b(?:cafd\s+payout(?:\s+ratio)?|distribution\s+payout\s*(?:ratio|%\s*of\s*cafd)|payout\s+ratio\s*\(?%?\s*of\s*cafd\)?)\b/i.test(l) && !hasMoneyScaleMarker && !/\b(?:target|growth|change)\b/i.test(l)) {
    return { key: "CAFD_PAYOUT_PCT", priority: prio };
  }
  if (/\b(?:(?:adj\.?|adjusted)?\s*ebitda\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:(?:fleet|portfolio|weighted[- ]average|net|renewable)?\s*capacity\s+factor)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "CAPACITY_FACTOR_PCT", priority: prio };
  }
  if (/\b(?:(?:average\s+|avg\.?\s+|weighted[- ]average\s+|realized\s+)?ppa\s+(?:price|tariff|rate)|realized\s+(?:power|energy)\s+price)\b/i.test(l) && !hasPctMarker && !hasMoneyScaleMarker && !/\b(?:term|life|years?|months?|growth|change)\b/i.test(l)) {
    return { key: "AVG_PPA_PRICE", priority: prio };
  }
  if (
    (/\b(?:(?:ira\s+)?(?:ptc|production\s+tax\s+credit)\s+(?:rate|value)(?:\s+per\s+mwh)?)\b/i.test(l) ||
      (/\b(?:ptc|production\s+tax\s+credits?)\b/i.test(l) && /(?:\/\s*mwh|\bper\s+mwh)\b/i.test(l))) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "PTC_RATE", priority: prio };
  }

  // 2. BESS Storage Capacity (MW & MWh) — RT80-13: support labels even when MW/MWh sits in a separate Units column!
  if (
    (/\b(?:(?:bess|battery(?:\s+energy)?|energy\s+storage)\s+energy\s+capacity|storage\s+energy\s+capacity)\b/i.test(lClean) ||
      (/\b(?:(?:bess|battery(?:\s+energy)?|energy\s+storage)\s+capacity)\b/i.test(lClean) && /\b(?:mwh|gwh|twh|kwh)\b/i.test(l))) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "BESS_ENERGY_MWH", priority: prio };
  }
  if (
    (/\b(?:(?:bess|battery(?:\s+energy)?|energy\s+storage)\s+power\s+capacity|storage\s+power\s+capacity)\b/i.test(lClean) ||
      (/\b(?:(?:bess|battery(?:\s+energy)?|energy\s+storage)\s+capacity)\b/i.test(lClean) && /\b(?:mw|gw|kw)\b/i.test(l) && !/\b(?:mwh|gwh)\b/i.test(l))) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "BESS_POWER_MW", priority: prio };
  }

  // 3. Nameplate Operating Capacity Rollforward (MW / GW) & Generation (MWh / GWh)
  if (/\b(?:beginning|opening|starting)\s+(?:operating\s+|nameplate\s+|installed\s+|renewable\s+)?capacity\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker && !/\b(?:factor|bess|battery|storage)\b/i.test(l)) {
    return { key: "BEG_CAPACITY_MW", priority: prio };
  }
  if (/\b(?:(?:new\s+)?cod\s+additions?|new\s+(?:capacity|wind|solar|renewable)\s+additions?|capacity\s+(?:additions?|commissioned|placed\s+in\s+service)|additions?\s*\(?cod\)?)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "COD_ADDITIONS_MW", priority: prio };
  }
  if (/\b(?:(?:capacity\s+)?(?:retirements?|divestitures?|decommissioning)(?:\s+(?:and|&|\/)\s+(?:divestitures?|retirements?|decommissioning))?)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker && !/\b(?:gain|loss|proceeds|asset\s+retirement\s+obligation|aro)\b/i.test(l)) {
    return { key: "RETIREMENTS_MW", priority: prio };
  }
  if (/\b(?:(?:ending|closing|total)?\s*(?:operating|nameplate|installed|renewable)\s+capacity)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker && !/\b(?:beginning|opening|factor|bess|battery|storage|revenue|payment|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "END_CAPACITY_MW", priority: /\b(?:ending|closing|total)\b/i.test(lClean) ? 3 : prio };
  }
  if (/\b(?:ptc[- ]eligible\s+generation|generation\s+eligible\s+for\s+ptc)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "PTC_ELIGIBLE_MWH", priority: prio };
  }
  if (/\b(?:(?:total\s+|net\s+|actual\s+|renewable\s+|wind\s+(?:and|&)\s+solar\s+)?(?:electricity\s+|power\s+|energy\s+)?generation|total\s+energy\s+produced)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker && !/\b(?:ptc[- ]eligible|cost|revenue|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "GENERATION_MWH", priority: isTotal ? 3 : prio };
  }

  // 4. Clean Energy Revenue Mix & IRA Tax Credits (PTC / ITC) — RT80-02 & RT80-13: guard per-unit rates, support plural revenues & Energy sales!
  if (
    /\b(?:total\s+(?:clean\s+energy\s+|renewable\s+|operating\s+|energy\s+)?revenues?|consolidated\s+revenues?|net\s+revenues?|^revenues?$)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerUnitRateMarker &&
    !/\b(?:ppa|storage|bess|rec|carbon|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "TOTAL_REVENUE", priority: isTotal ? 3 : prio };
  }
  if (
    /\b(?:(?:ppa|power\s+purchase\s+agreement)\s+(?:energy\s+)?revenues?|energy\s+(?:and\s+ppa\s+)?revenues?|(?:electricity|energy)\s+sales?(?:\s+revenues?)?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerUnitRateMarker &&
    !/\b(?:clean\s+energy|total\s+energy|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "PPA_ENERGY_REV", priority: prio };
  }
  if (/\b(?:(?:bess|battery|storage|capacity)\s+(?:and\s+(?:storage|capacity)\s+)?revenues?|capacity\s+payments?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "STORAGE_CAP_REV", priority: prio };
  }
  if (/\b(?:(?:rec|recs|renewable\s+energy\s+credits?|carbon\s+credits?|environmental\s+attributes?)\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "REC_CARBON_REV", priority: prio };
  }
  if (
    /\b(?:(?:ira\s+)?(?:production\s+tax\s+credits?|\bptc\b)(?:\s+(?:tax\s+)?credits?|\s+income|\s+benefits?)?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerUnitRateMarker &&
    !/\b(?:rate|eligible|liability|deferred|carryforward|receivable|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "PTC_CREDITS", priority: prio };
  }
  if (
    /\b(?:(?:ira\s+)?(?:investment\s+tax\s+credits?|\bitc\b)(?:\s+(?:tax\s+)?credits?|\s+income|\s+amortization)?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerUnitRateMarker &&
    !/\b(?:rate|liability|deferred|carryforward|receivable|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "ITC_CREDITS", priority: prio };
  }

  // 5. O&M, SG&A, Adjusted EBITDA, CAFD, CFADS, Debt Service (combined or split) & Net Debt
  if (
    /\b(?:(?:plant\s+|project\s+|fleet\s+)?(?:o&m|operations?\s+(?:and|&)\s+maintenance)(?:\s+(?:expenses?|costs?))?|operating\s+and\s+maintenance\s+costs?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerUnitRateMarker &&
    !/\b(?:ratio|%|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "OM_EXPENSE", priority: prio };
  }
  if (
    /\b(?:(?:sg&a|g&a|general\s+and\s+administrative|other\s+operating)(?:\s+(?:expenses?|costs?))?|corporate\s+(?:overhead|g&a))\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerUnitRateMarker &&
    !/\b(?:ratio|%|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "SGA_OTHER_OPEX", priority: prio };
  }
  if (
    /\b(?:(?:proportionate\s+)?(?:adjusted|adj\.?)\s+ebitda|\bebitda\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerUnitRateMarker &&
    !/\b(?:margin|debt\s*\/|to\s+ebitda|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "ADJ_EBITDA", priority: /\b(?:adjusted|adj\.?)\b/i.test(lClean) ? 3 : prio };
  }
  if (
    /\b(?:(?:total\s+|project(?:-level)?\s+|cash\s+)?debt\s+service|cash\s+interest\s+(?:and|&)\s+principal(?:\s+repayments?)?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerUnitRateMarker &&
    !/\b(?:coverage|dscr|ratio|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "DEBT_SERVICE", priority: prio };
  }
  if (/\b(?:cash\s+interest(?:\s+paid|\s+expense)?)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:principal|coverage|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "CASH_INTEREST_PAID", priority: prio };
  }
  if (/\b(?:(?:scheduled\s+)?(?:debt\s+)?principal\s+(?:repayments?|payments?|amortization))\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:interest|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "PRINCIPAL_REPAYMENTS", priority: prio };
  }
  if (/\b(?:maintenance\s+(?:capex|capital\s+expenditures?)|sustaining\s+capex)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "MAINT_CAPEX", priority: prio };
  }
  if (/\b(?:tax\s+equity\s+(?:and\s+nci\s+)?distributions?|distributions?\s+to\s+(?:tax\s+equity|noncontrolling\s+interests?))\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "TAX_EQUITY_DIST", priority: prio };
  }
  if (/\b(?:cash\s+flow\s+available\s+for\s+debt\s+service|\bcfads\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "CFADS", priority: prio };
  }
  if (/\b(?:cash\s+available\s+for\s+distribution|\bcafd\b)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:payout|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "CAFD", priority: prio };
  }
  if (
    /\b(?:(?:common\s+|lp\s+|total\s+|cash\s+)?distributions?\s+(?:paid|to\s+(?:common\s+|lp\s+)?(?:unitholders?|shareholders?|partners?))|(?:common\s+)?dividends?\s+paid(?:\s+to\s+(?:common|unitholders?))?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasPerUnitRateMarker &&
    !/\b(?:tax\s+equity|noncontrolling|nci|payout|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "DISTRIBUTIONS_PAID", priority: prio };
  }
  if (/\b(?:(?:total\s+|consolidated\s+|project\s+)?net\s+debt)\b/i.test(lClean) && !hasPctMarker && !hasPerUnitRateMarker && !/\b(?:\/ebitda|to\s+ebitda|service|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: isTotal ? 3 : prio };
  }

  return null;
}

const PCT_KEYS = new Set<CleanEnergyKey>(["CAPACITY_FACTOR_PCT", "ADJ_EBITDA_MARGIN_PCT", "CAFD_PAYOUT_PCT"]);
const MULTIPLE_KEYS = new Set<CleanEnergyKey>(["PROJECT_DSCR", "NET_DEBT_EBITDA"]);
const MONEY_KEYS = new Set<CleanEnergyKey>([
  "PPA_ENERGY_REV",
  "STORAGE_CAP_REV",
  "REC_CARBON_REV",
  "PTC_CREDITS",
  "ITC_CREDITS",
  "TOTAL_REVENUE",
  "OM_EXPENSE",
  "SGA_OTHER_OPEX",
  "ADJ_EBITDA",
  "DEBT_SERVICE",
  "CASH_INTEREST_PAID",
  "PRINCIPAL_REPAYMENTS",
  "MAINT_CAPEX",
  "TAX_EQUITY_DIST",
  "CFADS",
  "CAFD",
  "DISTRIBUTIONS_PAID",
  "NET_DEBT",
]);
const MW_KEYS = new Set<CleanEnergyKey>(["BEG_CAPACITY_MW", "COD_ADDITIONS_MW", "RETIREMENTS_MW", "END_CAPACITY_MW", "BESS_POWER_MW"]);
const MWH_KEYS = new Set<CleanEnergyKey>(["GENERATION_MWH", "PTC_ELIGIBLE_MWH", "BESS_ENERGY_MWH"]);

const CORE_CE_KEYS = new Set<CleanEnergyKey>([
  "BEG_CAPACITY_MW",
  "END_CAPACITY_MW",
  "CAPACITY_FACTOR_PCT",
  "GENERATION_MWH",
  "BESS_ENERGY_MWH",
  "BESS_DURATION_HRS",
  "AVG_PPA_PRICE",
  "PPA_ENERGY_REV",
  "PTC_CREDITS",
  "ITC_CREDITS",
  "CAFD",
  "CAFD_PAYOUT_PCT",
  "PROJECT_DSCR",
  "REMAINING_PPA_YEARS",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedCleanEnergyRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonCleanEnergySheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  // RT80-09: Avoid `\bbep\b` (collides with "Break-Even Point") and enforce hard non-CE sector rejections!
  const hasExplicitCeBanner =
    /\b(?:nextera\s+energy\s+partners|\bnep\b|brookfield\s+renewable|bep\s+renewable|clearway\s+energy|\bcwen\b|fluence\s+energy|\bflnc\b|ørsted|orsted|iberdrola|enel\s+green|edp\s+renov|ormat|sunrun|clean\s+energy|renewables?|wind\s+(?:and|&)\s+solar|solar\s+(?:and|&)\s+(?:wind|storage)|battery\s+storage|\bbess\b|yieldco|ira\s+tax\s+credit|production\s+tax\s+credit)\b/i.test(
      combined,
    );
  const hasPhysicsCeKey = rows.some((r) =>
    ["GENERATION_MWH", "CAPACITY_FACTOR_PCT", "PPA_ENERGY_REV", "AVG_PPA_PRICE", "BESS_ENERGY_MWH", "BESS_DURATION_HRS", "PTC_CREDITS", "REMAINING_PPA_YEARS"].includes(
      r.classified.key,
    ),
  );
  const hasTrueCeKey =
    hasPhysicsCeKey || rows.some((r) => ["CAFD", "CAFD_PAYOUT_PCT"].includes(r.classified.key));
  // Hard regulated-utility / O&G / midstream / other-sector markers that NEVER belong in Clean Energy even if title mentions "Clean Energy"
  const isHardOtherSector =
    /\b(?:rate\s+base|allowed\s+roe|authorized\s+roe|heat\s+rate|electric\s+utility|regulated\s+utility|proved\s+reserves|pv[- ]?10\b|smog\b|\bboe\b|aisc\b|midstream|pipeline|lng\b|pue\b|critical\s+it\s+load|colocation|1940\s+act|pik\s+interest|non[- ]accrual|cet1\b|basel\s*iii|same[- ]store\s+noi|tvpi\b|moic\b|carried\s+interest|combined\s+ratio|prasm\b|revpar\b|30\+?\s*dpd|merchant\s+discount|medical\s+loss\s+ratio|tipping\s+fee|title\s*iv|crpo\b|wafer\s+asp)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  // Soft REIT marker (\bffo\b/\baffo\b): allow YieldCo FFO (Brookfield Renewable style) when true Clean Energy physics keys exist!
  const isReitOnlyMarker = /\b(?:ffo|affo)\b/i.test(allDataText) && !hasPhysicsCeKey && !hasExplicitCeBanner;
  if (isReitOnlyMarker) return true;
  if (!hasExplicitCeBanner && !hasTrueCeKey) return true;
  if (!rows.some((r) => CORE_CE_KEYS.has(r.classified.key))) return true;
  return false;
}

export function runCleanEnergyAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: CleanEnergyAuditOptions,
): CleanEnergyAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: CleanEnergyAuditCheck[] = [];
  const schedule: CleanEnergyPeriodSchedule[] = [];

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
        standardLabel: "Institutional Clean Energy, Renewables, BESS Storage & IRA Tax Credits (PTC/ITC)",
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
      const classified = classifyCleanEnergyRow(label);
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
    if (isNonCleanEnergySheet(sheet.name, bannerText, extractedRows, numericDataLabelList.join(" "))) continue;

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

    // RT80-06: Vote whole-percent vs decimal PER KEY so mixed-format rows (CF=0.35 & Margin=72 or Margin=105) never corrupt each other!
    const keyUsesWholePct = new Map<CleanEnergyKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      const wholeLo = pk === "CAFD_PAYOUT_PCT" ? 5.0 : pk === "ADJ_EBITDA_MARGIN_PCT" ? 1.5 : 1.0;
      const wholeHi = pk === "CAFD_PAYOUT_PCT" ? 500 : pk === "ADJ_EBITDA_MARGIN_PCT" ? 250 : 100;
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

    const priorEndMwBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: CleanEnergyCellRef }>();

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
      const periodHours = computePeriodHours(pInfo);

      interface ValEntry {
        value: number;
        ref: CleanEnergyCellRef;
        priority: number;
        scale: number;
        ccy: string;
      }

      const vals = new Map<CleanEnergyKey, ValEntry>();
      const errKeys = new Map<CleanEnergyKey, { code: string; ref: CleanEnergyCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: CleanEnergyCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
            if (keyUsesWholePct.get(key)) v = v / 100;
          }
        } else if (MULTIPLE_KEYS.has(key)) {
          // RT80-06: `"125%"` on DSCR / Leverage converts to `1.25x` instead of `125.00x`!
          if (parsed.hadPercentSign || cellHasRealPercentFmt(cell)) {
            v = parsed.hadPercentSign ? v / 100 : v;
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
        } else if (MW_KEYS.has(key)) {
          // RT80-04: Never apply money inlineScale (`M`/`T`) to MW; use explicit inline power unit or row label unit!
          usedScale = parsed.inlinePowerToMw ?? inferPowerUnitToMw(er.label);
          v = v * usedScale;
        } else if (MWH_KEYS.has(key)) {
          usedScale = parsed.inlineEnergyToMwh ?? inferEnergyUnitToMwh(er.label);
          v = v * usedScale;
        } else if (key === "REMAINING_PPA_YEARS") {
          // RT80-02: Convert (months) -> years!
          if (/\(\s*(?:months?|mos?)\s*\)|\bin\s+months?\b/i.test(er.label)) v = v / 12;
        } else if (key === "BESS_DURATION_HRS") {
          // RT80-02: Convert (minutes) -> hours!
          if (/\(\s*(?:minutes?|mins?)\s*\)|\bin\s+minutes?\b/i.test(er.label)) v = v / 60;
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
          .filter(([k]) => MONEY_KEYS.has(k) || k === "AVG_PPA_PRICE" || k === "PTC_RATE")
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: CleanEnergyCheckUnit,
        status: CleanEnergyCheckStatus,
        detail: string,
        refs: CleanEnergyCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `CE-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: CleanEnergyCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy).filter(Boolean));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "CE_CURRENCY_MISMATCH",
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
          `CE_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const begMwE = vals.get("BEG_CAPACITY_MW");
      const addMwE = vals.get("COD_ADDITIONS_MW");
      const retMwE = vals.get("RETIREMENTS_MW");
      const endMwE = vals.get("END_CAPACITY_MW");
      const cfPctE = vals.get("CAPACITY_FACTOR_PCT");
      const genMwhE = vals.get("GENERATION_MWH");
      const ptcEligMwhE = vals.get("PTC_ELIGIBLE_MWH");
      const bessMwE = vals.get("BESS_POWER_MW");
      const bessMwhE = vals.get("BESS_ENERGY_MWH");
      const bessDurE = vals.get("BESS_DURATION_HRS");
      const ppaPriceE = vals.get("AVG_PPA_PRICE");
      const ppaRevE = vals.get("PPA_ENERGY_REV");
      const storRevE = vals.get("STORAGE_CAP_REV");
      const recRevE = vals.get("REC_CARBON_REV");
      const ptcRateE = vals.get("PTC_RATE");
      const ptcCredE = vals.get("PTC_CREDITS");
      const itcCredE = vals.get("ITC_CREDITS");
      const totalRevE = vals.get("TOTAL_REVENUE");
      const omExpE = vals.get("OM_EXPENSE");
      const sgaExpE = vals.get("SGA_OTHER_OPEX");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebitdaMarginE = vals.get("ADJ_EBITDA_MARGIN_PCT");
      const combinedDebtSvcE = vals.get("DEBT_SERVICE");
      const cashIntPaidE = vals.get("CASH_INTEREST_PAID");
      const princRepayE = vals.get("PRINCIPAL_REPAYMENTS");
      const debtSvcParts = combinedDebtSvcE
        ? [combinedDebtSvcE]
        : [cashIntPaidE, princRepayE].filter((x): x is ValEntry => Boolean(x));
      const debtSvcE: ValEntry | undefined = combinedDebtSvcE
        ? combinedDebtSvcE
        : debtSvcParts.length > 0
          ? {
              value: debtSvcParts.reduce((s, e) => s + e.value, 0),
              ref: debtSvcParts[0]!.ref,
              priority: debtSvcParts[0]!.priority,
              scale: Math.max(...debtSvcParts.map((e) => e.scale)),
              ccy: debtSvcParts[0]!.ccy,
            }
          : undefined;
      const maintCapexE = vals.get("MAINT_CAPEX");
      const taxEqDistE = vals.get("TAX_EQUITY_DIST");
      const cfadsE = vals.get("CFADS");
      const cafdE = vals.get("CAFD");
      const distPaidE = vals.get("DISTRIBUTIONS_PAID");
      const cafdPayoutE = vals.get("CAFD_PAYOUT_PCT");
      const dscrE = vals.get("PROJECT_DSCR");
      const netDebtE = vals.get("NET_DEBT");
      const ndEbitdaE = vals.get("NET_DEBT_EBITDA");
      const ppaYrsE = vals.get("REMAINING_PPA_YEARS");

      // RT80-07: Infer OpEx sign convention from primary expense row (omExpE if non-zero, else sgaExpE) so negative-convention O&M with positive credit/gain bridges cleanly!
      const opexParts = [omExpE, sgaExpE].filter((x): x is ValEntry => Boolean(x));
      const primaryOpex = omExpE && omExpE.value !== 0 ? omExpE : sgaExpE && sgaExpE.value !== 0 ? sgaExpE : undefined;
      const opexNeg = Boolean(primaryOpex && primaryOpex.value < 0);
      const toSignedOpex = (v: number) => (opexNeg ? -v : v);
      const effectiveTotalOpex = opexParts.length > 0 ? opexParts.reduce((s, e) => s + toSignedOpex(e.value), 0) : undefined;

      // RT80-07: Infer CAFD/CFADS deduction sign convention from Debt Service (or Maint CapEx if DS absent) so negative outflows work AND warranty rebates / tax-equity inflows are preserved!
      const cafdDeductionNeg = Boolean(debtSvcE && debtSvcE.value < 0);
      const toCafdOutflow = (v: number) => (cafdDeductionNeg ? -v : v);
      const effDebtSvcVal = debtSvcE ? toCafdOutflow(debtSvcE.value) : undefined;
      const effMaintCapexVal = maintCapexE ? toCafdOutflow(maintCapexE.value) : undefined;
      const effTaxEqDistVal = taxEqDistE ? toCafdOutflow(taxEqDistE.value) : undefined;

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

      // Domain guards — RT80-08: include PTC rate/eligible/credits, ITC credits, payout %, and negative-EBITDA positive-leverage guards!
      let begMwInv = false;
      let addMwInv = false;
      let endMwInv = false;
      let cfInv = false;
      let genInv = false;
      let ptcEligInv = false;
      let ptcRateInv = false;
      let ptcCredInv = false;
      let itcCredInv = false;
      let bessMwInv = false;
      let bessMwhInv = false;
      let bessDurInv = false;
      let ppaPriceInv = false;
      let totalRevInv = false;
      let cafdPayoutInv = false;
      let dscrInv = false;
      let ppaYrsInv = false;

      if (begMwE && begMwE.value < 0) {
        begMwInv = true;
        pushCheck("CE_BEG_MW_DOMAIN_ERR", `Negative Beginning Capacity (${pc.label})`, ">= 0 MW", begMwE.value, "MW", "FAIL", `Beginning Operating Capacity (${formatCleanEnergyMw(begMwE.value)}) cannot be negative.`, [begMwE.ref]);
      }
      if (addMwE && addMwE.value < 0) {
        addMwInv = true;
        pushCheck("CE_ADD_MW_DOMAIN_ERR", `Negative COD Additions (${pc.label})`, ">= 0 MW", addMwE.value, "MW", "FAIL", `New COD Capacity Additions (${formatCleanEnergyMw(addMwE.value)}) cannot be negative.`, [addMwE.ref]);
      }
      if (endMwE && endMwE.value <= 0) {
        endMwInv = true;
        pushCheck("CE_END_MW_DOMAIN_ERR", `Non-Positive Ending Capacity (${pc.label})`, "> 0 MW", endMwE.value, "MW", "FAIL", `Ending Operating Capacity (${formatCleanEnergyMw(endMwE.value)}) must be positive.`, [endMwE.ref]);
      }
      if (cfPctE && (cfPctE.value <= 0 || cfPctE.value > 1.0)) {
        cfInv = true;
        pushCheck("CE_CF_DOMAIN_ERR", `Capacity Factor Out of Physical Bounds (${pc.label})`, "0.00% .. 100.00%", cfPctE.value, "PERCENT", "FAIL", `Capacity Factor (${(cfPctE.value * 100).toFixed(2)}%) violates physics (must be in (0%, 100%]).`, [cfPctE.ref]);
      }
      if (genMwhE && genMwhE.value <= 0) {
        genInv = true;
        pushCheck("CE_GEN_DOMAIN_ERR", `Non-Positive Generation (${pc.label})`, "> 0 MWh", genMwhE.value, "MWH", "FAIL", `Total Generation (${formatCleanEnergyMwh(genMwhE.value)}) must be positive.`, [genMwhE.ref]);
      }
      if (ptcEligMwhE && ptcEligMwhE.value < 0) {
        ptcEligInv = true;
        pushCheck("CE_PTC_ELIG_DOMAIN_ERR", `Negative PTC-Eligible Generation (${pc.label})`, ">= 0 MWh", ptcEligMwhE.value, "MWH", "FAIL", `PTC-Eligible Generation cannot be negative.`, [ptcEligMwhE.ref]);
      }
      if (ptcEligMwhE && !ptcEligInv && genMwhE && !genInv && ptcEligMwhE.value > genMwhE.value * 1.01) {
        ptcEligInv = true;
        pushCheck("CE_PTC_EXCEEDS_GEN_ERR", `PTC-Eligible Generation Exceeds Total Generation (${pc.label})`, `<= ${formatCleanEnergyMwh(genMwhE.value)}`, ptcEligMwhE.value, "MWH", "FAIL", `PTC-Eligible Generation (${formatCleanEnergyMwh(ptcEligMwhE.value)}) exceeds Total Generation (${formatCleanEnergyMwh(genMwhE.value)}).`, [ptcEligMwhE.ref, genMwhE.ref]);
      }
      if (ptcRateE && ptcRateE.value < 0) {
        ptcRateInv = true;
        pushCheck("CE_PTC_RATE_DOMAIN_ERR", `Negative IRA PTC Rate (${pc.label})`, ">= $0/MWh", ptcRateE.value, "PER_MWH", "FAIL", `IRA PTC Rate (${formatCleanEnergyPrice(ptcRateE.value, ptcRateE.ccy)}) cannot be negative.`, [ptcRateE.ref], undefined, ptcRateE.ccy);
      }
      if (ptcCredE && ptcCredE.value < 0) {
        ptcCredInv = true;
        pushCheck("CE_PTC_CRED_DOMAIN_ERR", `Negative IRA PTC Credits (${pc.label})`, ">= 0", ptcCredE.value, "CURRENCY", "FAIL", `IRA Production Tax Credits (${formatCleanEnergyMoney(ptcCredE.value, ptcCredE.ccy)}) cannot be negative.`, [ptcCredE.ref], undefined, ptcCredE.ccy);
      }
      if (itcCredE && itcCredE.value < 0) {
        itcCredInv = true;
        pushCheck("CE_ITC_CRED_DOMAIN_ERR", `Negative IRA ITC Credits (${pc.label})`, ">= 0", itcCredE.value, "CURRENCY", "FAIL", `IRA Investment Tax Credits (${formatCleanEnergyMoney(itcCredE.value, itcCredE.ccy)}) cannot be negative.`, [itcCredE.ref], undefined, itcCredE.ccy);
      }
      if (bessMwE && bessMwE.value <= 0) {
        bessMwInv = true;
        pushCheck("CE_BESS_MW_DOMAIN_ERR", `Non-Positive BESS Power Capacity (${pc.label})`, "> 0 MW", bessMwE.value, "MW", "FAIL", `BESS Power Capacity must be positive.`, [bessMwE.ref]);
      }
      if (bessMwhE && bessMwhE.value <= 0) {
        bessMwhInv = true;
        pushCheck("CE_BESS_MWH_DOMAIN_ERR", `Non-Positive BESS Energy Capacity (${pc.label})`, "> 0 MWh", bessMwhE.value, "MWH", "FAIL", `BESS Energy Capacity must be positive.`, [bessMwhE.ref]);
      }
      if (bessDurE && bessDurE.value <= 0) {
        bessDurInv = true;
        pushCheck("CE_BESS_DUR_DOMAIN_ERR", `Non-Positive BESS Duration (${pc.label})`, "> 0 hrs", bessDurE.value, "HOURS", "FAIL", `BESS Storage Duration must be positive.`, [bessDurE.ref]);
      }
      if (ppaPriceE && ppaPriceE.value <= 0) {
        ppaPriceInv = true;
        pushCheck("CE_PPA_PRICE_DOMAIN_ERR", `Non-Positive PPA Price (${pc.label})`, "> $0/MWh", ppaPriceE.value, "PER_MWH", "FAIL", `Average Realized PPA Price must be positive.`, [ppaPriceE.ref], undefined, ppaPriceE.ccy);
      }
      if (totalRevE && totalRevE.value <= 0) {
        totalRevInv = true;
        pushCheck("CE_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totalRevE.value, "CURRENCY", "FAIL", `Total Clean Energy Revenue must be positive.`, [totalRevE.ref], undefined, totalRevE.ccy);
      }
      if (cafdPayoutE && cafdPayoutE.value < 0) {
        cafdPayoutInv = true;
        pushCheck("CE_PAYOUT_DOMAIN_ERR", `Negative CAFD Payout Ratio (${pc.label})`, ">= 0.00%", cafdPayoutE.value, "PERCENT", "FAIL", `CAFD Payout Ratio (${(cafdPayoutE.value * 100).toFixed(2)}%) cannot be negative.`, [cafdPayoutE.ref]);
      }
      if (dscrE && dscrE.value <= 0) {
        dscrInv = true;
        pushCheck("CE_DSCR_DOMAIN_ERR", `Non-Positive Project DSCR (${pc.label})`, "> 0.00x", dscrE.value, "MULTIPLE", "FAIL", `Project DSCR (${dscrE.value.toFixed(2)}x) must be positive.`, [dscrE.ref]);
      }
      if (ppaYrsE && ppaYrsE.value < 0) {
        ppaYrsInv = true;
        pushCheck("CE_PPA_YRS_DOMAIN_ERR", `Negative Remaining PPA Term (${pc.label})`, ">= 0 yrs", ppaYrsE.value, "YEARS", "FAIL", `Remaining PPA Term cannot be negative.`, [ppaYrsE.ref]);
      }
      if (ebitdaE && ebitdaE.value <= 0 && netDebtE && netDebtE.value > 0 && ndEbitdaE && ndEbitdaE.value > 0) {
        pushCheck("CE_LEVERAGE_DOMAIN_ERR", `Positive Leverage Multiple on Non-Positive EBITDA (${pc.label})`, "N/M (EBITDA <= 0)", ndEbitdaE.value, "MULTIPLE", "FAIL", `Reported Net Debt/EBITDA (${ndEbitdaE.value.toFixed(2)}x) is positive despite non-positive Adjusted EBITDA (${formatCleanEnergyMoney(ebitdaE.value, ebitdaE.ccy)}).`, [netDebtE.ref, ebitdaE.ref, ndEbitdaE.ref]);
      }

      // 1. Nameplate Operating Capacity Rollforward Proof
      if (begMwE && !begMwInv && addMwE && !addMwInv && endMwE && !endMwInv) {
        const expEndMw = begMwE.value + addMwE.value - (retMwE ? Math.abs(retMwE.value) : 0);
        const diff = endMwE.value - expEndMw;
        const mwTol = Math.max(0.5, 0.002 * Math.max(expEndMw, endMwE.value));
        const refs: CleanEnergyCellRef[] = [begMwE.ref, addMwE.ref, ...(retMwE ? [retMwE.ref] : []), endMwE.ref];
        pushCheck(
          "CE_CAPACITY_ROLLFORWARD_PROOF",
          `Nameplate Operating Capacity Rollforward Proof (${pc.label})`,
          expEndMw,
          endMwE.value,
          "MW",
          Math.abs(diff) <= mwTol ? "PASS" : "FAIL",
          `Beg (${formatCleanEnergyMw(begMwE.value)}) + COD Additions (${formatCleanEnergyMw(addMwE.value)})${retMwE ? ` − Retirements/Divestitures (${formatCleanEnergyMw(Math.abs(retMwE.value))})` : ""} = ${formatCleanEnergyMw(expEndMw)} vs Ending ${formatCleanEnergyMw(endMwE.value)}.`,
          refs,
          diff,
        );
      }

      // 2. Series-Grouped Capacity Carryforward Proof
      const seriesKey = pInfo.kind;
      const priorMw = priorEndMwBySeries.get(seriesKey);
      if (begMwE && !begMwInv && priorMw && areConsecutivePeriods(priorMw.pInfo, pInfo)) {
        const diff = begMwE.value - priorMw.val;
        const mwTol = Math.max(0.5, 0.002 * Math.max(priorMw.val, begMwE.value));
        pushCheck(
          "CE_CAPACITY_CARRYFORWARD_PROOF",
          `Operating Capacity Carryforward (${priorMw.period} -> ${pc.label})`,
          priorMw.val,
          begMwE.value,
          "MW",
          Math.abs(diff) <= mwTol ? "PASS" : "FAIL",
          `${priorMw.period} Ending Capacity (${formatCleanEnergyMw(priorMw.val)}) vs ${pc.label} Beginning Capacity (${formatCleanEnergyMw(begMwE.value)}).`,
          [priorMw.ref, begMwE.ref],
          diff,
        );
      }
      if (endMwE && !endMwInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndMwBySeries.set(seriesKey, { period: pc.label, pInfo, val: endMwE.value, ref: endMwE.ref });
      }

      // 3. Capacity Factor & Generation Physics Proof: Avg (or Ending) Capacity (MW) × Capacity Factor (%) × Hours = Generation (MWh)
      const capForGen =
        begMwE && !begMwInv && endMwE && !endMwInv
          ? { mw: (begMwE.value + endMwE.value) / 2, refs: [begMwE.ref, endMwE.ref], label: "Avg" }
          : endMwE && !endMwInv
            ? { mw: endMwE.value, refs: [endMwE.ref], label: "Ending" }
            : undefined;
      if (capForGen && cfPctE && !cfInv && genMwhE && !genInv) {
        if (periodHours <= 0) {
          warnings.push(`[${sheet.name} ${pc.label}] Skipped Generation Physics proof: YTD period length in hours is ambiguous without an explicit period-end date.`);
        } else {
          const expGenAvg = capForGen.mw * cfPctE.value * periodHours;
          const expGenEnd = endMwE && !endMwInv ? endMwE.value * cfPctE.value * periodHours : expGenAvg;
          const diffAvg = genMwhE.value - expGenAvg;
          const diffEnd = genMwhE.value - expGenEnd;
          const useEnd = Math.abs(diffEnd) < Math.abs(diffAvg);
          const expGen = useEnd ? expGenEnd : expGenAvg;
          const diff = useEnd ? diffEnd : diffAvg;
          const mwhTol = Math.max(500, 0.01 * Math.max(expGen, genMwhE.value));
          const refs = [...(useEnd && endMwE ? [endMwE.ref] : capForGen.refs), cfPctE.ref, genMwhE.ref];
          pushCheck(
            "CE_GENERATION_PHYSICS_PROOF",
            `Generation Physics Proof (MW × Capacity Factor × ${periodHours.toLocaleString("en-US")}h) (${pc.label})`,
            expGen,
            genMwhE.value,
            "MWH",
            Math.abs(diff) <= mwhTol ? "PASS" : "FAIL",
            `${useEnd ? "Ending" : capForGen.label} Capacity (${formatCleanEnergyMw(useEnd && endMwE ? endMwE.value : capForGen.mw)}) × CF ${(cfPctE.value * 100).toFixed(1)}% × ${periodHours}h = ${formatCleanEnergyMwh(expGen)} vs reported ${formatCleanEnergyMwh(genMwhE.value)}.`,
            refs,
            diff,
          );
        }
      }

      // 4. PPA Energy Revenue Proof: Generation (MWh) × Realized PPA Price ($/MWh) = Energy Revenue
      if (genMwhE && !genInv && ppaPriceE && !ppaPriceInv && ppaRevE) {
        if (!hasCurrencyMismatch("PPA Energy Revenue", "CURRENCY", [ppaPriceE, ppaRevE])) {
          const expPpaRev = genMwhE.value * ppaPriceE.value;
          const diff = ppaRevE.value - expPpaRev;
          const tol = Math.max(localMoneyTol(ppaRevE), 0.005 * Math.max(expPpaRev, Math.abs(ppaRevE.value)));
          pushCheck(
            "CE_PPA_REV_PROOF",
            `PPA Energy Revenue Proof (MWh × $/MWh) (${pc.label})`,
            expPpaRev,
            ppaRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Generation (${formatCleanEnergyMwh(genMwhE.value)}) × PPA Price (${formatCleanEnergyPrice(ppaPriceE.value, ppaPriceE.ccy)}) = ${formatCleanEnergyMoney(expPpaRev, ppaRevE.ccy)} vs reported ${formatCleanEnergyMoney(ppaRevE.value, ppaRevE.ccy)}.`,
            [genMwhE.ref, ppaPriceE.ref, ppaRevE.ref],
            diff,
            ppaRevE.ccy,
          );
        }
      }

      // 5. BESS Battery Storage Duration Proof: Energy (MWh) / Power (MW) = Duration (Hours)
      if (bessMwhE && !bessMwhInv && bessMwE && !bessMwInv && bessDurE && !bessDurInv) {
        const expDur = bessMwhE.value / bessMwE.value;
        const diff = bessDurE.value - expDur;
        pushCheck(
          "CE_BESS_DURATION_PROOF",
          `BESS Storage Duration Physics Proof (MWh ÷ MW) (${pc.label})`,
          expDur,
          bessDurE.value,
          "HOURS",
          Math.abs(diff) <= 0.05 ? "PASS" : "FAIL",
          `BESS Energy (${formatCleanEnergyMwh(bessMwhE.value)}) / BESS Power (${formatCleanEnergyMw(bessMwE.value)}) = ${expDur.toFixed(2)}h vs reported ${bessDurE.value.toFixed(2)}h.`,
          [bessMwhE.ref, bessMwE.ref, bessDurE.ref],
          diff,
        );
      }

      // 6. Total Clean Energy Revenue Mix Bridge — RT80-01: track whether Total Revenue includes or excludes IRA PTC/ITC so EBITDA never double-counts!
      let revMixExcludesTaxCredits: boolean | undefined;
      const validPtc = ptcCredE && !ptcCredInv ? ptcCredE : undefined;
      const validItc = itcCredE && !itcCredInv ? itcCredE : undefined;
      if (ppaRevE && (storRevE || recRevE || validPtc || validItc) && totalRevE && !totalRevInv) {
        const baseRevEntries = [ppaRevE, ...(storRevE ? [storRevE] : []), ...(recRevE ? [recRevE] : []), totalRevE];
        if (!hasCurrencyMismatch("Clean Energy Revenue Mix", "CURRENCY", baseRevEntries)) {
          const expExTc = ppaRevE.value + (storRevE?.value ?? 0) + (recRevE?.value ?? 0);
          const tcSameCcy =
            (validPtc && validPtc.ccy === totalRevE.ccy ? validPtc.value : 0) +
            (validItc && validItc.ccy === totalRevE.ccy ? validItc.value : 0);
          const expIncTc = expExTc + tcSameCcy;
          const tol = localMoneyTol(...baseRevEntries);
          const tiesExTc = Math.abs(totalRevE.value - expExTc) <= tol;
          const tiesIncTc = tcSameCcy > 0 && Math.abs(totalRevE.value - expIncTc) <= tol;
          if (tiesExTc) {
            revMixExcludesTaxCredits = true;
            pushCheck(
              "CE_REVENUE_MIX_PROOF",
              `Clean Energy Revenue Mix Bridge (PPA + BESS/Capacity + RECs) (${pc.label})`,
              expExTc,
              totalRevE.value,
              "CURRENCY",
              "PASS",
              `PPA Energy (${formatCleanEnergyMoney(ppaRevE.value, totalRevE.ccy)})${storRevE ? ` + Storage/Capacity (${formatCleanEnergyMoney(storRevE.value, totalRevE.ccy)})` : ""}${recRevE ? ` + REC/Carbon (${formatCleanEnergyMoney(recRevE.value, totalRevE.ccy)})` : ""} = ${formatCleanEnergyMoney(expExTc, totalRevE.ccy)} vs Total Revenue ${formatCleanEnergyMoney(totalRevE.value, totalRevE.ccy)}.`,
              [ppaRevE.ref, ...(storRevE ? [storRevE.ref] : []), ...(recRevE ? [recRevE.ref] : []), totalRevE.ref],
              totalRevE.value - expExTc,
              totalRevE.ccy,
            );
          } else if (tiesIncTc) {
            revMixExcludesTaxCredits = false;
            pushCheck(
              "CE_REVENUE_MIX_PROOF",
              `Clean Energy Revenue Mix Bridge (PPA + BESS/Capacity + RECs + IRA Tax Credits) (${pc.label})`,
              expIncTc,
              totalRevE.value,
              "CURRENCY",
              "PASS",
              `PPA Energy (${formatCleanEnergyMoney(ppaRevE.value, totalRevE.ccy)})${storRevE ? ` + Storage/Capacity (${formatCleanEnergyMoney(storRevE.value, totalRevE.ccy)})` : ""}${recRevE ? ` + REC/Carbon (${formatCleanEnergyMoney(recRevE.value, totalRevE.ccy)})` : ""} + IRA Tax Credits (${formatCleanEnergyMoney(tcSameCcy, totalRevE.ccy)}) = ${formatCleanEnergyMoney(expIncTc, totalRevE.ccy)} vs Total Revenue ${formatCleanEnergyMoney(totalRevE.value, totalRevE.ccy)}.`,
              [ppaRevE.ref, ...(storRevE ? [storRevE.ref] : []), ...(recRevE ? [recRevE.ref] : []), ...(validPtc ? [validPtc.ref] : []), ...(validItc ? [validItc.ref] : []), totalRevE.ref],
              totalRevE.value - expIncTc,
              totalRevE.ccy,
            );
          } else if (storRevE || recRevE) {
            const diff = totalRevE.value - expExTc;
            pushCheck(
              "CE_REVENUE_MIX_PROOF",
              `Clean Energy Revenue Mix Bridge (PPA + BESS/Capacity + RECs) (${pc.label})`,
              expExTc,
              totalRevE.value,
              "CURRENCY",
              "FAIL",
              `PPA Energy (${formatCleanEnergyMoney(ppaRevE.value, totalRevE.ccy)})${storRevE ? ` + Storage/Capacity (${formatCleanEnergyMoney(storRevE.value, totalRevE.ccy)})` : ""}${recRevE ? ` + REC/Carbon (${formatCleanEnergyMoney(recRevE.value, totalRevE.ccy)})` : ""} = ${formatCleanEnergyMoney(expExTc, totalRevE.ccy)} vs Total Revenue ${formatCleanEnergyMoney(totalRevE.value, totalRevE.ccy)}.`,
              [ppaRevE.ref, ...(storRevE ? [storRevE.ref] : []), ...(recRevE ? [recRevE.ref] : []), totalRevE.ref],
              diff,
              totalRevE.ccy,
            );
          }
        }
      }

      // 7. IRA §45/§45Y Production Tax Credit (PTC) Physics Proof: PTC-Eligible Generation (or Total Gen) × PTC Rate = PTC Credits
      const ptcGenE = ptcEligMwhE && !ptcEligInv && ptcEligMwhE.value > 0 ? ptcEligMwhE : genMwhE && !genInv ? genMwhE : undefined;
      if (ptcGenE && ptcRateE && !ptcRateInv && ptcRateE.value > 0 && validPtc) {
        if (!hasCurrencyMismatch("IRA PTC Tax Credits", "CURRENCY", [ptcRateE, validPtc])) {
          const expPtc = ptcGenE.value * ptcRateE.value;
          const diff = validPtc.value - expPtc;
          const tol = Math.max(localMoneyTol(validPtc), 0.005 * Math.max(expPtc, Math.abs(validPtc.value)));
          pushCheck(
            "CE_PTC_PROOF",
            `IRA §45/§45Y Production Tax Credit (PTC) Proof (${pc.label})`,
            expPtc,
            validPtc.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `PTC Generation (${formatCleanEnergyMwh(ptcGenE.value)}) × PTC Rate (${formatCleanEnergyPrice(ptcRateE.value, ptcRateE.ccy)}) = ${formatCleanEnergyMoney(expPtc, validPtc.ccy)} vs reported PTC ${formatCleanEnergyMoney(validPtc.value, validPtc.ccy)}.`,
            [ptcGenE.ref, ptcRateE.ref, validPtc.ref],
            diff,
            validPtc.ccy,
          );
        }
      }

      // 8. Adjusted EBITDA Bridge Proof — RT80-01 & RT80-03: NEVER double-count PTC/ITC when Total Revenue already includes them; check PTC/ITC currency mismatch!
      if (totalRevE && !totalRevInv && effectiveTotalOpex !== undefined && ebitdaE) {
        const ebEntries = [totalRevE, ...opexParts, ebitdaE];
        if (!hasCurrencyMismatch("Adjusted EBITDA Bridge", "CURRENCY", ebEntries)) {
          const expBase = totalRevE.value - effectiveTotalOpex;
          const tol = localMoneyTol(...ebEntries);
          const tcEntries = [validPtc, validItc].filter((x): x is ValEntry => Boolean(x));
          const tcMismatched = tcEntries.some((t) => t.ccy !== totalRevE.ccy);
          if (Math.abs(ebitdaE.value - expBase) > tol && tcMismatched && revMixExcludesTaxCredits !== false) {
            hasCurrencyMismatch("Adjusted EBITDA & IRA Tax Credits Bridge", "CURRENCY", [totalRevE, ...tcEntries]);
          } else {
            const taxCreditBoost =
              revMixExcludesTaxCredits === false
                ? 0
                : (validPtc && validPtc.ccy === totalRevE.ccy ? validPtc.value : 0) +
                  (validItc && validItc.ccy === totalRevE.ccy ? validItc.value : 0);
            const expWithTc = expBase + taxCreditBoost;
            const useWithTc =
              taxCreditBoost > 0 &&
              revMixExcludesTaxCredits !== false &&
              Math.abs(ebitdaE.value - expBase) > tol &&
              Math.abs(ebitdaE.value - expWithTc) <= tol;
            if (useWithTc && revMixExcludesTaxCredits === undefined) {
              warnings.push(
                `[${sheet.name} ${pc.label}] Adjusted EBITDA bridge adds IRA PTC/ITC tax credits (${formatCleanEnergyMoney(taxCreditBoost, totalRevE.ccy)}) outside Total Revenue; verify Total Revenue does not already include these tax credits.`,
              );
            }
            const expEb = useWithTc ? expWithTc : expBase;
            const diff = ebitdaE.value - expEb;
            const refs: CleanEnergyCellRef[] = [
              totalRevE.ref,
              ...(useWithTc && validPtc ? [validPtc.ref] : []),
              ...(useWithTc && validItc ? [validItc.ref] : []),
              ...opexParts.map((o) => o.ref),
              ebitdaE.ref,
            ];
            pushCheck(
              "CE_EBITDA_BRIDGE_PROOF",
              `Adjusted EBITDA Bridge Proof (${pc.label})`,
              expEb,
              ebitdaE.value,
              "CURRENCY",
              Math.abs(diff) <= tol ? "PASS" : "FAIL",
              `Total Revenue (${formatCleanEnergyMoney(totalRevE.value, totalRevE.ccy)})${useWithTc ? ` + IRA Tax Credits (${formatCleanEnergyMoney(taxCreditBoost, totalRevE.ccy)})` : ""} − O&M/SG&A (${formatCleanEnergyMoney(effectiveTotalOpex, totalRevE.ccy)}) = ${formatCleanEnergyMoney(expEb, totalRevE.ccy)} vs reported Adjusted EBITDA ${formatCleanEnergyMoney(ebitdaE.value, ebitdaE.ccy)}.`,
              refs,
              diff,
              totalRevE.ccy,
            );
          }
        }
      }

      // 9. Adjusted EBITDA Margin Proof
      if (ebitdaE && totalRevE && !totalRevInv && ebitdaMarginE) {
        if (!hasCurrencyMismatch("Adjusted EBITDA Margin", "PERCENT", [ebitdaE, totalRevE])) {
          const expMgn = ebitdaE.value / totalRevE.value;
          const diff = ebitdaMarginE.value - expMgn;
          pushCheck(
            "CE_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin Proof (${pc.label})`,
            expMgn,
            ebitdaMarginE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Adjusted EBITDA (${formatCleanEnergyMoney(ebitdaE.value, totalRevE.ccy)}) / Total Revenue (${formatCleanEnergyMoney(totalRevE.value, totalRevE.ccy)}) = ${(expMgn * 100).toFixed(2)}% vs reported ${(ebitdaMarginE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totalRevE.ref, ebitdaMarginE.ref],
            diff,
            totalRevE.ccy,
          );
        }
      }

      // 10. Cash Available for Distribution (CAFD) Bridge Proof — RT80-07: signed deductions preserve negative rebates/inflows & handle negative Debt Service!
      if (ebitdaE && debtSvcE && effDebtSvcVal !== undefined && cafdE) {
        const cafdEntries = [ebitdaE, ...debtSvcParts, ...(maintCapexE ? [maintCapexE] : []), ...(taxEqDistE ? [taxEqDistE] : []), cafdE];
        if (!hasCurrencyMismatch("CAFD Bridge", "CURRENCY", cafdEntries)) {
          const expCafd =
            ebitdaE.value -
            effDebtSvcVal -
            (effMaintCapexVal ?? 0) -
            (effTaxEqDistVal ?? 0);
          const diff = cafdE.value - expCafd;
          const tol = localMoneyTol(...cafdEntries);
          const refs: CleanEnergyCellRef[] = [
            ebitdaE.ref,
            ...debtSvcParts.map((d) => d.ref),
            ...(maintCapexE ? [maintCapexE.ref] : []),
            ...(taxEqDistE ? [taxEqDistE.ref] : []),
            cafdE.ref,
          ];
          pushCheck(
            "CE_CAFD_BRIDGE_PROOF",
            `Cash Available for Distribution (CAFD) Bridge Proof (${pc.label})`,
            expCafd,
            cafdE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Adjusted EBITDA (${formatCleanEnergyMoney(ebitdaE.value, ebitdaE.ccy)}) − Debt Service (${formatCleanEnergyMoney(effDebtSvcVal, ebitdaE.ccy)})${effMaintCapexVal !== undefined ? ` − Maint CapEx (${formatCleanEnergyMoney(effMaintCapexVal, ebitdaE.ccy)})` : ""}${effTaxEqDistVal !== undefined ? ` − Tax Equity Dist (${formatCleanEnergyMoney(effTaxEqDistVal, ebitdaE.ccy)})` : ""} = ${formatCleanEnergyMoney(expCafd, ebitdaE.ccy)} vs reported CAFD ${formatCleanEnergyMoney(cafdE.value, cafdE.ccy)}.`,
            refs,
            diff,
            ebitdaE.ccy,
          );
        }
      }

      // 11. CAFD Payout Ratio Proof
      let payoutCcyMismatchEmitted = false;
      if (distPaidE && cafdE && cafdE.value > 0 && cafdPayoutE && !cafdPayoutInv) {
        if (hasCurrencyMismatch("CAFD Payout Ratio", "PERCENT", [distPaidE, cafdE])) {
          payoutCcyMismatchEmitted = true;
        } else {
          const expPayout = Math.abs(distPaidE.value) / cafdE.value;
          const diff = cafdPayoutE.value - expPayout;
          pushCheck(
            "CE_CAFD_PAYOUT_PROOF",
            `CAFD Distribution Payout Ratio Proof (${pc.label})`,
            expPayout,
            cafdPayoutE.value,
            "PERCENT",
            Math.abs(diff) <= 0.005 ? "PASS" : "FAIL",
            `Distributions Paid (${formatCleanEnergyMoney(Math.abs(distPaidE.value), cafdE.ccy)}) / CAFD (${formatCleanEnergyMoney(cafdE.value, cafdE.ccy)}) = ${(expPayout * 100).toFixed(1)}% vs reported ${(cafdPayoutE.value * 100).toFixed(1)}%.`,
            [distPaidE.ref, cafdE.ref, cafdPayoutE.ref],
            diff,
            cafdE.ccy,
          );
        }
      }

      // 12. Project Finance Debt Service Coverage Ratio (DSCR) Proof — RT80-03 & RT80-07: include maintCapexE/taxEqDistE in currency check & preserve signed rebates!
      let dscrCcyMismatchEmitted = false;
      const derivedCfadsEntries = ebitdaE
        ? [ebitdaE, ...(maintCapexE ? [maintCapexE] : []), ...(taxEqDistE ? [taxEqDistE] : [])]
        : [];
      const effCfadsE =
        cfadsE ??
        (ebitdaE
          ? {
              value: ebitdaE.value - (effMaintCapexVal ?? 0) - (effTaxEqDistVal ?? 0),
              ref: ebitdaE.ref,
              priority: ebitdaE.priority,
              scale: ebitdaE.scale,
              ccy: ebitdaE.ccy,
            }
          : undefined);
      const dscrCheckEntries = [...(cfadsE ? [cfadsE] : derivedCfadsEntries), ...debtSvcParts];
      if (effCfadsE && debtSvcE && effDebtSvcVal !== undefined && effDebtSvcVal > 0 && dscrE && !dscrInv) {
        if (hasCurrencyMismatch("Project DSCR", "MULTIPLE", dscrCheckEntries)) {
          dscrCcyMismatchEmitted = true;
        } else {
          const expDscr = effCfadsE.value / effDebtSvcVal;
          const diff = dscrE.value - expDscr;
          const refs = [...(cfadsE ? [cfadsE.ref] : derivedCfadsEntries.map((e) => e.ref)), ...debtSvcParts.map((d) => d.ref), dscrE.ref];
          pushCheck(
            "CE_DSCR_PROOF",
            `Project Finance DSCR (CFADS ÷ Debt Service) Proof (${pc.label})`,
            expDscr,
            dscrE.value,
            "MULTIPLE",
            Math.abs(diff) <= 0.025 ? "PASS" : "FAIL",
            `CFADS (${formatCleanEnergyMoney(effCfadsE.value, effCfadsE.ccy)}) / Debt Service (${formatCleanEnergyMoney(effDebtSvcVal, debtSvcE.ccy)}) = ${expDscr.toFixed(2)}x vs reported ${dscrE.value.toFixed(2)}x.`,
            refs,
            diff,
            effCfadsE.ccy,
          );
        }
      }

      // 13. Net Debt / Adjusted EBITDA Leverage Proof
      let levCcyMismatchEmitted = false;
      if (netDebtE && ebitdaE && ebitdaE.value > 0 && ndEbitdaE) {
        if (hasCurrencyMismatch("Net Debt / EBITDA", "MULTIPLE", [netDebtE, ebitdaE])) {
          levCcyMismatchEmitted = true;
        } else {
          const expLev = netDebtE.value / ebitdaE.value;
          const diff = ndEbitdaE.value - expLev;
          pushCheck(
            "CE_LEVERAGE_PROOF",
            `Net Debt / Adjusted EBITDA Leverage Proof (${pc.label})`,
            expLev,
            ndEbitdaE.value,
            "MULTIPLE",
            Math.abs(diff) <= 0.05 ? "PASS" : "FAIL",
            `Net Debt (${formatCleanEnergyMoney(netDebtE.value, netDebtE.ccy)}) / Adjusted EBITDA (${formatCleanEnergyMoney(ebitdaE.value, ebitdaE.ccy)}) = ${expLev.toFixed(2)}x vs reported ${ndEbitdaE.value.toFixed(2)}x.`,
            [netDebtE.ref, ebitdaE.ref, ndEbitdaE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches (RT80-03 fallback currency mismatch + RT80-08 negative-CAFD distribution warning!) ──
      const effCfPct = cfPctE && !cfInv ? cfPctE.value : undefined;
      if (effCfPct !== undefined && effCfPct < 0.20) {
        pushCheck(
          "CE_WATCH_LOW_CAPACITY_FACTOR",
          `Low Fleet Capacity Factor / Curtailment Watch (< 20.0%) (${pc.label})`,
          ">= 20.00%",
          effCfPct,
          "PERCENT",
          "WARNING",
          `Fleet Capacity Factor (${(effCfPct * 100).toFixed(1)}%) is below 20.0% — inspect grid curtailment, resource intermittency, and turbine/inverter availability.`,
          [cfPctE!.ref],
        );
      }

      if (!payoutCcyMismatchEmitted && distPaidE && cafdE && distPaidE.ccy !== cafdE.ccy) {
        hasCurrencyMismatch("CAFD Payout Ratio", "PERCENT", [distPaidE, cafdE]);
      }
      const repPayout = cafdPayoutE && !cafdPayoutInv ? cafdPayoutE.value : undefined;
      const compPayout = distPaidE && cafdE && cafdE.value > 0 && distPaidE.ccy === cafdE.ccy ? Math.abs(distPaidE.value) / cafdE.value : undefined;
      const effPayout = repPayout ?? compPayout;
      const watchPayout = repPayout !== undefined && compPayout !== undefined ? Math.max(repPayout, compPayout) : effPayout;
      if (distPaidE && Math.abs(distPaidE.value) > 0 && cafdE && cafdE.value <= 0 && distPaidE.ccy === cafdE.ccy) {
        pushCheck(
          "CE_WATCH_HIGH_CAFD_PAYOUT",
          `Uncovered Distributions on Non-Positive CAFD Watch (${pc.label})`,
          "CAFD > Distributions Paid",
          "Uncovered (CAFD <= 0)",
          "PERCENT",
          "WARNING",
          `Distributions Paid (${formatCleanEnergyMoney(Math.abs(distPaidE.value), cafdE.ccy)}) exceed non-positive CAFD (${formatCleanEnergyMoney(cafdE.value, cafdE.ccy)}) — funded by debt or asset sales.`,
          [distPaidE.ref, cafdE.ref],
        );
      } else if (watchPayout !== undefined && watchPayout > 0.90) {
        const refs = compPayout !== undefined && (repPayout === undefined || compPayout > repPayout)
          ? [...(cafdPayoutE && !cafdPayoutInv ? [cafdPayoutE.ref] : []), distPaidE!.ref, cafdE!.ref]
          : [cafdPayoutE!.ref];
        pushCheck(
          "CE_WATCH_HIGH_CAFD_PAYOUT",
          `Elevated CAFD Payout Ratio Watch (> 90.0%) (${pc.label})`,
          "<= 90.00%",
          watchPayout,
          "PERCENT",
          "WARNING",
          `CAFD Payout Ratio (${(watchPayout * 100).toFixed(1)}%) exceeds 90.0% — tight distribution coverage leaves thin self-funding buffer for repowering & growth CapEx.`,
          refs,
        );
      }

      const dscrAllSameCcy = new Set(dscrCheckEntries.map((e) => e.ccy).filter(Boolean)).size <= 1;
      if (!dscrCcyMismatchEmitted && effCfadsE && debtSvcE && !dscrAllSameCcy) {
        hasCurrencyMismatch("Project DSCR", "MULTIPLE", dscrCheckEntries);
      }
      const repDscr = dscrE && !dscrInv ? dscrE.value : undefined;
      const compDscr = effCfadsE && debtSvcE && effDebtSvcVal !== undefined && effDebtSvcVal > 0 && dscrAllSameCcy ? effCfadsE.value / effDebtSvcVal : undefined;
      const effDscr = repDscr ?? compDscr;
      const watchDscr = repDscr !== undefined && compDscr !== undefined ? Math.min(repDscr, compDscr) : effDscr;
      if (watchDscr !== undefined && watchDscr < 1.25) {
        const refs = compDscr !== undefined && (repDscr === undefined || compDscr < repDscr)
          ? [...(dscrE && !dscrInv ? [dscrE.ref] : []), ...(cfadsE ? [cfadsE.ref] : derivedCfadsEntries.map((e) => e.ref)), ...debtSvcParts.map((d) => d.ref)]
          : [dscrE!.ref];
        pushCheck(
          "CE_WATCH_THIN_DSCR",
          `Thin Project Finance DSCR Lock-Up Watch (< 1.25x) (${pc.label})`,
          ">= 1.25x",
          watchDscr,
          "MULTIPLE",
          "WARNING",
          `Project DSCR (${watchDscr.toFixed(2)}x) is below 1.25x — approaching standard 1.15x–1.20x project debt distribution lock-up covenant.`,
          refs,
        );
      }

      if (!levCcyMismatchEmitted && netDebtE && ebitdaE && netDebtE.ccy !== ebitdaE.ccy) {
        hasCurrencyMismatch("Net Debt / EBITDA", "MULTIPLE", [netDebtE, ebitdaE]);
      }
      const repLev = ndEbitdaE ? ndEbitdaE.value : undefined;
      const compLev = netDebtE && ebitdaE && ebitdaE.value > 0 && netDebtE.ccy === ebitdaE.ccy ? netDebtE.value / ebitdaE.value : undefined;
      const effLev = repLev ?? compLev;
      const watchLev = repLev !== undefined && compLev !== undefined ? Math.max(repLev, compLev) : effLev;
      if (watchLev !== undefined && watchLev > 6.5) {
        const refs = compLev !== undefined && (repLev === undefined || compLev > repLev)
          ? [...(ndEbitdaE ? [ndEbitdaE.ref] : []), netDebtE!.ref, ebitdaE!.ref]
          : [ndEbitdaE!.ref];
        pushCheck(
          "CE_WATCH_HIGH_LEVERAGE",
          `Elevated Clean Energy Leverage Watch (Net Debt / EBITDA > 6.50x) (${pc.label})`,
          "<= 6.50x",
          watchLev,
          "MULTIPLE",
          "WARNING",
          `Net Debt / Adjusted EBITDA (${watchLev.toFixed(2)}x) exceeds 6.50x — elevated refinancing and interest-rate reset sensitivity.`,
          refs,
        );
      }

      if (ppaYrsE && !ppaYrsInv && ppaYrsE.value < 7.0) {
        pushCheck(
          "CE_WATCH_SHORT_PPA_TERM",
          `Short Remaining PPA Contract Term Watch (< 7.0 Years) (${pc.label})`,
          ">= 7.0 yrs",
          ppaYrsE.value,
          "YEARS",
          "WARNING",
          `Weighted Average Remaining PPA Term (${ppaYrsE.value.toFixed(1)} yrs) is below 7.0 years — merchant power price cliff exposure rising.`,
          [ppaYrsE.ref],
        );
      }

      const effBessDur = bessDurE && !bessDurInv ? bessDurE.value : bessMwhE && !bessMwhInv && bessMwE && !bessMwInv ? bessMwhE.value / bessMwE.value : undefined;
      const effEbitdaMargin = ebitdaMarginE ? ebitdaMarginE.value : ebitdaE && totalRevE && !totalRevInv && ebitdaE.ccy === totalRevE.ccy ? ebitdaE.value / totalRevE.value : undefined;

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        periodHours,
        begCapacityMw: begMwE?.value,
        codAdditionsMw: addMwE?.value,
        retirementsMw: retMwE?.value,
        endCapacityMw: endMwE?.value,
        capacityFactorPct: effCfPct,
        generationMwh: genMwhE?.value,
        ptcEligibleMwh: ptcEligMwhE?.value,
        bessPowerMw: bessMwE?.value,
        bessEnergyMwh: bessMwhE?.value,
        bessDurationHours: effBessDur,
        avgPpaPricePerMwh: ppaPriceE?.value,
        avgPpaPriceCcy: ppaPriceE?.ccy,
        ppaEnergyRev: ppaRevE?.value,
        ppaEnergyRevCcy: ppaRevE?.ccy,
        storageCapacityRev: storRevE?.value,
        storageCapacityRevCcy: storRevE?.ccy,
        recCarbonRev: recRevE?.value,
        recCarbonRevCcy: recRevE?.ccy,
        ptcRatePerMwh: ptcRateE?.value,
        ptcRateCcy: ptcRateE?.ccy,
        ptcCredits: ptcCredE?.value,
        ptcCreditsCcy: ptcCredE?.ccy,
        itcCredits: itcCredE?.value,
        itcCreditsCcy: itcCredE?.ccy,
        totalRevenue: totalRevE?.value,
        totalRevenueCcy: totalRevE?.ccy,
        omExpense: omExpE ? toSignedOpex(omExpE.value) : undefined,
        omExpenseCcy: omExpE?.ccy,
        sgaOtherOpex: sgaExpE ? toSignedOpex(sgaExpE.value) : undefined,
        sgaOtherOpexCcy: sgaExpE?.ccy,
        effectiveTotalOpex,
        adjEbitda: ebitdaE?.value,
        adjEbitdaCcy: ebitdaE?.ccy,
        adjEbitdaMarginPct: effEbitdaMargin,
        debtService: debtSvcE?.value,
        debtServiceCcy: debtSvcE?.ccy,
        maintCapex: maintCapexE?.value,
        maintCapexCcy: maintCapexE?.ccy,
        taxEquityDist: taxEqDistE?.value,
        taxEquityDistCcy: taxEqDistE?.ccy,
        effectiveDebtService: effDebtSvcVal,
        effectiveMaintCapex: effMaintCapexVal,
        effectiveTaxEqDist: effTaxEqDistVal,
        cfads: effCfadsE?.value,
        cfadsCcy: effCfadsE?.ccy,
        cafd: cafdE?.value,
        cafdCcy: cafdE?.ccy,
        distributionsPaid: distPaidE?.value,
        distributionsPaidCcy: distPaidE?.ccy,
        cafdPayoutPct: effPayout,
        projectDscr: effDscr,
        netDebt: netDebtE?.value,
        netDebtCcy: netDebtE?.ccy,
        netDebtToEbitda: effLev,
        remainingPpaYears: ppaYrsE?.value,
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

  const overallStatus: CleanEnergyAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof CleanEnergyPeriodSchedule>(k: K): CleanEnergyPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const revRow = pickLatest("totalRevenue");
  const ptcRow = pickLatest("ptcCredits");
  const ebRow = pickLatest("adjEbitda");
  const cafdRow = pickLatest("cafd");
  const ppaRow = pickLatest("avgPpaPricePerMwh");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Clean Energy, Renewables, BESS Storage & IRA Tax Credits (PTC/ITC)",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestCapacityMw: pickLatest("endCapacityMw")?.endCapacityMw,
      latestGenerationMwh: pickLatest("generationMwh")?.generationMwh,
      latestCapacityFactorPct: pickLatest("capacityFactorPct")?.capacityFactorPct,
      latestBessEnergyMwh: pickLatest("bessEnergyMwh")?.bessEnergyMwh,
      latestBessDurationHours: pickLatest("bessDurationHours")?.bessDurationHours,
      latestAvgPpaPrice: ppaRow?.avgPpaPricePerMwh,
      latestAvgPpaPriceCurrency: ppaRow?.avgPpaPriceCcy ?? ppaRow?.currency,
      latestTotalRevenue: revRow?.totalRevenue,
      latestTotalRevenueCurrency: revRow?.totalRevenueCcy ?? revRow?.currency,
      latestPtcCredits: ptcRow?.ptcCredits,
      latestPtcCreditsCurrency: ptcRow?.ptcCreditsCcy ?? ptcRow?.currency,
      latestAdjEbitda: ebRow?.adjEbitda,
      latestAdjEbitdaCurrency: ebRow?.adjEbitdaCcy ?? ebRow?.currency,
      latestAdjEbitdaMarginPct: pickLatest("adjEbitdaMarginPct")?.adjEbitdaMarginPct,
      latestCafd: cafdRow?.cafd,
      latestCafdCurrency: cafdRow?.cafdCcy ?? cafdRow?.currency,
      latestCafdPayoutPct: pickLatest("cafdPayoutPct")?.cafdPayoutPct,
      latestProjectDscr: pickLatest("projectDscr")?.projectDscr,
      latestNetDebtToEbitda: pickLatest("netDebtToEbitda")?.netDebtToEbitda,
      latestRemainingPpaYears: pickLatest("remainingPpaYears")?.remainingPpaYears,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildCleanEnergyAuditMemoMarkdown(
  report: CleanEnergyAuditReport,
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
  const fmtVal = (v: number | string, u: CleanEnergyCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "MW") return formatCleanEnergyMw(v);
    if (u === "MWH") return formatCleanEnergyMwh(v);
    if (u === "HOURS") return `${v.toFixed(2)}h`;
    if (u === "YEARS") return `${v.toFixed(1)} yrs`;
    if (u === "PER_MWH") return formatCleanEnergyPrice(v, ccy);
    return formatCleanEnergyMoney(v, ccy);
  };
  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Clean Energy, Renewables, BESS Storage & IRA Tax Credits Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestCapacityMw !== undefined) lines.push(`- **Operating Capacity:** ${formatCleanEnergyMw(m.latestCapacityMw)}`);
  if (m.latestGenerationMwh !== undefined) lines.push(`- **Total Generation:** ${formatCleanEnergyMwh(m.latestGenerationMwh)}`);
  if (m.latestCapacityFactorPct !== undefined) lines.push(`- **Fleet Capacity Factor:** ${(m.latestCapacityFactorPct * 100).toFixed(1)}%`);
  if (m.latestBessEnergyMwh !== undefined) lines.push(`- **BESS Storage Capacity / Duration:** ${formatCleanEnergyMwh(m.latestBessEnergyMwh)}${m.latestBessDurationHours !== undefined ? ` (${m.latestBessDurationHours.toFixed(1)}h)` : ""}`);
  if (m.latestAvgPpaPrice !== undefined) lines.push(`- **Realized PPA Price:** ${formatCleanEnergyPrice(m.latestAvgPpaPrice, m.latestAvgPpaPriceCurrency ?? mCcy)}`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Clean Energy Revenue:** ${formatCleanEnergyMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? mCcy)}`);
  if (m.latestPtcCredits !== undefined) lines.push(`- **IRA §45/§45Y PTC Tax Credits:** ${formatCleanEnergyMoney(m.latestPtcCredits, m.latestPtcCreditsCurrency ?? mCcy)}`);
  if (m.latestAdjEbitda !== undefined) lines.push(`- **Adjusted EBITDA:** ${formatCleanEnergyMoney(m.latestAdjEbitda, m.latestAdjEbitdaCurrency ?? mCcy)}${m.latestAdjEbitdaMarginPct !== undefined ? ` (${(m.latestAdjEbitdaMarginPct * 100).toFixed(1)}% margin)` : ""}`);
  if (m.latestCafd !== undefined) lines.push(`- **CAFD (Cash Available for Distribution):** ${formatCleanEnergyMoney(m.latestCafd, m.latestCafdCurrency ?? mCcy)}${m.latestCafdPayoutPct !== undefined ? ` (${(m.latestCafdPayoutPct * 100).toFixed(1)}% payout)` : ""}`);
  if (m.latestProjectDscr !== undefined) lines.push(`- **Project Finance DSCR:** ${m.latestProjectDscr.toFixed(2)}x`);
  if (m.latestNetDebtToEbitda !== undefined) lines.push(`- **Net Debt / Adjusted EBITDA:** ${m.latestNetDebtToEbitda.toFixed(2)}x`);
  if (m.latestRemainingPpaYears !== undefined) lines.push(`- **Weighted Avg Remaining PPA Term:** ${m.latestRemainingPpaYears.toFixed(1)} yrs`);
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
  lines.push("", "_Generated locally by Crossfoot (zero-upload institutional Clean Energy, Renewables, BESS & IRA Tax Credits verifier)._");
  return lines.join("\n");
}

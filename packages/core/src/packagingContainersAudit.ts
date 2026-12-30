import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";

export interface PkgCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type PkgCheckStatus = "PASS" | "WARNING" | "FAIL";
export type PkgCheckUnit = "CURRENCY" | "PERCENT" | "MULTIPLE" | "TONS" | "PER_TON";

export interface PkgAuditCheck {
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
  unit: PkgCheckUnit;
  status: PkgCheckStatus;
  detail: string;
  refs: PkgCellRef[];
}

export interface PkgPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Volume, Capacity & Integration (all normalized to Tons)
  shipmentsTons?: number;
  millProdTons?: number;
  millCapTons?: number;
  millOperRatePct?: number;
  internalBoxTons?: number;
  integrationRatePct?: number;
  // Realized Pricing, Unit Spread & Organic Growth
  realizedPricePerTon?: number;
  realizedPriceCcy?: string;
  rawMatCostPerTon?: number;
  rawMatCostPerTonCcy?: string;
  unitSpreadPerTon?: number;
  unitSpreadCcy?: string;
  unitEbitdaPerTon?: number;
  unitEbitdaCcy?: string;
  priceMixGrowthPct?: number;
  volumeGrowthPct?: number;
  organicGrowthPct?: number;
  // Revenue Mix
  corrugatedRev?: number;
  corrugatedRevCcy?: string;
  beverageCanRev?: number;
  beverageCanRevCcy?: string;
  plasticsRev?: number;
  plasticsRevCcy?: string;
  otherPkgRev?: number;
  otherPkgRevCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  // Raw Material Cost, Gross Profit, EBITDA, FCF & Leverage
  rawMatCost?: number;
  rawMatCostCcy?: string;
  rawMatCostPct?: number;
  cogs?: number;
  cogsCcy?: string;
  grossProfit?: number;
  grossProfitCcy?: string;
  grossMarginPct?: number;
  sgaExpense?: number;
  sgaExpenseCcy?: string;
  sgaOutflow?: number;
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
  totalDebt?: number;
  totalDebtCcy?: string;
  cashEquiv?: number;
  cashEquivCcy?: string;
  netDebt?: number;
  netDebtCcy?: string;
  netLeverage?: number;
  moneyTol: number;
}

export interface PkgAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestShipmentsTons?: number;
  latestMillOperRatePct?: number;
  latestIntegrationRatePct?: number;
  latestRealizedPricePerTon?: number;
  latestRealizedPriceCurrency?: string;
  latestUnitSpreadPerTon?: number;
  latestUnitSpreadCurrency?: string;
  latestUnitEbitdaPerTon?: number;
  latestUnitEbitdaCurrency?: string;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestRawMatCostPct?: number;
  latestGrossMarginPct?: number;
  latestAdjEbitda?: number;
  latestAdjEbitdaCurrency?: string;
  latestAdjEbitdaMarginPct?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestFcfConversionPct?: number;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestNetLeverage?: number;
  latestCurrency?: string;
}

export interface PkgAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: PkgAuditMetrics;
  schedule: PkgPeriodSchedule[];
  checks: PkgAuditCheck[];
  warnings: string[];
}

export interface PkgAuditOptions {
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

export function formatPkgMoney(val: number, ccy = "USD"): string {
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

export function formatPkgPerTon(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  return `${sign}${sym}${Math.abs(val).toFixed(0)}/ton`;
}

export function formatPkgTons(val: number): string {
  const abs = Math.abs(val);
  if (abs >= 1e6) return `${(val / 1e6).toFixed(2)}M tons`;
  if (abs >= 1e3) return `${(val / 1e3).toFixed(1)}K tons`;
  return `${val.toLocaleString("en-US", { maximumFractionDigits: 1 })} tons`;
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
  inlineTonScale?: number;
  hadBareT?: boolean;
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
      .replace(/\/\s*(?:ton(?:ne)?|mt|st|kt|msf|can|unit)\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/[$€£¥₹₩]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1");
    let inlineTonScale: number | undefined;
    let hadBareT = false;
    if (/(?<=[\d])\s*(?:MMT|M\s*tons?|M\s*tonnes?|millions?\s+(?:of\s+)?tons?)\s*$/i.test(s)) {
      inlineTonScale = 1e6;
      s = s.replace(/\s*(?:MMT|M\s*tons?|M\s*tonnes?|millions?\s+(?:of\s+)?tons?)\s*$/i, "");
    } else if (/(?<=[\d])\s*(?:kT|K\s*tons?|000\s*tons?|thousands?\s+(?:of\s+)?tons?)\s*$/i.test(s)) {
      inlineTonScale = 1e3;
      s = s.replace(/\s*(?:kT|K\s*tons?|000\s*tons?|thousands?\s+(?:of\s+)?tons?)\s*$/i, "");
    } else if (/(?<=[\dKkMmBbTt])\s*(?:short\s+tons?|metric\s+tons?|tons?|tonnes?|MT)\s*$/i.test(s)) {
      inlineTonScale = 1;
      s = s.replace(/\s*(?:short\s+tons?|metric\s+tons?|tons?|tonnes?|MT)\s*$/i, "");
    } else if (/(?<=[\d])\s+t\s*$/i.test(s)) {
      // RT83-02: Trailing space + `t` (e.g. "10.5 t") is metric tonnes, NOT trillions!
      inlineTonScale = 1;
      hadBareT = true;
      s = s.replace(/\s+t\s*$/i, "");
    }
    s = s.replace(/(?<=[\dKkMmBbTt])\s*(?:[x×]|units?|cans?|mmsf|msf|bsf)\s*$/i, "").replace(/[%\s]/g, "");
    let inlineScale: number | undefined;
    if (/trillions?$|tn$|t$/i.test(s)) {
      if (/t$/i.test(s) && !/(?:trillions?|tn)$/i.test(s)) hadBareT = true;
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
    // RT83-03: Detect EU decimal-comma strings ("12,5%", "2.500,75", "1,5M") cleanly before US comma stripping!
    if (/^[+-]?\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else if (/^[+-]?\d+,\d{1,2}$/.test(s)) {
      s = s.replace(",", ".");
    } else {
      s = s.replace(/,/g, "");
    }
    if (/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) {
      const n = Number(s);
      if (Number.isFinite(n)) {
        return { value: n, hadPercentSign, hadBps, hadMultipleX, inlineScale, inlineTonScale, hadBareT, currency: strCcy };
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

type PkgUnitFamily = "TON" | "SHORT_TON" | "METRIC_TON" | "MSF" | "CAN" | "UNIT";

function inferVolumeUnitFamily(label: string): PkgUnitFamily {
  const l = label;
  if (/\b(?:mmsf|msf|bsf|sq(?:uare|\.)?\s*f(?:ee)?t)\b/i.test(l) || /\/\s*(?:mmsf|msf)\b/i.test(l)) return "MSF";
  if (/\b(?:billion\s+cans?|millions?\s+(?:of\s+)?cans?|M\s*cans?|B\s*cans?)\b/i.test(l) || /\/\s*can\b|\bper\s+can\b/i.test(l)) return "CAN";
  if (/\bshort\s+tons?\b|\/\s*st\b|\bper\s+short\s+ton\b/i.test(l)) return "SHORT_TON";
  if (/\bmetric\s+tons?\b|\btonnes?\b|\b(?:mmt|kt|mt)\b|\/\s*(?:mt|tonne)\b/i.test(l)) return "METRIC_TON";
  if (/\btons?\b|\/\s*ton\b|\bper\s+ton\b/i.test(l)) return "TON";
  if (/\/\s*unit\b|\bper\s+unit\b/i.test(l)) return "UNIT";
  return "TON";
}

function areUnitFamiliesCompatible(volFam: PkgUnitFamily, pxFam: PkgUnitFamily): boolean {
  if (volFam === pxFam) return true;
  if (volFam === "TON" && (pxFam === "SHORT_TON" || pxFam === "METRIC_TON")) return true;
  if (pxFam === "TON" && (volFam === "SHORT_TON" || volFam === "METRIC_TON")) return true;
  return false;
}

function inferTonScaleFromText(label: string): number {
  // RT83-04: Support plural "millions of tons", "thousands of tons", "(000s)", MMSF/BSF, and billion/million cans!
  if (/\(\s*(?:BSF|billion\s+sq(?:uare|\.)?\s*f(?:ee)?t)\s*\)/i.test(label)) return 1e6; // 1 BSF = 1,000,000 MSF
  if (/\(\s*(?:MMSF|million\s+sq(?:uare|\.)?\s*f(?:ee)?t)\s*\)/i.test(label)) return 1e3; // 1 MMSF = 1,000 MSF
  if (/\(\s*(?:B\s*cans?|billions?\s+(?:of\s+)?cans?)\s*\)|\bin\s+billions?\s+(?:of\s+)?cans?\b/i.test(label)) return 1e9;
  if (/\(\s*(?:M\s*cans?|millions?\s+(?:of\s+)?cans?)\s*\)|\bin\s+millions?\s+(?:of\s+)?cans?\b/i.test(label)) return 1e6;
  if (/\(\s*(?:MMT|M\s*(?:short\s+|metric\s+)?tons?|millions?\s+(?:of\s+)?(?:short\s+|metric\s+)?tons?)\s*\)|\bin\s+millions?\s+(?:of\s+)?(?:short\s+|metric\s+)?tons?\b/i.test(label)) return 1e6;
  if (/\(\s*(?:kT|K\s*(?:short\s+|metric\s+)?tons?|'?000s?(?:\s*(?:short\s+|metric\s+)?tons?)?|thousands?\s+(?:of\s+)?(?:short\s+|metric\s+)?tons?)\s*\)|\bin\s+thousands?\s+(?:of\s+)?(?:short\s+|metric\s+)?tons?\b/i.test(label)) return 1e3;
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
  const fySlash = s.match(/\bFY\s*['’]?(\d{2})\/(\d{2})\b/i);
  if (fySlash) {
    const y2 = Number(fySlash[2]);
    return { kind: "FY", year: 2000 + y2, sub: 0, months: 12 };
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

type PkgKey =
  | "SHIPMENTS_TONS"
  | "MILL_PROD_TONS"
  | "MILL_CAP_TONS"
  | "MILL_OPER_RATE_PCT"
  | "INTERNAL_BOX_TONS"
  | "INTEGRATION_RATE_PCT"
  | "REALIZED_PRICE_PER_TON"
  | "RAWMAT_COST_PER_TON"
  | "UNIT_SPREAD_PER_TON"
  | "UNIT_EBITDA_PER_TON"
  | "PRICE_MIX_GROWTH_PCT"
  | "VOLUME_GROWTH_PCT"
  | "ORGANIC_GROWTH_PCT"
  | "CORRUGATED_REV"
  | "BEVERAGE_CAN_REV"
  | "PLASTICS_REV"
  | "OTHER_PKG_REV"
  | "TOTAL_REVENUE"
  | "RAWMAT_COST"
  | "RAWMAT_COST_PCT"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "SGA_EXPENSE"
  | "DA_EXPENSE"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_CONVERSION_PCT"
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "NET_LEVERAGE";

interface ClassifiedPkgRow {
  key: PkgKey;
  priority: number;
}

function classifyPkgRow(rawLabel: string): ClassifiedPkgRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 160) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const hasPerTonMarker =
    /(?:^|[\s($€£¥₹₩]|(?<=[A-Z]{3}))\/\s*(?:ton(?:ne)?|mt|st|kt|msf|can|unit)\b|\bper\s+(?:short\s+|metric\s+)?(?:ton(?:ne)?|mt|st|msf|can|unit)\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|illustrative|run[- ]rate)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);
  const hasLargeMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK},?\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|tn|bn|mm|mn|[TBM])\\b|\\b(?:amounts?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:trillions?|millions?|billions?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|MMT|kT|MT|M\s*tons?|K\s*tons?|tons?|tonnes?|short\s+tons?|metric\s+tons?|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Per-Ton Economics ($/Ton) — matched BEFORE dollar totals!
  if (hasPerTonMarker && !hasPctMarker && !hasLargeMoneyScaleMarker) {
    if (/\b(?:(?:realized|average|avg\.?|selling|net)?\s*(?:containerboard|corrugated|paperboard|packaging|linerboard|mill)?\s*(?:price|pricing|selling\s+price))\b/i.test(l)) {
      return { key: "REALIZED_PRICE_PER_TON", priority: prio };
    }
    if (/\b(?:(?:occ|fiber|fibre|pulp|resin|aluminum|raw\s+material|input)\s+(?:cost|price))\b/i.test(l)) {
      return { key: "RAWMAT_COST_PER_TON", priority: prio };
    }
    if (/\b(?:(?:unit\s+|fiber\s+|metal\s+|conversion\s+|packaging\s+)?spread|mill\s+spread)\b/i.test(l)) {
      return { key: "UNIT_SPREAD_PER_TON", priority: prio };
    }
    if (/\b(?:(?:unit\s+)?(?:adj\.?|adjusted)?\s*ebitda)\b/i.test(l)) {
      return { key: "UNIT_EBITDA_PER_TON", priority: prio };
    }
  }

  // 2. Percentages, Operating Rates, Integration Rate, Organic Growth & Leverage Multiples
  if (/\b(?:(?:mill|plant|containerboard|paperboard|can\s+plant)\s+(?:operating|utilization)\s+rate|mill\s+utilization)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "MILL_OPER_RATE_PCT", priority: prio };
  }
  if (/\b(?:(?:vertical\s+)?integration\s+rate|box\s+plant\s+integration)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "INTEGRATION_RATE_PCT", priority: prio };
  }
  if (/\b(?:price\s*(?:\/|and|&)\s*mix\s+(?:growth|change|impact|variance)|packaging\s+price\s+growth)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "PRICE_MIX_GROWTH_PCT", priority: prio };
  }
  if (/\b(?:(?:shipment|box|packaging|container)\s+volume\s+(?:growth|change)|volume\s+growth)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "VOLUME_GROWTH_PCT", priority: prio };
  }
  if (/\b(?:organic\s+(?:revenue|sales|net\s+sales)\s+growth)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "ORGANIC_GROWTH_PCT", priority: prio };
  }
  if (
    /\b(?:raw\s+materials?|occ|fiber|fibre|resin|aluminum|input)\s+costs?\b/i.test(lClean) &&
    (hasPctMarker || /\b(?:as\s+%\s+of\s+(?:rev|sales)|ratio|share)\b/i.test(l)) &&
    !hasMoneyScaleMarker &&
    !hasPerTonMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "RAWMAT_COST_PCT", priority: prio };
  }
  if (/\b(?:gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    const isSegMgn = /\b(?:corrugated|containerboard|paperboard|beverage|metal|can|plastic|flexible|rigid|segment)\b/i.test(lClean);
    return { key: "GROSS_MARGIN_PCT", priority: isNonGaap ? 1 : isSegMgn ? 1 : isTotal ? 3 : 2 };
  }
  if (/\b(?:(?:adj\.?|adjusted)?\s*ebitda\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    const isSegMgn = /\b(?:corrugated|containerboard|paperboard|beverage|metal|can|plastic|flexible|rigid|segment)\b/i.test(lClean);
    const isAdj = /\b(?:adj\.?|adjusted)\b/i.test(lClean);
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: isNonGaap ? 1 : isSegMgn ? 1 : isTotal ? 4 : isAdj ? 3 : 2 };
  }
  if (/\b(?:fcf\s+conversion(?:\s+rate|\s*%|\s*of\s*ebitda)?|free\s+cash\s+flow\s+conversion)\b/i.test(l) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "FCF_CONVERSION_PCT", priority: prio };
  }
  if (/\b(?:net\s+debt\s*(?:to|\/)\s*(?:ltm\s+|ttm\s+)?(?:adj\.?|adjusted)?\s*ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "NET_LEVERAGE", priority: prio };
  }

  // 3. Physical Tonnage / Capacity / Internal Consumption (non-money volume!)
  if (/\b(?:(?:internal|integrated|converting\s+plant)\s+(?:box\s+plant\s+)?(?:consumption|shipments?|tons?)|containerboard\s+consumed\s+internally)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !hasPerTonMarker) {
    return { key: "INTERNAL_BOX_TONS", priority: prio };
  }
  if (/\b(?:(?:mill|plant|containerboard|paperboard|packaging)\s+(?:nameplate\s+|installed\s+|total\s+)?capacity)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !hasPerTonMarker && !/\b(?:utilization|operating)\b/i.test(l)) {
    return { key: "MILL_CAP_TONS", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (/\b(?:(?:mill|containerboard|paperboard|plant)\s+(?:production(?:\s+volume)?|output|produced))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !hasPerTonMarker) {
    return { key: "MILL_PROD_TONS", priority: prio };
  }
  if (/\b(?:(?:total\s+)?(?:packaging|containerboard|corrugated(?:\s+box)?|paperboard|mill|box|beverage\s+can)\s+(?:shipments?|volume)(?:\s+shipped)?|total\s+tonnage)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !hasPerTonMarker && !/\b(?:internal|growth|change|revenues?|sales)\b/i.test(l)) {
    return { key: "SHIPMENTS_TONS", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }

  // 4. COGS & Raw Material Dollar Costs (matched BEFORE revenue lines!)
  if (/\b(?:(?:raw\s+materials?|occ\s+fiber|fiber|fibre|resin|ethylene\s+vinyl\s+resin|aluminum\s+sheet)\s+(?:costs?|expenses?|spend))\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "RAWMAT_COST", priority: prio };
  }
  if (/\b(?:cost\s+of\s+(?:revenues?|sales?|goods\s+sold|products?\s+sold)|\bcogs\b)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    // RT83-07: Demote segment COGS below consolidated COGS!
    const isSegCogs = /\b(?:corrugated|containerboard|paperboard|beverage|metal|can|plastic|flexible|rigid|segment)\b/i.test(lClean);
    return { key: "COGS", priority: isNonGaap ? 1 : isSegCogs ? 1 : isTotal ? 3 : 2 };
  }

  // 5. Packaging Revenue Mix & Total Revenue
  const isNonRevGuard = /\b(?:cost\s+of|deferred|unearned)\b/i.test(lClean);
  if (!isNonRevGuard && !hasPctMarker && !hasPerTonMarker) {
    if (
      (/\b(?:total\s+(?:packaging\s+|operating\s+)?(?:revenues?|net\s+sales(?:\s+and\s+other\s+revenues?)?)|consolidated\s+(?:revenues?|net\s+sales)|net\s+sales\s*[—–-]\s*consolidated|^net\s+(?:sales|revenues?)$|^revenues?$)\b/i.test(lClean)) &&
      !/\b(?:corrugated|containerboard|paperboard|beverage|metal|can|plastic|rigid|flexible|consumer|folding|carton|closures?|food|industrial|growth|yoy|qoq)\b/i.test(l) &&
      !/^\s*other\b/i.test(lClean)
    ) {
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
    }
    if (/\b(?:(?:corrugated|containerboard|paperboard|fiber[- ]based|folding\s+carton|carton|industrial\s+paper)(?:\s+packaging)?\s+(?:revenues?|net\s+sales|sales))\b/i.test(lClean) && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
      return { key: "CORRUGATED_REV", priority: prio };
    }
    if (/\b(?:(?:metal\s+beverage|aluminum\s+beverage|beverage\s*(?:&|and)\s*food|beverage|metal|aluminum|steel)\s+(?:cans?|containers?|packaging)\s+(?:revenues?|net\s+sales|sales))\b/i.test(lClean) && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
      return { key: "BEVERAGE_CAN_REV", priority: prio };
    }
    if (/\b(?:(?:rigid|flexible|polymer|plastic|protective|closures?)\s+(?:plastics?\s+)?(?:packaging\s+)?(?:revenues?|net\s+sales|sales))\b/i.test(lClean) && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
      return { key: "PLASTICS_REV", priority: prio };
    }
    if (/\b(?:(?:other|consumer|food)\s+(?:packaging\s+)?(?:revenues?|net\s+sales|sales))\b/i.test(lClean) && !/\b(?:total|growth|yoy|qoq)\b/i.test(l)) {
      return { key: "OTHER_PKG_REV", priority: prio };
    }
  }

  // 6. Gross Profit, SG&A, D&A, Adjusted EBITDA, OCF, CapEx, FCF & Net Debt
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:margin|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio };
  }
  if (/\b(?:(?:sg&a|selling,?\s+general\s+and\s+administrative|general\s+and\s+administrative)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:ratio|%|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "SGA_EXPENSE", priority: prio };
  }
  if (/\b(?:depreciation(?:,?\s+(?:depletion\s+)?(?:and|&)\s+amortization|\s*,\s*amortization\s+and\s+cost\s+of\s+timber\s+harvested)|\bd&a\b|\bdd&a\b)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "DA_EXPENSE", priority: prio };
  }
  if (/\b(?:(?:adjusted|adj\.?)\s+ebitda|\bebitda\b)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:margin|conversion|debt|leverage|growth|yoy|qoq)\b/i.test(l)) {
    // RT83-07: Never let Pro Forma / Illustrative Adjusted EBITDA override GAAP/reported Adjusted EBITDA!
    return { key: "ADJ_EBITDA", priority: isNonGaap ? 1 : /\b(?:adjusted|adj\.?)\b/i.test(lClean) ? 3 : prio };
  }
  if (/\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:provided\s+by|generated\s+(?:by|from)|from)\s+(?:operating\s+activities|operations)|\bocf\b)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "OCF", priority: prio };
  }
  if (/\b(?:capital\s+(?:expenditures?|spending)|(?:additions|purchases)\s+to\s+property,?\s+plant\s+and\s+equipment|purchases\s+of\s+property,?\s+plant\s+and\s+equipment|\bcapex\b)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:intensity|%|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "CAPEX", priority: prio };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:conversion|margin|yield|growth|yoy|qoq)\b/i.test(l)) {
    const isAdjFcf = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "FCF", priority: isNonGaap ? 1 : isAdjFcf ? 2 : isTotal ? 3 : 2 };
  }
  if (/\b(?:net\s+debt)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:ebitda|leverage|ratio|coverage|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: prio };
  }
  if (/\b(?:(?:total|gross)\s+(?:debt(?:\s+and\s+finance\s+lease\s+obligations)?|borrowings)|short[- ]term\s+and\s+long[- ]term\s+debt)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:net|ebitda|leverage|service|due\s+in|maturit|current\s+portion)\b/i.test(l)) {
    return { key: "TOTAL_DEBT", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (/\b(?:long[- ]term\s+debt)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:net|ebitda|leverage|service|due\s+in|maturit|current\s+portion|short[- ]term)\b/i.test(l)) {
    return { key: "TOTAL_DEBT", priority: 1 };
  }
  if (/\b(?:cash\s+and\s+cash\s+equivalents?|unrestricted\s+cash|\bcash\b)\b/i.test(lClean) && !hasPctMarker && !hasPerTonMarker && !/\b(?:flow|operating|free|provided|used|paid|restricted|sweep|beginning|ending|opening|closing|start\s+of|end\s+of|change\s+in|balance\s+at)\b/i.test(l)) {
    return { key: "CASH_EQUIV", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<PkgKey>([
  "MILL_OPER_RATE_PCT",
  "INTEGRATION_RATE_PCT",
  "PRICE_MIX_GROWTH_PCT",
  "VOLUME_GROWTH_PCT",
  "ORGANIC_GROWTH_PCT",
  "RAWMAT_COST_PCT",
  "GROSS_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "FCF_CONVERSION_PCT",
]);
const MONEY_KEYS = new Set<PkgKey>([
  "CORRUGATED_REV",
  "BEVERAGE_CAN_REV",
  "PLASTICS_REV",
  "OTHER_PKG_REV",
  "TOTAL_REVENUE",
  "RAWMAT_COST",
  "COGS",
  "GROSS_PROFIT",
  "SGA_EXPENSE",
  "DA_EXPENSE",
  "ADJ_EBITDA",
  "OCF",
  "CAPEX",
  "FCF",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
]);
const TON_KEYS = new Set<PkgKey>(["SHIPMENTS_TONS", "MILL_PROD_TONS", "MILL_CAP_TONS", "INTERNAL_BOX_TONS"]);
const PER_TON_KEYS = new Set<PkgKey>(["REALIZED_PRICE_PER_TON", "RAWMAT_COST_PER_TON", "UNIT_SPREAD_PER_TON", "UNIT_EBITDA_PER_TON"]);

const CORE_PKG_KEYS = new Set<PkgKey>([
  "SHIPMENTS_TONS",
  "MILL_PROD_TONS",
  "MILL_CAP_TONS",
  "MILL_OPER_RATE_PCT",
  "INTERNAL_BOX_TONS",
  "INTEGRATION_RATE_PCT",
  "REALIZED_PRICE_PER_TON",
  "UNIT_SPREAD_PER_TON",
  "UNIT_EBITDA_PER_TON",
  "CORRUGATED_REV",
  "BEVERAGE_CAN_REV",
  "PLASTICS_REV",
  "RAWMAT_COST",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedPkgRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonPackagingSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitPkgBanner =
    /\b(?:smurfit\s+westrock|westrock|international\s+paper|packaging\s+corp|ball\s+corp|crown\s+holdings|amcor|berry\s+global|graphic\s+packaging|sonoco|sealed\s+air|silgan|mondi|ds\s+smith|containerboard|corrugated\s+packaging|paperboard|beverage\s+cans?|packaging\s+(?:and|&)\s+containers?)\b/i.test(
      combined,
    );
  const hasTruePkgKey = rows.some((r) =>
    ["INTEGRATION_RATE_PCT", "INTERNAL_BOX_TONS", "CORRUGATED_REV", "BEVERAGE_CAN_REV", "PLASTICS_REV"].includes(
      r.classified.key,
    ),
  );
  // RT83-05: Strictly reject Steel/Metals/Mining, Chemicals/Refining (without falsely rejecting EVOH/ethylene-vinyl packaging resins!), Waste, Agri/CPG, Lessors, Airlines, Banks, REITs, BDCs, Clean Energy, Life Sciences, SaaS
  const isHardOtherSector =
    /\b(?:crack\s+spread|3-2-1|barrels?\s+per\s+day|\bbpd\b|refining\s+throughput|ethylene\s+(?:cracker|plant|margin|spread|capacity)|steam\s+cracker|petrochemical|steel\s+mill|crude\s+steel|blast\s+furnace|pig\s+iron|iron\s+ore|hot[- ]rolled|flat[- ]rolled|rebar\b|smelter|alumina\b|bauxite\b|coking\s+coal|met\s+coal|ore\s+milled|head\s+grade|arcelormittal|nucor|tipping\s+fee|landfill\s+airspace|harvest\s+acres|trade\s+promotion|case\s+volume|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|\bffo\b|\baffo\b|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|bioreactor|pull[- ]through|consumables?\s+revenues?|gross[- ]to[- ]net|\bgtn\b|rnpv\b|\barr\b|\bndr\b|\bgrr\b|crpo\b|pue\b|critical\s+it\s+load|proved\s+reserves|combined\s+ratio|tvpi\b|moic\b)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  if (!hasExplicitPkgBanner && !hasTruePkgKey) return true;
  if (!rows.some((r) => CORE_PKG_KEYS.has(r.classified.key))) return true;
  return false;
}

export function runPackagingContainersAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: PkgAuditOptions,
): PkgAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: PkgAuditCheck[] = [];
  const schedule: PkgPeriodSchedule[] = [];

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
        standardLabel: "Institutional Packaging, Paperboard, Corrugated & Beverage Containers",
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
      const classified = classifyPkgRow(label);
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
    if (isNonPackagingSheet(sheet.name, bannerText, extractedRows, numericDataLabelList.join(" "))) continue;

    // Consensus currency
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

    // Per-key whole-percent vs decimal voting (RT83-01: wholeLo = 1.05 so surge decimals like 1.005 = 100.5% are NOT divided by 100!)
    const keyUsesWholePct = new Map<PkgKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      const wholeLo = pk === "FCF_CONVERSION_PCT" ? 2.5 : 1.05;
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
        ref: PkgCellRef;
        priority: number;
        scale: number;
        ccy: string;
        unitFamily?: PkgUnitFamily;
      }

      const vals = new Map<PkgKey, ValEntry>();
      const errKeys = new Map<PkgKey, { code: string; ref: PkgCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: PkgCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
        } else if (TON_KEYS.has(key)) {
          // RT83-02: Never multiply bare trailing `t` (metric tonne) by 1e12 on physical volume keys!
          const baseTonScale = parsed.inlineTonScale ?? inferTonScaleFromText(er.label);
          const safeInlineScale = parsed.hadBareT ? 1 : parsed.inlineScale ?? 1;
          usedScale = baseTonScale * safeInlineScale;
          v = v * usedScale;
        } else if (PER_TON_KEYS.has(key)) {
          if (parsed.inlineScale !== undefined && !parsed.hadBareT) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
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
            unitFamily: TON_KEYS.has(key) || PER_TON_KEYS.has(key) ? inferVolumeUnitFamily(er.label) : undefined,
          });
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set(
        [...vals.entries()]
          .filter(([k]) => MONEY_KEYS.has(k) || PER_TON_KEYS.has(k))
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: PkgCheckUnit,
        status: PkgCheckStatus,
        detail: string,
        refs: PkgCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `PKG-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: PkgCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy).filter(Boolean));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "PKG_CURRENCY_MISMATCH",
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
          `PKG_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const shipTonsE = vals.get("SHIPMENTS_TONS");
      const millProdE = vals.get("MILL_PROD_TONS");
      const millCapE = vals.get("MILL_CAP_TONS");
      const millRateE = vals.get("MILL_OPER_RATE_PCT");
      const intBoxE = vals.get("INTERNAL_BOX_TONS");
      const integRateE = vals.get("INTEGRATION_RATE_PCT");
      const pxTonE = vals.get("REALIZED_PRICE_PER_TON");
      const rawTonE = vals.get("RAWMAT_COST_PER_TON");
      const spreadTonE = vals.get("UNIT_SPREAD_PER_TON");
      const ebTonE = vals.get("UNIT_EBITDA_PER_TON");
      const pmGrowE = vals.get("PRICE_MIX_GROWTH_PCT");
      const volGrowE = vals.get("VOLUME_GROWTH_PCT");
      const orgGrowE = vals.get("ORGANIC_GROWTH_PCT");
      const corrRevE = vals.get("CORRUGATED_REV");
      const canRevE = vals.get("BEVERAGE_CAN_REV");
      const plastRevE = vals.get("PLASTICS_REV");
      const otherRevE = vals.get("OTHER_PKG_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const rawCostE = vals.get("RAWMAT_COST");
      const rawCostPctE = vals.get("RAWMAT_COST_PCT");
      const cogsE = vals.get("COGS");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN_PCT");
      const sgaE = vals.get("SGA_EXPENSE");
      const daE = vals.get("DA_EXPENSE");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebMgnE = vals.get("ADJ_EBITDA_MARGIN_PCT");
      const ocfE = vals.get("OCF");
      const capexE = vals.get("CAPEX");
      const fcfE = vals.get("FCF");
      const fcfConvE = vals.get("FCF_CONVERSION_PCT");
      const debtE = vals.get("TOTAL_DEBT");
      const cashE = vals.get("CASH_EQUIV");
      const netDebtE = vals.get("NET_DEBT");
      const netLevE = vals.get("NET_LEVERAGE");

      // RT83-06: Handle mixed-sign P&L statements independently per expense line (e.g. COGS=+7000, SG&A=-1000)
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
      const multTol = 0.04;
      const isAmbiguousYtd = pInfo.kind === "YTD" && pInfo.months === 0;
      const annFactor = pInfo.months > 0 && pInfo.months < 12 ? 12 / pInfo.months : 1;

      // Domain guards
      let shipInv = false;
      let millProdInv = false;
      let millCapInv = false;
      let millRateInv = false;
      let intBoxInv = false;
      let integRateInv = false;
      let totRevInv = false;
      let gmInv = false;
      let rawPctInv = false;
      let debtInv = false;
      let cashInv = false;

      if (shipTonsE && shipTonsE.value <= 0) {
        shipInv = true;
        pushCheck("PKG_SHIP_DOMAIN_ERR", `Non-Positive Packaging Shipments (${pc.label})`, "> 0 tons", shipTonsE.value, "TONS", "FAIL", `Shipments volume must be positive.`, [shipTonsE.ref]);
      }
      if (millCapE && millCapE.value <= 0) {
        millCapInv = true;
        pushCheck("PKG_CAP_DOMAIN_ERR", `Non-Positive Mill Capacity (${pc.label})`, "> 0 tons", millCapE.value, "TONS", "FAIL", `Mill capacity must be positive.`, [millCapE.ref]);
      }
      if (millProdE && millProdE.value < 0) {
        millProdInv = true;
        pushCheck("PKG_PROD_DOMAIN_ERR", `Negative Mill Production (${pc.label})`, ">= 0 tons", millProdE.value, "TONS", "FAIL", `Mill production cannot be negative.`, [millProdE.ref]);
      }
      // RT83-01: Align surge tolerance at 1.05x nameplate across both production and mill operating rate!
      if (millProdE && !millProdInv && millCapE && !millCapInv && millProdE.value > millCapE.value * 1.05) {
        millProdInv = true;
        pushCheck("PKG_PROD_EXCEEDS_CAP_ERR", `Mill Production Exceeds Nameplate Capacity (${pc.label})`, `<= ${formatPkgTons(millCapE.value)}`, millProdE.value, "TONS", "FAIL", `Mill Production (${formatPkgTons(millProdE.value)}) exceeds 105% of Nameplate Capacity (${formatPkgTons(millCapE.value)}).`, [millProdE.ref, millCapE.ref]);
      }
      if (millRateE && (millRateE.value < 0 || millRateE.value > 1.05)) {
        millRateInv = true;
        pushCheck("PKG_OPER_RATE_DOMAIN_ERR", `Mill Operating Rate Out of Bounds (${pc.label})`, "0.00% .. 105.00%", millRateE.value, "PERCENT", "FAIL", `Mill Operating Rate (${(millRateE.value * 100).toFixed(1)}%) is outside [0%, 105%].`, [millRateE.ref]);
      }
      if (intBoxE && intBoxE.value < 0) {
        intBoxInv = true;
        pushCheck("PKG_INT_BOX_DOMAIN_ERR", `Negative Internal Box Consumption (${pc.label})`, ">= 0 tons", intBoxE.value, "TONS", "FAIL", `Internal box plant consumption cannot be negative.`, [intBoxE.ref]);
      }
      if (intBoxE && !intBoxInv && millProdE && !millProdInv && intBoxE.value > millProdE.value * 1.01) {
        intBoxInv = true;
        pushCheck("PKG_INT_EXCEEDS_PROD_ERR", `Internal Box Consumption Exceeds Mill Production (${pc.label})`, `<= ${formatPkgTons(millProdE.value)}`, intBoxE.value, "TONS", "FAIL", `Internal consumption (${formatPkgTons(intBoxE.value)}) exceeds Mill Production (${formatPkgTons(millProdE.value)}).`, [intBoxE.ref, millProdE.ref]);
      }
      if (integRateE && (integRateE.value < 0 || integRateE.value > 1.05)) {
        integRateInv = true;
        pushCheck("PKG_INTEG_RATE_DOMAIN_ERR", `Vertical Integration Rate Out of Bounds (${pc.label})`, "0.00% .. 105.00%", integRateE.value, "PERCENT", "FAIL", `Vertical Integration Rate (${(integRateE.value * 100).toFixed(1)}%) is outside [0%, 105%].`, [integRateE.ref]);
      }
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("PKG_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Packaging Revenue must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("PKG_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(1)}%) cannot exceed 100.0%.`, [gmE.ref]);
      }
      if (rawCostPctE && (rawCostPctE.value < 0 || rawCostPctE.value > 1.0)) {
        rawPctInv = true;
        pushCheck("PKG_RAWMAT_PCT_DOMAIN_ERR", `Raw Material Cost % Out of Bounds (${pc.label})`, "0.00% .. 100.00%", rawCostPctE.value, "PERCENT", "FAIL", `Raw Material Cost % (${(rawCostPctE.value * 100).toFixed(1)}%) is outside [0%, 100%].`, [rawCostPctE.ref]);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("PKG_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("PKG_CASH_DOMAIN_ERR", `Negative Cash / Bank Overdraft (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash and Cash Equivalents (${formatPkgMoney(cashE.value, cashE.ccy)}) is negative (bank overdraft) and cannot be silently inverted via Math.abs.`, [cashE.ref], undefined, cashE.ccy);
      }

      // 1. Shipments × Realized Price ($/Unit) = Packaging Revenue Proof
      const shipOrPxIsCorrugatedSpecific = Boolean(
        corrRevE &&
        (/\b(?:containerboard|corrugated|paperboard|linerboard|kraft|boxboard|carton)\b/i.test(shipTonsE?.ref.label ?? "") ||
          /\b(?:containerboard|corrugated|paperboard|linerboard|kraft|boxboard|carton)\b/i.test(pxTonE?.ref.label ?? "")),
      );
      const hasOtherSegments = Boolean(canRevE || plastRevE || otherRevE);
      // RT83-12: Do NOT silently fall back to corrRevE when totRevE is invalid and other segments exist!
      const shipRevTargetE = shipOrPxIsCorrugatedSpecific
        ? corrRevE
        : corrRevE && !hasOtherSegments
          ? corrRevE
          : totRevE
            ? totRevInv
              ? undefined
              : totRevE
            : corrRevE;
      const shipPxUnitCompat =
        !shipTonsE || !pxTonE || areUnitFamiliesCompatible(shipTonsE.unitFamily ?? "TON", pxTonE.unitFamily ?? "TON");
      if (shipTonsE && !shipInv && pxTonE && shipRevTargetE) {
        if (!shipPxUnitCompat) {
          warnings.push(
            `Skipped Shipments × Price proof on ${sheet.name} (${pc.label}): incompatible unit families (${shipTonsE.unitFamily} vs ${pxTonE.unitFamily}).`,
          );
        } else if (!hasCurrencyMismatch("Packaging Shipments Revenue", "CURRENCY", [pxTonE, shipRevTargetE])) {
          const expRev = shipTonsE.value * pxTonE.value;
          const diff = shipRevTargetE.value - expRev;
          const tol = Math.max(localMoneyTol(shipRevTargetE), 0.005 * Math.max(Math.abs(expRev), Math.abs(shipRevTargetE.value)));
          pushCheck(
            "PKG_SHIPMENTS_REV_PROOF",
            `Packaging Shipments × Realized Price Proof (${pc.label})`,
            expRev,
            shipRevTargetE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Shipments (${formatPkgTons(shipTonsE.value)}) × Realized Price (${formatPkgPerTon(pxTonE.value, pxTonE.ccy)}) = ${formatPkgMoney(expRev, shipRevTargetE.ccy)} vs ${shipRevTargetE.ref.label ?? "Revenue"} ${formatPkgMoney(shipRevTargetE.value, shipRevTargetE.ccy)}.`,
            [shipTonsE.ref, pxTonE.ref, shipRevTargetE.ref],
            diff,
            shipRevTargetE.ccy,
          );
        }
      }

      // 2. Mill Operating Rate Proof (Mill Production / Mill Nameplate Capacity)
      if (millProdE && !millProdInv && millCapE && !millCapInv && millRateE && !millRateInv) {
        const expRate = millProdE.value / millCapE.value;
        const diff = millRateE.value - expRate;
        pushCheck(
          "PKG_MILL_UTIL_PROOF",
          `Mill Operating Rate Proof (Production ÷ Capacity) (${pc.label})`,
          expRate,
          millRateE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Mill Production (${formatPkgTons(millProdE.value)}) / Capacity (${formatPkgTons(millCapE.value)}) = ${(expRate * 100).toFixed(2)}% vs reported ${(millRateE.value * 100).toFixed(2)}%.`,
          [millProdE.ref, millCapE.ref, millRateE.ref],
          diff,
        );
      }

      // 3. Vertical Integration Rate Proof (Internal Box Consumption / Mill Production)
      if (intBoxE && !intBoxInv && millProdE && !millProdInv && millProdE.value > 0 && integRateE && !integRateInv) {
        const expInteg = intBoxE.value / millProdE.value;
        const diff = integRateE.value - expInteg;
        pushCheck(
          "PKG_INTEGRATION_RATE_PROOF",
          `Vertical Integration Rate Proof (Internal Box ÷ Mill Prod) (${pc.label})`,
          expInteg,
          integRateE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Internal Box Consumption (${formatPkgTons(intBoxE.value)}) / Mill Production (${formatPkgTons(millProdE.value)}) = ${(expInteg * 100).toFixed(2)}% vs reported ${(integRateE.value * 100).toFixed(2)}%.`,
          [intBoxE.ref, millProdE.ref, integRateE.ref],
          diff,
        );
      }

      // 4. Packaging Revenue Mix Bridge
      const revParts = [corrRevE, canRevE, plastRevE, otherRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && revParts.length >= 2) {
        if (!hasCurrencyMismatch("Packaging Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          pushCheck(
            "PKG_REV_MIX_PROOF",
            `Packaging Revenue Mix Bridge (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of packaging segments = ${formatPkgMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatPkgMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.map((r) => r.ref), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 5. Organic Revenue Growth Bridge (RT83-10: supports BOTH additive Price/Mix + Volume and multiplicative (1+p)(1+v)-1!)
      if (pmGrowE && volGrowE && orgGrowE) {
        const expAdd = pmGrowE.value + volGrowE.value;
        const expMult = (1 + pmGrowE.value) * (1 + volGrowE.value) - 1;
        const diffAdd = orgGrowE.value - expAdd;
        const diffMult = orgGrowE.value - expMult;
        const useMult = Math.abs(diffMult) < Math.abs(diffAdd);
        const expOrg = useMult ? expMult : expAdd;
        const diff = useMult ? diffMult : diffAdd;
        pushCheck(
          "PKG_ORGANIC_GROWTH_PROOF",
          `Organic Revenue Growth Bridge (Price/Mix + Volume) (${pc.label})`,
          expOrg,
          orgGrowE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Price/Mix (${(pmGrowE.value * 100).toFixed(2)}%) ${useMult ? "×" : "+"} Volume (${(volGrowE.value * 100).toFixed(2)}%) = ${(expOrg * 100).toFixed(2)}% (${useMult ? "multiplicative" : "additive"}) vs reported ${(orgGrowE.value * 100).toFixed(2)}%.`,
          [pmGrowE.ref, volGrowE.ref, orgGrowE.ref],
          diff,
        );
      }

      // 6. Raw Material Cost % of Revenue Proof
      if (rawCostE && totRevE && !totRevInv && rawCostPctE && !rawPctInv) {
        if (!hasCurrencyMismatch("Raw Material Cost %", "PERCENT", [rawCostE, totRevE])) {
          const expRawPct = Math.abs(rawCostE.value) / totRevE.value;
          const diff = rawCostPctE.value - expRawPct;
          pushCheck(
            "PKG_RAWMAT_COST_PCT_PROOF",
            `Raw Material Cost % of Revenue Proof (${pc.label})`,
            expRawPct,
            rawCostPctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Raw Material Cost (${formatPkgMoney(Math.abs(rawCostE.value), totRevE.ccy)}) / Total Revenue (${formatPkgMoney(totRevE.value, totRevE.ccy)}) = ${(expRawPct * 100).toFixed(2)}% vs reported ${(rawCostPctE.value * 100).toFixed(2)}%.`,
            [rawCostE.ref, totRevE.ref, rawCostPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 7. Unit Fiber / Metal Conversion Spread ($/Ton) Proof
      if (pxTonE && rawTonE && spreadTonE) {
        if (!hasCurrencyMismatch("Unit Fiber/Metal Spread", "PER_TON", [pxTonE, rawTonE, spreadTonE])) {
          const expSpread = pxTonE.value - Math.abs(rawTonE.value);
          const diff = spreadTonE.value - expSpread;
          const tol = Math.max(1.0, 0.005 * Math.abs(expSpread));
          pushCheck(
            "PKG_UNIT_SPREAD_PROOF",
            `Unit Fiber/Metal Spread Proof (Price/Ton − RawMat/Ton) (${pc.label})`,
            expSpread,
            spreadTonE.value,
            "PER_TON",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Realized Price (${formatPkgPerTon(pxTonE.value, spreadTonE.ccy)}) − RawMat Cost (${formatPkgPerTon(Math.abs(rawTonE.value), spreadTonE.ccy)}) = ${formatPkgPerTon(expSpread, spreadTonE.ccy)} vs reported ${formatPkgPerTon(spreadTonE.value, spreadTonE.ccy)}.`,
            [pxTonE.ref, rawTonE.ref, spreadTonE.ref],
            diff,
            spreadTonE.ccy,
          );
        }
      }

      // 8. Unit Adjusted EBITDA per Ton Proof (Adj EBITDA / Shipments Tons; RT83-04 & RT83-09 unit-family & multi-segment guards!)
      if (ebitdaE && shipTonsE && !shipInv && ebTonE) {
        const ebUnitCompat = areUnitFamiliesCompatible(shipTonsE.unitFamily ?? "TON", ebTonE.unitFamily ?? "TON");
        if (!ebUnitCompat) {
          warnings.push(
            `Skipped Unit EBITDA per Ton proof on ${sheet.name} (${pc.label}): incompatible unit families (${shipTonsE.unitFamily} vs ${ebTonE.unitFamily}).`,
          );
        } else if (!hasCurrencyMismatch("Unit EBITDA per Ton", "PER_TON", [ebitdaE, ebTonE])) {
          const expEbTon = ebitdaE.value / shipTonsE.value;
          const diff = ebTonE.value - expEbTon;
          const tol = Math.max(1.0, 0.005 * Math.abs(expEbTon));
          const isPass = Math.abs(diff) <= tol;
          const isMultiSegSegmentShip =
            !isPass &&
            shipOrPxIsCorrugatedSpecific &&
            hasOtherSegments &&
            ebTonE.value < expEbTon;
          pushCheck(
            "PKG_EBITDA_PER_TON_PROOF",
            `Unit Adjusted EBITDA per Ton Proof (EBITDA ÷ Shipments) (${pc.label})`,
            expEbTon,
            ebTonE.value,
            "PER_TON",
            isPass ? "PASS" : isMultiSegSegmentShip ? "WARNING" : "FAIL",
            isMultiSegSegmentShip
              ? `Consolidated Adj EBITDA (${formatPkgMoney(ebitdaE.value, ebitdaE.ccy)}) / segment-scoped Shipments (${formatPkgTons(shipTonsE.value)}) = ${formatPkgPerTon(expEbTon, ebTonE.ccy)} vs reported ${formatPkgPerTon(ebTonE.value, ebTonE.ccy)} (multi-segment issuer — verify segment-level EBITDA denominator).`
              : `Adj EBITDA (${formatPkgMoney(ebitdaE.value, ebitdaE.ccy)}) / Shipments (${formatPkgTons(shipTonsE.value)}) = ${formatPkgPerTon(expEbTon, ebTonE.ccy)} vs reported ${formatPkgPerTon(ebTonE.value, ebTonE.ccy)}.`,
            [ebitdaE.ref, shipTonsE.ref, ebTonE.ref],
            diff,
            ebTonE.ccy,
          );
        }
      }

      // 9. Gross Profit Bridge Proof (Total Revenue - COGS = Gross Profit)
      if (totRevE && !totRevInv && cogsE && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, cogsE, gpE])) {
          const effCogs = expenseOutflow(cogsE);
          const expGp = totRevE.value - effCogs;
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, cogsE, gpE);
          pushCheck(
            "PKG_GROSS_PROFIT_PROOF",
            `Gross Profit Bridge Proof (Total Revenue − COGS) (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatPkgMoney(totRevE.value, gpE.ccy)}) − COGS (${formatPkgMoney(effCogs, gpE.ccy)}) = ${formatPkgMoney(expGp, gpE.ccy)} vs reported Gross Profit ${formatPkgMoney(gpE.value, gpE.ccy)}.`,
            [totRevE.ref, cogsE.ref, gpE.ref],
            diff,
            gpE.ccy,
          );
        }
      }

      // 10. Gross Margin Proof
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
            "PKG_GROSS_MARGIN_PROOF",
            `Gross Margin Proof (Gross Profit ÷ Total Revenue) (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatPkgMoney(effGpVal!, totRevE.ccy)}) / Total Revenue (${formatPkgMoney(totRevE.value, totRevE.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            refs,
            diff,
            totRevE.ccy,
          );
        }
      }

      // 11. Adjusted EBITDA Bridge Proof (GP - SG&A + D&A = Adj EBITDA; requires D&A & SG&A!)
      const sgaOutVal = sgaE ? expenseOutflow(sgaE) : undefined;
      if ((gpE || (totRevE && cogsE)) && sgaE && daE && ebitdaE) {
        const ebEntries = [...(gpE ? [gpE] : [totRevE!, cogsE!]), sgaE, daE, ebitdaE];
        if (!hasCurrencyMismatch("Adjusted EBITDA Bridge", "CURRENCY", ebEntries)) {
          const gpBase = gpE ? gpE.value : totRevE!.value - expenseOutflow(cogsE!);
          const expEb = gpBase - sgaOutVal! + Math.abs(daE.value);
          const diff = ebitdaE.value - expEb;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "PKG_EBITDA_BRIDGE_PROOF",
            `Adjusted EBITDA Bridge Proof (GP − SG&A + D&A) (${pc.label})`,
            expEb,
            ebitdaE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Gross Profit (${formatPkgMoney(gpBase, ebitdaE.ccy)}) − SG&A (${formatPkgMoney(sgaOutVal!, ebitdaE.ccy)}) + D&A (${formatPkgMoney(Math.abs(daE.value), ebitdaE.ccy)}) = ${formatPkgMoney(expEb, ebitdaE.ccy)} vs reported Adj EBITDA ${formatPkgMoney(ebitdaE.value, ebitdaE.ccy)}.`,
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
            "PKG_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin Proof (${pc.label})`,
            expEbMgn,
            ebMgnE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Adj EBITDA (${formatPkgMoney(ebitdaE.value, totRevE.ccy)}) / Total Revenue (${formatPkgMoney(totRevE.value, totRevE.ccy)}) = ${(expEbMgn * 100).toFixed(2)}% vs reported ${(ebMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totRevE.ref, ebMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 13. Free Cash Flow Bridge Proof (OCF - CapEx = FCF)
      if (ocfE && capexE && fcfE) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "PKG_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatPkgMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatPkgMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatPkgMoney(expFcf, fcfE.ccy)} vs reported FCF ${formatPkgMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, capexE.ref, fcfE.ref],
            diff,
            fcfE.ccy,
          );
        }
      }

      // 14. FCF Conversion Proof (FCF / Adj EBITDA)
      const effFcfE =
        fcfE ??
        (ocfE && capexE && ocfE.ccy === capexE.ccy
          ? { value: ocfE.value - Math.abs(capexE.value), ref: ocfE.ref, priority: ocfE.priority, scale: ocfE.scale, ccy: ocfE.ccy }
          : undefined);
      if (effFcfE && ebitdaE && ebitdaE.value > 0 && fcfConvE) {
        const convEntries = [...(fcfE ? [fcfE] : [ocfE!, capexE!]), ebitdaE];
        if (!hasCurrencyMismatch("FCF Conversion", "PERCENT", convEntries)) {
          const expConv = effFcfE.value / ebitdaE.value;
          const diff = fcfConvE.value - expConv;
          pushCheck(
            "PKG_FCF_CONVERSION_PROOF",
            `FCF / Adjusted EBITDA Conversion Proof (${pc.label})`,
            expConv,
            fcfConvE.value,
            "PERCENT",
            Math.abs(diff) <= 0.005 ? "PASS" : "FAIL",
            `FCF (${formatPkgMoney(effFcfE.value, effFcfE.ccy)}) / Adj EBITDA (${formatPkgMoney(ebitdaE.value, ebitdaE.ccy)}) = ${(expConv * 100).toFixed(1)}% vs reported ${(fcfConvE.value * 100).toFixed(1)}%.`,
            [...convEntries.map((e) => e.ref), fcfConvE.ref],
            diff,
            effFcfE.ccy,
          );
        }
      }

      // 15. Net Debt Bridge & Net Debt / EBITDA Leverage Proofs (RT83-06: never invert overdraft via Math.abs!)
      if (debtE && !debtInv && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "PKG_NET_DEBT_PROOF",
            `Net Debt Bridge Proof (Total Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatPkgMoney(debtE.value, netDebtE.ccy)}) − Cash (${formatPkgMoney(cashE.value, netDebtE.ccy)}) = ${formatPkgMoney(expNd, netDebtE.ccy)} vs reported Net Debt ${formatPkgMoney(netDebtE.value, netDebtE.ccy)}.`,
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
      let levCcyMismatch = false;
      const isLtmLevOnSubAnnual = Boolean(annFactor > 1 && netLevE && /\b(?:ltm|ttm)\b/i.test(netLevE.ref.label ?? ""));
      if (!isAmbiguousYtd && effNetDebtE && ebitdaE && ebitdaE.value > 0 && netLevE) {
        const levEntries = [...(netDebtE ? [netDebtE] : [debtE!, cashE!]), ebitdaE];
        if (hasCurrencyMismatch("Net Leverage", "MULTIPLE", levEntries)) {
          levCcyMismatch = true;
        } else if (isLtmLevOnSubAnnual) {
          warnings.push(
            `Skipped seasonal annualization on Net Leverage (${sheet.name} ${pc.label}): row specifies LTM/TTM EBITDA on a sub-annual (${pInfo.months}M) period.`,
          );
        } else {
          const annEb = ebitdaE.value * annFactor;
          const expLev = effNetDebtE.value / annEb;
          const diff = netLevE.value - expLev;
          pushCheck(
            "PKG_NET_LEVERAGE_PROOF",
            `Net Debt / Adjusted EBITDA Leverage Proof (${pc.label})`,
            expLev,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= multTol ? "PASS" : "FAIL",
            `Net Debt (${formatPkgMoney(effNetDebtE.value, effNetDebtE.ccy)}) / ${annFactor > 1 ? `Annualized (${annFactor}×) ` : ""}Adj EBITDA (${formatPkgMoney(annEb, ebitdaE.ccy)}) = ${expLev.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [...levEntries.map((e) => e.ref), netLevE.ref],
            diff,
            effNetDebtE.ccy,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      const repMillRate = millRateE && !millRateInv ? millRateE.value : undefined;
      const compMillRate = millProdE && !millProdInv && millCapE && !millCapInv ? millProdE.value / millCapE.value : undefined;
      const effMillRate = repMillRate ?? compMillRate;
      const watchMillRate = repMillRate !== undefined && compMillRate !== undefined ? Math.min(repMillRate, compMillRate) : effMillRate;
      if (watchMillRate !== undefined && watchMillRate < 0.85) {
        const refs = compMillRate !== undefined && (repMillRate === undefined || compMillRate < repMillRate)
          ? [...(millRateE && !millRateInv ? [millRateE.ref] : []), millProdE!.ref, millCapE!.ref]
          : [millRateE!.ref];
        pushCheck(
          "PKG_WATCH_LOW_MILL_RATE",
          `Low Mill Operating Rate Watch (< 85.0%) (${pc.label})`,
          ">= 85.00%",
          watchMillRate,
          "PERCENT",
          "WARNING",
          `Mill Operating Rate (${(watchMillRate * 100).toFixed(1)}%) is below 85.0% — elevated economic downtime and fixed mill unabsorbed overhead drag.`,
          refs,
        );
      }

      const repInteg = integRateE && !integRateInv ? integRateE.value : undefined;
      const compInteg = intBoxE && !intBoxInv && millProdE && !millProdInv && millProdE.value > 0 ? intBoxE.value / millProdE.value : undefined;
      const effInteg = repInteg ?? compInteg;
      const watchInteg = repInteg !== undefined && compInteg !== undefined ? Math.min(repInteg, compInteg) : effInteg;
      if (watchInteg !== undefined && watchInteg < 0.70) {
        const refs = compInteg !== undefined && (repInteg === undefined || compInteg < repInteg)
          ? [...(integRateE && !integRateInv ? [integRateE.ref] : []), intBoxE!.ref, millProdE!.ref]
          : [integRateE!.ref];
        pushCheck(
          "PKG_WATCH_LOW_INTEGRATION",
          `Low Vertical Integration Rate Watch (< 70.0%) (${pc.label})`,
          ">= 70.00%",
          watchInteg,
          "PERCENT",
          "WARNING",
          `Vertical Integration Rate (${(watchInteg * 100).toFixed(1)}%) is below 70.0% — elevated open-market linerboard/export spot pricing exposure.`,
          refs,
        );
      }

      const repRawPct = rawCostPctE && !rawPctInv ? rawCostPctE.value : undefined;
      const compRawPct = rawCostE && totRevE && !totRevInv && rawCostE.ccy === totRevE.ccy ? Math.abs(rawCostE.value) / totRevE.value : undefined;
      const effRawPct = repRawPct ?? compRawPct;
      const watchRawPct = repRawPct !== undefined && compRawPct !== undefined ? Math.max(repRawPct, compRawPct) : effRawPct;
      if (watchRawPct !== undefined && watchRawPct > 0.55) {
        const refs = compRawPct !== undefined && (repRawPct === undefined || compRawPct > repRawPct)
          ? [...(rawCostPctE && !rawPctInv ? [rawCostPctE.ref] : []), rawCostE!.ref, totRevE!.ref]
          : [rawCostPctE!.ref];
        pushCheck(
          "PKG_WATCH_HIGH_RAWMAT_COST",
          `Elevated Raw Material / Fiber / Resin Cost Watch (> 55.0%) (${pc.label})`,
          "<= 55.00%",
          watchRawPct,
          "PERCENT",
          "WARNING",
          `Raw Material Cost (${(watchRawPct * 100).toFixed(1)}% of revenue) exceeds 55.0% — inspect OCC/resin/aluminum pass-through lag.`,
          refs,
        );
      }

      const repEbMgn = ebMgnE?.value;
      const compEbMgn = ebitdaE && totRevE && !totRevInv && ebitdaE.ccy === totRevE.ccy ? ebitdaE.value / totRevE.value : undefined;
      const effEbMgn = repEbMgn ?? compEbMgn;
      const watchEbMgn = repEbMgn !== undefined && compEbMgn !== undefined ? Math.min(repEbMgn, compEbMgn) : effEbMgn;
      if (watchEbMgn !== undefined && watchEbMgn < 0.14) {
        const refs = compEbMgn !== undefined && (repEbMgn === undefined || compEbMgn < repEbMgn)
          ? [...(ebMgnE ? [ebMgnE.ref] : []), ebitdaE!.ref, totRevE!.ref]
          : [ebMgnE!.ref];
        pushCheck(
          "PKG_WATCH_WEAK_EBITDA_MARGIN",
          `Weak Packaging Adjusted EBITDA Margin Watch (< 14.0%) (${pc.label})`,
          ">= 14.00%",
          watchEbMgn,
          "PERCENT",
          "WARNING",
          `Adjusted EBITDA Margin (${(watchEbMgn * 100).toFixed(1)}%) is below 14.0% — sub-peer containerboard/can converting profitability.`,
          refs,
        );
      }

      if (!levCcyMismatch && effNetDebtE && ebitdaE && effNetDebtE.ccy !== ebitdaE.ccy) {
        hasCurrencyMismatch("Net Leverage", "MULTIPLE", [effNetDebtE, ebitdaE]);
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
          "PKG_WATCH_HIGH_NET_LEVERAGE",
          `Elevated Packaging Net Debt / EBITDA Leverage Watch (> 3.50x) (${pc.label})`,
          "<= 3.50x",
          watchLev,
          "MULTIPLE",
          "WARNING",
          `Net Debt / EBITDA (${watchLev.toFixed(2)}x) exceeds 3.50x — watch M&A deleveraging trajectory and dividend coverage.`,
          refs,
        );
      }

      const effGm = gmE && !gmInv ? gmE.value : effGpVal !== undefined && totRevE && !totRevInv ? effGpVal / totRevE.value : undefined;
      const effFcfConv = fcfConvE?.value ?? (effFcfE && ebitdaE && ebitdaE.value > 0 && effFcfE.ccy === ebitdaE.ccy ? effFcfE.value / ebitdaE.value : undefined);
      const effEbPerTon =
        ebTonE?.value ??
        (ebitdaE && shipTonsE && !shipInv && (shipTonsE.unitFamily === "TON" || shipTonsE.unitFamily === "SHORT_TON" || shipTonsE.unitFamily === "METRIC_TON")
          ? ebitdaE.value / shipTonsE.value
          : undefined);
      const effSpreadTon = spreadTonE?.value ?? (pxTonE && rawTonE && pxTonE.ccy === rawTonE.ccy ? pxTonE.value - Math.abs(rawTonE.value) : undefined);

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        shipmentsTons: shipTonsE?.value,
        millProdTons: millProdE?.value,
        millCapTons: millCapE?.value,
        millOperRatePct: effMillRate,
        internalBoxTons: intBoxE?.value,
        integrationRatePct: effInteg,
        realizedPricePerTon: pxTonE?.value,
        realizedPriceCcy: pxTonE?.ccy,
        rawMatCostPerTon: rawTonE?.value,
        rawMatCostPerTonCcy: rawTonE?.ccy,
        unitSpreadPerTon: effSpreadTon,
        unitSpreadCcy: spreadTonE?.ccy ?? pxTonE?.ccy,
        unitEbitdaPerTon: effEbPerTon,
        unitEbitdaCcy: ebTonE?.ccy ?? ebitdaE?.ccy,
        priceMixGrowthPct: pmGrowE?.value,
        volumeGrowthPct: volGrowE?.value,
        organicGrowthPct: orgGrowE?.value,
        corrugatedRev: corrRevE?.value,
        corrugatedRevCcy: corrRevE?.ccy,
        beverageCanRev: canRevE?.value,
        beverageCanRevCcy: canRevE?.ccy,
        plasticsRev: plastRevE?.value,
        plasticsRevCcy: plastRevE?.ccy,
        otherPkgRev: otherRevE?.value,
        otherPkgRevCcy: otherRevE?.ccy,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        rawMatCost: rawCostE?.value,
        rawMatCostCcy: rawCostE?.ccy,
        rawMatCostPct: effRawPct,
        cogs: cogsE?.value,
        cogsCcy: cogsE?.ccy,
        grossProfit: effGpVal,
        grossProfitCcy: gpE?.ccy ?? totRevE?.ccy,
        grossMarginPct: effGm,
        sgaExpense: sgaE?.value,
        sgaExpenseCcy: sgaE?.ccy,
        sgaOutflow: sgaOutVal,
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
        totalDebt: debtE?.value,
        totalDebtCcy: debtE?.ccy,
        cashEquiv: cashE?.value,
        cashEquivCcy: cashE?.ccy,
        netDebt: effNetDebtE?.value,
        netDebtCcy: effNetDebtE?.ccy,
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

  const overallStatus: PkgAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof PkgPeriodSchedule>(k: K): PkgPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const pxRow = pickLatest("realizedPricePerTon");
  const spRow = pickLatest("unitSpreadPerTon");
  const ebTonRow = pickLatest("unitEbitdaPerTon");
  const revRow = pickLatest("totalRevenue");
  const ebRow = pickLatest("adjEbitda");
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
      standardLabel: "Institutional Packaging, Paperboard, Corrugated & Beverage Containers",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestShipmentsTons: pickLatest("shipmentsTons")?.shipmentsTons,
      latestMillOperRatePct: pickLatest("millOperRatePct")?.millOperRatePct,
      latestIntegrationRatePct: pickLatest("integrationRatePct")?.integrationRatePct,
      latestRealizedPricePerTon: pxRow?.realizedPricePerTon,
      latestRealizedPriceCurrency: pxRow?.realizedPriceCcy ?? pxRow?.currency,
      latestUnitSpreadPerTon: spRow?.unitSpreadPerTon,
      latestUnitSpreadCurrency: spRow?.unitSpreadCcy ?? spRow?.currency,
      latestUnitEbitdaPerTon: ebTonRow?.unitEbitdaPerTon,
      latestUnitEbitdaCurrency: ebTonRow?.unitEbitdaCcy ?? ebTonRow?.currency,
      latestTotalRevenue: revRow?.totalRevenue,
      latestTotalRevenueCurrency: revRow?.totalRevenueCcy ?? revRow?.currency,
      latestRawMatCostPct: pickLatest("rawMatCostPct")?.rawMatCostPct,
      latestGrossMarginPct: pickLatest("grossMarginPct")?.grossMarginPct,
      latestAdjEbitda: ebRow?.adjEbitda,
      latestAdjEbitdaCurrency: ebRow?.adjEbitdaCcy ?? ebRow?.currency,
      latestAdjEbitdaMarginPct: ebRow?.adjEbitdaMarginPct ?? pickLatest("adjEbitdaMarginPct")?.adjEbitdaMarginPct,
      latestFcf: fcfRow?.fcf,
      latestFcfCurrency: fcfRow?.fcfCcy ?? fcfRow?.currency,
      latestFcfConversionPct: fcfRow?.fcfConversionPct ?? pickLatest("fcfConversionPct")?.fcfConversionPct,
      latestNetDebt: ndRow?.netDebt,
      latestNetDebtCurrency: ndRow?.netDebtCcy ?? ndRow?.currency,
      latestNetLeverage: ndRow?.netLeverage ?? pickLatest("netLeverage")?.netLeverage,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildPackagingContainersAuditMemoMarkdown(
  report: PkgAuditReport,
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
  const fmtVal = (v: number | string, u: PkgCheckUnit, ccy: string): string => {
    if (typeof v !== "number") return esc(String(v));
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "TONS") return formatPkgTons(v);
    if (u === "PER_TON") return formatPkgPerTon(v, ccy);
    return formatPkgMoney(v, ccy);
  };
  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const lines: string[] = [
    "# Crossfoot Packaging, Paperboard, Corrugated & Beverage Containers Audit Memo",
    "",
    `- **Client / Source:** ${esc(meta?.clientName || report.sourceName)}`,
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Period:** ${esc(meta?.engagementPeriod || m.latestPeriod || "Multi-Period")}`,
    `- **Standard:** ${esc(m.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${m.periodCount}`,
  ];
  if (m.latestShipmentsTons !== undefined) lines.push(`- **Packaging Shipments:** ${formatPkgTons(m.latestShipmentsTons)}`);
  if (m.latestMillOperRatePct !== undefined) lines.push(`- **Mill Operating Rate:** ${(m.latestMillOperRatePct * 100).toFixed(1)}%`);
  if (m.latestIntegrationRatePct !== undefined) lines.push(`- **Vertical Integration Rate:** ${(m.latestIntegrationRatePct * 100).toFixed(1)}%`);
  if (m.latestRealizedPricePerTon !== undefined) lines.push(`- **Realized Price / Ton:** ${formatPkgPerTon(m.latestRealizedPricePerTon, m.latestRealizedPriceCurrency ?? mCcy)}`);
  if (m.latestUnitSpreadPerTon !== undefined) lines.push(`- **Unit Fiber/Metal Spread:** ${formatPkgPerTon(m.latestUnitSpreadPerTon, m.latestUnitSpreadCurrency ?? mCcy)}`);
  if (m.latestUnitEbitdaPerTon !== undefined) lines.push(`- **Unit Adj EBITDA / Ton:** ${formatPkgPerTon(m.latestUnitEbitdaPerTon, m.latestUnitEbitdaCurrency ?? mCcy)}`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Packaging Revenue:** ${formatPkgMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? mCcy)}`);
  if (m.latestRawMatCostPct !== undefined) lines.push(`- **Raw Material Cost %:** ${(m.latestRawMatCostPct * 100).toFixed(1)}%`);
  if (m.latestGrossMarginPct !== undefined) lines.push(`- **Gross Margin:** ${(m.latestGrossMarginPct * 100).toFixed(1)}%`);
  if (m.latestAdjEbitda !== undefined) lines.push(`- **Adjusted EBITDA:** ${formatPkgMoney(m.latestAdjEbitda, m.latestAdjEbitdaCurrency ?? mCcy)}${m.latestAdjEbitdaMarginPct !== undefined ? ` (${(m.latestAdjEbitdaMarginPct * 100).toFixed(1)}% margin)` : ""}`);
  if (m.latestFcf !== undefined) lines.push(`- **Free Cash Flow:** ${formatPkgMoney(m.latestFcf, m.latestFcfCurrency ?? mCcy)}${m.latestFcfConversionPct !== undefined ? ` (${(m.latestFcfConversionPct * 100).toFixed(1)}% EBITDA conversion)` : ""}`);
  if (m.latestNetDebt !== undefined) lines.push(`- **Net Debt / Leverage:** ${formatPkgMoney(m.latestNetDebt, m.latestNetDebtCurrency ?? mCcy)}${m.latestNetLeverage !== undefined ? ` (${m.latestNetLeverage.toFixed(2)}x)` : ""}`);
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
  lines.push("", "_Generated locally by Crossfoot (zero-upload institutional Packaging, Paperboard, Corrugated & Beverage Containers verifier)._");
  return lines.join("\n");
}

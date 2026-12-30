/**
 * Crossfoot v8.0.0 — Commercial Engine #58:
 * Institutional Chemicals, Petrochemicals, Oil Refining & Basic Materials Economics Audit Engine.
 *
 * Audits Dow, LyondellBasell, BASF, Linde, Air Liquide, Sherwin-Williams, Valero, Marathon Petroleum,
 * Phillips 66, Nucor, Cleveland-Cliffs & Alcoa:
 *  1. Refining 3-2-1 Crack Spread Proof: (2 × Gasoline + 1 × Distillate) / 3 − Crude Oil = 3-2-1 Crack Spread ($/bbl)
 *  2. Refining Total Throughput Proof: Crude Throughput (bpd / Mbpd) × Period Days = Total Refining Throughput (bbl)
 *  3. Refining Gross Margin Total Proof: Realized Refining Margin ($/bbl) × Total Throughput (bbl) = Refining Gross Margin ($)
 *  4. Refining Crack Capture Rate Proof: Realized Refining Margin ($/bbl) / 3-2-1 Crack Spread ($/bbl) = Capture Rate (%)
 *  5. Plant / Refinery Operating Utilization Proof: Actual Output (or Throughput) / Nameplate Capacity = Utilization (%)
 *  6. Chemicals / Basic Materials Unit Cash Margin Proof: Realized Price ($/MT) − Unit Feedstock/Conversion Cost ($/MT) = Unit Margin ($/MT)
 *  7. Chemicals Volume × Realized Price Revenue Proof: Sales Volume × Realized Price = Chemical/Materials Revenue (with unit-mismatch guard!)
 *  8. Chemicals / Materials EBITDA per Ton Proof: Adjusted EBITDA / Sales Volume = EBITDA per Ton ($/MT)
 *  9. Feedstock & Energy Cost Intensity Proof: Feedstock & Energy Cost / Total Revenue = Feedstock & Energy % of Revenue
 * 10. Gross Profit Bridge Proof: Total Revenue − Cost of Sales = Gross Profit
 * 11. Gross Margin Proof: Gross Profit / Total Revenue = Gross Margin (%)
 * 12. Adjusted EBITDA Margin Proof: Adjusted EBITDA / Total Revenue = Adjusted EBITDA Margin (%)
 * + 5 Independent AMBER Institutional Chemicals & Refining Risk Watches (Low Plant Util < 75%, Weak Crack Capture < 65%,
 *   Thin Refining Margin < $8/bbl, High Feedstock & Energy % > 65%, Heavy Turnaround CapEx > 20% of EBITDA).
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type ChemCheckUnit = "CURRENCY" | "PERCENT" | "UNIT_MONEY" | "VOLUME" | "DAYS";
export type ChemCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface ChemCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface ChemAuditCheck {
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
  unit: ChemCheckUnit;
  status: ChemCheckStatus;
  detail: string;
  refs: ChemCellRef[];
}

export interface ChemPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  daysInPeriod: number;
  // Refining Crack Spread, Throughput & Capture
  crudePrice?: number;
  gasolinePrice?: number;
  distillatePrice?: number;
  crackSpread321?: number;
  throughputBpd?: number;
  operatingDays?: number;
  totalThroughputBbl?: number;
  nameplateCap?: number;
  plantUtilPct?: number;
  realizedRefMarginBbl?: number;
  captureRatePct?: number;
  totalRefGrossMargin?: number;
  // Chemicals & Basic Materials Unit Economics
  salesVolume?: number;
  realizedPricePerUnit?: number;
  unitFeedstockCost?: number;
  unitCashMargin?: number;
  ebitdaPerUnit?: number;
  // P&L & Turnaround CapEx
  totalRevenue?: number;
  feedstockEnergyCost?: number;
  feedstockPct?: number;
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  turnaroundCapex?: number;
  moneyTol: number;
}

export interface ChemAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestCrackSpread321?: number;
  latestRealizedRefMarginBbl?: number;
  latestCaptureRatePct?: number;
  latestPlantUtilPct?: number;
  latestUnitCashMargin?: number;
  latestEbitdaPerUnit?: number;
  latestFeedstockPct?: number;
  latestGrossMarginPct?: number;
  latestEbitdaMarginPct?: number;
  latestMarginCurrency?: string;
}

export interface ChemAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: ChemAuditMetrics;
  schedule: ChemPeriodSchedule[];
  checks: ChemAuditCheck[];
  warnings: string[];
}

export interface ChemAuditOptions {
  materiality?: number;
  currency?: string;
}

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  CHF: "CHF ",
  JPY: "¥",
  KRW: "₩",
  CNY: "CN¥",
  CAD: "C$",
  AUD: "A$",
  HKD: "HK$",
  NZD: "NZ$",
  MXN: "MX$",
  SGD: "S$",
  BRL: "R$",
  INR: "₹",
  DKK: "DKK ",
  SEK: "SEK ",
  NOK: "NOK ",
};

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

export function formatChemMoney(val: number, ccy = "USD"): string {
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

/** RT70-17: Full-precision unit price formatter (never collapses $1,200 vs $1,240 into $1.2K!). */
export function formatChemUnitMoney(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (ccy === "JPY" || ccy === "KRW") return `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function formatQty(val: number): string {
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${Math.round(abs).toLocaleString("en-US")}`;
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

function inferCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/\bEUR\b|€/i.test(t)) return "EUR";
  if (/\bGBP\b|£/i.test(t)) return "GBP";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\bDKK\b/i.test(t)) return "DKK";
  if (/\bSEK\b/i.test(t)) return "SEK";
  if (/\bNOK\b/i.test(t)) return "NOK";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\b(?:CNY|RMB)\b|CN¥/i.test(t)) return "CNY";
  if (/\bJPY\b|¥/i.test(t)) return "JPY";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(t)) return "AUD";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(t)) return "HKD";
  if (/\bNZD\b|(?<![A-Za-z])NZ\$/i.test(t)) return "NZD";
  if (/\bMXN\b|(?<![A-Za-z])MX\$/i.test(t)) return "MXN";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(t)) return "SGD";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(t)) return "BRL";
  if (/\bUSD\b|(?<![A-Za-z])US\$|\$/i.test(t)) return "USD";
  return undefined;
}

function inferCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const nf = numFmt.replace(/"[^"]*"/g, "");
  const br = nf.match(/\[\$([^-\]]+)/);
  if (br) {
    const tok = br[1]!;
    if (tok.includes("€")) return "EUR";
    if (tok.includes("£")) return "GBP";
    if (/CNY|RMB|CN¥/i.test(tok)) return "CNY";
    if (tok.includes("¥")) return "JPY";
    if (tok.includes("₩")) return "KRW";
    if (tok.includes("₹")) return "INR";
    if (/CHF/i.test(tok)) return "CHF";
    if (/DKK/i.test(tok)) return "DKK";
    if (/SEK/i.test(tok)) return "SEK";
    if (/NOK/i.test(tok)) return "NOK";
    if (/HKD|HK\$/i.test(tok)) return "HKD";
    if (/SGD|S\$/i.test(tok)) return "SGD";
    if (/NZD|NZ\$/i.test(tok)) return "NZD";
    if (/MXN|MX\$/i.test(tok)) return "MXN";
    if (/BRL|R\$/i.test(tok)) return "BRL";
    if (/CAD|C\$/i.test(tok)) return "CAD";
    if (/AUD|A\$/i.test(tok)) return "AUD";
    if (tok.includes("$")) return "USD";
  }
  if (nf.includes("€")) return "EUR";
  if (nf.includes("£")) return "GBP";
  if (nf.includes("¥")) return "JPY";
  if (nf.includes("₩")) return "KRW";
  if (nf.includes("₹")) return "INR";
  if (nf.includes("$")) return "USD";
  return undefined;
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const m = text.match(
    new RegExp(
      `(?:${CCY_TOK}\\s*(?:in\\s+)?|\\bin\\s+(?:${CCY_TOK}\\s*)?)(trillions?|billions?|millions?|thousands?|actuals?|exact|unscaled|mm|[TBMK])(?=$|[\\s,;)\\]])|\\(\\s*${CCY_TOK}\\s*(mm|[TBMK])\\s*\\)|\\(\\s*(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?|actuals?)\\s*\\)`,
      "i",
    ),
  );
  if (!m) return undefined;
  const tok = (m[1] ?? m[2] ?? m[3] ?? "").toLowerCase();
  if (tok === "t" || tok.startsWith("tril")) return 1e12;
  if (tok === "b" || tok.startsWith("bil")) return 1e9;
  if (tok === "m" || tok === "mm" || tok.startsWith("mil")) return 1e6;
  if (tok === "k" || tok.startsWith("thou") || tok.includes("000")) return 1e3;
  if (tok.startsWith("actual") || tok === "exact" || tok === "unscaled") return 1;
  return undefined;
}

/** Infer volume scale (`Mbpd`/`kbpd`/`(000 MT)` = 1e3, `MMbbl`/`MMT`/`million lbs` = 1e6); returns undefined on conflicting mixed Mbpd+MMbbl banners! */
function inferVolScaleFromText(text: string): number | undefined {
  const has1e6 = /\b(?:mmbbls?|mmt|mmtons?|mm\s*lbs?|million\s+(?:barrels?|bbls?|metric\s+tons?|tonnes?|tons?|mt|lbs?|pounds?))\b/i.test(text);
  const has1e3 =
    /\b(?:mbpd|kbpd|mbbls?|kbbls?|kmt|ktons?|kt)\b/i.test(text) ||
    /\(\s*'?000s?\s+(?:mt|metric\s+tons?|tons?|tonnes?|bbls?|barrels?|bpd|lbs?)\s*\)/i.test(text);
  if (has1e6 && has1e3) return undefined; // RT70-09: Mixed Mbpd + MMbbl banner — defer to row-level units!
  if (has1e6) return 1e6;
  if (has1e3) return 1e3;
  const m = text.match(
    /\b(?:volumes?|throughput|capacity|barrels?|bbls?|metric\s+tons?|tonnes?|tons?|mt|lbs?|pounds?)\s*(?:\(\s*)?(?:in\s+)?(billions?|millions?|thousands?|'?000s?)(?:\s*\))?|\bin\s+(billions?|millions?|thousands?|'?000s?)\s+of\s+(?:barrels?|bbls?|metric\s+tons?|tonnes?|tons?|mt|lbs?)\b/i,
  );
  if (!m) return undefined;
  const tok = (m[1] ?? m[2] ?? "").toLowerCase();
  if (tok.startsWith("bil")) return 1e9;
  if (tok.startsWith("mil")) return 1e6;
  if (tok.startsWith("thou") || tok.includes("000")) return 1e3;
  return undefined;
}

function stripNonPnlScaleClauses(text: string): string {
  return text
    .replace(/\b(?:volumes?|throughput|capacity|barrels?|bbls?|metric\s+tons?|tonnes?|tons?|mt|lbs?)\s*(?:\(\s*)?(?:in\s+)?(?:billions?|millions?|thousands?|'?000s?|mmbbls?|mbpd|kbpd|kmt|mmt)(?:\s*\))?/gi, " ")
    .replace(/\(\s*'?000s?\s+(?:mt|metric\s+tons?|tons?|tonnes?|bbls?|barrels?|bpd|lbs?)\s*\)/gi, " ")
    .replace(/\bin\s+(?:billions?|millions?|thousands?|'?000s?)\s+of\s+(?:barrels?|bbls?|metric\s+tons?|tonnes?|tons?|mt|lbs?)\b/gi, " ");
}

type PhysMassUnit = "MT" | "TON" | "LB" | "BBL" | "GAL";

function inferPhysUnit(label: string): PhysMassUnit | undefined {
  if (/(?:\/|\bper\s+)(?:gal|gallon)\b|\b(?:cents?\/gal|¢\/gal)\b/i.test(label)) return "GAL";
  if (/(?:\/|\bper\s+|\bin\s+)(?:metric\s+tons?|tonnes?|mt)\b|\b(?:kmt|mmt|mt)\b|\(\s*'?000s?\s+mt\s*\)/i.test(label)) return "MT";
  if (/(?:\/|\bper\s+|\bin\s+)(?:short\s+tons?|tons?|st)\b|\b(?:ktons?|mmtons?|tons?)\b|\(\s*'?000s?\s+tons?\s*\)/i.test(label)) return "TON";
  if (/(?:\/|\bper\s+|\bin\s+)(?:lbs?|pounds?)\b|\b(?:mm\s*lbs?|lbs?|cents?\/lb|¢\/lb)\b/i.test(label)) return "LB";
  if (/(?:\/|\bper\s+|\bin\s+)(?:bbls?|barrels?)\b|\b(?:mbpd|kbpd|bpd|mmbbls?|mbbls?|kbbls?|bbls?)\b|\(\s*'?000s?\s+bpd\s*\)/i.test(label)) return "BBL";
  return undefined;
}

function cellEffectiveValue(cell?: XlsxCellModel): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.evaluatedValue !== undefined && cell.evaluatedValue !== null) return cell.evaluatedValue;
  return cell.cachedValue;
}

function cellErrorCode(cell?: XlsxCellModel): string | null {
  if (!cell) return null;
  if (cell.rawType === "error") return String(cell.evaluatedValue ?? cell.cachedValue ?? "#ERR");
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(eff.trim())) {
    return eff.trim().toUpperCase();
  }
  return null;
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  if (!cell?.numFmt) return false;
  const stripped = cell.numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return stripped.includes("%");
}

function parseNumericWithCurrency(cell?: XlsxCellModel): {
  value?: number;
  explicitCcy?: string;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  hadCents?: boolean;
  hasInlineSuffix?: boolean;
  inlinePhysUnit?: PhysMassUnit;
  isZeroDash?: boolean;
} {
  if (!cell) return {};
  if (cell.isZeroDash) return { value: 0, isZeroDash: true };
  if (cellErrorCode(cell) !== null) return {};
  const eff = cellEffectiveValue(cell);
  const nfBps = Boolean(cell.numFmt && /\bbps\b/i.test(cell.numFmt));
  if (typeof eff === "number" && Number.isFinite(eff)) {
    return { value: eff, hadBps: nfBps || undefined, hasInlineSuffix: cell.inlineSuffixScaled || undefined };
  }
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^(?:n\/?a|nm|n\/?m|none)$/i.test(s)) return { value: undefined };
    if (/^[-–—\u2212]+$/.test(s) || /^nil$/i.test(s)) return { value: 0, isZeroDash: true };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    const hadBps = nfBps || /\bbps\b/i.test(s);
    const hadCents = /¢|\bcents?\b/i.test(s);
    const inlinePhysUnit = inferPhysUnit(s);

    // RT70-03: Detect combined inline volume suffixes (MMbbl, MMT, Mbpd, kMT, MT, etc.) BEFORE stripping!
    let inlineVolMult: number | undefined;
    const volSufM = s.match(
      /\b(mmbbls?|mmt|mmtons?|mm\s*lbs?|mbpd|kbpd|mbbls?|kbbls?|kmt|ktons?|kt|bpd|bbls?|mt|tons?|tonnes?|lbs?)\b/i,
    );
    if (volSufM && !/\/\s*(?:bbl|mt|ton|tonne|lb|gal|day)\b/i.test(s)) {
      const vt = volSufM[1]!.toLowerCase().replace(/\s+/g, "");
      if (vt.startsWith("mm")) inlineVolMult = 1e6;
      else if (vt === "mbpd" || vt === "kbpd" || vt.startsWith("mbbl") || vt.startsWith("kbbl") || vt === "kmt" || vt.startsWith("kton") || vt === "kt") {
        inlineVolMult = 1e3;
      } else {
        inlineVolMult = 1; // Explicit unscaled unit like "10,000 MT" -> do NOT apply row kMT scale!
      }
    }

    s = s
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/CN(?=¥)/gi, "")
      .replace(/(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%¢]/g, "")
      .replace(/\b(?:bps|cents?)\b/gi, "")
      .replace(/\/\s*(?:bbl|mt|ton|tonne|lb|gal|gallon|day)\b/gi, "")
      .replace(/\s+\b(?:mmbbls?|mmt|mmtons?|mm\s*lbs?|mbpd|kbpd|mbbls?|kbbls?|kmt|ktons?|kt|bpd|bbls?|mt|tons?|tonnes?|lbs?|days?|x)\b/gi, "")
      .replace(/(?<=\d)(?:x|days?)\b/gi, "")
      .replace(/^[\u2212\u2013]/, "-")
      .trim();

    let neg = false;
    if (/^\(.*\)$/.test(s)) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    s = s.replace(/^[\u2212\u2013]/, "-").replace(/,/g, "").trim();
    let mult = inlineVolMult ?? 1;
    let hasInlineSuffix = inlineVolMult !== undefined;
    if (!hasInlineSuffix) {
      const sufM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(MM|[TBMK])$/i);
      if (sufM) {
        s = sufM[1]!;
        const u = sufM[2]!.toUpperCase();
        mult = u === "T" ? 1e12 : u === "B" ? 1e9 : u === "M" || u === "MM" ? 1e6 : 1e3;
        hasInlineSuffix = true;
      }
    }
    if (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return { value: undefined };
    let v = Number(s) * mult;
    if (neg) v = -Math.abs(v);
    if (!Number.isFinite(v)) return { value: undefined };
    return {
      value: v,
      explicitCcy,
      hadPercentSign,
      hadBps: hadBps || undefined,
      hadCents: hadCents || undefined,
      hasInlineSuffix,
      inlinePhysUnit,
    };
  }
  return { value: undefined };
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 42) return false;
  if (/^(?:fy\s*)?(?:19|20)\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)'?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:q[1-4]|[1-4]q)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?'?(?:19|20)?\d{2}[\s-]*(?:q[1-4]|[1-4]q)(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?(?:19|20)?\d{2}[\s-]*(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:ltm|ttm)$/i.test(t)) return true;
  if (/^(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2}|\d{4}-\d{2}-\d{2})$/i.test(t)) {
    return true;
  }
  return false;
}

function parseExplicitDateParts(period: string): { y: number; m: number; d: number; ms: number } | null {
  const p = period.trim();
  const iso = p.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    return { y, m, d, ms: Date.UTC(y, m - 1, d) };
  }
  const mMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mon = p.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const m = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (m > 0) {
      const y = Number(mon[3]);
      const d = Number(mon[2]);
      return { y, m, d, ms: Date.UTC(y, m - 1, d) };
    }
  }
  return null;
}

function isLeapYear(y: number): boolean {
  return y > 0 && ((y % 4 === 0 && y % 100 !== 0) || y % 400 === 0);
}

interface PeriodKindInfo {
  kind: "FY" | "Q" | "H" | "M3" | "M6" | "M9" | "YTD" | "LTM" | "OTHER";
  year: number;
  sub: number;
  months: number;
  days: number;
}

function parsePeriodInfo(period: string): PeriodKindInfo {
  const p = period.trim();
  const yrM =
    p.match(/(?:19|20)\d{2}/) ??
    p.match(/(?:fy|q[1-4]|[1-4]q|h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*'?(\d{2})(?=$|\b|q[1-4]|[1-4]q|h[12]|[12]h|[eapf]\b|\s*\([eapf]\))/i);
  const rawY = yrM ? Number(yrM[1] ?? yrM[0]) : 0;
  const year = rawY > 0 && rawY < 100 ? 2000 + rawY : rawY;
  const leap = isLeapYear(year);
  if (/(?:^|[\s\-_/]|(?<=\d))9m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M9", year, sub: 3, months: 9, days: leap ? 274 : 273 };
  if (/(?:^|[\s\-_/]|(?<=\d))6m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M6", year, sub: 2, months: 6, days: leap ? 182 : 181 };
  if (/(?:^|[\s\-_/]|(?<=\d))3m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M3", year, sub: 1, months: 3, days: leap ? 91 : 90 };
  if (/(?:^|[\s\-_/]|(?<=\d))ytd(?:$|[\s\-_/']|(?=\d))/i.test(p)) {
    const qYtd = p.match(/(?:^|\b|(?<=\d))(?:q([1-4])|([1-4])q)(?:\b|(?=\d)|(?=\s|$))/i);
    if (qYtd) {
      const q = Number(qYtd[1] ?? qYtd[2]);
      const d = q === 1 ? (leap ? 91 : 90) : q === 2 ? (leap ? 182 : 181) : q === 3 ? (leap ? 274 : 273) : leap ? 366 : 365;
      return { kind: "YTD", year, sub: q, months: q * 3, days: d };
    }
    return { kind: "YTD", year, sub: 0, months: 12, days: leap ? 366 : 365 };
  }
  if (/(?:^|[\s\-_/]|(?<=\d))(?:ltm|ttm)(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "LTM", year, sub: 0, months: 12, days: 365 };
  const qM = p.match(/(?:^|\b|(?<=\d))(?:q([1-4])|([1-4])q)(?:\b|(?=\d)|(?=\s|$))/i);
  if (qM) {
    const q = Number(qM[1] ?? qM[2]);
    const d = q === 1 ? (leap ? 91 : 90) : q === 2 ? 91 : 92;
    return { kind: "Q", year, sub: q, months: 3, days: d };
  }
  const hM = p.match(/(?:^|\b|(?<=\d))(?:h([12])|([12])h)(?:\b|(?=\d)|(?=\s|$))/i);
  if (hM) {
    const h = Number(hM[1] ?? hM[2]);
    return { kind: "H", year, sub: h, months: 6, days: h === 1 ? (leap ? 182 : 181) : 184 };
  }
  if (year > 0) return { kind: "FY", year, sub: 0, months: 12, days: leap ? 366 : 365 };
  return { kind: "OTHER", year: 0, sub: 0, months: 12, days: 365 };
}

function periodChronoKey(period: string, idx: number): number {
  const p = period.trim();
  const iso = p.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) return Number(iso[1]) * 10000 + Number(iso[2]) * 100 + Number(iso[3]) + idx * 0.0001;
  const mMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mon = p.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const mm = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (mm > 0) return Number(mon[3]) * 10000 + mm * 100 + Number(mon[2]) + idx * 0.0001;
  }
  const info = parsePeriodInfo(p);
  if (info.year === 0) return 99990000 + idx;
  let sub = 1200;
  if (info.kind === "Q") sub = info.sub * 300;
  else if (info.kind === "H") sub = info.sub === 1 ? 600 : 1200;
  else if (info.kind === "M3") sub = 301;
  else if (info.kind === "M6") sub = 601;
  else if (info.kind === "M9") sub = 901;
  else if (info.kind === "YTD") sub = info.sub > 0 ? info.sub * 300 + 2 : 1150;
  return info.year * 10000 + sub + idx * 0.0001;
}

type ChemKey =
  | "CRUDE_PRICE"
  | "GASOLINE_PRICE"
  | "DISTILLATE_PRICE"
  | "CRACK_SPREAD_321"
  | "THROUGHPUT_BPD"
  | "OPERATING_DAYS"
  | "TOTAL_THROUGHPUT_BBL"
  | "NAMEPLATE_CAP"
  | "PLANT_UTIL"
  | "REALIZED_REF_MARGIN_BBL"
  | "CAPTURE_RATE"
  | "TOTAL_REF_GROSS_MARGIN"
  | "SALES_VOLUME"
  | "REALIZED_PRICE_UNIT"
  | "UNIT_FEEDSTOCK_COST"
  | "UNIT_CASH_MARGIN"
  | "EBITDA_PER_UNIT"
  | "CHEM_REV"
  | "REFINING_REV"
  | "TOTAL_REV"
  | "FEEDSTOCK_ENERGY_COST"
  | "FEEDSTOCK_PCT"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN"
  | "EBITDA"
  | "EBITDA_MARGIN"
  | "TURNAROUND_CAPEX";

interface ClassifiedChemRow {
  key: ChemKey;
  priority: number;
  isGeneric?: boolean;
  physUnit?: PhysMassUnit;
  isCentsUnit?: boolean;
}

function classifyChemRow(rawLabel: string): ClassifiedChemRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 130) return null;

  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy|qoq|mom|bps\s+ch(?:g|ange)|delta\s+vs|variance)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|core|normalized)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasPerBbl = /(?:\/|\bper\s+)(?:bbl|barrel)\b/i.test(l);
  const hasPerMass = /(?:\/|\bper\s+)(?:mt|metric\s+ton|tonne|ton|st|lb|pound)\b/i.test(l);
  const hasPerGal = /(?:\/|\bper\s+)(?:gal|gallon)\b/i.test(l);
  const isCentsUnit = /¢|\bcents?\b/i.test(l);
  const hasRateSlash = hasPerBbl || hasPerMass || hasPerGal || /\bper\s+(?:share|unit)\b/i.test(l);
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|mm|[TBMK])|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);
  const physUnit = inferPhysUnit(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩¢]|cents?|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:\/(?:bbl|mt|ton|tonne|lb|gal|gallon)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|mm|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?(?:\s+(?:mt|tons?|tonnes?|bbls?|bpd|lbs?))?|actuals?|exact|unscaled|%|bps|mbpd|kbpd|bpd|mmbbls?|mbbls?|kbbls?|bbls?|kmt|mmt|mt|ktons?|mmtons?|tons?|tonnes?|lbs?|days?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Refining 3-2-1 Crack Spread, Throughput & Capture
  if (
    /\b(?:3[- ]2[- ]1\s+crack(?:\s+spread)?|(?:benchmark|indicator|market)\s+crack\s+spread|crack\s+spread)\b/i.test(lClean) &&
    !/\b(?!3[- ]2[- ]1\b)\d[- ]\d[- ]\d\s+crack/i.test(lClean) &&
    !hasPctMarker &&
    !hasMoneyScaleMarker
  ) {
    return { key: "CRACK_SPREAD_321", priority: prio, physUnit: "BBL", isCentsUnit };
  }
  if (/\b(?:(?:wti|brent|crude(?:\s+oil)?)\s+(?:benchmark\s+)?price)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "CRUDE_PRICE", priority: prio, physUnit: physUnit ?? "BBL", isCentsUnit };
  }
  if (/\b(?:(?:rbob\s+)?gasoline\s+(?:benchmark\s+)?price)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "GASOLINE_PRICE", priority: prio, physUnit: physUnit ?? "BBL", isCentsUnit };
  }
  if (/\b(?:(?:ulsd|diesel|distillate|heating\s+oil)\s+(?:benchmark\s+)?price)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "DISTILLATE_PRICE", priority: prio, physUnit: physUnit ?? "BBL", isCentsUnit };
  }
  if (/\b(?:(?:crack(?:\s+spread)?|margin)\s+capture(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "CAPTURE_RATE", priority: prio };
  }
  if (/\b(?:(?:plant|refinery|cracker|operating|capacity)\s+utilization(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:time|dollar|fleet|fab)\b/i.test(l)) {
    const isSpecificChemUtil = /\b(?:refinery|refining|cracker|chemical|petrochemical|ethylene|smelter)\b/i.test(l);
    return { key: "PLANT_UTIL", priority: prio, isGeneric: !isSpecificChemUtil };
  }
  if (/\b(?:operating\s+days?|calendar\s+days?|refining\s+days?)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "OPERATING_DAYS", priority: prio };
  }
  if (
    (/\b(?:(?:crude|refining|refinery)\s+throughput(?:\s+volumes?)?(?:\s+per\s+day)?|barrels?\s+per\s+day)\b/i.test(lClean) &&
      (/\b(?:mbpd|kbpd|bpd|per\s+day)\b/i.test(l) || !/\btotal\b/i.test(l))) &&
    !hasPctMarker &&
    !hasPerBbl &&
    !/\b(?:capacity|margin|cost|revenue)\b/i.test(l)
  ) {
    return { key: "THROUGHPUT_BPD", priority: prio, physUnit: "BBL" };
  }
  if (/\b(?:total\s+(?:crude\s+|refining\s+|refinery\s+)?throughput|total\s+barrels?\s+processed|total\s+refining\s+volume)\b/i.test(lClean) && !hasPctMarker && !hasPerBbl && !/\b(?:mbpd|kbpd|bpd|per\s+day)\b/i.test(l)) {
    return { key: "TOTAL_THROUGHPUT_BBL", priority: prio, physUnit: "BBL" };
  }
  if (/\b(?:nameplate\s+(?:refining\s+|plant\s+|cracker\s+)?capacity|refining\s+capacity|plant\s+capacity|production\s+capacity)\b/i.test(lClean) && !hasPctMarker && !hasPerBbl) {
    const isSpecificCap = /\b(?:refining|refinery|cracker|chemical|petrochemical|ethylene|smelter)\b/i.test(l);
    return { key: "NAMEPLATE_CAP", priority: prio, isGeneric: !isSpecificCap, physUnit };
  }
  if (/\b(?:(?:realized\s+)?refining\s+(?:gross\s+|cash\s+)?margin|refining\s*(?:and|&)\s*marketing\s+margin|refining\s+margin\s+per\s+barrel)\b/i.test(lClean) && hasPerBbl && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "REALIZED_REF_MARGIN_BBL", priority: prio, physUnit: "BBL", isCentsUnit };
  }
  if (/\b(?:(?:total\s+)?refining\s+gross\s+margin|total\s+refining\s+margin)\b/i.test(lClean) && !hasPerBbl && !hasPctMarker) {
    return { key: "TOTAL_REF_GROSS_MARGIN", priority: prio };
  }

  // 2. Chemicals & Basic Materials Unit Economics ($/MT, $/ton, $/lb, ¢/lb)
  if (/\b(?:(?:chemical|ethylene|polyethylene|steel(?:\s+mill)?|aluminum|materials?)\s+(?:(?:sales\s+|shipped\s+)?volumes?|shipments?)|sales\s+volume|shipped\s+tonnage|(?:short\s+|metric\s+)?tons?\s+(?:sold|shipped))\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "SALES_VOLUME", priority: prio, physUnit };
  }
  if (/\b(?:(?:average\s+)?realized\s+(?:(?:selling|sales|steel|aluminum|chemical|materials?)\s+)?price|average\s+(?:selling|sales)\s+price(?:\s+per\s+(?:mt|ton|tonne|lb))?|chemical\s+selling\s+price)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "REALIZED_PRICE_UNIT", priority: prio, physUnit, isCentsUnit };
  }
  if (/\b(?:(?:unit\s+)?feedstock(?:\s+(?:and|&)\s+conversion)?\s+cost\s+per\s+(?:mt|ton|tonne|lb|unit)|unit\s+feedstock\s+cost|variable\s+cost\s+per\s+(?:mt|ton|tonne|lb))\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "UNIT_FEEDSTOCK_COST", priority: prio, physUnit, isCentsUnit };
  }
  if (/\b(?:(?:ethylene|polyethylene|chemical|materials?|unit)\s+(?:cash\s+)?margin(?:\s+per\s+(?:mt|ton|tonne|lb))?|cash\s+margin\s+per\s+(?:mt|ton|tonne|lb)|metal\s+spread)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "UNIT_CASH_MARGIN", priority: prio, physUnit, isCentsUnit };
  }
  if (/\b(?:(?:adjusted\s+)?ebitda(?:\s+per\s+|\s*\/\s*)(?:mt|metric\s+ton|tonne|ton|lb))\b/i.test(l) && !hasPctMarker && !hasMoneyScaleMarker) {
    return { key: "EBITDA_PER_UNIT", priority: prio, physUnit, isCentsUnit };
  }

  // 3. Feedstock & Energy Cost, Turnaround CapEx & P&L
  if (
    (/\b(?:feedstock(?:\s*(?:and|&)\s*energy)?|raw\s+materials?(?:\s*(?:and|&)\s*energy)?)\s*(?:cost\s+)?(?:%|as\s+(?:a\s+)?%|pct|share|intensity|ratio)(?=$|[\s,;:)/])/i.test(l) ||
      (hasPctMarker && /\b(?:feedstock|raw\s+materials?\s*(?:and|&)\s*energy)\b/i.test(lClean))) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "FEEDSTOCK_PCT", priority: prio };
  }
  if (/\b(?:feedstock(?:\s*(?:and|&)\s*energy)?\s+(?:costs?|expense)|raw\s+materials?\s*(?:and|&)\s*energy\s+costs?|hydrocarbon\s+feedstock\s+costs?)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "FEEDSTOCK_ENERGY_COST", priority: prio };
  }
  if (/\b(?:turnaround(?:\s*(?:and|&)\s*catalyst)?\s+cap(?:ital\s+expenditures?|ex)|refinery\s+turnaround\s+(?:spend|costs?|capex)|cracker\s+turnaround\s+capex)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "TURNAROUND_CAPEX", priority: prio };
  }
  if (/\b(?:(?:adjusted\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPerBbl && !/\brefining\b/i.test(l)) {
    return { key: "GROSS_MARGIN", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?ebitda\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "EBITDA_MARGIN", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\bmargin\b/i.test(l)) {
    return { key: "GROSS_PROFIT", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+|operating\s+)?ebitda)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash && !/\bmargin\b/i.test(l)) {
    return { key: "EBITDA", priority: isAdjusted ? 3 : prio, isGeneric: true };
  }
  if (/\b(?:cost\s+of\s+(?:goods\s+sold|sales|revenues?)|\bcogs\b)\b/i.test(lClean) && !hasPctMarker && !hasRateSlash) {
    return { key: "COGS", priority: prio, isGeneric: true };
  }
  if (
    /\b(?:(?:total\s+)?(?:chemical|petrochemical|olefins|polyolefins|materials?|steel|aluminum)\s+(?:net\s+)?(?:revenues?|sales))\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasRateSlash &&
    !/\b(?:cost(?:\s+of)?|margin|ratio|growth|volume|price)\b/i.test(l)
  ) {
    return { key: "CHEM_REV", priority: prio, isGeneric: true };
  }
  if (
    /\b(?:(?:total\s+)?refining\s+(?:net\s+)?(?:revenues?|sales))\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasRateSlash &&
    !/\b(?:cost(?:\s+of)?|margin|ratio|growth|volume|price)\b/i.test(l)
  ) {
    return { key: "REFINING_REV", priority: prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:total|consolidated)\s+(?:net\s+)?(?:revenues?|sales)|total\s+sales|net\s+(?:revenues?|sales))\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasRateSlash &&
    !/\b(?:cost(?:\s+of)?|margin|ratio|growth|volume|price)\b/i.test(l)
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : prio, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<ChemKey>(["PLANT_UTIL", "CAPTURE_RATE", "FEEDSTOCK_PCT", "GROSS_MARGIN", "EBITDA_MARGIN"]);
const MONEY_KEYS = new Set<ChemKey>([
  "TOTAL_REF_GROSS_MARGIN",
  "CHEM_REV",
  "REFINING_REV",
  "TOTAL_REV",
  "FEEDSTOCK_ENERGY_COST",
  "COGS",
  "GROSS_PROFIT",
  "EBITDA",
  "TURNAROUND_CAPEX",
]);
const UNIT_RATE_KEYS = new Set<ChemKey>([
  "CRUDE_PRICE",
  "GASOLINE_PRICE",
  "DISTILLATE_PRICE",
  "CRACK_SPREAD_321",
  "REALIZED_REF_MARGIN_BBL",
  "REALIZED_PRICE_UNIT",
  "UNIT_FEEDSTOCK_COST",
  "UNIT_CASH_MARGIN",
  "EBITDA_PER_UNIT",
]);
const VOL_KEYS = new Set<ChemKey>(["THROUGHPUT_BPD", "TOTAL_THROUGHPUT_BBL", "NAMEPLATE_CAP", "SALES_VOLUME"]);
const DAY_KEYS = new Set<ChemKey>(["OPERATING_DAYS"]);

const UNMISTAKABLE_CHEM_KEYS = new Set<ChemKey>([
  "CRUDE_PRICE",
  "GASOLINE_PRICE",
  "DISTILLATE_PRICE",
  "CRACK_SPREAD_321",
  "THROUGHPUT_BPD",
  "TOTAL_THROUGHPUT_BBL",
  "NAMEPLATE_CAP",
  "PLANT_UTIL",
  "REALIZED_REF_MARGIN_BBL",
  "CAPTURE_RATE",
  "TOTAL_REF_GROSS_MARGIN",
  "UNIT_FEEDSTOCK_COST",
  "UNIT_CASH_MARGIN",
  "EBITDA_PER_UNIT",
  "FEEDSTOCK_ENERGY_COST",
  "FEEDSTOCK_PCT",
  "TURNAROUND_CAPEX",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedChemRow;
  sectionMoneyScale?: number;
  sectionVolScale?: number;
  sectionCcy?: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonChemSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const unmistakable = rows.some((r) => !r.classified.isGeneric && UNMISTAKABLE_CHEM_KEYS.has(r.classified.key));
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitBanner =
    /\b(?:chemicals?|petrochemicals?|olefins?|polyolefins?|chlor[- ]alkali|specialty\s+chemicals?|refining|refinery|basic\s+materials?|crack\s+spread|ethylene|polyethylene|valero|marathon\s+petroleum|phillips\s*66|lyondellbasell|dow\s+inc|basf|linde|air\s+liquide|nucor|cleveland[- ]cliffs|alcoa|steel\s+mill)\b/i.test(
      combined,
    );
  // Strictly reject Upstream E&P (ASC 932/SMOG/PV-10/MMBOE/BOE), Mining (Copper/Gold/AISC/Ore Milled), Power/Renewables (MW/MWh/Spark Spread/Solar),
  // Auto/Vehicle Assembly, Industrial Machinery, Agri Crush Margin, Airlines (ASM/RPK/CASM), Banks, REITs, SaaS, Pharma, Semis, Healthcare, Wealth!
  const isOtherSectorData =
    /\b(?:asc\s*932|smog\b|pv[- ]?10|proved\s+reserves?|1p\s+reserves?|2p\s+reserves?|finding\s+and\s+development|f&d\s+cost|reserve\s+replacement|upstream\s+e&p|mmboe\b|\bboe\b|boepd\b|lifting\s+cost|copper\s+mining|gold\s+mining|\bmining\b|\baisc\b|ore\s+milled|\boz\b|\bmwh\b|\bgwh\b|\bmw\b|spark\s+spread|capacity\s+factor|solar\s+power|wind\s+farm|vehicle\s+assembly|vehicles?\s+delivered|auto(?:motive)?\s+oem|machinery\s+plant|industrial\s+machinery|(?:soybean|corn|wheat|oilseed)\s+crush|crush\s+margin|rate\s+base|allowed\s+roe|cet1\b|basel\s*iii|reit\b|ffo\b|saas\b|arr\b|ndr\b|wafer\s+asp|fab\s+utilization|fleet\s+oec|time\s+utilization|dollar\s+utilization|percentage[- ]of[- ]completion|crop\s+yield|stumpage|medical\s+loss\s+ratio|staffed\s+beds|aum\b|net\s+new\s+assets|darts\b|funded\s+backlog|available\s+seat\s+kilomet(?:er|re)s?|rpk\b|\basm\b|\brpm\b|\bcasm\b|\bprasm\b)\b/i.test(
      allDataText,
    );
  if (isOtherSectorData) return true;
  if (!unmistakable && !hasExplicitBanner) return true;
  return false;
}

export function runChemRefiningAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: ChemAuditOptions,
): ChemAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: ChemAuditCheck[] = [];
  const schedule: ChemPeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    addWarning("Chemicals, Petrochemicals & Refining audit requires an .xlsx, .csv, or .tsv workbook.");
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional Chemicals, Petrochemicals, Oil Refining & Basic Materials Economics",
        periodCount: 0,
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? opts.materiality
      : undefined;
  const userCcy = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;

  let workbookCurrency = userCcy ?? "USD";
  let currencyDetected = Boolean(userCcy);

  for (const sheet of input.xlsxModel.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];
    let headerLabelText = "";

    for (let r = 1; r <= Math.min(sheet.rowCount, 18); r++) {
      const found: Array<{ col: number; label: string }> = [];
      for (let c = 1; c <= Math.min(sheet.colCount, 28); c++) {
        const txt = getRowString(sheet, r, c);
        if (isPeriodHeader(txt)) found.push({ col: c, label: txt });
      }
      if (found.length >= 1) {
        headerRow = r;
        periodCols = found;
        const firstPCol = found[0]!.col;
        for (let c = 1; c < firstPCol; c++) {
          const t = getRowString(sheet, r, c);
          if (t) {
            labelCol = c;
            headerLabelText += " " + t;
            break;
          }
        }
        break;
      }
    }

    if (headerRow === -1 || periodCols.length === 0) continue;

    let bannerText = sheet.name;
    let sheetCcy: string | undefined = userCcy;
    let sheetMoneyScale: number | undefined;
    let sheetVolScale: number | undefined;

    for (let r = 1; r < headerRow; r++) {
      for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
        const txt = getRowString(sheet, r, c);
        if (!txt) continue;
        bannerText += " " + txt;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(txt);
        if (sheetVolScale === undefined) sheetVolScale = inferVolScaleFromText(txt);
        if (sheetMoneyScale === undefined) {
          sheetMoneyScale = inferMoneyScaleFromText(stripNonPnlScaleClauses(txt));
        }
      }
    }
    if (headerLabelText) {
      bannerText += " " + headerLabelText;
      if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
      if (sheetVolScale === undefined) sheetVolScale = inferVolScaleFromText(headerLabelText);
      if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(stripNonPnlScaleClauses(headerLabelText));
    }

    if (!sheetCcy) {
      for (let r = headerRow + 1; r <= Math.min(sheet.rowCount, headerRow + 45) && !sheetCcy; r++) {
        for (const pc of periodCols) {
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
          const nfCcy = inferCurrencyFromNumFmt(cell?.numFmt);
          if (nfCcy) {
            sheetCcy = nfCcy;
            break;
          }
        }
      }
    }

    const resolvedSheetCcy = sheetCcy ?? "USD";
    const baseMoneyScale = sheetMoneyScale ?? 1;
    const baseVolScale = sheetVolScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabels: string[] = [];
    let curMoneyScale = baseMoneyScale;
    let curVolScale = baseVolScale;
    let curSectionCcy = resolvedSheetCcy;

    for (let r = headerRow + 1; r <= sheet.rowCount; r++) {
      let label = getRowString(sheet, r, labelCol);
      if (!label && labelCol > 1) label = getRowString(sheet, r, 1);
      if (!label) continue;

      let hasAnyNumeric = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (cellErrorCode(cell) !== null || parseNumericWithCurrency(cell).value !== undefined) {
          hasAnyNumeric = true;
          break;
        }
      }

      if (!hasAnyNumeric) {
        if (/^\s*(?:note|footnote|source)\b/i.test(label)) continue;
        const subVol = inferVolScaleFromText(label);
        const hasExplicitMoneyCcy = new RegExp(CCY_TOK, "i").test(label);
        const strippedSec = stripNonPnlScaleClauses(label);
        const subMoney = hasExplicitMoneyCcy ? inferMoneyScaleFromText(strippedSec) : undefined;
        const isStructuralCcy = new RegExp(`\\([^)]*${CCY_TOK}[^)]*\\)|\\bin\\s+(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b`, "i").test(label);
        const subCcy = isStructuralCcy ? inferCurrencyFromText(label) : undefined;
        if (subVol !== undefined) curVolScale = subVol;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (subCcy) curSectionCcy = subCcy;
        continue;
      }

      numericDataLabels.push(label);
      const classified = classifyChemRow(label);
      if (!classified) continue;

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionVolScale: curVolScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonChemSheet(sheet.name, bannerText, extractedRows, numericDataLabels.join(" "))) continue;

    let finalSheetCcy = resolvedSheetCcy;
    if (!sheetCcy) {
      const ccyCounts = new Map<string, number>();
      for (const er of extractedRows) {
        const rowC = inferCurrencyFromText(er.label);
        if (rowC) ccyCounts.set(rowC, (ccyCounts.get(rowC) ?? 0) + 1);
      }
      if (ccyCounts.size === 1) {
        const onlyCcy = [...ccyCounts.keys()][0]!;
        sheetCcy = onlyCcy;
        finalSheetCcy = onlyCcy;
        for (const er of extractedRows) {
          if (er.sectionCcy === "USD") er.sectionCcy = onlyCcy;
        }
      }
    }

    if (!currencyDetected && sheetCcy) {
      workbookCurrency = sheetCcy;
      currencyDetected = true;
    }

    // Sheet-level whole-percent voting (allow CAPTURE_RATE up to 250%, bounded pct up to 100%)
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
        const maxWhole =
          er.classified.key === "CAPTURE_RATE"
            ? 250
            : er.classified.key === "FEEDSTOCK_PCT"
              ? 150
              : er.classified.key === "PLANT_UTIL"
                ? 115
                : 100;
        if (av >= 2.5 && av <= maxWhole) sheetWholePctVotes += 3;
        else if (av > 0 && av <= 1) sheetDecPctVotes += 2;
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes >= sheetDecPctVotes;

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    // RT70-02: Infer exact period days/months for explicit date headers ("Mar 31, 2025", "Jun 30, 2025", "2024-03-31")!
    const expDateParts = sortedPeriodCols.map((c) => parseExplicitDateParts(c.label));
    const nonNullDates = expDateParts.filter((x): x is NonNullable<typeof x> => Boolean(x));
    const ds: number[] = [];
    for (let i = 1; i < expDateParts.length; i++) {
      const a = expDateParts[i - 1];
      const b = expDateParts[i];
      if (a && b) {
        const dd = Math.round((b.ms - a.ms) / 86_400_000);
        if (dd > 20 && dd < 400) ds.push(dd);
      }
    }
    const minExpDateDelta = ds.length > 0 ? Math.min(...ds) : undefined;
    const allSameMonthAnnual =
      ds.length > 0 &&
      ds.every((d) => d >= 350 && d <= 380) &&
      new Set(nonNullDates.map((x) => x.m)).size === 1;

    for (let pcIdx = 0; pcIdx < sortedPeriodCols.length; pcIdx++) {
      const pc = sortedPeriodCols[pcIdx]!;
      const rawPInfo = parsePeriodInfo(pc.label);
      const dp = expDateParts[pcIdx];
      let pInfo: PeriodKindInfo = rawPInfo;
      if (dp) {
        const leap = isLeapYear(dp.y);
        const isQuarterlyDate =
          !allSameMonthAnnual &&
          ((minExpDateDelta !== undefined && minExpDateDelta >= 75 && minExpDateDelta <= 105) ||
            (minExpDateDelta === undefined && (dp.m === 3 || dp.m === 6 || dp.m === 9)));
        const isHalfDate =
          !allSameMonthAnnual &&
          !isQuarterlyDate &&
          minExpDateDelta !== undefined &&
          minExpDateDelta >= 165 &&
          minExpDateDelta <= 200;
        if (isQuarterlyDate) {
          const qDays = dp.m === 3 ? (leap ? 91 : 90) : dp.m === 6 ? 91 : 92;
          pInfo = { kind: "Q", year: dp.y, sub: Math.ceil(dp.m / 3), months: 3, days: qDays };
        } else if (isHalfDate) {
          pInfo = { kind: "H", year: dp.y, sub: dp.m <= 6 ? 1 : 2, months: 6, days: dp.m <= 6 ? (leap ? 182 : 181) : 184 };
        }
      }

      interface ValEntry {
        value: number;
        ref: ChemCellRef;
        priority: number;
        localScale: number;
        rowCcy: string;
        physUnit?: PhysMassUnit;
        crossCcyBlocked?: boolean;
      }

      const vals = new Map<ChemKey, ValEntry>();
      const erroredKeys = new Map<ChemKey, { code: string; ref: ChemCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        const ref: ChemCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const errCode = cellErrorCode(cell);
        if (errCode !== null) {
          if (!erroredKeys.has(er.classified.key)) erroredKeys.set(er.classified.key, { code: errCode, ref });
          continue;
        }
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        let val = parsed.value;
        let localScale = 1;
        let rowCcy = er.sectionCcy ?? finalSheetCcy;
        const k = er.classified.key;

        if (MONEY_KEYS.has(k) || UNIT_RATE_KEYS.has(k)) {
          const explicitCellCcy = parsed.explicitCcy ?? inferCurrencyFromNumFmt(cell?.numFmt) ?? inferCurrencyFromText(er.label);
          if (explicitCellCcy) rowCcy = explicitCellCcy;
        }

        if (MONEY_KEYS.has(k)) {
          const rowSc = inferMoneyScaleFromText(er.label);
          localScale = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionMoneyScale ?? baseMoneyScale);
          val *= localScale;
        } else if (VOL_KEYS.has(k)) {
          const rowSc = inferVolScaleFromText(er.label) ?? inferMoneyScaleFromText(er.label);
          localScale = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionVolScale ?? baseVolScale);
          val *= localScale;
        } else if (UNIT_RATE_KEYS.has(k)) {
          // RT70-01 & RT70-09: Normalize cents/lb or cents/gal into currency unit (/100)!
          if (parsed.hadCents || er.classified.isCentsUnit) {
            val /= 100;
          }
        } else if (PCT_KEYS.has(k)) {
          if (cellHasRealPercentFmt(cell)) {
            // Excel decimal percent already normalized
          } else if (parsed.hadBps || /\bbps\b/i.test(er.label)) {
            val /= 10_000;
          } else if (parsed.hadPercentSign) {
            val /= 100;
          } else if (sheetUsesWholePct) {
            val /= 100;
          }
        }

        let crossCcyBlocked = false;
        if ((MONEY_KEYS.has(k) || UNIT_RATE_KEYS.has(k)) && rowCcy !== finalSheetCcy) {
          crossCcyBlocked = true;
          addWarning(
            `Cross-currency row detected on ${sheet.name}!${addr} (${er.label}: ${rowCcy} vs sheet ${finalSheetCcy}) — excluded from arithmetic proofs to prevent silent FX mixing.`,
          );
        }

        const prev = vals.get(k);
        if (!prev || er.classified.priority > prev.priority) {
          vals.set(k, {
            value: val,
            ref,
            priority: er.classified.priority,
            localScale,
            rowCcy,
            physUnit: parsed.inlinePhysUnit ?? er.classified.physUnit,
            crossCcyBlocked,
          });
        }
      }

      const unitForKey = (k: ChemKey): ChemCheckUnit => {
        if (PCT_KEYS.has(k)) return "PERCENT";
        if (UNIT_RATE_KEYS.has(k)) return "UNIT_MONEY";
        if (VOL_KEYS.has(k)) return "VOLUME";
        if (DAY_KEYS.has(k)) return "DAYS";
        return "CURRENCY";
      };

      for (const [ek, info] of erroredKeys.entries()) {
        checkSeq++;
        checks.push({
          id: `CHEM-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: finalSheetCcy,
          accountKey: `CHEM_ERR_${ek}`,
          label: `Formula Error in ${info.ref.label ?? ek} (${pc.label})`,
          expected: "Finite Value",
          actual: info.code,
          unit: unitForKey(ek),
          status: "FAIL",
          detail: `${info.ref.sheet}!${info.ref.address} (${info.ref.label ?? ek}) evaluated to Excel error ${info.code}.`,
          refs: [info.ref],
        });
      }

      const localMoneyTol = (...entries: Array<ValEntry | undefined>): number => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        let maxSc = 1;
        for (const e of entries) if (e && e.localScale > maxSc) maxSc = e.localScale;
        return Math.max(0.015 * maxSc, 1e-2);
      };
      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(0.015 * baseMoneyScale, 1e-2);
      const pctTol = userMat === 0 ? 1e-4 : 0.0025;
      const unitMoneyTol = userMat === 0 ? 0.01 : 0.15;

      const getVal = (k: ChemKey): ValEntry | undefined => {
        if (erroredKeys.has(k)) return undefined;
        const v = vals.get(k);
        if (!v || v.crossCcyBlocked) return undefined;
        return v;
      };

      const crudeE = getVal("CRUDE_PRICE");
      const gasE = getVal("GASOLINE_PRICE");
      const distE = getVal("DISTILLATE_PRICE");
      const crackE = getVal("CRACK_SPREAD_321");
      const bpdE = getVal("THROUGHPUT_BPD");
      const opDaysE = getVal("OPERATING_DAYS");
      const totBblE = getVal("TOTAL_THROUGHPUT_BBL");
      const capE = getVal("NAMEPLATE_CAP");
      const utilE = getVal("PLANT_UTIL");
      const refMgnBblE = getVal("REALIZED_REF_MARGIN_BBL");
      const capRateE = getVal("CAPTURE_RATE");
      const totRefMgnE = getVal("TOTAL_REF_GROSS_MARGIN");
      const volE = getVal("SALES_VOLUME");
      const priceUnitE = getVal("REALIZED_PRICE_UNIT");
      const feedUnitE = getVal("UNIT_FEEDSTOCK_COST");
      const cashMgnE = getVal("UNIT_CASH_MARGIN");
      const ebitdaUnitE = getVal("EBITDA_PER_UNIT");
      const chemRevE = getVal("CHEM_REV");
      const refRevE = getVal("REFINING_REV");
      const rawTotRevE = getVal("TOTAL_REV");
      const totRevE = rawTotRevE ?? chemRevE ?? refRevE;
      const feedCostE = getVal("FEEDSTOCK_ENERGY_COST");
      const feedPctE = getVal("FEEDSTOCK_PCT");
      const cogsE = getVal("COGS");
      const gpE = getVal("GROSS_PROFIT");
      const gmE = getVal("GROSS_MARGIN");
      const ebitdaE = getVal("EBITDA");
      const ebitdaMgnE = getVal("EBITDA_MARGIN");
      const taCapexE = getVal("TURNAROUND_CAPEX");

      const sched: ChemPeriodSchedule = {
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: finalSheetCcy,
        monthsInPeriod: pInfo.months,
        daysInPeriod: opDaysE?.value ?? pInfo.days,
        crudePrice: crudeE?.value,
        gasolinePrice: gasE?.value,
        distillatePrice: distE?.value,
        crackSpread321: crackE?.value,
        throughputBpd: bpdE?.value,
        operatingDays: opDaysE?.value,
        totalThroughputBbl: totBblE?.value,
        nameplateCap: capE?.value,
        plantUtilPct: utilE?.value,
        realizedRefMarginBbl: refMgnBblE?.value,
        captureRatePct: capRateE?.value,
        totalRefGrossMargin: totRefMgnE?.value,
        salesVolume: volE?.value,
        realizedPricePerUnit: priceUnitE?.value,
        unitFeedstockCost: feedUnitE?.value,
        unitCashMargin: cashMgnE?.value,
        ebitdaPerUnit: ebitdaUnitE?.value,
        totalRevenue: totRevE?.value,
        feedstockEnergyCost: feedCostE?.value,
        feedstockPct: feedPctE?.value,
        cogs: cogsE?.value,
        grossProfit: gpE?.value,
        grossMarginPct: gmE?.value,
        ebitda: ebitdaE?.value,
        ebitdaMarginPct: ebitdaMgnE?.value,
        turnaroundCapex: taCapexE?.value,
        moneyTol,
      };

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: ChemCheckUnit,
        status: ChemCheckStatus,
        detail: string,
        refs: ChemCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `CHEM-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: finalSheetCcy,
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

      // Domain guards
      let crudeInvalid = false;
      let gasInvalid = false;
      let distInvalid = false;
      let bpdInvalid = false;
      let opDaysInvalid = false;
      let totBblInvalid = false;
      let capInvalid = false;
      let utilInvalid = false;
      let capRateInvalid = false;
      let volInvalid = false;
      let priceUnitInvalid = false;
      let feedUnitInvalid = false;
      let totRevInvalid = false;
      let feedCostInvalid = false;
      let feedPctInvalid = false;
      let gmInvalid = false;
      let ebitdaMgnInvalid = false;
      let taCapexInvalid = false;

      if (crudeE && crudeE.value <= 0) {
        crudeInvalid = true;
        pushCheck("CHEM_CRUDE_DOMAIN_ERR", `Non-Positive Crude Oil Price (${pc.label})`, "> 0", crudeE.value, "UNIT_MONEY", "FAIL", `Crude Oil Price (${formatChemMoney(crudeE.value, finalSheetCcy)}/bbl) must be positive.`, [crudeE.ref]);
      }
      if (gasE && gasE.value < 0) {
        gasInvalid = true;
        pushCheck("CHEM_GASOLINE_DOMAIN_ERR", `Negative Gasoline Price (${pc.label})`, ">= 0", gasE.value, "UNIT_MONEY", "FAIL", `Gasoline Price (${formatChemMoney(gasE.value, finalSheetCcy)}/bbl) cannot be negative.`, [gasE.ref]);
      }
      if (distE && distE.value < 0) {
        distInvalid = true;
        pushCheck("CHEM_DISTILLATE_DOMAIN_ERR", `Negative Distillate Price (${pc.label})`, ">= 0", distE.value, "UNIT_MONEY", "FAIL", `Distillate Price (${formatChemMoney(distE.value, finalSheetCcy)}/bbl) cannot be negative.`, [distE.ref]);
      }
      if (bpdE && bpdE.value < 0) {
        bpdInvalid = true;
        pushCheck("CHEM_THROUGHPUT_DOMAIN_ERR", `Negative Crude Throughput (${pc.label})`, ">= 0", bpdE.value, "VOLUME", "FAIL", `Crude Throughput (${formatQty(bpdE.value)} bpd) cannot be negative.`, [bpdE.ref]);
      }
      if (opDaysE && (opDaysE.value <= 0 || opDaysE.value > 366)) {
        opDaysInvalid = true;
        pushCheck("CHEM_DAYS_DOMAIN_ERR", `Operating Days Out of Bounds (${pc.label})`, "1 .. 366 days", opDaysE.value, "DAYS", "FAIL", `Operating Days (${opDaysE.value}) must be in [1, 366].`, [opDaysE.ref]);
      }
      if (totBblE && totBblE.value < 0) {
        totBblInvalid = true;
        pushCheck("CHEM_TOT_BBL_DOMAIN_ERR", `Negative Total Refining Throughput (${pc.label})`, ">= 0", totBblE.value, "VOLUME", "FAIL", `Total Throughput (${formatQty(totBblE.value)} bbl) cannot be negative.`, [totBblE.ref]);
      }
      if (capE && capE.value <= 0) {
        capInvalid = true;
        pushCheck("CHEM_CAP_DOMAIN_ERR", `Non-Positive Nameplate Capacity (${pc.label})`, "> 0", capE.value, "VOLUME", "FAIL", `Nameplate Capacity (${formatQty(capE.value)}) must be positive.`, [capE.ref]);
      }
      if (utilE && (utilE.value < 0 || utilE.value > 1.15)) {
        utilInvalid = true;
        pushCheck("CHEM_UTIL_DOMAIN_ERR", `Plant Utilization Out of Bounds (${pc.label})`, "0.00% .. 115.00%", utilE.value, "PERCENT", "FAIL", `Plant Utilization (${(utilE.value * 100).toFixed(2)}%) is outside institutional bounds [0%, 115%].`, [utilE.ref]);
      }
      if (capRateE && (capRateE.value < -2.5 || capRateE.value > 2.5)) {
        capRateInvalid = true;
        pushCheck("CHEM_CAPTURE_DOMAIN_ERR", `Crack Capture Rate Out of Bounds (${pc.label})`, "-250.00% .. 250.00%", capRateE.value, "PERCENT", "FAIL", `Crack Capture Rate (${(capRateE.value * 100).toFixed(2)}%) is outside institutional bounds [-250%, 250%].`, [capRateE.ref]);
      }
      if (volE && volE.value < 0) {
        volInvalid = true;
        pushCheck("CHEM_VOL_DOMAIN_ERR", `Negative Chemical Sales Volume (${pc.label})`, ">= 0", volE.value, "VOLUME", "FAIL", `Sales Volume (${formatQty(volE.value)}) cannot be negative.`, [volE.ref]);
      }
      if (priceUnitE && priceUnitE.value < 0) {
        priceUnitInvalid = true;
        pushCheck("CHEM_PRICE_DOMAIN_ERR", `Negative Realized Selling Price (${pc.label})`, ">= 0", priceUnitE.value, "UNIT_MONEY", "FAIL", `Realized Price (${formatChemMoney(priceUnitE.value, finalSheetCcy)}/unit) cannot be negative.`, [priceUnitE.ref]);
      }
      if (feedUnitE && feedUnitE.value < 0) {
        feedUnitInvalid = true;
        pushCheck("CHEM_FEED_UNIT_DOMAIN_ERR", `Negative Unit Feedstock Cost (${pc.label})`, ">= 0", feedUnitE.value, "UNIT_MONEY", "FAIL", `Unit Feedstock Cost (${formatChemMoney(feedUnitE.value, finalSheetCcy)}/unit) cannot be negative.`, [feedUnitE.ref]);
      }
      if (totRevE && totRevE.value < 0) {
        totRevInvalid = true;
        pushCheck("CHEM_REV_DOMAIN_ERR", `Negative Total Revenue (${pc.label})`, ">= 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatChemMoney(totRevE.value, finalSheetCcy)}) cannot be negative.`, [totRevE.ref]);
      }
      if (feedCostE && feedCostE.value < 0) {
        feedCostInvalid = true;
        pushCheck("CHEM_FEED_COST_DOMAIN_ERR", `Negative Feedstock & Energy Cost (${pc.label})`, ">= 0", feedCostE.value, "CURRENCY", "FAIL", `Feedstock & Energy Cost (${formatChemMoney(feedCostE.value, finalSheetCcy)}) cannot be negative.`, [feedCostE.ref]);
      }
      if (feedPctE && (feedPctE.value < 0 || feedPctE.value > 1.5)) {
        feedPctInvalid = true;
        pushCheck("CHEM_FEED_PCT_DOMAIN_ERR", `Feedstock % of Revenue Out of Bounds (${pc.label})`, "0.00% .. 150.00%", feedPctE.value, "PERCENT", "FAIL", `Feedstock & Energy % (${(feedPctE.value * 100).toFixed(2)}%) is outside institutional bounds.`, [feedPctE.ref]);
      }
      if (gmE && gmE.value > 1.0) {
        gmInvalid = true;
        pushCheck("CHEM_GROSS_MARGIN_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [gmE.ref]);
      }
      if (ebitdaMgnE && ebitdaMgnE.value > 1.0) {
        ebitdaMgnInvalid = true;
        pushCheck("CHEM_EBITDA_MARGIN_DOMAIN_ERR", `Adjusted EBITDA Margin Exceeds 100% (${pc.label})`, "<= 100.00%", ebitdaMgnE.value, "PERCENT", "FAIL", `Adjusted EBITDA Margin (${(ebitdaMgnE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [ebitdaMgnE.ref]);
      }
      if (taCapexE && taCapexE.value < 0) {
        taCapexInvalid = true;
        pushCheck("CHEM_TURNAROUND_DOMAIN_ERR", `Negative Turnaround CapEx (${pc.label})`, ">= 0", taCapexE.value, "CURRENCY", "FAIL", `Turnaround CapEx (${formatChemMoney(taCapexE.value, finalSheetCcy)}) cannot be negative.`, [taCapexE.ref]);
      }

      // 1. Refining 3-2-1 Crack Spread Proof: (2 × Gasoline + 1 × Distillate) / 3 − Crude (RT70-01: auto-converts $/gal × 42 gal/bbl!)
      if (gasE && !gasInvalid && distE && !distInvalid && crudeE && !crudeInvalid && crackE) {
        const gasBbl = gasE.physUnit === "GAL" ? gasE.value * 42 : gasE.value;
        const distBbl = distE.physUnit === "GAL" ? distE.value * 42 : distE.value;
        const crudeBbl = crudeE.physUnit === "GAL" ? crudeE.value * 42 : crudeE.value;
        const expCrack = (2 * gasBbl + distBbl) / 3 - crudeBbl;
        const diff = crackE.value - expCrack;
        pushCheck(
          "CHEM_CRACK_SPREAD_PROOF",
          `Refining 3-2-1 Crack Spread Proof (${pc.label})`,
          expCrack,
          crackE.value,
          "UNIT_MONEY",
          Math.abs(diff) <= unitMoneyTol ? "PASS" : "FAIL",
          `(2 × Gasoline ${formatChemUnitMoney(gasBbl, finalSheetCcy)}/bbl + Distillate ${formatChemUnitMoney(distBbl, finalSheetCcy)}/bbl) / 3 − Crude ${formatChemUnitMoney(crudeBbl, finalSheetCcy)}/bbl = ${formatChemUnitMoney(expCrack, finalSheetCcy)}/bbl vs reported ${formatChemUnitMoney(crackE.value, finalSheetCcy)}/bbl.`,
          [gasE.ref, distE.ref, crudeE.ref, crackE.ref],
          diff,
        );
      }

      // 2. Refining Total Throughput Proof: Throughput (bpd) × Days = Total Throughput (bbl)
      if (bpdE && !bpdInvalid && totBblE && !totBblInvalid && (!opDaysE || !opDaysInvalid)) {
        const days = opDaysE ? opDaysE.value : pInfo.days;
        const expBbl = bpdE.value * days;
        const diff = totBblE.value - expBbl;
        const tol = Math.max(0.005 * Math.max(Math.abs(expBbl), Math.abs(totBblE.value)), 1000);
        const refs: ChemCellRef[] = [bpdE.ref];
        if (opDaysE) refs.push(opDaysE.ref);
        refs.push(totBblE.ref);
        pushCheck(
          "CHEM_THROUGHPUT_PROOF",
          `Refining Total Throughput (BPD × Days) Proof (${pc.label})`,
          expBbl,
          totBblE.value,
          "VOLUME",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Daily Throughput (${formatQty(bpdE.value)} bpd) × ${days} days = ${formatQty(expBbl)} bbl vs reported ${formatQty(totBblE.value)} bbl.`,
          refs,
          diff,
        );
      }

      // 3. Refining Total Gross Margin Proof: Realized Refining Margin ($/bbl) × Total Throughput (bbl) = Total Refining Gross Margin ($)
      const effTotalBbl = totBblE && !totBblInvalid ? totBblE.value : bpdE && !bpdInvalid && (!opDaysE || !opDaysInvalid) ? bpdE.value * (opDaysE?.value ?? pInfo.days) : undefined;
      if (refMgnBblE && effTotalBbl !== undefined && effTotalBbl > 0 && totRefMgnE) {
        const expTotRef = refMgnBblE.value * effTotalBbl;
        const diff = totRefMgnE.value - expTotRef;
        // RT70-16: Honor explicit userMat directly without swallowing it under a 0.5% relative term!
        const tol =
          userMat !== undefined
            ? Math.max(userMat, 1e-6)
            : Math.max(localMoneyTol(totRefMgnE), 0.005 * Math.max(Math.abs(expTotRef), Math.abs(totRefMgnE.value)));
        const refs: ChemCellRef[] = [refMgnBblE.ref];
        if (totBblE && !totBblInvalid) refs.push(totBblE.ref);
        else if (bpdE) {
          refs.push(bpdE.ref);
          if (opDaysE) refs.push(opDaysE.ref); // RT70-17: Include Operating Days ref!
        }
        refs.push(totRefMgnE.ref);
        pushCheck(
          "CHEM_REFINING_MARGIN_PROOF",
          `Total Refining Gross Margin ($/bbl × Bbl) Proof (${pc.label})`,
          expTotRef,
          totRefMgnE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Realized Margin (${formatChemUnitMoney(refMgnBblE.value, finalSheetCcy)}/bbl) × Throughput (${formatQty(effTotalBbl)} bbl) = ${formatChemMoney(expTotRef, finalSheetCcy)} vs reported ${formatChemMoney(totRefMgnE.value, finalSheetCcy)}.`,
          refs,
          diff,
        );
      }

      // 4. Refining Crack Capture Rate Proof: Realized Refining Margin / 3-2-1 Crack Spread = Capture Rate %
      if (refMgnBblE && crackE && crackE.value > 0 && capRateE && !capRateInvalid) {
        const expCap = refMgnBblE.value / crackE.value;
        const diff = capRateE.value - expCap;
        pushCheck(
          "CHEM_CAPTURE_RATE_PROOF",
          `Refining Crack Spread Capture Rate Proof (${pc.label})`,
          expCap,
          capRateE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Realized Margin (${formatChemUnitMoney(refMgnBblE.value, finalSheetCcy)}/bbl) / 3-2-1 Crack (${formatChemUnitMoney(crackE.value, finalSheetCcy)}/bbl) = ${(expCap * 100).toFixed(2)}% vs reported ${(capRateE.value * 100).toFixed(2)}%.`,
          [refMgnBblE.ref, crackE.ref, capRateE.ref],
          diff,
        );
      }

      // 5. Plant / Refinery Operating Utilization Proof (RT70-04: match numerator physUnit to Nameplate Capacity & fail on unit mismatch!)
      const validBpdE = bpdE && !bpdInvalid ? bpdE : undefined;
      const validVolE = volE && !volInvalid ? volE : undefined;
      const utilNumE =
        capE?.physUnit && capE.physUnit !== "BBL"
          ? (validVolE ?? validBpdE)
          : capE?.physUnit === "BBL"
            ? (validBpdE ?? validVolE)
            : (validBpdE ?? validVolE);
      if (utilNumE && capE && !capInvalid && utilE && !utilInvalid) {
        if (utilNumE.physUnit && capE.physUnit && utilNumE.physUnit !== capE.physUnit) {
          pushCheck(
            "CHEM_UTIL_UNIT_MISMATCH",
            `Physical Unit Mismatch in Plant Utilization (${pc.label})`,
            capE.physUnit,
            utilNumE.physUnit,
            "PERCENT",
            "FAIL",
            `Throughput/Volume unit (${utilNumE.physUnit}) does not match Nameplate Capacity unit (${capE.physUnit}).`,
            [utilNumE.ref, capE.ref, utilE.ref],
          );
        } else {
          const expUtil = utilNumE.value / capE.value;
          const diff = utilE.value - expUtil;
          pushCheck(
            "CHEM_UTILIZATION_PROOF",
            `Plant / Refinery Operating Utilization Proof (${pc.label})`,
            expUtil,
            utilE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Actual Throughput/Volume (${formatQty(utilNumE.value)}) / Nameplate Capacity (${formatQty(capE.value)}) = ${(expUtil * 100).toFixed(2)}% vs reported ${(utilE.value * 100).toFixed(2)}%.`,
            [utilNumE.ref, capE.ref, utilE.ref],
            diff,
          );
        }
      }

      // 6. Chemicals / Basic Materials Unit Cash Margin Proof: Realized Price − Unit Feedstock Cost = Unit Cash Margin
      if (priceUnitE && !priceUnitInvalid && feedUnitE && !feedUnitInvalid && cashMgnE) {
        const units = [priceUnitE.physUnit, feedUnitE.physUnit, cashMgnE.physUnit].filter((u): u is PhysMassUnit => Boolean(u));
        const hasUnitMismatch = units.length >= 2 && new Set(units).size > 1;
        if (hasUnitMismatch) {
          pushCheck(
            "CHEM_UNIT_MISMATCH_ERR",
            `Physical Unit Mismatch in Unit Margin (${pc.label})`,
            "Consistent Mass Unit",
            [...new Set(units)].join(" vs "),
            "UNIT_MONEY",
            "FAIL",
            `Conflicting mass units (${[...new Set(units)].join(" vs ")}) across Realized Price, Unit Feedstock Cost, and Unit Cash Margin.`,
            [priceUnitE.ref, feedUnitE.ref, cashMgnE.ref],
          );
        } else {
          const expUm = priceUnitE.value - feedUnitE.value;
          const diff = cashMgnE.value - expUm;
          pushCheck(
            "CHEM_UNIT_MARGIN_PROOF",
            `Chemicals / Materials Unit Cash Margin Proof (${pc.label})`,
            expUm,
            cashMgnE.value,
            "UNIT_MONEY",
            Math.abs(diff) <= unitMoneyTol ? "PASS" : "FAIL",
            `Realized Price (${formatChemUnitMoney(priceUnitE.value, finalSheetCcy)}) − Unit Feedstock Cost (${formatChemUnitMoney(feedUnitE.value, finalSheetCcy)}) = ${formatChemUnitMoney(expUm, finalSheetCcy)} vs reported ${formatChemUnitMoney(cashMgnE.value, finalSheetCcy)}.`,
            [priceUnitE.ref, feedUnitE.ref, cashMgnE.ref],
            diff,
          );
        }
      }

      // 7. Chemicals Volume × Realized Price Revenue Proof (RT70-10: match Chemical Revenue, never Refining Revenue!)
      const hasRefiningContext = Boolean(refRevE || bpdE || totBblE || crackE);
      const volRevTargetE = chemRevE ?? (!hasRefiningContext ? rawTotRevE : undefined);
      if (volE && !volInvalid && priceUnitE && !priceUnitInvalid && volRevTargetE && volRevTargetE.value >= 0) {
        if (volE.physUnit && priceUnitE.physUnit && volE.physUnit !== priceUnitE.physUnit) {
          pushCheck(
            "CHEM_VOL_UNIT_MISMATCH",
            `Physical Unit Mismatch in Volume × Price (${pc.label})`,
            volE.physUnit,
            priceUnitE.physUnit,
            "CURRENCY",
            "FAIL",
            `Sales Volume unit (${volE.physUnit}) does not match Realized Price unit (${priceUnitE.physUnit}).`,
            [volE.ref, priceUnitE.ref],
          );
        } else {
          const expRev = volE.value * priceUnitE.value;
          const diff = volRevTargetE.value - expRev;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(volRevTargetE), 0.005 * Math.max(Math.abs(expRev), Math.abs(volRevTargetE.value)));
          pushCheck(
            "CHEM_VOL_REV_PROOF",
            `Chemicals Volume × Realized Price Revenue Proof (${pc.label})`,
            expRev,
            volRevTargetE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sales Volume (${formatQty(volE.value)}) × Realized Price (${formatChemUnitMoney(priceUnitE.value, finalSheetCcy)}) = ${formatChemMoney(expRev, finalSheetCcy)} vs Revenue ${formatChemMoney(volRevTargetE.value, finalSheetCcy)}.`,
            [volE.ref, priceUnitE.ref, volRevTargetE.ref],
            diff,
          );
        }
      }

      // 8. Chemicals / Materials EBITDA per Ton Proof
      if (ebitdaE && volE && !volInvalid && volE.value > 0 && ebitdaUnitE) {
        if (volE.physUnit && ebitdaUnitE.physUnit && volE.physUnit !== ebitdaUnitE.physUnit) {
          pushCheck(
            "CHEM_EBITDA_UNIT_MISMATCH",
            `Physical Unit Mismatch in EBITDA/Unit (${pc.label})`,
            volE.physUnit,
            ebitdaUnitE.physUnit,
            "UNIT_MONEY",
            "FAIL",
            `Sales Volume unit (${volE.physUnit}) does not match EBITDA/Unit (${ebitdaUnitE.physUnit}).`,
            [volE.ref, ebitdaUnitE.ref],
          );
        } else {
          const expEu = ebitdaE.value / volE.value;
          const diff = ebitdaUnitE.value - expEu;
          const euTol = userMat !== undefined ? Math.max(unitMoneyTol, 1e-4) : Math.max(unitMoneyTol, 0.005 * Math.abs(expEu));
          pushCheck(
            "CHEM_EBITDA_PER_TON_PROOF",
            `Chemicals / Materials EBITDA per Ton Proof (${pc.label})`,
            expEu,
            ebitdaUnitE.value,
            "UNIT_MONEY",
            Math.abs(diff) <= euTol ? "PASS" : "FAIL",
            `Adjusted EBITDA (${formatChemMoney(ebitdaE.value, finalSheetCcy)}) / Sales Volume (${formatQty(volE.value)}) = ${formatChemUnitMoney(expEu, finalSheetCcy)}/unit vs reported ${formatChemUnitMoney(ebitdaUnitE.value, finalSheetCcy)}/unit.`,
            [ebitdaE.ref, volE.ref, ebitdaUnitE.ref],
            diff,
          );
        }
      }

      // 9. Feedstock & Energy Cost Intensity Proof
      if (feedCostE && !feedCostInvalid && totRevE && !totRevInvalid && totRevE.value > 0 && feedPctE && !feedPctInvalid) {
        const expFp = feedCostE.value / totRevE.value;
        const diff = feedPctE.value - expFp;
        pushCheck(
          "CHEM_FEEDSTOCK_PCT_PROOF",
          `Feedstock & Energy Cost % of Revenue Proof (${pc.label})`,
          expFp,
          feedPctE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Feedstock & Energy Cost (${formatChemMoney(feedCostE.value, finalSheetCcy)}) / Revenue (${formatChemMoney(totRevE.value, finalSheetCcy)}) = ${(expFp * 100).toFixed(2)}% vs reported ${(feedPctE.value * 100).toFixed(2)}%.`,
          [feedCostE.ref, totRevE.ref, feedPctE.ref],
          diff,
        );
      }

      // 10. Gross Profit Bridge, Gross Margin & Adjusted EBITDA Margin Proofs
      if (totRevE && !totRevInvalid && cogsE && gpE) {
        const expGp = totRevE.value - Math.abs(cogsE.value);
        const diff = gpE.value - expGp;
        const tol =
          userMat !== undefined
            ? Math.max(userMat, 1e-6)
            : Math.max(localMoneyTol(totRevE, cogsE, gpE), 0.001 * Math.max(Math.abs(expGp), Math.abs(gpE.value)));
        pushCheck(
          "CHEM_GROSS_PROFIT_PROOF",
          `Gross Profit Bridge Proof (${pc.label})`,
          expGp,
          gpE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Revenue (${formatChemMoney(totRevE.value, finalSheetCcy)}) − Cost of Sales (${formatChemMoney(Math.abs(cogsE.value), finalSheetCcy)}) = ${formatChemMoney(expGp, finalSheetCcy)} vs Gross Profit ${formatChemMoney(gpE.value, finalSheetCcy)}.`,
          [totRevE.ref, cogsE.ref, gpE.ref],
          diff,
        );
      }
      if (gpE && totRevE && !totRevInvalid && totRevE.value > 0 && gmE && !gmInvalid) {
        const expGm = gpE.value / totRevE.value;
        const diff = gmE.value - expGm;
        pushCheck(
          "CHEM_GROSS_MARGIN_PROOF",
          `Gross Margin Proof (${pc.label})`,
          expGm,
          gmE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Gross Profit (${formatChemMoney(gpE.value, finalSheetCcy)}) / Revenue (${formatChemMoney(totRevE.value, finalSheetCcy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
          [gpE.ref, totRevE.ref, gmE.ref],
          diff,
        );
      }
      if (ebitdaE && totRevE && !totRevInvalid && totRevE.value > 0 && ebitdaMgnE && !ebitdaMgnInvalid) {
        const expEm = ebitdaE.value / totRevE.value;
        const diff = ebitdaMgnE.value - expEm;
        pushCheck(
          "CHEM_EBITDA_MARGIN_PROOF",
          `Adjusted EBITDA Margin Proof (${pc.label})`,
          expEm,
          ebitdaMgnE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Adjusted EBITDA (${formatChemMoney(ebitdaE.value, finalSheetCcy)}) / Revenue (${formatChemMoney(totRevE.value, finalSheetCcy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
          [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
          diff,
        );
      }

      // ── 5 Independent AMBER Institutional Chemicals & Refining Risk Watches ──
      // Watch 1: Low Plant Operating Utilization (< 75%)
      const utilUnitsMatch = !(utilNumE?.physUnit && capE?.physUnit && utilNumE.physUnit !== capE.physUnit);
      const effUtil =
        utilE && !utilInvalid
          ? utilE.value
          : !utilE && utilNumE && capE && !capInvalid && utilUnitsMatch
            ? utilNumE.value / capE.value
            : undefined;
      if (effUtil !== undefined && effUtil < 0.75) {
        const refs = [utilE?.ref, utilNumE?.ref, capE?.ref].filter((x): x is ChemCellRef => Boolean(x));
        pushCheck(
          "CHEM_WATCH_LOW_UTIL",
          `Low Plant Operating Utilization < 75% (${pc.label})`,
          ">= 75.00%",
          effUtil,
          "PERCENT",
          "WARNING",
          `Plant Operating Utilization (${(effUtil * 100).toFixed(2)}%) is below 75% — fixed-cost deleveraging or cyclical oversupply.`,
          refs,
        );
      }

      // Watch 2: Weak Refining Crack Spread Capture Rate (< 65%)
      const effCapRate =
        capRateE && !capRateInvalid
          ? capRateE.value
          : !capRateE && refMgnBblE && crackE && crackE.value > 0
            ? refMgnBblE.value / crackE.value
            : undefined;
      if (effCapRate !== undefined && effCapRate < 0.65) {
        const refs = [capRateE?.ref, refMgnBblE?.ref, crackE?.ref].filter((x): x is ChemCellRef => Boolean(x));
        pushCheck(
          "CHEM_WATCH_LOW_CAPTURE",
          `Weak Refining Crack Capture Rate < 65% (${pc.label})`,
          ">= 65.00%",
          effCapRate,
          "PERCENT",
          "WARNING",
          `Refining Capture Rate (${(effCapRate * 100).toFixed(2)}%) is below 65% — inspect crude differential disadvantage, RINs drag, or unplanned outages.`,
          refs,
        );
      }

      // Watch 3: Compressed Realized Refining Margin (< $8.00/bbl on USD/EUR/GBP/CHF/CAD/AUD)
      const isMajorBblCcy = ["USD", "EUR", "GBP", "CHF", "CAD", "AUD"].includes(finalSheetCcy);
      if (refMgnBblE && isMajorBblCcy && refMgnBblE.value < 8.0) {
        pushCheck(
          "CHEM_WATCH_THIN_REFINING_MARGIN",
          `Compressed Realized Refining Margin < 8.00/bbl (${pc.label})`,
          ">= 8.00/bbl",
          refMgnBblE.value,
          "UNIT_MONEY",
          "WARNING",
          `Realized Refining Margin (${formatChemMoney(refMgnBblE.value, finalSheetCcy)}/bbl) is below 8.00/bbl — watch refinery cash operating breakeven.`,
          [refMgnBblE.ref],
        );
      }

      // Watch 4: Elevated Feedstock & Energy Cost Share (> 65% of Revenue)
      const effFeedPct =
        feedPctE && !feedPctInvalid
          ? feedPctE.value
          : !feedPctE && feedCostE && !feedCostInvalid && totRevE && !totRevInvalid && totRevE.value > 0
            ? feedCostE.value / totRevE.value
            : undefined;
      if (effFeedPct !== undefined && effFeedPct > 0.65) {
        const refs = [feedPctE?.ref, feedCostE?.ref, totRevE?.ref].filter((x): x is ChemCellRef => Boolean(x));
        pushCheck(
          "CHEM_WATCH_HIGH_FEEDSTOCK_PCT",
          `Elevated Feedstock & Energy Cost > 65% of Revenue (${pc.label})`,
          "<= 65.00%",
          effFeedPct,
          "PERCENT",
          "WARNING",
          `Feedstock & Energy Cost (${(effFeedPct * 100).toFixed(2)}% of revenue) exceeds 65% — hydrocarbon/naphtha cost squeeze.`,
          refs,
        );
      }

      // Watch 5: Heavy Refinery / Cracker Turnaround CapEx (> 20% of EBITDA)
      if (taCapexE && !taCapexInvalid && ebitdaE && ebitdaE.value > 0) {
        const taShare = taCapexE.value / ebitdaE.value;
        if (taShare > 0.2) {
          pushCheck(
            "CHEM_WATCH_HEAVY_TURNAROUND",
            `Heavy Turnaround CapEx > 20% of EBITDA (${pc.label})`,
            "<= 20.00%",
            taShare,
            "PERCENT",
            "WARNING",
            `Turnaround CapEx (${formatChemMoney(taCapexE.value, finalSheetCcy)}, ${(taShare * 100).toFixed(2)}% of EBITDA) exceeds 20% — heavy planned maintenance cash outflow.`,
            [taCapexE.ref, ebitdaE.ref],
          );
        }
      }

      const hasAnyVal =
        sched.crudePrice !== undefined ||
        sched.crackSpread321 !== undefined ||
        sched.throughputBpd !== undefined ||
        sched.totalThroughputBbl !== undefined ||
        sched.plantUtilPct !== undefined ||
        sched.realizedRefMarginBbl !== undefined ||
        sched.captureRatePct !== undefined ||
        sched.totalRefGrossMargin !== undefined ||
        sched.salesVolume !== undefined ||
        sched.realizedPricePerUnit !== undefined ||
        sched.unitCashMargin !== undefined ||
        sched.ebitdaPerUnit !== undefined ||
        sched.feedstockEnergyCost !== undefined ||
        sched.feedstockPct !== undefined ||
        sched.turnaroundCapex !== undefined ||
        sched.totalRevenue !== undefined ||
        sched.grossMarginPct !== undefined ||
        sched.ebitdaMarginPct !== undefined;
      if (hasAnyVal) schedule.push(sched);
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ChemAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let latestCrackSpread321: number | undefined;
  let latestRealizedRefMarginBbl: number | undefined;
  let latestCaptureRatePct: number | undefined;
  let latestPlantUtilPct: number | undefined;
  let latestUnitCashMargin: number | undefined;
  let latestEbitdaPerUnit: number | undefined;
  let latestFeedstockPct: number | undefined;
  let latestGrossMarginPct: number | undefined;
  let latestEbitdaMarginPct: number | undefined;
  let latestMarginCurrency: string | undefined;

  for (let i = schedule.length - 1; i >= 0; i--) {
    const s = schedule[i]!;
    if (latestCrackSpread321 === undefined && s.crackSpread321 !== undefined) {
      latestCrackSpread321 = s.crackSpread321;
      latestMarginCurrency = s.currency;
    }
    if (latestRealizedRefMarginBbl === undefined && s.realizedRefMarginBbl !== undefined) {
      latestRealizedRefMarginBbl = s.realizedRefMarginBbl;
      if (!latestMarginCurrency) latestMarginCurrency = s.currency;
    }
    if (latestCaptureRatePct === undefined && s.captureRatePct !== undefined && s.captureRatePct >= -2.5 && s.captureRatePct <= 2.5) {
      latestCaptureRatePct = s.captureRatePct;
    }
    if (latestPlantUtilPct === undefined && s.plantUtilPct !== undefined && s.plantUtilPct >= 0 && s.plantUtilPct <= 1.15) {
      latestPlantUtilPct = s.plantUtilPct;
    }
    if (latestUnitCashMargin === undefined && s.unitCashMargin !== undefined) {
      latestUnitCashMargin = s.unitCashMargin;
      if (!latestMarginCurrency) latestMarginCurrency = s.currency;
    }
    if (latestEbitdaPerUnit === undefined && s.ebitdaPerUnit !== undefined) {
      latestEbitdaPerUnit = s.ebitdaPerUnit;
      if (!latestMarginCurrency) latestMarginCurrency = s.currency;
    }
    if (latestFeedstockPct === undefined && s.feedstockPct !== undefined && s.feedstockPct >= 0 && s.feedstockPct <= 1.5) {
      latestFeedstockPct = s.feedstockPct;
    }
    if (latestGrossMarginPct === undefined && s.grossMarginPct !== undefined && s.grossMarginPct <= 1) {
      latestGrossMarginPct = s.grossMarginPct;
    }
    if (latestEbitdaMarginPct === undefined && s.ebitdaMarginPct !== undefined && s.ebitdaMarginPct <= 1) {
      latestEbitdaMarginPct = s.ebitdaMarginPct;
    }
  }

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Chemicals, Petrochemicals, Oil Refining & Basic Materials Economics",
      periodCount: schedule.length,
      latestPeriod: schedule[schedule.length - 1]?.period,
      latestCrackSpread321,
      latestRealizedRefMarginBbl,
      latestCaptureRatePct,
      latestPlantUtilPct,
      latestUnitCashMargin,
      latestEbitdaPerUnit,
      latestFeedstockPct,
      latestGrossMarginPct,
      latestEbitdaMarginPct,
      latestMarginCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

function mdEsc(s: string): string {
  return s
    .replace(/\x1b\[[0-9;]*[A-Za-z]/g, "")
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f]/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`")
    .trim();
}

export function buildChemRefiningAuditMemoMarkdown(
  report: ChemAuditReport,
  engagement?: EngagementMetadata,
): string {
  const fmtVal = (v: number | string, u: ChemCheckUnit, ccy: string): string => {
    if (typeof v === "string") return mdEsc(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "VOLUME") return formatQty(v);
    if (u === "DAYS") return `${Math.round(v)} days`;
    if (u === "UNIT_MONEY") return formatChemUnitMoney(v, ccy);
    return formatChemMoney(v, ccy);
  };

  const lines: string[] = [
    `# Crossfoot Institutional Chemicals, Petrochemicals, Oil Refining & Basic Materials Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Client / Source:** ${mdEsc(engagement?.clientName ?? report.sourceName)}`,
    ...(engagement?.engagementPeriod ? [`- **Period:** ${mdEsc(engagement.engagementPeriod)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdEsc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  const mCcy = report.metrics.latestMarginCurrency ?? report.currency;
  if (report.metrics.latestCrackSpread321 !== undefined) {
    lines.push(`- **Latest 3-2-1 Crack Spread:** ${formatChemMoney(report.metrics.latestCrackSpread321, mCcy)}/bbl`);
  }
  if (report.metrics.latestRealizedRefMarginBbl !== undefined) {
    lines.push(`- **Latest Realized Refining Margin:** ${formatChemMoney(report.metrics.latestRealizedRefMarginBbl, mCcy)}/bbl`);
  }
  if (report.metrics.latestCaptureRatePct !== undefined) {
    lines.push(`- **Latest Crack Capture Rate:** ${(report.metrics.latestCaptureRatePct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestPlantUtilPct !== undefined) {
    lines.push(`- **Latest Plant Operating Utilization:** ${(report.metrics.latestPlantUtilPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestUnitCashMargin !== undefined) {
    lines.push(`- **Latest Chemical Unit Cash Margin:** ${formatChemMoney(report.metrics.latestUnitCashMargin, mCcy)}/unit`);
  }
  if (report.metrics.latestEbitdaPerUnit !== undefined) {
    lines.push(`- **Latest EBITDA per Ton:** ${formatChemMoney(report.metrics.latestEbitdaPerUnit, mCcy)}/unit`);
  }
  if (report.metrics.latestFeedstockPct !== undefined) {
    lines.push(`- **Latest Feedstock & Energy % of Revenue:** ${(report.metrics.latestFeedstockPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestEbitdaMarginPct !== undefined) {
    lines.push(`- **Latest Adjusted EBITDA Margin:** ${(report.metrics.latestEbitdaMarginPct * 100).toFixed(2)}%`);
  }
  lines.push(``);

  if (report.checks.length > 0) {
    lines.push(
      `## Audit Checks`,
      ``,
      `| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`,
      `| --- | --- | --- | ---: | ---: | --- | :---: | --- |`,
    );
    for (const c of report.checks) {
      const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
      lines.push(
        `| ${c.id} | ${mdEsc(c.period)} | ${mdEsc(c.label)} | ${fmtVal(c.expected, c.unit, c.currency)} | ${fmtVal(c.actual, c.unit, c.currency)} | ${mdEsc(cells)} | **${c.status}** | ${mdEsc(c.detail)} |`,
      );
    }
    lines.push(``);
  }

  if (report.warnings.length > 0) {
    lines.push(`## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${mdEsc(w)}`);
    lines.push(``);
  }
  return lines.join("\n");
}

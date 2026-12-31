/**
 * Crossfoot v12.4.0 (100-Pillar IC Deal-Room [100×1%=100% EXACT!!] · 1,370 Canonical Functions!)
 * Platform Super-Engine: Institutional Quality of Earnings (QoE), Beneish M-Score,
 * Altman Z / Z''-Score, Sloan Accruals & EBITDA Add-Back Creep Forensics Engine
 *
 * Designed for Private Equity, Growth Equity, Credit Funds & Big 4 TAS (Transaction Advisory Services):
 *  1. QOE_ADD_BACK_CREEP          — EBITDA Add-Back Load % (Add-Backs ÷ Adj. EBITDA) & Recurring "One-Time" Add-Back Detection (>=2 consecutive periods!)
 *  2. QOE_CASH_QUALITY_SLOAN      — CFO ÷ Adj. EBITDA Cash Conversion %, FCF ÷ Net Income % & Sloan Accruals Ratio ((NI − CFO) ÷ Avg Total Assets)
 *  3. QOE_BENEISH_MSCORE          — Full 8-Variable Beneish M-Score (DSRI, GMI, AQI, SGI, DEPI, SGAI, LVGI, TATA -> M > -1.78 High Manipulation Risk!)
 *  4. QOE_ALTMAN_ZSCORE           — Altman Z-Score (Public Manufacturing) & Z''-Score (Private / Non-Manufacturing: 6.56X1 + 3.26X2 + 6.72X3 + 1.05X4)
 *  5. QOE_CHANNEL_STUFFING        — AR Growth − Revenue Growth (> +15 pp Watch / > +25 pp FAIL) & Inventory Growth − COGS Growth
 *  6. QOE_CAPEX_STARVATION        — CapEx ÷ D&A Reinvestment Ratio (< 0.70x Watch / < 0.50x FAIL — pre-sale FCF window dressing!)
 *  7. QOE_MARGIN_CASH_DIVERGENCE  — EBITDA Margin Expansion while Cash Conversion Contracts (> +1.5 pp margin & < -10 pp cash conv) + Q4 Hockey-Stick (> 35%/42%)
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type QoeCheckKind =
  | "QOE_ADD_BACK_CREEP"
  | "QOE_CASH_QUALITY_SLOAN"
  | "QOE_BENEISH_MSCORE"
  | "QOE_ALTMAN_ZSCORE"
  | "QOE_CHANNEL_STUFFING"
  | "QOE_CAPEX_STARVATION"
  | "QOE_MARGIN_CASH_DIVERGENCE"
  | "QOE_EVAL_ERROR";

export interface QoeAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface QoeAuditCheck {
  id: string;
  kind: QoeCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  sheetName: string;
  period: string;
  currency: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "SCORE";
  refs: QoeAuditRef[];
}

export interface BeneishBreakdown {
  period: string;
  priorPeriod: string;
  dsri: number;
  gmi: number;
  aqi: number;
  sgi: number;
  depi: number;
  sgai: number;
  lvgi: number;
  tata: number;
  mScore: number;
  zone: "CLEAN" | "GREY_ZONE" | "MANIPULATION_RISK";
}

export interface AltmanBreakdown {
  period: string;
  variant: "Z_PUBLIC" | "Z_DOUBLE_PRIME_PRIVATE";
  x1WcTa: number;
  x2ReTa: number;
  x3EbitTa: number;
  x4EqTl: number;
  x5RevTa?: number;
  zScore: number;
  zone: "SAFE" | "GREY_ZONE" | "DISTRESS";
}

export interface QoePeriodSnapshot {
  sheetName: string;
  period: string;
  currency: string;
  seriesKey: "FY" | "Q" | "H";
  seqStep: number;
  seq: number;
  isForecast?: boolean;
  revenue?: number;
  cogs?: number;
  grossProfit?: number;
  sga?: number;
  operatingIncome?: number;
  depreciation?: number;
  depreciationIncludesAmort?: boolean;
  ebitdaAdj?: number;
  adjEbitda?: number;
  netIncome?: number;
  cfo?: number;
  capex?: number;
  fcf?: number;
  accountsReceivable?: number;
  inventory?: number;
  currentAssets?: number;
  netPpe?: number;
  totalAssets?: number;
  currentLiabilities?: number;
  longTermDebt?: number;
  totalLiabilities?: number;
  retainedEarnings?: number;
  totalEquity?: number;
  marketCap?: number;
  addBackLoadPct?: number;
  cfoToEbitdaPct?: number;
  sloanAccrualPct?: number;
  capexToDaRatio?: number;
}

export interface QoeAuditMetrics {
  periodCount: number;
  currency: string;
  primaryLatestPeriod?: string;
  qoeScore: number; // 0..100
  qoeGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
  latestAddBackLoadPct?: number;
  latestCfoToEbitdaPct?: number;
  latestSloanAccrualPct?: number;
  latestCapexToDaRatio?: number;
  latestBeneishMScore?: number;
  latestBeneishZone?: BeneishBreakdown["zone"];
  latestAltmanZScore?: number;
  latestAltmanZone?: AltmanBreakdown["zone"];
  latestAltmanVariant?: AltmanBreakdown["variant"];
  recurringAddBackPeriods: number;
}

export interface QoeForensicsReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: QoeAuditMetrics;
  beneishHistory: BeneishBreakdown[];
  altmanHistory: AltmanBreakdown[];
  schedule: QoePeriodSnapshot[];
  checks: QoeAuditCheck[];
  warnings: string[];
}

export interface QoeAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface QoeAuditOptions {
  currency?: string;
}

type FieldKey =
  | "REVENUE"
  | "COGS"
  | "GROSS_PROFIT"
  | "SGA"
  | "OP_INCOME"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "NET_INCOME"
  | "CFO"
  | "CAPEX"
  | "FCF"
  | "AR"
  | "INVENTORY"
  | "CURRENT_ASSETS"
  | "NET_PPE"
  | "TOTAL_ASSETS"
  | "CURRENT_LIAB"
  | "LT_DEBT"
  | "TOTAL_LIAB"
  | "RETAINED_EARNINGS"
  | "TOTAL_EQUITY"
  | "MARKET_CAP";

interface RawEntry {
  value: number;
  rawSign?: number;
  hasInlineMult: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  ref: QoeAuditRef;
  priority: number;
  additive?: boolean;
  includesAmort?: boolean;
  sourceRefs?: QoeAuditRef[];
}

interface ParsedQoeTable {
  sheetName: string;
  currency: string;
  moneyScale: number;
  parseWarnings: string[];
  mixedCurrencies?: string[];
  periods: Array<{
    period: string;
    seriesKey: "FY" | "Q" | "H";
    seqStep: number;
    seq: number;
    yearNum?: number;
    quarterNum?: number;
    isForecast?: boolean;
    fields: Map<FieldKey, RawEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: QoeAuditRef }>;
  }>;
}

export function formatQoeCurrencySymbol(ccy: string): string {
  const c = (ccy || "USD").toUpperCase();
  if (c === "USD") return "$";
  if (c === "EUR") return "€";
  if (c === "GBP") return "£";
  if (c === "JPY") return "¥";
  if (c === "CAD") return "C$";
  if (c === "AUD") return "A$";
  if (c === "CHF") return "CHF ";
  if (c === "HKD") return "HK$";
  if (c === "INR") return "₹";
  return `${c} `;
}

export function formatQoeMoney(val: number, ccy = "USD"): string {
  const sym = formatQoeCurrencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function detectCurrency(text: string): string | undefined {
  if (/\bus\$|\busd\b/i.test(text)) return "USD";
  if (/\bc\$|\bcad\b/i.test(text)) return "CAD";
  if (/\ba\$|\baud\b/i.test(text)) return "AUD";
  if (/\bhk\$|\bhkd\b/i.test(text)) return "HKD";
  if (/\beur\b|€/i.test(text)) return "EUR";
  if (/\bgbp\b|£/i.test(text)) return "GBP";
  if (/\bchf\b/i.test(text)) return "CHF";
  if (/\binr\b|₹/i.test(text)) return "INR";
  if (/\bjpy\b|¥/i.test(text)) return "JPY";
  if (/(?:^|[\s(])\$(?=\s*(?:in\b|millions?|billions?|thousands?|mm\b|mn\b|bn\b|m\b|b\b|k\b|\d))/i.test(text)) return "USD";
  return undefined;
}

function detectScale(text: string): number | undefined {
  const parenClauses = [...text.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const rawCl of parenClauses) {
    for (const part of rawCl.split(/[;,]/)) {
      const cl = part.replace(/\bexcept\s+per\s+[^;,)]+/gi, "").trim();
      if (!cl || /\bper\s+share\b/i.test(cl)) continue;
      if (/\b(?:billions?|bn)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*b\b|\bbn?\s*[$€£¥₹]/i.test(cl)) return 1e9;
      if (/\b(?:millions?|mm|mn)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*m\b|\b(?:m|mm|mn)\s*[$€£¥₹]/i.test(cl)) return 1e6;
      if (/\b(?:thousands?|000s?)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*k\b|\bk\s*[$€£¥₹]/i.test(cl)) return 1e3;
    }
  }
  const cleaned = text.replace(/\bexcept\s+per\s+[^;,)\n]+/gi, "");
  if (!/\bper\s+share\b/i.test(cleaned)) {
    if (/\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|hkd|inr)?\s*(?:billions?|bn|b)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*(?:billions?|bn)\b/i.test(cleaned)) return 1e9;
    if (/\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|hkd|inr)?\s*(?:millions?|mm|mn|m)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*(?:millions?|mm|mn)\b/i.test(cleaned)) return 1e6;
    if (/\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|hkd|inr)?\s*(?:thousands?|000s?|k)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*(?:thousands?|000s?)\b/i.test(cleaned)) return 1e3;
  }
  return undefined;
}

function isErrorToken(raw: string): boolean {
  return /^\s*#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)\s*$/i.test(raw);
}

function parseNumericToken(raw: string, euLocale = false): { value: number; hasInlineMult: boolean; ccy?: string } | null {
  const s0 = raw.trim();
  if (!s0 || s0 === "-" || s0 === "—" || s0 === "–" || /^n\/?a$/i.test(s0) || isErrorToken(s0)) return null;
  if (s0.endsWith("%")) return null; // QoE table rows are monetary amounts, not % ratios!
  const ccy = detectCurrency(s0);
  let s = s0.replace(/^(?:US\$|C\$|A\$|HK\$|CHF|EUR|GBP|JPY|INR|CAD|AUD|USD|[$€£¥₹])\s*/i, "");
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  s = s.replace(/^(?:US\$|C\$|A\$|HK\$|[$€£¥₹])\s*/i, "");
  if (s.startsWith("-")) {
    neg = !neg;
    s = s.slice(1).trim();
  } else if (s.startsWith("+")) {
    s = s.slice(1).trim();
  }
  let mult = 1;
  let hasInlineMult = false;
  const mMatch = s.match(/^([0-9.,\s]+)\s*(bn|b|mm|mn|m|k)\b$/i);
  if (mMatch) {
    s = mMatch[1]!.trim();
    const u = mMatch[2]!.toLowerCase();
    hasInlineMult = true;
    if (u === "b" || u === "bn") mult = 1e9;
    else if (u === "m" || u === "mm" || u === "mn") mult = 1e6;
    else if (u === "k") mult = 1e3;
  }
  s = s.replace(/\s+/g, "");
  if (!/^[0-9.,]+$/.test(s)) return null;
  if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) s = s.replace(/\./g, "").replace(",", ".");
  else if (euLocale) {
    if (s.includes(",") && s.includes(".")) s = s.lastIndexOf(",") > s.lastIndexOf(".") ? s.replace(/\./g, "").replace(",", ".") : s.replace(/,/g, "");
    else if (s.includes(",")) s = /^\d{1,3}(?:,\d{3})+$/.test(s) ? s.replace(/,/g, "") : s.replace(",", ".");
    else if (/^\d{1,3}(?:\.\d{3})+$/.test(s)) s = s.replace(/\./g, "");
  } else {
    if (s.includes(",") && s.includes(".")) s = s.lastIndexOf(",") > s.lastIndexOf(".") ? s.replace(/\./g, "").replace(",", ".") : s.replace(/,/g, "");
    else if (s.includes(",")) s = /^\d+,\d{1,2}$/.test(s) && !/^\d{1,3},\d{3}$/.test(s) ? s.replace(",", ".") : s.replace(/,/g, "");
  }
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  return { value: (neg ? -1 : 1) * num * mult, hasInlineMult, ccy };
}

function detectPeriod(raw: string): {
  label: string;
  seriesKey: "FY" | "Q" | "H";
  seqStep: number;
  seq: number;
  yearNum: number;
  quarterNum?: number;
  isForecast: boolean;
} | null {
  const s = raw.trim().replace(/\s+/g, " ");
  if (!s || s.length > 72) return null;
  if (/\b(?:vs\.?|var(?:iance)?|change|yoy|qoq|delta|diff|bps|%|budget|plan|target)\b/i.test(s)) return null;

  const isForecastSuffix = (tok?: string): boolean => {
    if (!tok) return false;
    return /^(?:[efp]|est\.?|estimate|proj\.?|projected|forecast)$/i.test(tok.trim());
  };

  // SEC 10-K / 10-Q verbose date headers: "Year Ended December 31, 2025", "Three Months Ended March 31, 2025", "Six Months Ended June 30, 2025"
  const threeMo = s.match(/^(?:three|3)\s+months?\s+ended\s+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+\d{1,2},?\s+(\d{4})(?:\s*\(?([AEFP]|actual|est\.?|proj\.?)\)?)?$/i);
  if (threeMo) {
    const mon = threeMo[1]!.toLowerCase().slice(0, 3);
    const yr = Number(threeMo[2]);
    const q = mon === "jan" || mon === "feb" || mon === "mar" ? 1 : mon === "apr" || mon === "may" || mon === "jun" ? 2 : mon === "jul" || mon === "aug" || mon === "sep" ? 3 : 4;
    const isF = isForecastSuffix(threeMo[3]);
    if (yr >= 1990 && yr <= 2100) {
      return { label: isF ? `Q${q} ${yr}E` : `Q${q} ${yr}`, seriesKey: "Q", seqStep: yr * 4 + (q - 1), seq: yr * 100 + q * 10 + (isF ? 1 : 0), yearNum: yr, quarterNum: q, isForecast: isF };
    }
  }
  const sixMo = s.match(/^(?:six|6)\s+months?\s+ended\s+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+\d{1,2},?\s+(\d{4})(?:\s*\(?([AEFP]|actual|est\.?|proj\.?)\)?)?$/i);
  if (sixMo) {
    const mon = sixMo[1]!.toLowerCase().slice(0, 3);
    const yr = Number(sixMo[2]);
    const h = mon === "jan" || mon === "feb" || mon === "mar" || mon === "apr" || mon === "may" || mon === "jun" ? 1 : 2;
    const isF = isForecastSuffix(sixMo[3]);
    if (yr >= 1990 && yr <= 2100) {
      return { label: isF ? `H${h} ${yr}E` : `H${h} ${yr}`, seriesKey: "H", seqStep: yr * 2 + (h - 1), seq: yr * 100 + h * 20 + (isF ? 1 : 0), yearNum: yr, isForecast: isF };
    }
  }
  const yrEnd = s.match(/^(?:(?:fiscal\s+)?year\s+ended|twelve\s+months?\s+ended|12\s+months?\s+ended)\s+[a-z]+\.?\s+\d{1,2},?\s+(\d{4})(?:\s*\(?([AEFP]|actual|est\.?|proj\.?)\)?)?$/i);
  if (yrEnd) {
    const yr = Number(yrEnd[1]);
    const isF = isForecastSuffix(yrEnd[2]);
    if (yr >= 1990 && yr <= 2100) {
      return { label: isF ? `FY ${yr}E` : `FY ${yr}`, seriesKey: "FY", seqStep: yr, seq: yr * 100 + 50 + (isF ? 1 : 0), yearNum: yr, isForecast: isF };
    }
  }

  const q1 = s.match(/^(?:(?:Q([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})([AEFP])?)|(?:([1-4])Q\s*['’]?(?:FY\s*)?(\d{2,4})([AEFP])?)|(?:(?:FY\s*)?['’]?(\d{2,4})\s*Q([1-4])([AEFP])?))(?:\s+(actual|est\.?|proj\.?|forecast))?$/i);
  if (q1) {
    const q = Number(q1[1] ?? q1[4] ?? q1[8]);
    let yr = Number(q1[2] ?? q1[5] ?? q1[7]);
    const suf = q1[3] ?? q1[6] ?? q1[9] ?? q1[10];
    const isF = isForecastSuffix(suf);
    if (yr < 100) yr += 2000;
    if (yr >= 1990 && yr <= 2100) {
      return { label: isF ? `Q${q} ${yr}E` : `Q${q} ${yr}`, seriesKey: "Q", seqStep: yr * 4 + (q - 1), seq: yr * 100 + q * 10 + (isF ? 1 : 0), yearNum: yr, quarterNum: q, isForecast: isF };
    }
  }
  const h1 = s.match(/^(?:(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(\d{2,4})([AEFP])?|(?:FY\s*)?(\d{4})\s*(?:([12])H|H([12]))([AEFP])?)(?:\s+(actual|est\.?|proj\.?|forecast))?$/i);
  if (h1) {
    const h = Number(h1[1] ?? h1[2] ?? h1[6] ?? h1[7]);
    let yr = Number(h1[3] ?? h1[5]);
    const suf = h1[4] ?? h1[8] ?? h1[9];
    const isF = isForecastSuffix(suf);
    if (yr < 100) yr += 2000;
    if (yr >= 1990 && yr <= 2100) {
      return { label: isF ? `H${h} ${yr}E` : `H${h} ${yr}`, seriesKey: "H", seqStep: yr * 2 + (h - 1), seq: yr * 100 + h * 20 + (isF ? 1 : 0), yearNum: yr, isForecast: isF };
    }
  }
  const fy = s.match(/^(?:(?:FY|CY|Fiscal\s+Year)\s*['’]?(\d{2,4})([AEFP])?|(\d{4})([AEFP])?)(?:\s+(actual|est\.?|estimate|proj\.?|projected|forecast))?$/i);
  if (fy) {
    let yr = Number(fy[1] ?? fy[3]);
    const suf = fy[2] ?? fy[4] ?? fy[5];
    const isF = isForecastSuffix(suf);
    if (yr < 100) yr += 2000;
    if (yr >= 1990 && yr <= 2100) {
      return { label: isF ? `FY ${yr}E` : `FY ${yr}`, seriesKey: "FY", seqStep: yr, seq: yr * 100 + 50 + (isF ? 1 : 0), yearNum: yr, isForecast: isF };
    }
  }
  return null;
}

function classifyQoeRow(rawLabel: string): { key: FieldKey; priority: number; additive?: boolean; includesAmort?: boolean } | null {
  const low = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 140) return null;
  if (/%|\b(?:margin|ratio|growth|change|yoy|qoq|bps|per\s+share|eps|multiple|days|dso|dio|turns?|turnover)\b/i.test(low)) return null;

  if (/\b(?:total\s+(?:net\s+|operating\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?revenues?|net\s+(?:revenues?|sales))\b/i.test(low) || /^\s*(?:revenues?|sales)\s*(?:\([^)]*\))?$/i.test(low)) {
    return { key: "REVENUE", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:cost\s+of\s+(?:goods\s+sold|revenues?|sales|services)|\bcogs\b)\b/i.test(low)) return { key: "COGS", priority: 5 };
  if (/\bgross\s+profit\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 5 };
  if (/\b(?:sg\s*&\s*a|selling,?\s+general,?\s+(?:&|and)\s+admin(?:istrative)?(?:\s+expenses?)?)\b/i.test(low)) return { key: "SGA", priority: 5 };
  if (/\b(?:ebitda\s+adj(?:ustments?)?|non-?recurring\s+(?:add-?backs?|charges?|items?)|restructuring\s+(?:&|and)\s+(?:integration|other)|add-?backs?)\b/i.test(low)) {
    const isParent = /\b(?:total\s+|ebitda\s+adj(?:ustments?)?|total\s+add-?backs?)\b/i.test(low);
    return { key: "EBITDA_ADJ", priority: isParent ? 5 : 4, additive: !isParent };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/\/|\b(?:ev|debt|leverage|coverage|conversion|reconciliation)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 5 : 3 };
  }
  if (
    (/\b(?:operating\s+(?:income|profit|loss|earnings?)|(?:income|profit|loss)\s+from\s+operations|earnings\s+before\s+interest\s+(?:&|and)\s+taxes|\bebit\b)\b/i.test(low)) &&
    !/non-?operating\b/i.test(low) &&
    !/\/|\b(?:ebitda|cash\s+flow|expenses?)\b/i.test(low)
  ) {
    return { key: "OP_INCOME", priority: 5 };
  }
  if (/\b(?:total\s+)?(?:depreciation(?:\s*(?:&|and)\s*amort(?:ization|\.)?)?|d\s*&\s*a)\b/i.test(low) && !/\baccumulated\b/i.test(low)) {
    const hasAmort = /\b(?:d\s*&\s*a|amort)/i.test(low);
    const isCombined = /\b(?:total|d\s*&\s*a)\b/i.test(low) || (/\bdepreciation\b/i.test(low) && /\bamort/i.test(low));
    return { key: "DA", priority: isCombined ? 5 : 4, additive: !isCombined, includesAmort: hasAmort };
  }
  if (
    /\bamort(?:ization|\.)(?:\s+of\s+(?:intangible\s+assets?|intangibles?|acquired\s+intangibles?))?\b/i.test(low) &&
    !/\b(?:accumulated|debt\s+issuance|financing|deferred|discount|premium|loan|lease)\b/i.test(low)
  ) {
    return { key: "DA", priority: 4, additive: true, includesAmort: true };
  }
  if (/\b(?:net\s+(?:income|earnings|profit|loss)|net\s+(?:income|loss)\s+attributable)\b/i.test(low) && !/\b(?:before|pre-?tax|operating)\b/i.test(low)) {
    return { key: "NET_INCOME", priority: 5 };
  }
  if (/\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:flows?\s+)?(?:provided\s+by|used\s+in|from|generated\s+(?:by|from))\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low)) return { key: "CFO", priority: 5 };
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low)) return { key: "FCF", priority: 5 };
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b|(?:purchases?|additions?)\s+(?:of|to)\s+property(?:,?\s+plant)?(?:\s+(?:&|and)\s+equipment)?)\b/i.test(low)) return { key: "CAPEX", priority: 5 };

  // Balance Sheet for Beneish M-Score, Sloan Accruals, Altman Z / Z'' & Channel Stuffing
  if (
    /\b(?:(?:trade\s+|net\s+)?accounts\s+receivable|receivables,?\s*net)\b/i.test(low) &&
    !/^\s*(?:less\s+)?allowance\b/i.test(low) &&
    !/\b(?:change\s+in|increase|decrease|turnover)\b/i.test(low)
  ) {
    return { key: "AR", priority: 5 };
  }
  if (/\b(?:total\s+)?inventor(?:y|ies)\b/i.test(low) && !/\b(?:change\s+in|increase|decrease|write-?down|reserve|turnover)\b/i.test(low)) {
    return { key: "INVENTORY", priority: 5 };
  }
  if (/\btotal\s+current\s+assets\b/i.test(low)) return { key: "CURRENT_ASSETS", priority: 5 };
  if (
    /\b(?:(?:net\s+)?property(?:,?\s+plant)?\s+(?:&|and)\s+equipment|net\s+pp\s*&\s*e|\bpp\s*&\s*e,?\s*net)\b/i.test(low) &&
    !/\b(?:gross|at\s+cost|accumulated|purchases?|additions?|sale|disposal)\b/i.test(low)
  ) {
    return { key: "NET_PPE", priority: /\bnet\b/i.test(low) ? 5 : 4 };
  }
  if (/\btotal\s+assets\b/i.test(low)) return { key: "TOTAL_ASSETS", priority: 5 };
  if (/\btotal\s+current\s+liabilities\b/i.test(low)) return { key: "CURRENT_LIAB", priority: 5 };
  if (
    /\b(?:long-?term\s+(?:debt|borrowings?)|senior\s+notes|notes\s+payable,?\s*(?:long-?term|non-?current))\b/i.test(low) &&
    !/\bcurrent\s+portion\b/i.test(low)
  ) {
    return { key: "LT_DEBT", priority: 5 };
  }
  if (/\btotal\s+liabilities\b/i.test(low) && !/\b(?:equity|deficit)\b/i.test(low)) return { key: "TOTAL_LIAB", priority: 5 };
  if (/\b(?:retained\s+earnings|accumulated\s+deficit)\b/i.test(low)) return { key: "RETAINED_EARNINGS", priority: 5 };
  if (
    /\b(?:total\s+(?:(?:stockholders|shareholders|owners|members|partners)['’]?\s+|book\s+)?(?:equity|deficit)|(?:stockholders|shareholders)['’]?\s+equity\s*\(deficit\)|book\s+value\s+of\s+equity)\b/i.test(low) &&
    !/\bliabilities\b/i.test(low)
  ) {
    return { key: "TOTAL_EQUITY", priority: 5 };
  }
  if (/\b(?:market\s+cap(?:italization)?|equity\s+market\s+value)\b/i.test(low)) return { key: "MARKET_CAP", priority: 5 };
  return null;
}

function parseQoeWorkbook(wb: XlsxWorkbookModel, overrideCcy?: string): ParsedQoeTable | null {
  // Merge financial statements across all non-Crossfoot sheets by period!
  const periodMap = new Map<string, ParsedQoeTable["periods"][number]>();
  let detectedCcy = overrideCcy?.toUpperCase();
  let autoDetectedCcy: string | undefined;
  let primaryScale = 1;
  let primarySheet = wb.fileName || "Workbook";
  const parseWarnings: string[] = [];
  const seenCurrencies = new Set<string>();

  // First pass: detect workbook-level primary scale & currency from sheets with explicit banners
  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const topTexts: string[] = [sheet.name.replace(/[_-]+/g, " ")];
    for (const cell of sheet.cells.values()) {
      if (cell.row <= 8) {
        const rv = cell.evaluatedValue ?? cell.cachedValue;
        if (rv !== null && rv !== undefined) topTexts.push(String(rv));
      }
    }
    const hdr = topTexts.join(" ");
    const sc = detectScale(hdr);
    if (primaryScale === 1 && sc && sc !== 1) primaryScale = sc;
    const cc = detectCurrency(hdr);
    if (cc) {
      seenCurrencies.add(cc);
      if (!autoDetectedCcy) autoDetectedCcy = cc;
    }
  }
  if (!detectedCcy) detectedCcy = autoDetectedCcy;
  if (overrideCcy && autoDetectedCcy && overrideCcy.toUpperCase() !== autoDetectedCcy) {
    parseWarnings.push(`Currency label overridden from ${autoDetectedCcy} to ${overrideCcy.toUpperCase()} without FX conversion.`);
  }

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<number, Map<number, { raw: string; num?: number; addr: string; err: boolean }>>();
    let maxRow = 0;
    let maxCol = 0;
    let euHits = 0;
    let euIntGroupHits = 0;
    let usHits = 0;
    const allTexts: string[] = [sheet.name];

    for (const [addr, cell] of sheet.cells.entries()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      const rv = cell.evaluatedValue ?? cell.cachedValue;
      const raw = rv === null || rv === undefined ? "" : String(rv);
      if (raw) {
        allTexts.push(raw);
        const tr = raw.trim().replace(/^[($€£¥₹+-]+|[)]+$/g, "").trim();
        if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(tr)) euHits++;
        else if (/^\d{1,3}(?:\.\d{3}){2,}$/.test(tr)) euHits += 2;
        else if (/^\d{1,3}\.\d{3}$/.test(tr)) euIntGroupHits++;
        else if (/^\d{1,3}(?:,\d{3})+\.\d+$/.test(tr) || /^\d{1,3}(?:,\d{3})+$/.test(tr)) usHits++;
      }
      const err = isErrorToken(raw) || cell.staleCheckStatus === "EVAL_ERROR";
      if (!grid.has(cell.row)) grid.set(cell.row, new Map());
      grid.get(cell.row)!.set(cell.col, {
        raw,
        num: typeof rv === "number" && Number.isFinite(rv) ? rv : undefined,
        addr,
        err,
      });
    }

    let periodRow = -1;
    let periodCols: Array<{
      col: number;
      period: string;
      seriesKey: "FY" | "Q" | "H";
      seqStep: number;
      seq: number;
      yearNum: number;
      quarterNum?: number;
      isForecast: boolean;
    }> = [];
    for (let r = 1; r <= Math.min(maxRow, 30); r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const found: typeof periodCols = [];
      for (let c = 1; c <= maxCol; c++) {
        const cell = rm.get(c);
        if (!cell) continue;
        const p = detectPeriod(cell.raw);
        if (p) found.push({ col: c, period: p.label, seriesKey: p.seriesKey, seqStep: p.seqStep, seq: p.seq, yearNum: p.yearNum, quarterNum: p.quarterNum, isForecast: p.isForecast });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        periodRow = r;
      }
    }
    if (periodCols.length === 0) continue;

    const seenP = new Set<string>();
    periodCols = periodCols.filter((pc) => {
      if (seenP.has(pc.period)) return false;
      seenP.add(pc.period);
      return true;
    });

    const preLines: string[] = [];
    for (let r = 1; r < periodRow; r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const ln = [...rm.values()].map((x) => x.raw).filter(Boolean).join(" ");
      if (ln) preLines.push(ln);
    }
    const banner = `${sheet.name.replace(/[_-]+/g, " ")} ${preLines.join(" ")}`;
    const explicitSheetScale = detectScale(banner);
    const sheetScale = explicitSheetScale ?? primaryScale;
    if (explicitSheetScale === undefined && primaryScale !== 1) {
      parseWarnings.push(`Sheet "${sheet.name}" has no explicit scale banner; inherited workbook scale (${primaryScale === 1e9 ? "billions" : primaryScale === 1e6 ? "millions" : "thousands"}).`);
    }
    const sheetCcy = detectCurrency(banner) ?? detectCurrency(allTexts.join("\n"));
    if (sheetCcy) seenCurrencies.add(sheetCcy);
    if (!detectedCcy && sheetCcy) detectedCcy = sheetCcy;
    if (primarySheet === (wb.fileName || "Workbook")) primarySheet = sheet.name;

    const isEu =
      (euHits > usHits && euHits >= 2) ||
      (usHits === 0 && euIntGroupHits >= 3 && (sheetCcy === "EUR" || sheetCcy === "CHF" || detectedCcy === "EUR" || detectedCcy === "CHF"));

    const firstPeriodCol = Math.min(...periodCols.map((p) => p.col));
    for (let r = periodRow + 1; r <= maxRow; r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const parts: string[] = [];
      for (let c = 1; c < firstPeriodCol; c++) {
        const cell = rm.get(c);
        if (cell?.raw?.trim()) parts.push(cell.raw.trim());
      }
      const label = parts.join(" ").trim();
      if (!label) continue;
      const cls = classifyQoeRow(label);
      if (!cls) continue;
      const rowScale = detectScale(label) ?? sheetScale;

      for (const pc of periodCols) {
        const cell = rm.get(pc.col);
        if (!cell) continue;
        const ref: QoeAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (!periodMap.has(pc.period)) {
          periodMap.set(pc.period, {
            period: pc.period,
            seriesKey: pc.seriesKey,
            seqStep: pc.seqStep,
            seq: pc.seq,
            yearNum: pc.yearNum,
            quarterNum: pc.quarterNum,
            isForecast: pc.isForecast,
            fields: new Map(),
            formulaErrors: [],
          });
        }
        const pb = periodMap.get(pc.period)!;
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val = cell.num;
        let hasInlineMult = false;
        let ccy: string | undefined;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEu);
          if (parsed) {
            val = parsed.value;
            hasInlineMult = parsed.hasInlineMult;
            ccy = parsed.ccy;
          }
        }
        if (ccy) seenCurrencies.add(ccy);
        if (val === undefined || !Number.isFinite(val)) continue;
        const scaledVal = hasInlineMult ? val : val * rowScale;
        const nextEntry: RawEntry = {
          value: scaledVal,
          rawSign: scaledVal < 0 ? -1 : scaledVal > 0 ? 1 : 0,
          hasInlineMult: true,
          ccy,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          includesAmort: cls.includesAmort,
          sourceRefs: [ref],
        };
        const existing = pb.fields.get(cls.key);
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive && existing.ref.sheet === nextEntry.ref.sheet) {
          existing.value += nextEntry.value;
          existing.includesAmort = Boolean(existing.includesAmort || nextEntry.includesAmort);
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }
  }

  const periods = [...periodMap.values()].filter((p) => p.fields.size >= 2);
  if (periods.length === 0) return null;
  const mixedCurrencies = !overrideCcy && seenCurrencies.size > 1 ? [...seenCurrencies].sort() : undefined;
  return {
    sheetName: primarySheet,
    currency: (detectedCcy || "USD").toUpperCase(),
    moneyScale: primaryScale,
    parseWarnings,
    mixedCurrencies,
    periods,
  };
}

function parseQoePdf(pdfDoc: PdfExtractionResult, overrideCcy?: string): ParsedQoeTable | null {
  const periodMap = new Map<string, ParsedQoeTable["periods"][number]>();
  const allBanner = pdfDoc.tables.map((t) => `${t.title ?? ""} ${t.bannerText ?? ""}`).join(" ");
  const autoCcy = detectCurrency(allBanner);
  const currency = (overrideCcy || autoCcy || "USD").toUpperCase();
  const baseScale = detectScale(allBanner) ?? 1;
  const parseWarnings: string[] = [];
  const seenCurrencies = new Set<string>();
  if (autoCcy) seenCurrencies.add(autoCcy);
  if (overrideCcy && autoCcy && overrideCcy.toUpperCase() !== autoCcy) {
    parseWarnings.push(`Currency label overridden from ${autoCcy} to ${overrideCcy.toUpperCase()} without FX conversion.`);
  }

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const tblScale = detectScale(tblBanner) ?? baseScale;
    const tblCcy = detectCurrency(tblBanner);
    if (tblCcy) seenCurrencies.add(tblCcy);
    const cols: Array<{ idx: number; p: NonNullable<ReturnType<typeof detectPeriod>> }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriod(tbl.headers[hi]!);
      if (p) cols.push({ idx: hi, p });
    }
    if (cols.length === 0) continue;
    const headerOffset = tbl.headers.length > 0 && !detectPeriod(tbl.headers[0]!) ? 1 : 0;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const cls = classifyQoeRow(row.label);
      if (!cls) continue;
      const rowScale = detectScale(row.label) ?? tblScale;
      for (const { idx, p } of cols) {
        const ci = idx - headerOffset;
        if (ci < 0 || ci >= row.cells.length) continue;
        const cell = row.cells[ci]!;
        const ref: QoeAuditRef = { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${ri + 1}C${ci + 1}`, label: row.label };
        if (!periodMap.has(p.label)) {
          periodMap.set(p.label, {
            period: p.label,
            seriesKey: p.seriesKey,
            seqStep: p.seqStep,
            seq: p.seq,
            yearNum: p.yearNum,
            quarterNum: p.quarterNum,
            isForecast: p.isForecast,
            fields: new Map(),
            formulaErrors: [],
          });
        }
        const pb = periodMap.get(p.label)!;
        if (isErrorToken(cell.rawText)) {
          pb.formulaErrors.push({ label: row.label, raw: cell.rawText, ref });
          continue;
        }
        const parsed = parseNumericToken(cell.rawText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        if (parsed.ccy) seenCurrencies.add(parsed.ccy);
        const scaledVal = parsed.hasInlineMult ? parsed.value : parsed.value * rowScale;
        const nextEntry: RawEntry = {
          value: scaledVal,
          rawSign: scaledVal < 0 ? -1 : scaledVal > 0 ? 1 : 0,
          hasInlineMult: true,
          ccy: parsed.ccy,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          includesAmort: cls.includesAmort,
          sourceRefs: [ref],
        };
        const existing = pb.fields.get(cls.key);
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive && existing.ref.sheet === nextEntry.ref.sheet) {
          existing.value += nextEntry.value;
          existing.includesAmort = Boolean(existing.includesAmort || nextEntry.includesAmort);
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }
  }

  const periods = [...periodMap.values()].filter((p) => p.fields.size >= 2);
  if (periods.length === 0) return null;
  const mixedCurrencies = !overrideCcy && seenCurrencies.size > 1 ? [...seenCurrencies].sort() : undefined;
  return {
    sheetName: pdfDoc.fileName || "PDF Schedule",
    currency,
    moneyScale: baseScale,
    parseWarnings,
    mixedCurrencies,
    periods,
  };
}

function scoreToGrade(score: number): QoeAuditMetrics["qoeGrade"] {
  if (score >= 92) return "A+";
  if (score >= 84) return "A";
  if (score >= 74) return "B";
  if (score >= 62) return "C";
  if (score >= 48) return "D";
  return "F";
}

export function runQoeForensicsAudit(
  input: QoeAuditInput,
  options: QoeAuditOptions = {},
): QoeForensicsReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "qoe_model.xlsx";
  const evaluatedAtIso = new Date().toISOString();

  const xlsxTbl = input.xlsxModel ? parseQoeWorkbook(input.xlsxModel, options.currency) : null;
  const tbl = xlsxTbl ?? (input.pdfDoc ? parseQoePdf(input.pdfDoc, options.currency) : null);

  if (!tbl) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        currency: (options.currency || "USD").toUpperCase(),
        qoeScore: 0,
        qoeGrade: "N/A",
        recurringAddBackPeriods: 0,
      },
      beneishHistory: [],
      altmanHistory: [],
      schedule: [],
      checks: [],
      warnings: ["No Quality of Earnings (P&L / Balance Sheet / Cash Flow) multi-line schedule detected."],
    };
  }

  const ccy = tbl.currency;
  const sorted = [...tbl.periods].sort((a, b) => a.seq - b.seq);
  const checks: QoeAuditCheck[] = [];
  const warnings: string[] = [...tbl.parseWarnings];
  const schedule: QoePeriodSnapshot[] = [];
  const beneishHistory: BeneishBreakdown[] = [];
  const altmanHistory: AltmanBreakdown[] = [];
  let seq = 1;

  const pushCheck = (c: Omit<QoeAuditCheck, "id" | "currency">) => {
    checks.push({ id: `QOE-${seq++}`, currency: ccy, ...c });
  };

  if (tbl.mixedCurrencies && tbl.mixedCurrencies.length > 1) {
    warnings.push(`Multiple currencies detected across statements (${tbl.mixedCurrencies.join(", ")}) without FX normalization.`);
    pushCheck({
      kind: "QOE_EVAL_ERROR",
      status: "WARNING",
      severity: "MEDIUM",
      sheetName: tbl.sheetName,
      period: "Workbook",
      title: `Mixed Reporting Currencies Detected (${tbl.mixedCurrencies.join(" / ")})`,
      detail: `Sheets/rows contain mixed currencies (${tbl.mixedCurrencies.join(", ")}) — cross-statement ratios require uniform currency or explicit FX translation.`,
      refs: [],
    });
  }

  const forecastPeriods = sorted.filter((p) => p.isForecast);
  if (forecastPeriods.length > 0) {
    warnings.push(`Excluded ${forecastPeriods.length} projected period(s) (${forecastPeriods.map((p) => p.period).join(", ")}) from historical manipulation & accrual forensics.`);
  }

  // Track raw CapEx sign consistency across historical periods (RT114-16)
  const capexSigns = new Set<number>();
  for (const pb of sorted) {
    if (pb.isForecast) continue;
    const rawSign = pb.fields.get("CAPEX")?.rawSign;
    if (rawSign === 1 || rawSign === -1) capexSigns.add(rawSign);
  }
  if (capexSigns.size > 1) {
    warnings.push("Mixed positive and negative CapEx signs detected across periods — verify whether positive entries represent net asset disposal inflows.");
  }

  // Index historical FY totalAssets by seqStep so Sloan Accruals can use Avg Total Assets (RT114-14)
  const fyTotalAssetsByStep = new Map<number, number>();
  for (const pb of sorted) {
    if (!pb.isForecast && pb.seriesKey === "FY") {
      const ta = pb.fields.get("TOTAL_ASSETS")?.value;
      if (ta !== undefined && ta > 0) fyTotalAssetsByStep.set(pb.seqStep, ta);
    }
  }

  const snapByPeriod = new Map<string, QoePeriodSnapshot>();
  const refsByPeriod = new Map<string, Map<FieldKey, QoeAuditRef[]>>();

  for (const pb of sorted) {
    const f = pb.fields;
    const refsMap = new Map<FieldKey, QoeAuditRef[]>();
    for (const [k, e] of f.entries()) {
      refsMap.set(k, e.sourceRefs && e.sourceRefs.length > 0 ? e.sourceRefs : [e.ref]);
    }
    refsByPeriod.set(pb.period, refsMap);
    const refsOf = (...keys: FieldKey[]): QoeAuditRef[] => keys.flatMap((k) => refsMap.get(k) ?? []);
    const get = (k: FieldKey): number | undefined => f.get(k)?.value;

    for (const fe of pb.formulaErrors) {
      pushCheck({
        kind: "QOE_EVAL_ERROR",
        status: "FAIL",
        severity: "CRITICAL",
        sheetName: tbl.sheetName,
        period: pb.period,
        title: `Formula Error in ${fe.label} (${pb.period})`,
        detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluates to ${fe.raw}.`,
        refs: [fe.ref],
      });
    }

    const revenue = get("REVENUE");
    const cogs = get("COGS") !== undefined ? Math.abs(get("COGS")!) : undefined;
    const grossProfit = get("GROSS_PROFIT") ?? (revenue !== undefined && cogs !== undefined ? revenue - cogs : undefined);
    const sga = get("SGA") !== undefined ? Math.abs(get("SGA")!) : undefined;
    const operatingIncome = get("OP_INCOME");
    const depreciation = get("DA") !== undefined ? Math.abs(get("DA")!) : undefined;
    const depreciationIncludesAmort = Boolean(f.get("DA")?.includesAmort);
    const adjEbitda = get("ADJ_EBITDA");
    const explicitAddBacks = get("EBITDA_ADJ");
    const impliedAddBacks =
      explicitAddBacks ??
      (adjEbitda !== undefined && operatingIncome !== undefined && depreciation !== undefined
        ? adjEbitda - (operatingIncome + depreciation)
        : undefined);
    const netIncome = get("NET_INCOME");
    const cfo = get("CFO");
    const capex = get("CAPEX") !== undefined ? Math.abs(get("CAPEX")!) : undefined;
    const fcf = get("FCF") ?? (cfo !== undefined && capex !== undefined ? cfo - capex : undefined);

    const accountsReceivable = get("AR");
    const inventory = get("INVENTORY");
    const currentAssets = get("CURRENT_ASSETS");
    const netPpe = get("NET_PPE");
    const totalAssets = get("TOTAL_ASSETS");
    const currentLiabilities = get("CURRENT_LIAB");
    const longTermDebt = get("LT_DEBT");
    const totalLiabilities = get("TOTAL_LIAB");
    const retainedEarnings = get("RETAINED_EARNINGS");
    const totalEquity = get("TOTAL_EQUITY");
    const marketCap = get("MARKET_CAP");

    let addBackLoadPct: number | undefined;
    let cfoToEbitdaPct: number | undefined;
    let sloanAccrualPct: number | undefined;
    let capexToDaRatio: number | undefined;

    if (!pb.isForecast) {
      // 1. EBITDA Add-Back Creep (RT114-11: handle negative add-backs & non-positive Adj. EBITDA!)
      if (impliedAddBacks !== undefined && adjEbitda !== undefined) {
        if (adjEbitda > 0) {
          addBackLoadPct = (impliedAddBacks / adjEbitda) * 100;
          if (impliedAddBacks < 0 && Math.abs(addBackLoadPct) > 5) {
            pushCheck({
              kind: "QOE_ADD_BACK_CREEP",
              status: "WARNING",
              severity: "MEDIUM",
              sheetName: tbl.sheetName,
              period: pb.period,
              title: `Negative EBITDA Add-Backs / Sign Reconciliation Check (${pb.period})`,
              detail: `EBITDA add-backs of ${formatQoeMoney(impliedAddBacks, ccy)} (${addBackLoadPct.toFixed(1)}% of Adj. EBITDA) are negative — verify whether expense sign convention inverted or one-time gains were deducted.`,
              expectedValue: 0,
              actualValue: addBackLoadPct,
              variance: addBackLoadPct,
              unit: "PCT",
              refs: refsOf("EBITDA_ADJ", "OP_INCOME", "DA", "ADJ_EBITDA"),
            });
          } else {
            const status: QoeAuditCheck["status"] = addBackLoadPct > 30 ? "FAIL" : addBackLoadPct > 15 ? "WARNING" : "PASS";
            pushCheck({
              kind: "QOE_ADD_BACK_CREEP",
              status,
              severity: status === "FAIL" ? "CRITICAL" : status === "WARNING" ? "MEDIUM" : "INFO",
              sheetName: tbl.sheetName,
              period: pb.period,
              title: `EBITDA Add-Back Load (${pb.period})`,
              detail: `EBITDA add-backs of ${formatQoeMoney(impliedAddBacks, ccy)} represent ${addBackLoadPct.toFixed(1)}% of Adj. EBITDA (${formatQoeMoney(adjEbitda, ccy)}). Institutional threshold <= 15% (Red Flag > 30%).`,
              expectedValue: 15.0,
              actualValue: addBackLoadPct,
              variance: addBackLoadPct - 15.0,
              unit: "PCT",
              refs: refsOf("EBITDA_ADJ", "OP_INCOME", "DA", "ADJ_EBITDA"),
            });
          }
        } else if (impliedAddBacks > 0) {
          pushCheck({
            kind: "QOE_ADD_BACK_CREEP",
            status: "FAIL",
            severity: "HIGH",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `Positive Add-Backs on Non-Positive Adj. EBITDA (${pb.period})`,
            detail: `Company reports ${formatQoeMoney(impliedAddBacks, ccy)} of positive add-backs while Adj. EBITDA remains non-positive (${formatQoeMoney(adjEbitda, ccy)}), masking deeper GAAP operating losses.`,
            actualValue: impliedAddBacks,
            expectedValue: 0,
            unit: "MONEY",
            refs: refsOf("EBITDA_ADJ", "OP_INCOME", "DA", "ADJ_EBITDA"),
          });
        }
      }

      // 2. Cash Earnings Conversion (CFO / Adj. EBITDA & FY-only Sloan Accruals with Avg Total Assets!)
      if (cfo !== undefined && adjEbitda !== undefined && adjEbitda > 0) {
        cfoToEbitdaPct = (cfo / adjEbitda) * 100;
        const status: QoeAuditCheck["status"] = cfoToEbitdaPct < 40 ? "FAIL" : cfoToEbitdaPct < 65 ? "WARNING" : "PASS";
        pushCheck({
          kind: "QOE_CASH_QUALITY_SLOAN",
          status,
          severity: status === "FAIL" ? "HIGH" : status === "WARNING" ? "MEDIUM" : "INFO",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Operating Cash Flow / Adj. EBITDA Conversion (${pb.period})`,
          detail: `CFO (${formatQoeMoney(cfo, ccy)}) ÷ Adj. EBITDA (${formatQoeMoney(adjEbitda, ccy)}) = ${cfoToEbitdaPct.toFixed(1)}% (Healthy >= 65%, Distress < 40%).`,
          expectedValue: 65.0,
          actualValue: cfoToEbitdaPct,
          variance: cfoToEbitdaPct - 65.0,
          unit: "PCT",
          refs: refsOf("CFO", "ADJ_EBITDA"),
        });
      }

      // RT114-01 & RT114-14: Sloan Accruals runs ONLY on FY periods (annual flow ÷ Avg Total Assets when prior FY exists!)
      if (pb.seriesKey === "FY" && netIncome !== undefined && cfo !== undefined && totalAssets !== undefined && totalAssets > 0) {
        const prevTa = fyTotalAssetsByStep.get(pb.seqStep - 1);
        const denomTa = prevTa !== undefined ? (prevTa + totalAssets) / 2 : totalAssets;
        const denomLabel = prevTa !== undefined ? "Avg Total Assets" : "Ending Total Assets";
        sloanAccrualPct = ((netIncome - cfo) / denomTa) * 100;
        const status: QoeAuditCheck["status"] = sloanAccrualPct > 15 ? "FAIL" : sloanAccrualPct > 10 ? "WARNING" : "PASS";
        pushCheck({
          kind: "QOE_CASH_QUALITY_SLOAN",
          status,
          severity: status === "FAIL" ? "HIGH" : status === "WARNING" ? "MEDIUM" : "INFO",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Sloan Accruals Ratio (${pb.period})`,
          detail: `(Net Income ${formatQoeMoney(netIncome, ccy)} − CFO ${formatQoeMoney(cfo, ccy)}) ÷ ${denomLabel} ${formatQoeMoney(denomTa, ccy)} = ${sloanAccrualPct.toFixed(2)}% (Safe <= 10%, High Non-Cash Earnings > 15%).`,
          expectedValue: 10.0,
          actualValue: sloanAccrualPct,
          variance: sloanAccrualPct - 10.0,
          unit: "PCT",
          refs: refsOf("NET_INCOME", "CFO", "TOTAL_ASSETS"),
        });
      }

      // 3. CapEx Starvation (CapEx / D&A)
      if (capex !== undefined && depreciation !== undefined && depreciation > 0) {
        capexToDaRatio = capex / depreciation;
        const status: QoeAuditCheck["status"] = capexToDaRatio < 0.5 ? "FAIL" : capexToDaRatio < 0.7 ? "WARNING" : "PASS";
        const amortNote = depreciationIncludesAmort ? " (Note: D&A includes intangible amortization; verify PP&E-only depreciation in acquisition rollups.)" : "";
        pushCheck({
          kind: "QOE_CAPEX_STARVATION",
          status,
          severity: status === "FAIL" ? "HIGH" : status === "WARNING" ? "MEDIUM" : "INFO",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `CapEx / D&A Reinvestment Ratio (${pb.period})`,
          detail: `CapEx (${formatQoeMoney(capex, ccy)}) ÷ D&A (${formatQoeMoney(depreciation, ccy)}) = ${capexToDaRatio.toFixed(2)}× (Maintenance floor >= 0.70×; < 0.50× indicates pre-sale FCF window dressing).${amortNote}`,
          expectedValue: 0.7,
          actualValue: capexToDaRatio,
          variance: capexToDaRatio - 0.7,
          unit: "RATIO",
          refs: refsOf("CAPEX", "DA"),
        });
      }

      // 4. Altman Z-Score (Public) or Z''-Score (Private / Non-Manufacturing) — FY ONLY so quarterly flow terms NEVER corrupt X3/X5 (RT114-01)!
      if (
        pb.seriesKey === "FY" &&
        totalAssets !== undefined &&
        totalAssets > 0 &&
        currentAssets !== undefined &&
        currentLiabilities !== undefined &&
        retainedEarnings !== undefined &&
        operatingIncome !== undefined &&
        totalLiabilities !== undefined &&
        totalLiabilities > 0
      ) {
        const wc = currentAssets - currentLiabilities;
        const x1 = wc / totalAssets;
        const x2 = retainedEarnings / totalAssets;
        const x3 = operatingIncome / totalAssets;

        if (marketCap !== undefined && marketCap > 0 && revenue !== undefined) {
          const x4 = marketCap / totalLiabilities;
          const x5 = revenue / totalAssets;
          const z = 1.2 * x1 + 1.4 * x2 + 3.3 * x3 + 0.6 * x4 + 1.0 * x5;
          const zone: AltmanBreakdown["zone"] = z < 1.81 ? "DISTRESS" : z < 2.99 ? "GREY_ZONE" : "SAFE";
          altmanHistory.push({ period: pb.period, variant: "Z_PUBLIC", x1WcTa: x1, x2ReTa: x2, x3EbitTa: x3, x4EqTl: x4, x5RevTa: x5, zScore: z, zone });
          const status: QoeAuditCheck["status"] = zone === "DISTRESS" ? "FAIL" : zone === "GREY_ZONE" ? "WARNING" : "PASS";
          pushCheck({
            kind: "QOE_ALTMAN_ZSCORE",
            status,
            severity: status === "FAIL" ? "CRITICAL" : status === "WARNING" ? "MEDIUM" : "INFO",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `Altman Z-Score [Public] (${pb.period})`,
            detail: `Z = ${z.toFixed(2)} (${zone}; Safe > 2.99, Distress < 1.81). Components: X1=${x1.toFixed(2)}, X2=${x2.toFixed(2)}, X3=${x3.toFixed(2)}, X4=${x4.toFixed(2)}, X5=${x5.toFixed(2)}.`,
            expectedValue: 2.99,
            actualValue: z,
            variance: z - 2.99,
            unit: "SCORE",
            refs: refsOf("CURRENT_ASSETS", "CURRENT_LIAB", "RETAINED_EARNINGS", "OP_INCOME", "MARKET_CAP", "TOTAL_LIAB", "REVENUE", "TOTAL_ASSETS"),
          });
        } else if (totalEquity !== undefined) {
          const x4 = totalEquity / totalLiabilities;
          const z2 = 6.56 * x1 + 3.26 * x2 + 6.72 * x3 + 1.05 * x4;
          const zone: AltmanBreakdown["zone"] = z2 < 1.1 ? "DISTRESS" : z2 < 2.6 ? "GREY_ZONE" : "SAFE";
          altmanHistory.push({ period: pb.period, variant: "Z_DOUBLE_PRIME_PRIVATE", x1WcTa: x1, x2ReTa: x2, x3EbitTa: x3, x4EqTl: x4, zScore: z2, zone });
          const status: QoeAuditCheck["status"] = zone === "DISTRESS" ? "FAIL" : zone === "GREY_ZONE" ? "WARNING" : "PASS";
          pushCheck({
            kind: "QOE_ALTMAN_ZSCORE",
            status,
            severity: status === "FAIL" ? "CRITICAL" : status === "WARNING" ? "MEDIUM" : "INFO",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `Altman Z''-Score [Private / Services] (${pb.period})`,
            detail: `Z'' = ${z2.toFixed(2)} (${zone}; Safe > 2.60, Distress < 1.10). Components: X1=${x1.toFixed(2)}, X2=${x2.toFixed(2)}, X3=${x3.toFixed(2)}, X4=${x4.toFixed(2)}.`,
            expectedValue: 2.6,
            actualValue: z2,
            variance: z2 - 2.6,
            unit: "SCORE",
            refs: refsOf("CURRENT_ASSETS", "CURRENT_LIAB", "RETAINED_EARNINGS", "OP_INCOME", "TOTAL_EQUITY", "TOTAL_LIAB", "TOTAL_ASSETS"),
          });
        }
      }
    }

    const snap: QoePeriodSnapshot = {
      sheetName: tbl.sheetName,
      period: pb.period,
      currency: ccy,
      seriesKey: pb.seriesKey,
      seqStep: pb.seqStep,
      seq: pb.seq,
      isForecast: pb.isForecast,
      revenue,
      cogs,
      grossProfit,
      sga,
      operatingIncome,
      depreciation,
      depreciationIncludesAmort,
      ebitdaAdj: impliedAddBacks,
      adjEbitda,
      netIncome,
      cfo,
      capex,
      fcf,
      accountsReceivable,
      inventory,
      currentAssets,
      netPpe,
      totalAssets,
      currentLiabilities,
      longTermDebt,
      totalLiabilities,
      retainedEarnings,
      totalEquity,
      marketCap,
      addBackLoadPct,
      cfoToEbitdaPct,
      sloanAccrualPct,
      capexToDaRatio,
    };
    schedule.push(snap);
    snapByPeriod.set(pb.period, snap);
  }

  // Consecutive-period checks within each historical series: Recurring Add-Backs (contiguous run!), Beneish M-Score, YoY Channel Stuffing & Margin-Cash Divergence
  let recurringAddBackPeriods = 0;
  for (const sk of ["FY", "Q", "H"] as const) {
    const grp = schedule.filter((s) => s.seriesKey === sk && !s.isForecast).sort((a, b) => a.seqStep - b.seqStep);
    if (sk === "FY") {
      // RT114-10: Longest contiguous consecutive-year run where addBackLoadPct > 5% and seqStep increments by 1!
      let bestRun: QoePeriodSnapshot[] = [];
      let curRun: QoePeriodSnapshot[] = [];
      for (const s of grp) {
        if ((s.addBackLoadPct ?? 0) > 5) {
          if (curRun.length > 0 && s.seqStep - curRun[curRun.length - 1]!.seqStep === 1) {
            curRun.push(s);
          } else {
            curRun = [s];
          }
          if (curRun.length > bestRun.length) bestRun = [...curRun];
        } else {
          curRun = [];
        }
      }
      if (bestRun.length >= 2) {
        recurringAddBackPeriods = bestRun.length;
        pushCheck({
          kind: "QOE_ADD_BACK_CREEP",
          status: bestRun.length >= 3 ? "FAIL" : "WARNING",
          severity: bestRun.length >= 3 ? "HIGH" : "MEDIUM",
          sheetName: tbl.sheetName,
          period: `${bestRun[0]!.period}–${bestRun[bestRun.length - 1]!.period}`,
          title: `Recurring "One-Time" EBITDA Add-Backs Across ${bestRun.length} Consecutive Years`,
          detail: `Positive EBITDA add-backs >5% of Adj. EBITDA appear in ${bestRun.length} consecutive fiscal years (${bestRun.map((x) => `${x.period}: ${x.addBackLoadPct!.toFixed(1)}%`).join(", ")}) — recurring charges should be normalized into run-rate OpEx.`,
          actualValue: bestRun.length,
          expectedValue: 1,
          unit: "RATIO",
          refs: bestRun.flatMap((x) => refsByPeriod.get(x.period)?.get("EBITDA_ADJ") ?? refsByPeriod.get(x.period)?.get("ADJ_EBITDA") ?? []),
        });
      }
    }

    // RT114-09: Channel Stuffing compares YoY ONLY (FY: diff=1, Q: diff=4, H: diff=2) with >=1% materiality floor!
    const yoyStep = sk === "FY" ? 1 : sk === "Q" ? 4 : 2;
    const byStep = new Map<number, QoePeriodSnapshot>();
    for (const s of grp) byStep.set(s.seqStep, s);
    for (const curr of grp) {
      const prev = byStep.get(curr.seqStep - yoyStep);
      if (!prev) continue;
      const pRefs = (k: FieldKey) => [...(refsByPeriod.get(prev.period)?.get(k) ?? []), ...(refsByPeriod.get(curr.period)?.get(k) ?? [])];

      if (
        prev.revenue && prev.revenue > 0 && curr.revenue && curr.revenue > 0 &&
        prev.accountsReceivable && prev.accountsReceivable > 0 && curr.accountsReceivable !== undefined &&
        prev.accountsReceivable / prev.revenue >= 0.01
      ) {
        const revGr = ((curr.revenue - prev.revenue) / prev.revenue) * 100;
        const arGr = ((curr.accountsReceivable - prev.accountsReceivable) / prev.accountsReceivable) * 100;
        const spread = arGr - revGr;
        const status: QoeAuditCheck["status"] = spread > 25 ? "FAIL" : spread > 15 ? "WARNING" : "PASS";
        pushCheck({
          kind: "QOE_CHANNEL_STUFFING",
          status,
          severity: status === "FAIL" ? "CRITICAL" : status === "WARNING" ? "MEDIUM" : "INFO",
          sheetName: tbl.sheetName,
          period: `${prev.period} → ${curr.period}`,
          title: `Receivables vs Revenue Growth Spread (${prev.period} → ${curr.period})`,
          detail: `AR grew ${arGr.toFixed(1)}% vs Revenue ${revGr.toFixed(1)}% YoY (spread ${spread >= 0 ? "+" : ""}${spread.toFixed(1)} pp; Channel-stuffing red flag > +25 pp).`,
          expectedValue: 15.0,
          actualValue: spread,
          variance: spread - 15.0,
          unit: "PCT",
          refs: [...pRefs("AR"), ...pRefs("REVENUE")],
        });
      }

      if (
        prev.cogs && prev.cogs > 0 && curr.cogs && curr.cogs > 0 &&
        prev.inventory && prev.inventory > 0 && curr.inventory !== undefined &&
        prev.inventory / prev.cogs >= 0.01
      ) {
        const cogsGr = ((curr.cogs - prev.cogs) / prev.cogs) * 100;
        const invGr = ((curr.inventory - prev.inventory) / prev.inventory) * 100;
        const spread = invGr - cogsGr;
        const status: QoeAuditCheck["status"] = spread > 25 ? "FAIL" : spread > 15 ? "WARNING" : "PASS";
        pushCheck({
          kind: "QOE_CHANNEL_STUFFING",
          status,
          severity: status === "FAIL" ? "HIGH" : status === "WARNING" ? "MEDIUM" : "INFO",
          sheetName: tbl.sheetName,
          period: `${prev.period} → ${curr.period}`,
          title: `Inventory vs COGS Growth Spread (${prev.period} → ${curr.period})`,
          detail: `Inventory grew ${invGr.toFixed(1)}% vs COGS ${cogsGr.toFixed(1)}% YoY (spread ${spread >= 0 ? "+" : ""}${spread.toFixed(1)} pp; Obsolescence/overproduction flag > +25 pp).`,
          expectedValue: 15.0,
          actualValue: spread,
          variance: spread - 15.0,
          unit: "PCT",
          refs: [...pRefs("INVENTORY"), ...pRefs("COGS")],
        });
      }
    }

    for (let i = 1; i < grp.length; i++) {
      const prev = grp[i - 1]!;
      const curr = grp[i]!;
      if (curr.seqStep - prev.seqStep !== 1) continue;
      const pRefs = (k: FieldKey) => [...(refsByPeriod.get(prev.period)?.get(k) ?? []), ...(refsByPeriod.get(curr.period)?.get(k) ?? [])];

      // 6. Margin Expansion vs Cash Contraction Divergence (FY consecutive periods or YoY)
      if (
        sk === "FY" &&
        prev.revenue && prev.revenue > 0 && curr.revenue && curr.revenue > 0 &&
        prev.adjEbitda && curr.adjEbitda &&
        prev.cfoToEbitdaPct !== undefined && curr.cfoToEbitdaPct !== undefined
      ) {
        const prevMgn = (prev.adjEbitda / prev.revenue) * 100;
        const currMgn = (curr.adjEbitda / curr.revenue) * 100;
        const mgnDelta = currMgn - prevMgn;
        const cashDelta = curr.cfoToEbitdaPct - prev.cfoToEbitdaPct;
        if (mgnDelta >= 1.5 && cashDelta <= -10.0) {
          pushCheck({
            kind: "QOE_MARGIN_CASH_DIVERGENCE",
            status: cashDelta <= -20.0 ? "FAIL" : "WARNING",
            severity: cashDelta <= -20.0 ? "HIGH" : "MEDIUM",
            sheetName: tbl.sheetName,
            period: `${prev.period} → ${curr.period}`,
            title: `Margin Expansion vs Cash Conversion Divergence (${prev.period} → ${curr.period})`,
            detail: `Adj. EBITDA Margin expanded +${mgnDelta.toFixed(1)} pp (${prevMgn.toFixed(1)}% → ${currMgn.toFixed(1)}%) while CFO/EBITDA contracted ${cashDelta.toFixed(1)} pp (${prev.cfoToEbitdaPct.toFixed(1)}% → ${curr.cfoToEbitdaPct.toFixed(1)}%).`,
            actualValue: cashDelta,
            expectedValue: 0,
            unit: "PCT",
            refs: [...pRefs("ADJ_EBITDA"), ...pRefs("CFO")],
          });
        }
      }

      // 7. Full 8-Variable Beneish M-Score (FY consecutive periods; RT114-06 edge-case guards, clamping & full refs!)
      if (
        sk === "FY" &&
        prev.revenue && prev.revenue > 0 && curr.revenue && curr.revenue > 0 &&
        prev.grossProfit !== undefined && curr.grossProfit !== undefined &&
        prev.accountsReceivable !== undefined && curr.accountsReceivable !== undefined &&
        prev.totalAssets && prev.totalAssets > 0 && curr.totalAssets && curr.totalAssets > 0 &&
        prev.currentAssets !== undefined && curr.currentAssets !== undefined &&
        prev.netPpe !== undefined && curr.netPpe !== undefined &&
        prev.depreciation !== undefined && curr.depreciation !== undefined &&
        prev.sga !== undefined && curr.sga !== undefined &&
        prev.currentLiabilities !== undefined && curr.currentLiabilities !== undefined &&
        prev.longTermDebt !== undefined && curr.longTermDebt !== undefined &&
        curr.netIncome !== undefined && curr.cfo !== undefined
      ) {
        const clampB = (name: string, v: number, lo = 0.1, hi = 6.0): number => {
          if (v > hi) {
            warnings.push(`Beneish ${name} (${curr.period}) clamped from ${v.toFixed(2)} to ${hi.toFixed(2)} due to tiny prior-year denominator.`);
            return hi;
          }
          if (v < lo) return lo;
          return v;
        };

        const dsriDen = prev.accountsReceivable / prev.revenue;
        let dsriRaw = 1.0;
        if (dsriDen > 1e-6) dsriRaw = (curr.accountsReceivable / curr.revenue) / dsriDen;
        else if (curr.accountsReceivable > 0) {
          dsriRaw = 4.0;
          warnings.push(`Beneish DSRI (${curr.period}): prior-year receivables were zero while current receivables > 0; flagged at 4.00.`);
        }
        const dsri = clampB("DSRI", dsriRaw);

        const prevGm = prev.grossProfit / prev.revenue;
        const currGm = curr.grossProfit / curr.revenue;
        let gmiRaw = 1.0;
        if (currGm > 1e-6) gmiRaw = prevGm / currGm;
        else if (prevGm > 0 && currGm <= 0) {
          gmiRaw = 4.0;
          warnings.push(`Beneish GMI (${curr.period}): gross margin collapsed from positive to <= 0%; flagged at 4.00.`);
        }
        const gmi = clampB("GMI", gmiRaw);

        const prevAqRaw = 1 - (prev.currentAssets + prev.netPpe) / prev.totalAssets;
        const currAqRaw = 1 - (curr.currentAssets + curr.netPpe) / curr.totalAssets;
        if (prevAqRaw < -0.005 || currAqRaw < -0.005) {
          warnings.push(`Balance Sheet inconsistency in ${prev.period}/${curr.period}: Current Assets + Net PP&E exceeds Total Assets.`);
        }
        const prevAq = Math.max(0, prevAqRaw);
        const currAq = Math.max(0, currAqRaw);
        const aqi = prevAq > 1e-4 ? clampB("AQI", currAq / prevAq) : 1.0;

        const sgi = clampB("SGI", curr.revenue / prev.revenue);

        const prevDepRate = prev.depreciation + prev.netPpe > 0 ? prev.depreciation / (prev.depreciation + prev.netPpe) : 0;
        const currDepRate = curr.depreciation + curr.netPpe > 0 ? curr.depreciation / (curr.depreciation + curr.netPpe) : 0;
        const depi = prevDepRate > 1e-6 && currDepRate > 1e-6 ? clampB("DEPI", prevDepRate / currDepRate) : 1.0;

        const prevSgaRate = prev.sga / prev.revenue;
        const currSgaRate = curr.sga / curr.revenue;
        const sgai = prevSgaRate > 1e-6 ? clampB("SGAI", currSgaRate / prevSgaRate) : 1.0;

        const prevLev = (prev.currentLiabilities + prev.longTermDebt) / prev.totalAssets;
        const currLev = (curr.currentLiabilities + curr.longTermDebt) / curr.totalAssets;
        const lvgi = prevLev > 1e-6 ? clampB("LVGI", currLev / prevLev) : 1.0;

        const tataRaw = (curr.netIncome - curr.cfo) / curr.totalAssets;
        const tata = Math.max(-1.5, Math.min(1.5, tataRaw));

        const mScore =
          -4.84 +
          0.92 * dsri +
          0.528 * gmi +
          0.404 * aqi +
          0.892 * sgi +
          0.115 * depi -
          0.172 * sgai +
          4.679 * tata -
          0.327 * lvgi;

        const zone: BeneishBreakdown["zone"] = mScore > -1.78 ? "MANIPULATION_RISK" : mScore > -2.22 ? "GREY_ZONE" : "CLEAN";
        beneishHistory.push({ period: curr.period, priorPeriod: prev.period, dsri, gmi, aqi, sgi, depi, sgai, lvgi, tata, mScore, zone });
        const status: QoeAuditCheck["status"] = zone === "MANIPULATION_RISK" ? "FAIL" : zone === "GREY_ZONE" ? "WARNING" : "PASS";
        pushCheck({
          kind: "QOE_BENEISH_MSCORE",
          status,
          severity: status === "FAIL" ? "CRITICAL" : status === "WARNING" ? "MEDIUM" : "INFO",
          sheetName: tbl.sheetName,
          period: `${prev.period} → ${curr.period}`,
          title: `8-Variable Beneish M-Score (${prev.period} → ${curr.period})`,
          detail: `M-Score = ${mScore.toFixed(2)} (${zone}; Threshold > -1.78 flags earnings manipulation). DSRI=${dsri.toFixed(2)}, GMI=${gmi.toFixed(2)}, AQI=${aqi.toFixed(2)}, SGI=${sgi.toFixed(2)}, DEPI=${depi.toFixed(2)}, SGAI=${sgai.toFixed(2)}, LVGI=${lvgi.toFixed(2)}, TATA=${tata.toFixed(3)}.`,
          expectedValue: -1.78,
          actualValue: mScore,
          variance: mScore - -1.78,
          unit: "SCORE",
          refs: [
            ...pRefs("REVENUE"),
            ...pRefs("COGS"),
            ...pRefs("GROSS_PROFIT"),
            ...pRefs("AR"),
            ...pRefs("CURRENT_ASSETS"),
            ...pRefs("NET_PPE"),
            ...pRefs("TOTAL_ASSETS"),
            ...pRefs("DA"),
            ...pRefs("SGA"),
            ...pRefs("CURRENT_LIAB"),
            ...pRefs("LT_DEBT"),
            ...(refsByPeriod.get(curr.period)?.get("NET_INCOME") ?? []),
            ...(refsByPeriod.get(curr.period)?.get("CFO") ?? []),
          ],
        });
      }
    }
  }

  // Q4 Hockey-Stick Revenue Stuffing & Q1+Q2+Q3+Q4 vs FY Reconciliation (RT114-22)
  const qByYr = new Map<number, Array<{ q: number; rev: number; period: string }>>();
  const qNonPosByYr = new Set<number>();
  for (const pb of sorted) {
    if (!pb.isForecast && pb.seriesKey === "Q" && pb.yearNum && pb.quarterNum) {
      const rev = pb.fields.get("REVENUE")?.value;
      if (rev !== undefined) {
        if (rev > 0) {
          if (!qByYr.has(pb.yearNum)) qByYr.set(pb.yearNum, []);
          qByYr.get(pb.yearNum)!.push({ q: pb.quarterNum, rev, period: pb.period });
        } else {
          qNonPosByYr.add(pb.yearNum);
        }
      }
    }
  }
  for (const yr of qNonPosByYr) {
    warnings.push(`Skipped Q4 hockey-stick concentration check for ${yr} because one or more quarters reported non-positive revenue.`);
  }
  for (const [yr, list] of qByYr.entries()) {
    const qSet = new Set(list.map((x) => x.q));
    if (qSet.size === 4 && !qNonPosByYr.has(yr)) {
      const totalYr = list.reduce((a, b) => a + b.rev, 0);
      const q4 = list.find((x) => x.q === 4)!;
      const q4Share = (q4.rev / totalYr) * 100;
      const status: QoeAuditCheck["status"] = q4Share > 42 ? "FAIL" : q4Share > 35 ? "WARNING" : "PASS";
      pushCheck({
        kind: "QOE_MARGIN_CASH_DIVERGENCE",
        status,
        severity: status === "FAIL" ? "HIGH" : status === "WARNING" ? "MEDIUM" : "INFO",
        sheetName: tbl.sheetName,
        period: `Q4 ${yr}`,
        title: `Q4 Revenue Hockey-Stick Concentration (${yr})`,
        detail: `Q4 ${yr} accounts for ${q4Share.toFixed(1)}% of full-year quarterly revenue (${formatQoeMoney(q4.rev, ccy)} / ${formatQoeMoney(totalYr, ccy)}; Watch > 35%, Stuffing Flag > 42%).`,
        expectedValue: 35.0,
        actualValue: q4Share,
        variance: q4Share - 35.0,
        unit: "PCT",
        refs: refsByPeriod.get(q4.period)?.get("REVENUE") ?? [],
      });

      const fySnap = schedule.find((s) => !s.isForecast && s.seriesKey === "FY" && s.seqStep === yr);
      if (fySnap?.revenue && fySnap.revenue > 0) {
        const diffPct = (Math.abs(totalYr - fySnap.revenue) / fySnap.revenue) * 100;
        if (diffPct > 1.0) {
          pushCheck({
            kind: "QOE_MARGIN_CASH_DIVERGENCE",
            status: "WARNING",
            severity: "MEDIUM",
            sheetName: tbl.sheetName,
            period: `FY ${yr}`,
            title: `Quarterly Sum vs Full-Year Revenue Reconciliation (${yr})`,
            detail: `Sum of Q1–Q4 ${yr} revenue (${formatQoeMoney(totalYr, ccy)}) differs from reported FY ${yr} revenue (${formatQoeMoney(fySnap.revenue, ccy)}) by ${diffPct.toFixed(2)}%.`,
            expectedValue: fySnap.revenue,
            actualValue: totalYr,
            variance: totalYr - fySnap.revenue,
            unit: "MONEY",
            refs: [...list.flatMap((x) => refsByPeriod.get(x.period)?.get("REVENUE") ?? []), ...(refsByPeriod.get(fySnap.period)?.get("REVENUE") ?? [])],
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: QoeForensicsReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT114-01: Prefer latest historical FY period for headline summary metrics!
  const histSchedule = schedule.filter((s) => !s.isForecast);
  const fyHist = histSchedule.filter((s) => s.seriesKey === "FY");
  const latest = (fyHist.length > 0 ? fyHist[fyHist.length - 1] : histSchedule[histSchedule.length - 1]) ?? schedule[schedule.length - 1];
  const latestBeneish = beneishHistory[beneishHistory.length - 1];
  const latestAltman = altmanHistory[altmanHistory.length - 1];

  // RT114-08: Aggregate QoE score penalties per distinct check-kind (worst severity + bounded recurrence kicker) so multi-period schedules never double-penalize healthy companies to 0/F!
  let penalty = 0;
  if (checks.length > 0) {
    const byKind = new Map<QoeCheckKind, QoeAuditCheck[]>();
    for (const c of checks) {
      if (!byKind.has(c.kind)) byKind.set(c.kind, []);
      byKind.get(c.kind)!.push(c);
    }
    for (const list of byKind.values()) {
      const kCrit = list.filter((c) => c.status === "FAIL" && c.severity === "CRITICAL").length;
      const kHigh = list.filter((c) => c.status === "FAIL" && c.severity !== "CRITICAL").length;
      const kWarn = list.filter((c) => c.status === "WARNING").length;
      if (kCrit > 0) {
        penalty += 18 + Math.min(6, (kCrit + kHigh - 1) * 3);
      } else if (kHigh > 0) {
        penalty += 13 + Math.min(6, (kHigh - 1) * 3);
      } else if (kWarn > 0) {
        penalty += 6 + Math.min(4, (kWarn - 1) * 2);
      }
    }
  }
  const rawScore = checks.length === 0 ? 0 : Math.max(0, Math.round(100 - penalty));

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      periodCount: schedule.length,
      currency: ccy,
      primaryLatestPeriod: latest?.period,
      qoeScore: rawScore,
      qoeGrade: checks.length === 0 ? "N/A" : scoreToGrade(rawScore),
      latestAddBackLoadPct: latest?.addBackLoadPct,
      latestCfoToEbitdaPct: latest?.cfoToEbitdaPct,
      latestSloanAccrualPct: latest?.sloanAccrualPct,
      latestCapexToDaRatio: latest?.capexToDaRatio,
      latestBeneishMScore: latestBeneish?.mScore,
      latestBeneishZone: latestBeneish?.zone,
      latestAltmanZScore: latestAltman?.zScore,
      latestAltmanZone: latestAltman?.zone,
      latestAltmanVariant: latestAltman?.variant,
      recurringAddBackPeriods,
    },
    beneishHistory,
    altmanHistory,
    schedule,
    checks,
    warnings,
  };
}

export function renderQoeForensicsMarkdown(
  report: QoeForensicsReport,
  engagement?: EngagementMetadata,
): string {
  const escMd = (v: unknown): string =>
    String(v ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/`/g, "\\`")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .trim();

  const m = report.metrics;
  const lines: string[] = [
    "# Crossfoot Institutional Quality of Earnings (QoE) & Accounting Forensics Memo",
    "",
    `- **Client / Target:** ${escMd(engagement?.clientName || report.sourceName)}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period / Scope:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMd(engagement.reviewer)}`);
  lines.push(
    `- **QoE Score & Grade:** **${m.qoeScore}/100 (Grade ${m.qoeGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${m.periodCount} periods)`,
    `- **Key Forensics (${escMd(m.primaryLatestPeriod ?? "Latest")}):** Beneish M-Score ${m.latestBeneishMScore !== undefined ? `${m.latestBeneishMScore.toFixed(2)} (${m.latestBeneishZone})` : "—"} · Altman ${m.latestAltmanVariant === "Z_PUBLIC" ? "Z" : "Z''"} ${m.latestAltmanZScore !== undefined ? `${m.latestAltmanZScore.toFixed(2)} (${m.latestAltmanZone})` : "—"} · Add-Back Load ${m.latestAddBackLoadPct !== undefined ? `${m.latestAddBackLoadPct.toFixed(1)}%` : "—"} · CFO/EBITDA ${m.latestCfoToEbitdaPct !== undefined ? `${m.latestCfoToEbitdaPct.toFixed(1)}%` : "—"} · Sloan Accruals ${m.latestSloanAccrualPct !== undefined ? `${m.latestSloanAccrualPct.toFixed(2)}%` : "—"}`,
    "",
    "## Quality of Earnings & Forensics Checks",
    "| ID | Period | Check | Threshold | Actual | Status |",
    "| --- | --- | --- | ---: | ---: | :---: |",
  );

  const fmtVal = (v: number | undefined, u: QoeAuditCheck["unit"], c: string) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return `${v.toFixed(2)}%`;
    if (u === "RATIO") return `${v.toFixed(2)}×`;
    if (u === "SCORE") return v.toFixed(2);
    return formatQoeMoney(v, c);
  };
  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.period)} | ${escMd(c.title)} | ${escMd(fmtVal(c.expectedValue, c.unit, c.currency))} | ${escMd(fmtVal(c.actualValue, c.unit, c.currency))} | **${c.status}** |`,
    );
  }
  return lines.join("\n");
}

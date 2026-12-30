/**
 * Crossfoot Institutional Metals, Mining, Gold/Copper Operations & Precious-Metal Royalty/Streaming Audit Engine
 * (Commercial Engine #83 — Crossfoot v10.5.0, 100% MIT/Apache-2.0, zero network).
 *
 * Covers global senior/mid-tier miners & precious-metal royalty/streaming companies:
 *   Gold & Silver Miners: Newmont (NEM), Barrick Gold (GOLD), Agnico Eagle (AEM), Kinross (KGC),
 *     AngloGold Ashanti (AU), Gold Fields (GFI), Northern Star (NST), Evolution Mining (EVN), Endeavour (EDV).
 *   Copper & Diversified Base Metals: Freeport-McMoRan (FCX), Southern Copper (SCCO), Antofagasta (ANTO),
 *     First Quantum (FM), Ivanhoe Mines (IVN), Rio Tinto (RIO), BHP, Vale, Glencore, Teck Resources (TECK).
 *   Precious-Metal Royalty & Streaming: Wheaton Precious Metals (WPM), Franco-Nevada (FNV),
 *     Royal Gold (RGLD), Triple Flag (TFPM), Osisko Gold Royalties (OR), Sandstorm Gold (SAND).
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type MiningCheckStatus = "PASS" | "WARNING" | "FAIL";

export type MiningCheckUnit = "CURRENCY" | "PERCENT" | "VOLUME" | "MULTIPLE" | "YEARS" | "UNIT_COST";

export interface MiningCellRef {
  sheet: string;
  address: string;
  label: string;
}

export interface MiningAuditCheck {
  id: string;
  sheet: string;
  period: string;
  accountKey: string;
  label: string;
  expected: number | string;
  actual: number | string;
  variance?: number;
  unit: MiningCheckUnit;
  currency: string;
  status: MiningCheckStatus;
  detail: string;
  refs: MiningCellRef[];
}

export interface MiningPeriodSchedule {
  sheet: string;
  period: string;
  currency: string;
  monthsInPeriod: number;
  moneyTol: number;
  subSector: "GOLD_MINER" | "COPPER_BASE" | "ROYALTY_STREAM" | "DIVERSIFIED_MINING";
  // Ore Processing & Metallurgy (Ore Milled × Grade × Recovery = Payable Metal)
  oreMilledTonnes?: number;
  wasteMinedTonnes?: number;
  stripRatioX?: number;
  headGradeGpt?: number; // g/t Au (or % Cu stored in headGradePct)
  headGradePct?: number; // % Cu
  recoveryRatePct?: number;
  // Payable Production, GEOs & Realized Metal Pricing
  payableGoldOz?: number; // troy ounces (or GEOs)
  realizedGoldPricePerOz?: number;
  payableCopperLbs?: number; // pounds of Cu
  realizedCopperPricePerLb?: number;
  grossMetalRevenue?: number;
  tcRcDeductions?: number; // Treatment & Refining Charges + Royalties
  netRevenue?: number;
  // Royalty / Streaming Economics
  geosSold?: number; // Gold Equivalent Ounces
  streamDeliveryCostPerOz?: number;
  streamDeliveryPctSpot?: number;
  // World Gold Council (WGC) All-In Sustaining Costs (AISC) & Cash Costs
  cashCostPerOz?: number; // Total Cash Costs / C1 Cash Cost per oz (or per lb Cu)
  sustainingCapexPerOz?: number;
  gaExplPerOz?: number;
  aiscPerOz?: number;
  aiscMarginPerOz?: number;
  cashCostPerLbCu?: number;
  // Income Statement, CapEx, Cash Flow & Leverage
  operatingCosts?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  ddaExpense?: number;
  ebit?: number;
  sustainingCapex?: number;
  growthCapex?: number;
  totalCapex?: number;
  ocf?: number;
  fcf?: number;
  totalDebt?: number;
  cashEquiv?: number;
  netDebt?: number;
  netLeverageX?: number;
  // Mineral Reserves & Reserve Life Index (RLI)
  begReservesOz?: number;
  reserveAdditionsOz?: number;
  reserveDepletionOz?: number;
  endReservesOz?: number;
  reserveLifeYears?: number;
}

export interface MiningAuditMetrics {
  periodsAnalyzed: number;
  sheetsDetected: number;
  latestPeriod?: string;
  latestCurrency: string;
  latestSubSector?: MiningPeriodSchedule["subSector"];
  latestPayableGoldOz?: number;
  latestPayableCopperLbs?: number;
  latestRealizedGoldPrice?: number;
  latestAiscPerOz?: number;
  latestAiscMarginPerOz?: number;
  latestNetRevenue?: number;
  latestEbitda?: number;
  latestEbitdaMarginPct?: number;
  latestFcf?: number;
  latestNetDebt?: number;
  latestNetLeverageX?: number;
  latestReserveLifeYears?: number;
}

export interface MiningAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "NOT_DETECTED";
  detectedSheets: string[];
  schedule: MiningPeriodSchedule[];
  checks: MiningAuditCheck[];
  metrics: MiningAuditMetrics;
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface MiningAuditOptions {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  materiality?: number;
  currency?: string;
}

type MiningAccountKey =
  | "ORE_MILLED_TONNES"
  | "WASTE_MINED_TONNES"
  | "STRIP_RATIO_X"
  | "HEAD_GRADE_GPT"
  | "HEAD_GRADE_PCT"
  | "RECOVERY_RATE_PCT"
  | "AU_RECOVERY_RATE_PCT"
  | "CU_RECOVERY_RATE_PCT"
  | "PAYABLE_GOLD_OZ"
  | "REALIZED_GOLD_PRICE"
  | "PAYABLE_COPPER_LBS"
  | "REALIZED_COPPER_PRICE"
  | "GROSS_METAL_REV"
  | "TC_RC_DEDUCTIONS"
  | "NET_REVENUE"
  | "GEOS_SOLD"
  | "STREAM_DELIVERY_COST_OZ"
  | "STREAM_DELIVERY_PCT_SPOT"
  | "CASH_COST_PER_OZ"
  | "SUSTAINING_CAPEX_PER_OZ"
  | "GA_EXPL_PER_OZ"
  | "AISC_PER_OZ"
  | "AISC_MARGIN_PER_OZ"
  | "CASH_COST_PER_LB_CU"
  | "OPERATING_COSTS"
  | "EBITDA"
  | "EBITDA_MARGIN_PCT"
  | "DDA_EXPENSE"
  | "EBIT"
  | "SUSTAINING_CAPEX"
  | "GROWTH_CAPEX"
  | "TOTAL_CAPEX"
  | "OCF"
  | "FCF"
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "NET_LEVERAGE_X"
  | "BEG_RESERVES_OZ"
  | "RESERVE_ADDITIONS_OZ"
  | "RESERVE_DEPLETION_OZ"
  | "END_RESERVES_OZ"
  | "RESERVE_LIFE_YEARS";

interface MiningLineClassification {
  key: MiningAccountKey;
  priority: number;
  additive?: boolean;
}

interface PeriodColumn {
  col: number;
  label: string;
  monthsInPeriod: number;
  colCurrency?: string;
  colMoneyScale?: number;
}

interface CellNumericEntry {
  value: number;
  rawValue: number;
  unitScale: number;
  ccy: string;
  ref: MiningCellRef;
  priority: number;
  isPercentFmt: boolean;
  isRawPercentText: boolean;
  extraRefs?: MiningCellRef[];
  sourceValues?: number[];
}

const GRAMS_PER_TROY_OZ = 31.1034768;
const LBS_PER_METRIC_TONNE = 2204.62262185;
const TONNES_PER_SHORT_TON = 0.90718474;

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

export function formatMiningCurrencySymbol(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "EUR": return "€";
    case "GBP": return "£";
    case "AUD": return "A$";
    case "CAD": return "C$";
    case "ZAR": return "R ";
    case "BRL": return "R$";
    case "MXN": return "MX$";
    case "CHF": return "CHF ";
    case "JPY": return "¥";
    case "CNY": return "CN¥";
    case "INR": return "₹";
    case "MIXED": return "MIXED ";
    default: return "$";
  }
}

function ccySymbol(ccy: string): string {
  return formatMiningCurrencySymbol(ccy);
}

export function formatMiningMoney(val: number, ccy = "USD"): string {
  const sym = ccySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const s = text.trim();
  if (/\bEUR\b|€|\beuros?\b/i.test(s)) return "EUR";
  if (/\bGBP\b|£|\bpounds?\b/i.test(s)) return "GBP";
  if (/\bCHF\b/i.test(s)) return "CHF";
  if (/\bAUD\b|\bAU?\$/i.test(s)) return "AUD";
  if (/\bCAD\b|\bCA?\$/i.test(s)) return "CAD";
  if (/\bBRL\b|\bR\$/i.test(s)) return "BRL";
  // RT95-06: Recognize South African Rand ("R 2,400", "(R millions)", "Rm", "ZAR") without colliding with "R$" (BRL)!
  if (/\bZAR\b|\brand\b|\bRm\b|\(\s*R\s*(?:in\s+)?(?:millions?|billions?|thousands?|'000s?|M|B|K)\s*\)|(?:^|[\s(])R\s+\d/i.test(s)) return "ZAR";
  if (/\bMXN\b|\bMX\$/i.test(s)) return "MXN";
  if (/\bINR\b|₹/i.test(s)) return "INR";
  if (/\bJPY\b|\bCNY\b|\bRMB\b|CN¥|¥/i.test(s)) return /\bCNY\b|\bRMB\b|CN¥/i.test(s) ? "CNY" : "JPY";
  if (/\bUSD\b|\bUS\$|\$|dollars?/i.test(s)) return "USD";
  return undefined;
}

function detectCurrencyFromNumFmt(fmt: string | undefined): string | undefined {
  if (!fmt) return undefined;
  if (/€|\[\$€|EUR/i.test(fmt)) return "EUR";
  if (/£|\[\$£|GBP/i.test(fmt)) return "GBP";
  // RT95-17: Match both bracketed [$A$ and quoted "A$" Excel currency formats!
  if (/(?:^|"|\[\$)AU?\$|AUD/i.test(fmt)) return "AUD";
  if (/(?:^|"|\[\$)CA?\$|CAD/i.test(fmt)) return "CAD";
  if (/(?:^|"|\[\$)R\$|BRL/i.test(fmt)) return "BRL";
  if (/(?:^|"|\[\$)R\s|ZAR/i.test(fmt)) return "ZAR";
  if (/(?:^|"|\[\$)MX\$|MXN/i.test(fmt)) return "MXN";
  if (/CHF/i.test(fmt)) return "CHF";
  if (/₹|INR/i.test(fmt)) return "INR";
  if (/¥|JPY|CNY/i.test(fmt)) return /CNY/i.test(fmt) ? "CNY" : "JPY";
  if (/\$|USD/i.test(fmt)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ");
  // RT95-03: Only strip "except per ..." clauses & standalone volume-only parentheticals — NEVER wipe "($ in millions, except per oz data)"!
  const cleaned = s
    .replace(/,?\s*except\s+[^),;]+/gi, " ")
    .replace(/;\s*(?:copper|gold|ore|silver|volumes?)\s+in\s+[^)]+/gi, " ")
    .replace(/\(\s*(?:[^)]*(?:per\s+(?:oz|ounce|geo|lb|pound|tonne|ton|t)|\/\s*(?:oz|geo|lb|tonne|ton|t))\b[^)]*)\)/gi, " ")
    .replace(/\(\s*(?:in\s+)?(?:koz|moz|geos?|k\s*geos?|oz|ounces?|mm?\s*lbs?|k\s*lbs?|lbs?|pounds?|mt|kt|mst|st|tonnes?|short\s+tons?|tons?|g\/t|years?|yrs?)(?:\s+(?:au|cu|ag|au\s*eq|ore|dry|recoverable))?\s*\)/gi, " ");
  const ccyPref = "(?:(?:US|AU|CA|MX|A|C|R)\\$|[$€£¥₹]|USD|EUR|GBP|AUD|CAD|ZAR|BRL|MXN|INR|R\\s*)?";
  if (new RegExp(`\\b(?:in\\s+)?trillions?\\b|\\(\\s*${ccyPref}\\s*(?:T|Tn)\\s*\\)`, "i").test(cleaned)) return 1e12;
  if (new RegExp(`\\b(?:in\\s+)?billions?\\b|\\(\\s*${ccyPref}\\s*(?:B|Bn)\\s*\\)`, "i").test(cleaned)) return 1e9;
  if (/\b(?:in\s+)?crores?\b|\(\s*(?:₹|INR)?\s*(?:crores?|cr\.?)\s*\)/i.test(cleaned)) return 1e7;
  if (new RegExp(`\\b(?:in\\s+)?millions?\\b|\\bRm\\b|\\(\\s*${ccyPref}\\s*(?:M|MM|Mn)\\b`, "i").test(cleaned)) return 1e6;
  if (new RegExp(`\\b(?:in\\s+)?thousands?\\b|\\(\\s*${ccyPref}\\s*(?:K|'000s?|000s?)\\b`, "i").test(cleaned)) return 1e3;
  if (/\b(?:actuals?|exact|unscaled)\b/i.test(cleaned)) return 1;
  return undefined;
}

function detectVolumeScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ");
  // RT95-04: Support (kt Cu), (M lbs Cu), (millions of recoverable pounds), (Mt dry), (000s oz), unparenthesized kt/Mt/M lbs/k GEOs!
  if (
    /\(\s*(?:in\s+)?(?:Moz|Mt|Mst|MM?\s*(?:of\s+)?(?:recoverable\s+|payable\s+|dry\s+)?(?:oz|ounces?|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?)|millions?\s+(?:of\s+)?(?:recoverable\s+|payable\s+|dry\s+)?(?:oz|ounces?|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?)?)(?:\s+(?:au|cu|ag|au\s*eq|ore|dry))?\s*\)|\b(?:moz|mt|mst|mm?\s*lbs?|millions?\s+(?:of\s+)?(?:recoverable\s+|payable\s+|dry\s+)?(?:ounces?|oz|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?))\b/i.test(
      s,
    )
  ) {
    return 1e6;
  }
  if (
    /\(\s*(?:in\s+)?(?:koz|kt|kst|k\s*(?:oz|ounces?|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?)|'?000s?\s*(?:of\s+)?(?:recoverable\s+|payable\s+|dry\s+)?(?:oz|ounces?|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?)?|thousands?\s+(?:of\s+)?(?:recoverable\s+|payable\s+|dry\s+)?(?:oz|ounces?|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?)?)(?:\s+(?:au|cu|ag|au\s*eq|ore|dry))?\s*\)|\b(?:koz|kt|kst|k\s*(?:lbs?|geos?|oz)|thousands?\s+(?:of\s+)?(?:recoverable\s+|payable\s+|dry\s+)?(?:ounces?|oz|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?))\b/i.test(
      s,
    )
  ) {
    return 1e3;
  }
  if (/\(\s*(?:actuals?|exact|oz|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?)(?:\s+(?:au|cu|ag|ore))?\s*\)/i.test(s)) return 1;
  return undefined;
}

function detectPhysicalUnitFromText(text: string): "LB" | "TONNE" | "SHORT_TON" | undefined {
  if (!text) return undefined;
  if (/\b(?:short\s+tons?|mst|kst|\bst\b)\b/i.test(text)) return "SHORT_TON";
  if (/\b(?:lbs?|pounds?)\b|\/\s*lb\b/i.test(text)) return "LB";
  if (/\b(?:kt|mt|tonnes?|metric\s+tons?)\b|\/\s*(?:t|tonne)\b/i.test(text)) return "TONNE";
  return undefined;
}

function parseNumericToken(raw: string, isEuLocale: boolean): { value: number; isPct: boolean; ccy?: string } | null {
  const s0 = raw.replace(/\u00A0/g, " ").trim();
  if (!s0 || /^[-–—]+$/.test(s0) || /^(?:n\/a|na|nm|n\.m\.|tbd|#(?:ref|div\/0|value|name|n\/a|num)!?)$/i.test(s0)) return null;
  const ccy = detectCurrencyFromText(s0);
  const isPct = /%$/.test(s0);
  let neg = false;
  let body = s0;
  if (/^\(.*\)$/.test(body)) {
    neg = true;
    body = body.slice(1, -1).trim();
  }
  body = body
    .replace(/%$/, "")
    .replace(/(?:US|AU|CA|MX|A|C|R)\$|CN¥|[$€£¥₹]/g, "")
    .replace(/(?:^|\s)R(?=\s*\d)/g, "") // RT95-06: Strip ZAR "R 2,400" prefix!
    .replace(/(?:\bg\/t\b|\/(?:oz|geo|lb|lbs|t|tonne|ton)\b)/gi, "") // Strip g/t and /lb, /oz, /t BEFORE bare unit tokens!
    .replace(/\b(?:USD|EUR|GBP|CHF|AUD|CAD|ZAR|BRL|MXN|INR|JPY|CNY|RMB|x|yrs?|years?|oz|lb|lbs)\b/gi, "")
    .trim();
  if (body.startsWith("-")) {
    neg = !neg;
    body = body.slice(1).trim();
  } else if (body.startsWith("+")) {
    body = body.slice(1).trim();
  }
  if (!body || !/^\d[\d.,\s']*$/.test(body)) return null;

  const compact = body.replace(/[\s']/g, "");
  let numStr: string;
  if (/^\d{1,3}(?:,\d{3}){2,}(?:\.\d+)?$/.test(compact) || /^\d{1,3}(?:,\d{3})+\.\d+$/.test(compact)) {
    // Unambiguous US thousands grouping
    numStr = compact.replace(/,/g, "");
  } else if (/^\d{1,3}(?:\.\d{3}){2,}(?:,\d+)?$/.test(compact) || /^\d{1,3}(?:\.\d{3})+,\d+$/.test(compact)) {
    // Unambiguous EU dot-thousands (2+ dots or dot+comma)
    numStr = compact.replace(/\./g, "").replace(",", ".");
  } else if (isEuLocale && /^\d{1,3}\.\d{3}$/.test(compact)) {
    // RT95-06: Only treat single-dot 3-digit (e.g. "1.250") as EU thousands when sheet IS EU locale — never corrupt US "1.250 g/t" or "$4.125/lb"!
    numStr = compact.replace(/\./g, "");
  } else if (isEuLocale && /^\d+,\d+$/.test(compact)) {
    numStr = compact.replace(",", ".");
  } else if (/^\d{1,3},\d{3}$/.test(compact)) {
    numStr = compact.replace(/,/g, "");
  } else if (/^\d+,\d{1,2}$/.test(compact)) {
    numStr = compact.replace(",", ".");
  } else if (/^\d+(?:\.\d+)?$/.test(compact)) {
    numStr = compact;
  } else {
    return null;
  }

  const parsed = Number(numStr);
  if (!Number.isFinite(parsed)) return null;
  return { value: neg ? -parsed : parsed, isPct, ccy };
}

function parsePeriodHeader(raw: string): { label: string; months: number; ccy?: string; scale?: number } | null {
  const s = raw.replace(/\u00A0/g, " ").replace(/\s+/g, " ").trim();
  if (!s || s.length > 64) return null;
  if (/^(?:metric|line\s*item|description|item|account|category|segment|notes?|ref|unit|units|driver|kpi|subtotal|total|variance|change|diff|yoy|qoq|bps|%?\s*chg)$/i.test(s)) {
    return null;
  }
  const ccy = detectCurrencyFromText(s);
  const scale = detectMoneyScaleFromText(s);
  if (/\b(?:Q[1-4]|[1-4]Q)\s*[-'’/]?\s*(?:19|20)?\d{2}\b|\b(?:19|20)\d{2}\s*[-/]?\s*(?:Q[1-4]|[1-4]Q)\b|\b3M\s*(?:ended|FY|19|20)?\s*\d{2,4}\b/i.test(s)) {
    return { label: s, months: 3, ccy, scale };
  }
  if (/\b(?:H[12]|[12]H)\s*[-'’/]?\s*(?:19|20)?\d{2}\b|\b(?:19|20)\d{2}\s*[-/]?\s*(?:H[12]|[12]H)\b|\b6M\s*(?:ended|FY|19|20)?\s*\d{2,4}\b/i.test(s)) {
    return { label: s, months: 6, ccy, scale };
  }
  if (/\b9M\s*(?:ended|FY|19|20)?\s*\d{2,4}\b/i.test(s)) {
    return { label: s, months: 9, ccy, scale };
  }
  if (/\b(?:FY|CY|LTM|TTM)\s*[-'’/]?\s*(?:19|20)?\d{2}[AEFP]?\b|\b(?:19|20)\d{2}[AEFP]?\b|\b(?:12M|Full\s*Year)\s*(?:19|20)?\d{2}\b/i.test(s)) {
    return { label: s, months: 12, ccy, scale };
  }
  if (/^(?:20\d{2}-\d{2}-\d{2}|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+20\d{2})$/i.test(s)) {
    return { label: s, months: 12, ccy, scale };
  }
  return null;
}

function getCellDisplayText(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string") return v.trim();
  if (typeof v === "number") return String(v);
  return "";
}

function getCellRawNumeric(
  cell: XlsxCellModel | undefined,
  isEuMoneyLocale: boolean,
  isEuPctLocale: boolean,
): { value: number; isPctFmt: boolean; isRawPctText: boolean; ccy?: string } | null {
  if (!cell) return null;
  if (cell.staleCheckStatus === "EVAL_ERROR") return null;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  const fmtCcy = detectCurrencyFromNumFmt(cell.numFmt);
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, isPctFmt: Boolean(cell.isPercentFmt), isRawPctText: false, ccy: fmtCcy };
  }
  if (typeof v === "string") {
    const isPctText = /%\s*$/.test(v.trim());
    const parsed = parseNumericToken(v, isPctText ? isEuPctLocale : isEuMoneyLocale);
    if (!parsed) return null;
    return {
      value: parsed.isPct ? parsed.value / 100 : parsed.value,
      isPctFmt: Boolean(cell.isPercentFmt),
      isRawPctText: parsed.isPct,
      ccy: parsed.ccy ?? fmtCcy,
    };
  }
  return null;
}

function classifyMiningLine(rawLabel: string): MiningLineClassification | null {
  const l = rawLabel.replace(/\u00A0/g, " ").replace(/\s+/g, " ").trim();
  if (!l || l.length < 2) return null;

  const isTotal = /\b(?:total|consolidated|combined|group|attributable)\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|constant\s+currency|underlying)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasStrictPctMarker = /%|\b(?:pct|percent|percentage)\b/i.test(l);
  const hasPerOzMarker = /\/\s*(?:oz|geo|au\s*eq)\b|\bper\s+(?:oz|ounce|geo|gold\s+equivalent\s+ounce)\b/i.test(l);
  const hasPerLbMarker = /\/\s*(?:lb|pound)\b|\bper\s+(?:recoverable\s+|payable\s+)?(?:lb|pound)\b/i.test(l);
  const hasPerTonneMarker = /\/\s*(?:t|tonne|ton)\b|\bper\s+(?:metric\s+)?(?:tonne|ton)\b/i.test(l);
  const hasGptMarker = /\bg\/t\b|\bgrams?\s+per\s+ton(?:ne)?\b/i.test(l);
  const hasVolUnitMarker = /\b(?:koz|moz|kt|mt|mst|kst|geos?|ounces?|oz|lbs?|pounds?|tonnes?|short\s+tons?)\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:US|AU|CA|MX|A|C|R)\$|CN¥|[$€£¥₹]|USD|EUR|GBP|CHF|AUD|CAD|ZAR|BRL|MXN|INR|JPY|CNY)?\s*(?:in\s+)?(?:trillions?|billions?|crores?|millions?|thousands?|tn|bn|mm|mn|cr\.?|'?000s?|actuals?|exact|unscaled|gaap|non[- ]gaap|ifrs|wgc|%|x|yrs?|years?|koz|moz|kt|mt|mst|kst|g\/t|oz|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?|\/\s*(?:oz|geo|lb|t|tonne)|per\s+(?:recoverable\s+|payable\s+)?(?:oz|ounce|geo|lb|pound|tonne|ton)|M|B|T|K)(?:\s+(?:of\s+)?(?:recoverable\s+|payable\s+|dry\s+)?(?:oz|ounces?|geos?|lbs?|pounds?|tonnes?|short\s+tons?|tons?|cu|au|ag|au\s*eq))*\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  const isMemoOrSubItem = /\b(?:of\s+which|including|incl\.?|memo|footnote|note\s+\d+)\b/i.test(lClean);
  if (isMemoOrSubItem && /\b(?:memo|footnote|note\s+\d+)\b/i.test(lClean)) return null;
  if (/\b(?:yoy|qoq|change\s*\(\s*bps\s*\)|chg\s*\(\s*bps\s*\)|growth\s*%|%\s*change|variance)\b/i.test(l)) return null;

  // 1. Per-Ounce & Per-Pound Unit Economics, Prices & WGC AISC Components (BEFORE total dollars!)
  if (/\b(?:realized\s+(?:gold|au|au\s*eq|geo)\s+price|average\s+realized\s+(?:gold\s+)?price(?:\s+per\s+(?:oz|ounce|geo))?|gold\s+price\s+realized)\b/i.test(lClean) && !hasStrictPctMarker && !hasPerLbMarker && !hasPerTonneMarker && !/\bcopper|cu\b/i.test(l)) {
    return { key: "REALIZED_GOLD_PRICE", priority: prio };
  }
  if (/\b(?:realized\s+(?:copper|cu)\s+price|average\s+realized\s+(?:copper\s+)?price(?:\s+per\s+(?:lb|pound|tonne|ton))?|copper\s+price\s+realized)\b/i.test(lClean) && !hasStrictPctMarker && (/\bcopper|cu\b/i.test(l) || hasPerLbMarker || hasPerTonneMarker)) {
    return { key: "REALIZED_COPPER_PRICE", priority: prio };
  }
  if (/\b(?:stream\s+delivery\s+cost\s*(?:%|as\s+%\s+of\s+spot)|ongoing\s+payment\s+%\s+of\s+spot)/i.test(lClean)) {
    return { key: "STREAM_DELIVERY_PCT_SPOT", priority: prio };
  }
  // RT95-05: Wheaton/FNV "Average cash cost ($/GEO)" -> STREAM_DELIVERY_COST_OZ (checked BEFORE generic CASH_COST_PER_OZ!)
  if (
    (/\b(?:stream\s+delivery\s+cost|ongoing\s+(?:cash\s+)?payment\s+per\s+(?:oz|geo)|average\s+cash\s+cost\s+per\s+geo)\b/i.test(lClean) ||
      (hasPerOzMarker && /\b(?:geo|stream)\b/i.test(l) && /\bcash\s+cost\b/i.test(lClean))) &&
    !hasStrictPctMarker
  ) {
    return { key: "STREAM_DELIVERY_COST_OZ", priority: prio };
  }
  if (/\b(?:aisc\s+margin|all[- ]in\s+sustaining\s+(?:cost\s+)?margin|cash\s+operating\s+margin\s+per\s+geo)\b/i.test(lClean) && !hasStrictPctMarker) {
    return { key: "AISC_MARGIN_PER_OZ", priority: prio };
  }
  if (/\b(?:all[- ]in\s+sustaining\s+costs?|\baisc\b)\b/i.test(lClean) && !hasStrictPctMarker && !/\bmargin\b/i.test(lClean)) {
    return { key: "AISC_PER_OZ", priority: prio };
  }
  if (/\b(?:sustaining\s+(?:capex|capital)\s+per\s+(?:oz|ounce|geo)|sustaining\s+capex\s*\/\s*oz)\b/i.test(lClean) || (hasPerOzMarker && /\bsustaining\s+(?:capex|capital)\b/i.test(lClean))) {
    return { key: "SUSTAINING_CAPEX_PER_OZ", priority: prio };
  }
  if (/\b(?:(?:corporate\s+)?g&a(?:\s*(?:and|&|\+)\s*exploration)?\s+per\s+(?:oz|ounce|geo)|g&a\s*(?:&|and|\+)\s*expl(?:oration)?\s*\/\s*oz|other\s+sustaining\s+costs?\s+per\s+oz)\b/i.test(lClean) || (hasPerOzMarker && /\b(?:g&a|corporate|exploration)\b/i.test(lClean))) {
    return { key: "GA_EXPL_PER_OZ", priority: prio };
  }
  if (hasPerLbMarker && /\b(?:c1\s+cash\s+cost|net\s+cash\s+cost|unit\s+net\s+cash\s+costs?|cash\s+costs?)\b/i.test(lClean)) {
    return { key: "CASH_COST_PER_LB_CU", priority: prio };
  }
  // RT95-05: Support Newmont "Costs applicable to sales ($/oz)" and Barrick "Cost of sales per ounce"
  if (
    /\b(?:(?:total\s+|c1\s+|net\s+)?cash\s+costs?\s+per\s+(?:oz|ounce|geo)|(?:total\s+|c1\s+)?cash\s+costs?\s*\/\s*oz|costs?\s+applicable\s+to\s+sales\s+per\s+(?:oz|ounce)|cost\s+of\s+sales\s+per\s+(?:oz|ounce)|\bcas\b\s*\/\s*oz)\b/i.test(lClean) ||
    (hasPerOzMarker && /\b(?:cash\s+cost|cas|costs?\s+applicable\s+to\s+sales|cost\s+of\s+sales)\b/i.test(lClean))
  ) {
    return { key: "CASH_COST_PER_OZ", priority: prio };
  }

  // 2. Ratios, Percentages, Grades, Recovery, Strip Ratio & Reserve Life
  if (/\b(?:(?:gold|au|copper|cu|mill|ore)\s+(?:head\s+)?grade|head\s+grade)\b/i.test(lClean)) {
    if (hasGptMarker || /\b(?:gold|au)\b/i.test(l)) return { key: "HEAD_GRADE_GPT", priority: prio };
    if (hasStrictPctMarker || /\b(?:copper|cu)\b/i.test(l)) return { key: "HEAD_GRADE_PCT", priority: prio };
    return { key: "HEAD_GRADE_GPT", priority: prio };
  }
  // RT95-08: Reject non-metallurgical recovery lines ("Insurance recovery", "Tax recovery", "Cost recovery") AND split Au vs Cu recovery!
  if (/\b(?:(?:mill|metallurgical|gold|copper|au|cu)?\s*recovery(?:\s+rate)?)\b/i.test(lClean) && !/\b(?:tax|cost|insurance|environmental|asset|capital|receivables?|litigation|claim|credit)\b/i.test(l)) {
    if (/\b(?:gold|au)\b/i.test(l) && !/\b(?:copper|cu)\b/i.test(l)) return { key: "AU_RECOVERY_RATE_PCT", priority: prio };
    if (/\b(?:copper|cu)\b/i.test(l) && !/\b(?:gold|au)\b/i.test(l)) return { key: "CU_RECOVERY_RATE_PCT", priority: prio };
    return { key: "RECOVERY_RATE_PCT", priority: prio };
  }
  if (/\b(?:strip(?:ping)?\s+ratio)\b/i.test(lClean)) {
    return { key: "STRIP_RATIO_X", priority: prio };
  }
  if (/\b(?:reserve\s+life(?:\s+index)?|\brli\b|mine\s+life(?:\s+remaining)?)\b/i.test(lClean)) {
    return { key: "RESERVE_LIFE_YEARS", priority: prio };
  }
  if (/\b(?:(?:adjusted|adj\.?|operating)?\s*ebitda\s+margin)\b/i.test(lClean)) {
    return { key: "EBITDA_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:net\s+(?:debt\s*(?:\/|to)\s*(?:adj\.?\s*)?ebitda|leverage(?:\s+ratio)?))\b/i.test(lClean) && !hasStrictPctMarker) {
    return { key: "NET_LEVERAGE_X", priority: prio };
  }

  // 3. Reserves Rollforward (RT95-08: handle "Net of depletion" -> END_RESERVES_OZ, plus "acquired" & "divestitures/dispositions"!)
  if (!hasStrictPctMarker && /\b(?:reserves?|p&p\s+reserves?|proven\s+(?:and|&)\s+probable)\b/i.test(lClean)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(lClean)) return { key: "BEG_RESERVES_OZ", priority: prio };
    if (/\bnet\s+of\s+depletion\b/i.test(lClean)) return { key: "END_RESERVES_OZ", priority: prio };
    if (/\b(?:additions?|discoveries?|extensions?|revisions?|acquisitions?|acquired)\b/i.test(lClean)) return { key: "RESERVE_ADDITIONS_OZ", priority: prio, additive: !isTotal };
    if (/\b(?:depletion|mined|produced|extraction|divestitures?|dispositions?|sales?\s+of\s+reserves?)\b/i.test(lClean)) return { key: "RESERVE_DEPLETION_OZ", priority: prio, additive: !isTotal };
    if (/\b(?:ending|closing|end\.?|year[- ]end|total|proven\s+(?:and|&)\s+probable)\b/i.test(lClean)) return { key: "END_RESERVES_OZ", priority: prio };
  }

  // 4. Physical Tonnage & Metal Production/Sales Volumes (RT95-05: allow "Gold sales (koz)" & "Copper sales (M lbs / millions of recoverable pounds)" when volume unit present!)
  if (!hasStrictPctMarker && !hasPerOzMarker && !hasPerLbMarker && !hasPerTonneMarker && !/\b(?:revenues?|cost|expense|capex|price|margin)\b/i.test(lClean) && (hasVolUnitMarker || !/\bsales\b/i.test(lClean))) {
    if (/\b(?:ore\s+(?:milled|processed|treated|crushed)|tonnes?\s+(?:milled|processed))\b/i.test(lClean)) {
      return { key: "ORE_MILLED_TONNES", priority: prio };
    }
    if (/\b(?:waste\s+(?:mined|moved|stripped|tonnes?))\b/i.test(lClean)) {
      return { key: "WASTE_MINED_TONNES", priority: prio };
    }
    if (/\b(?:gold\s+equivalent\s+ounces?\s*(?:sold|produced|attributable)?|\bgeos?\b(?:\s+(?:sold|produced|attributable))?)\b/i.test(lClean)) {
      return { key: "GEOS_SOLD", priority: prio };
    }
    if (/\b(?:(?:payable|attributable|consolidated|total)?\s*(?:gold|au)\s+(?:production|ounces?\s+(?:sold|produced)|output|sold|sales)|(?:gold|au)\s+ounces?\s+(?:produced|sold))\b/i.test(lClean)) {
      // RT95-08: Prefer gold sold over gold produced when both rows appear (priority 3 vs 2)!
      const isSold = /\b(?:sold|sales)\b/i.test(lClean);
      return { key: "PAYABLE_GOLD_OZ", priority: isSold ? 3 : prio };
    }
    if (/\b(?:(?:payable|attributable|consolidated|total)?\s*(?:copper|cu)\s+(?:production|sales|pounds?|output|sold)|copper\s*\(\s*(?:kt|mt|m\s*lbs?)\s*\))\b/i.test(l) || (/\b(?:copper|cu)\b/i.test(lClean) && hasVolUnitMarker)) {
      const isSold = /\b(?:sold|sales)\b/i.test(lClean);
      return { key: "PAYABLE_COPPER_LBS", priority: isSold ? 3 : prio };
    }
  }

  // 5. Revenues, TC/RC Smelting & Royalty Deductions (RT95-05: additive distinct "Stream revenue" + "Royalty revenue"!)
  if (!isMemoOrSubItem && !hasStrictPctMarker && !hasPerOzMarker && !hasPerLbMarker && !hasPerTonneMarker && !hasVolUnitMarker) {
    if (/\b(?:treatment\s+(?:and|&)\s+refining\s+charges?|\btc\/rc\b|smelting\s+(?:and|&)\s+refining\s+(?:charges?|deductions?)|royalty\s+deductions?)\b/i.test(lClean)) {
      return { key: "TC_RC_DEDUCTIONS", priority: prio, additive: !isTotal };
    }
    if (/\b(?:gross\s+(?:metal\s+|mining\s+|gold\s+|copper\s+)?(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "GROSS_METAL_REV", priority: prio };
    }
    if (/^(?:stream(?:ing)?|royalty)\s+(?:revenues?|sales)$/i.test(lClean)) {
      return { key: "NET_REVENUE", priority: 2, additive: true };
    }
    if (
      /^(?:total\s+|net\s+)?(?:metal\s+|mining\s+|gold\s+|copper\s+|royalty\s+(?:and\s+streaming\s+)?|stream(?:ing)?\s+|consolidated\s+)?(?:revenues?|sales)$/i.test(lClean) ||
      /\b(?:net\s+(?:metal\s+|mining\s+)?(?:revenues?|sales)|total\s+(?:consolidated\s+)?(?:revenues?|sales))\b/i.test(lClean)
    ) {
      return { key: "NET_REVENUE", priority: isTotal || /\bnet\b/i.test(lClean) ? 3 : 2 };
    }
  }

  // 6. Operating Costs, EBITDA, DD&A, EBIT, CapEx, OCF, FCF & Net Debt (RT95-05 & RT95-08!)
  if (!isMemoOrSubItem && !hasStrictPctMarker && !hasPerOzMarker && !hasPerLbMarker && !hasPerTonneMarker) {
    if (/\b(?:(?:total\s+)?(?:operating|production|mining)\s+(?:costs?|expenses?)|site\s+production\s+(?:and|&)\s+delivery\s+costs?|costs?\s+applicable\s+to\s+sales|cost\s+of\s+sales(?:\s+excl\.?\s*dd&a)?)\b/i.test(lClean) && !/\b(?:margin|ratio|per\s+oz|per\s+lb)\b/i.test(l)) {
      const isTotOp = isTotal || /^(?:operating\s+(?:costs?|expenses?)|costs?\s+applicable\s+to\s+sales|cost\s+of\s+sales)$/i.test(lClean);
      return { key: "OPERATING_COSTS", priority: isTotOp ? 3 : 2, additive: !isTotOp };
    }
    if (/\b(?:(?:adjusted|adj\.?|consolidated|operating)?\s*ebitda)\b/i.test(lClean) && !/\b(?:margin|leverage|debt|multiple|ratio)\b/i.test(l)) {
      return { key: "EBITDA", priority: isNonGaap ? 1 : /\badj/i.test(lClean) ? 4 : prio };
    }
    if (/\b(?:depreciation,?\s+depletion\s+(?:and|&)\s+amortization|\bdd&a\b|depreciation\s+(?:and|&)\s+amortization|\bd&a\b|depletion\s+expense)\b/i.test(lClean) && !/\b(?:accumulated|ebitda)\b/i.test(l)) {
      return { key: "DDA_EXPENSE", priority: prio };
    }
    if (/\b(?:(?:consolidated\s+)?(?:operating\s+(?:income|profit)|income\s+from\s+operations)|\bebit\b)\b/i.test(lClean) && !/\b(?:margin|ebitda|cash\s+flow|activities)\b/i.test(l)) {
      return { key: "EBIT", priority: isNonGaap ? 1 : prio };
    }
    if (/\b(?:sustaining\s+(?:capex|capital\s+expenditures?))\b/i.test(lClean)) {
      return { key: "SUSTAINING_CAPEX", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:growth|development|expansion|project)\s+(?:capex|capital\s+expenditures?))\b/i.test(lClean)) {
      return { key: "GROWTH_CAPEX", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:total\s+)?(?:capex|capital\s+expenditures?|additions\s+to\s+property,?\s+plant\s+and\s+mine\s+development))\b/i.test(lClean) && !/\b(?:sustaining|growth|development|expansion|intensity|%)\b/i.test(lClean)) {
      return { key: "TOTAL_CAPEX", priority: isTotal ? 3 : 2 };
    }
    if (/\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:provided\s+by|generated\s+(?:by|from)|from)\s+(?:operating\s+activities|operations)|\bocf\b)\b/i.test(lClean) && !/\b(?:change\s+in|working\s+capital|before\s+changes)\b/i.test(l)) {
      return { key: "OCF", priority: prio };
    }
    if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !/\b(?:margin|conversion|yield)\b/i.test(l)) {
      return { key: "FCF", priority: prio };
    }
    if (/\b(?:net\s+(?:financial\s+)?debt)\b/i.test(lClean) && !/\b(?:ebitda|leverage|ratio)\b/i.test(l)) {
      return { key: "NET_DEBT", priority: prio };
    }
    if (/\b(?:(?:total|gross|consolidated)\s+(?:debt|borrowings)|short[- ]term\s+debt|long[- ]term\s+debt)\b/i.test(lClean) && !/\b(?:ebitda|leverage|service|issuance|repayment|net\s+debt)\b/i.test(l)) {
      const isTotD = /\b(?:total|gross|consolidated)\s+(?:debt|borrowings)\b/i.test(lClean);
      return { key: "TOTAL_DEBT", priority: isTotD ? 3 : 2, additive: !isTotD };
    }
    // RT95-08: Exclude "Net cash", "Cash dividends", "Cash interest", "Cash used in" from CASH_EQUIV!
    if (/\b(?:cash(?:\s+(?:and|&)\s+cash\s+equivalents?)?|unrestricted\s+cash)\b/i.test(lClean) && !/\b(?:flow|cost|restricted|paid|taxes|provided|from\s+operating|net\s+cash|dividends?|interest|used\s+in|investing|financing)\b/i.test(l)) {
      return { key: "CASH_EQUIV", priority: prio };
    }
  }

  return null;
}

const MONEY_KEYS = new Set<MiningAccountKey>([
  "GROSS_METAL_REV",
  "TC_RC_DEDUCTIONS",
  "NET_REVENUE",
  "OPERATING_COSTS",
  "EBITDA",
  "DDA_EXPENSE",
  "EBIT",
  "SUSTAINING_CAPEX",
  "GROWTH_CAPEX",
  "TOTAL_CAPEX",
  "OCF",
  "FCF",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
]);

const VOLUME_KEYS = new Set<MiningAccountKey>([
  "ORE_MILLED_TONNES",
  "WASTE_MINED_TONNES",
  "PAYABLE_GOLD_OZ",
  "PAYABLE_COPPER_LBS",
  "GEOS_SOLD",
  "BEG_RESERVES_OZ",
  "RESERVE_ADDITIONS_OZ",
  "RESERVE_DEPLETION_OZ",
  "END_RESERVES_OZ",
]);

const UNIT_COST_KEYS = new Set<MiningAccountKey>([
  "REALIZED_GOLD_PRICE",
  "REALIZED_COPPER_PRICE",
  "STREAM_DELIVERY_COST_OZ",
  "CASH_COST_PER_OZ",
  "SUSTAINING_CAPEX_PER_OZ",
  "GA_EXPL_PER_OZ",
  "AISC_PER_OZ",
  "AISC_MARGIN_PER_OZ",
  "CASH_COST_PER_LB_CU",
]);

const PCT_KEYS = new Set<MiningAccountKey>([
  "HEAD_GRADE_PCT",
  "RECOVERY_RATE_PCT",
  "AU_RECOVERY_RATE_PCT",
  "CU_RECOVERY_RATE_PCT",
  "STREAM_DELIVERY_PCT_SPOT",
  "EBITDA_MARGIN_PCT",
]);

const SIGNATURE_MINING_KEYS = new Set<MiningAccountKey>([
  "ORE_MILLED_TONNES",
  "WASTE_MINED_TONNES",
  "STRIP_RATIO_X",
  "HEAD_GRADE_GPT",
  "HEAD_GRADE_PCT",
  "RECOVERY_RATE_PCT",
  "AU_RECOVERY_RATE_PCT",
  "CU_RECOVERY_RATE_PCT",
  "PAYABLE_GOLD_OZ",
  "REALIZED_GOLD_PRICE",
  "PAYABLE_COPPER_LBS",
  "REALIZED_COPPER_PRICE",
  "TC_RC_DEDUCTIONS",
  "GEOS_SOLD",
  "STREAM_DELIVERY_COST_OZ",
  "CASH_COST_PER_OZ",
  "AISC_PER_OZ",
  "AISC_MARGIN_PER_OZ",
  "CASH_COST_PER_LB_CU",
  "END_RESERVES_OZ",
  "RESERVE_LIFE_YEARS",
]);

interface ClassifiedRow {
  row: number;
  label: string;
  classified: MiningLineClassification;
  rowCurrency?: string;
  rowMoneyScale?: number;
  rowVolumeScale?: number;
  physicalUnit?: "LB" | "TONNE" | "SHORT_TON";
}

function isNonMiningSheet(sheet: XlsxSheetModel, bannerText: string, rows: ClassifiedRow[], allDataText: string): boolean {
  const combined = `${sheet.name} ${bannerText}`.toLowerCase();
  const hasExplicitBanner =
    /\b(?:newmont\b|barrick\b|agnico\s+eagle|kinross\b|anglogold|gold\s+fields|northern\s+star|evolution\s+mining|endeavour\s+mining|freeport[- ]mcmoran|\bfcx\b|southern\s+copper|\bscco\b|antofagasta|first\s+quantum|ivanhoe\s+mines|rio\s+tinto|bhp\b|vale\s+s\.?a\.?|glencore|teck\s+resources|wheaton\s+precious|franco[- ]nevada|royal\s+gold|triple\s+flag|osisko\s+gold|sandstorm\s+gold|gold\s+min(?:er|ing)|copper\s+min(?:er|ing)|precious\s+metals?|royalty\s+(?:and|&)\s+streaming|\baisc\b)\b/i.test(
      combined,
    );
  const sigKeys = new Set(rows.map((r) => r.classified.key).filter((k) => SIGNATURE_MINING_KEYS.has(k)));
  const hasExclusiveMiningKey =
    sigKeys.has("AISC_PER_OZ") ||
    sigKeys.has("PAYABLE_GOLD_OZ") ||
    sigKeys.has("PAYABLE_COPPER_LBS") ||
    sigKeys.has("GEOS_SOLD") ||
    sigKeys.has("ORE_MILLED_TONNES") ||
    sigKeys.has("HEAD_GRADE_GPT") ||
    sigKeys.has("TC_RC_DEDUCTIONS") ||
    sigKeys.has("STREAM_DELIVERY_COST_OZ");

  // RT95-01: Hard reject non-mining sectors while allowing Franco-Nevada Energy/BOE & Canadian 40-F FFO lines when explicit mining banner + exclusive mining keys are present!
  const isHardOtherSector =
    /\b(?:standardized\s+measure|\bsmog\b|proved\s+developed\s+producing|crack\s+spread|refinery\s+utilization|crushed\s+stone|aggregates?\s+shipments?|ready[- ]mix|book[- ]to[- ]bill|passengers?\s*\(m\s*pax\)|aeronautical\s+revenue|toll\s+traffic|container\s+throughput|ifric\s*12|ebitdac\b|fiduciary\s+assets?|prasm\b|casm\b|cet1\b|net\s+interest\s+margin|combined\s+ratio|magic\s+number|net\s+dollar\s+retention)\b/i.test(
      allDataText,
    );
  const isSoftOtherSector =
    /\b(?:barrels?\s+of\s+oil|\bboe\b|\bboepd\b|\bmmboe\b|\bmcf\b|\bmmcf\b|\bpdp\b|\bffo\b|\baffo\b)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  if (isSoftOtherSector && !(hasExplicitBanner && hasExclusiveMiningKey)) return true;
  if (!hasExplicitBanner && !hasExclusiveMiningKey) return true;
  if (!hasExclusiveMiningKey && sigKeys.size < 2) return true;
  return false;
}

function buildRowsGrid(sheet: XlsxSheetModel): { maxRow: number; maxCol: number; byRow: Map<number, Map<number, XlsxCellModel>> } {
  const byRow = new Map<number, Map<number, XlsxCellModel>>();
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    let rm = byRow.get(cell.row);
    if (!rm) {
      rm = new Map();
      byRow.set(cell.row, rm);
    }
    rm.set(cell.col, cell);
  }
  return { maxRow, maxCol, byRow };
}

function detectSheetLocales(byRow: Map<number, Map<number, XlsxCellModel>>, headerRow: number): { isEuMoney: boolean; isEuPct: boolean } {
  let euMoney = 0;
  let usMoney = 0;
  let euPct = 0;
  let usPct = 0;
  const ccyPrefix = "(?:(?:US|AU|CA|MX|A|C|R)\\$|[$€£¥₹]|USD|EUR|GBP|AUD|CAD|ZAR|BRL|MXN|CHF|R\\s)?";
  const euMultiRe = new RegExp(`^\\(?[+-]?${ccyPrefix}\\s*(?:\\d{1,3}(?:\\.\\d{3}){2,}(?:,\\d+)?|\\d{1,3}(?:\\.\\d{3})+,\\d+|\\d+,\\d{1,2})\\)?$`, "i");
  const usMultiRe = new RegExp(`^\\(?[+-]?${ccyPrefix}\\s*(?:\\d{1,3}(?:,\\d{3})+(?:\\.\\d+)?|\\d+\\.\\d{1,2})\\)?$`, "i");
  for (const [r, rm] of byRow.entries()) {
    if (r <= headerRow) continue;
    for (const [c, cell] of rm.entries()) {
      if (c <= 1) continue;
      const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      if (typeof v !== "string") continue;
      const s = v.replace(/\u00A0/g, " ").trim();
      if (/%$/.test(s)) {
        if (/,\d+%$/.test(s)) euPct++;
        else if (/\.\d+%$/.test(s)) usPct++;
      } else {
        if (euMultiRe.test(s)) euMoney++;
        else if (usMultiRe.test(s)) usMoney++;
      }
    }
  }
  return { isEuMoney: euMoney > usMoney, isEuPct: euPct > usPct };
}

export function runMiningMetalsRoyaltiesAudit(opts: MiningAuditOptions): MiningAuditReport {
  const sourceName = opts.sourceName ?? opts.xlsxModel?.fileName ?? opts.pdfModel?.fileName ?? "unknown";
  const evaluatedAtIso = new Date().toISOString();
  const emptyMetrics: MiningAuditMetrics = { periodsAnalyzed: 0, sheetsDetected: 0, latestCurrency: "USD" };
  if (!opts.xlsxModel || opts.xlsxModel.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "NOT_DETECTED",
      detectedSheets: [],
      schedule: [],
      checks: [],
      metrics: emptyMetrics,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: [],
    };
  }

  const detectedSheets: string[] = [];
  const allSchedule: MiningPeriodSchedule[] = [];
  const allChecks: MiningAuditCheck[] = [];
  const warnings: string[] = [];
  let checkSeq = 0;

  for (const sheet of opts.xlsxModel.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;
    const { maxRow, maxCol, byRow } = buildRowsGrid(sheet);
    if (maxRow < 4 || maxCol < 2) continue;

    // 1. Header-First Detection
    let headerRow = -1;
    let periodCols: PeriodColumn[] = [];
    for (let r = 1; r <= Math.min(maxRow, 15); r++) {
      const rm = byRow.get(r);
      if (!rm) continue;
      const found: PeriodColumn[] = [];
      for (let c = 2; c <= maxCol; c++) {
        const txt = getCellDisplayText(rm.get(c));
        const p = parsePeriodHeader(txt);
        if (p) found.push({ col: c, label: p.label, monthsInPeriod: p.months, colCurrency: p.ccy, colMoneyScale: p.scale });
      }
      if (found.length > periodCols.length) {
        headerRow = r;
        periodCols = found;
      }
    }
    if (headerRow < 1 || periodCols.length === 0) continue;

    // 2. Banner text strictly rows < headerRow
    const bannerParts: string[] = [];
    for (let r = 1; r < headerRow; r++) {
      const rm = byRow.get(r);
      if (!rm) continue;
      for (let c = 1; c <= Math.min(maxCol, 8); c++) {
        const t = getCellDisplayText(rm.get(c));
        if (t) bannerParts.push(t);
      }
    }
    const bannerText = bannerParts.join(" | ");
    const sheetCurrency = opts.currency ?? detectCurrencyFromText(bannerText) ?? detectCurrencyFromText(sheet.name) ?? "USD";
    const sheetMoneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(sheet.name) ?? 1;

    // 3. Classify data rows
    const classifiedRows: ClassifiedRow[] = [];
    const allTextParts: string[] = [sheet.name, bannerText];
    for (let r = headerRow + 1; r <= maxRow; r++) {
      const rm = byRow.get(r);
      if (!rm) continue;
      const lbl = getCellDisplayText(rm.get(1));
      if (!lbl) continue;
      allTextParts.push(lbl);
      const cl = classifyMiningLine(lbl);
      if (!cl) continue;
      classifiedRows.push({
        row: r,
        label: lbl,
        classified: cl,
        rowCurrency: detectCurrencyFromText(lbl),
        rowMoneyScale: detectMoneyScaleFromText(lbl),
        rowVolumeScale: detectVolumeScaleFromText(lbl),
        physicalUnit: detectPhysicalUnitFromText(lbl),
      });
    }
    if (classifiedRows.length < 3) continue;
    const allDataText = allTextParts.join(" | ");
    if (isNonMiningSheet(sheet, bannerText, classifiedRows, allDataText)) continue;

    detectedSheets.push(sheet.name);
    const { isEuMoney, isEuPct } = detectSheetLocales(byRow, headerRow);

    const keyUsesWholePct = new Map<MiningAccountKey, boolean>();
    for (const key of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      for (const cr of classifiedRows) {
        if (cr.classified.key !== key) continue;
        const rm = byRow.get(cr.row);
        if (!rm) continue;
        for (const pc of periodCols) {
          const parsed = getCellRawNumeric(rm.get(pc.col), isEuMoney, isEuPct);
          if (!parsed || parsed.isPctFmt || parsed.isRawPctText) continue;
          const av = Math.abs(parsed.value);
          if (av >= 2) wVotes++;
          else if (av > 0 && av <= 1.05) dVotes++;
        }
      }
      keyUsesWholePct.set(key, wVotes > dVotes);
    }

    const keysPresent = new Set(classifiedRows.map((r) => r.classified.key));
    const isRoyalty = keysPresent.has("GEOS_SOLD") || keysPresent.has("STREAM_DELIVERY_COST_OZ") || keysPresent.has("STREAM_DELIVERY_PCT_SPOT");
    const isGold = keysPresent.has("PAYABLE_GOLD_OZ") || keysPresent.has("AISC_PER_OZ") || keysPresent.has("HEAD_GRADE_GPT");
    const isCopper = keysPresent.has("PAYABLE_COPPER_LBS") || keysPresent.has("REALIZED_COPPER_PRICE") || keysPresent.has("CASH_COST_PER_LB_CU");
    const subSector: MiningPeriodSchedule["subSector"] =
      isRoyalty ? "ROYALTY_STREAM" : isGold && isCopper ? "DIVERSIFIED_MINING" : isCopper ? "COPPER_BASE" : "GOLD_MINER";

    const sheetSchedules: Array<MiningPeriodSchedule & { _begResRef?: MiningCellRef; _endResRef?: MiningCellRef }> = [];

    for (const pc of periodCols) {
      const vals = new Map<MiningAccountKey, CellNumericEntry>();
      const additiveSignConflicts = new Map<MiningAccountKey, MiningCellRef[]>();
      const additiveMismatchKeys = new Set<MiningAccountKey>();
      const periodCurrencies = new Set<string>();

      for (const cr of classifiedRows) {
        const cell = byRow.get(cr.row)?.get(pc.col);
        const parsed = getCellRawNumeric(cell, isEuMoney, isEuPct);
        if (!parsed) continue;
        const key = cr.classified.key;
        const ref: MiningCellRef = { sheet: sheet.name, address: `${colToLetter(pc.col)}${cr.row}`, label: cr.label };
        const ccy = parsed.ccy ?? cr.rowCurrency ?? pc.colCurrency ?? sheetCurrency;

        let unitScale = 1;
        let scaledVal = parsed.value;
        if (MONEY_KEYS.has(key)) {
          unitScale = cr.rowMoneyScale ?? pc.colMoneyScale ?? sheetMoneyScale;
          scaledVal = parsed.value * unitScale;
          periodCurrencies.add(ccy);
        } else if (VOLUME_KEYS.has(key)) {
          unitScale = cr.rowVolumeScale ?? 1;
          scaledVal = parsed.value * unitScale;
          // RT95-02: Normalize physical copper tonnes -> lbs (×2204.6226) & short tons -> metric tonnes (×0.90718474)!
          if (key === "PAYABLE_COPPER_LBS") {
            if (cr.physicalUnit === "TONNE") scaledVal *= LBS_PER_METRIC_TONNE;
            else if (cr.physicalUnit === "SHORT_TON") scaledVal *= 2000;
          } else if (key === "ORE_MILLED_TONNES" || key === "WASTE_MINED_TONNES") {
            if (cr.physicalUnit === "SHORT_TON") scaledVal *= TONNES_PER_SHORT_TON;
          }
        } else if (PCT_KEYS.has(key)) {
          if (!parsed.isPctFmt && !parsed.isRawPctText && keyUsesWholePct.get(key)) {
            scaledVal = parsed.value / 100;
          }
        } else if (UNIT_COST_KEYS.has(key)) {
          // RT95-02: Convert $/tonne copper price -> $/lb (÷2204.6226) so Proof 4 is unit-consistent!
          if (key === "REALIZED_COPPER_PRICE" && cr.physicalUnit === "TONNE") {
            scaledVal = parsed.value / LBS_PER_METRIC_TONNE;
          }
          periodCurrencies.add(ccy);
        }

        const existing = vals.get(key);
        if (!existing) {
          vals.set(key, {
            value: scaledVal,
            rawValue: parsed.value,
            unitScale,
            ccy,
            ref,
            priority: cr.classified.priority,
            isPercentFmt: parsed.isPctFmt,
            isRawPercentText: parsed.isRawPctText,
            sourceValues: [scaledVal],
          });
        } else if (cr.classified.additive && existing.priority === cr.classified.priority) {
          if (existing.ccy !== ccy) {
            additiveMismatchKeys.add(key);
          } else {
            const prevVals = existing.sourceValues ?? [existing.value];
            const hasPos = prevVals.some((v) => v > 0) || scaledVal > 0;
            const hasNeg = prevVals.some((v) => v < 0) || scaledVal < 0;
            if (hasPos && hasNeg && (key === "OPERATING_COSTS" || key === "SUSTAINING_CAPEX" || key === "GROWTH_CAPEX" || key === "TOTAL_DEBT")) {
              additiveSignConflicts.set(key, [existing.ref, ...(existing.extraRefs ?? []), ref]);
            }
            existing.value += scaledVal;
            existing.extraRefs = [...(existing.extraRefs ?? []), ref];
            existing.sourceValues = [...prevVals, scaledVal];
          }
        } else if (cr.classified.priority > existing.priority) {
          vals.set(key, {
            value: scaledVal,
            rawValue: parsed.value,
            unitScale,
            ccy,
            ref,
            priority: cr.classified.priority,
            isPercentFmt: parsed.isPctFmt,
            isRawPercentText: parsed.isRawPctText,
            sourceValues: [scaledVal],
          });
        }
      }

      const periodCcy = periodCurrencies.size > 1 ? "MIXED" : (Array.from(periodCurrencies)[0] ?? sheetCurrency);
      const customMat = opts.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : 0;
      const moneyTol = Math.max(customMat, 0.5 * sheetMoneyScale, 50_000);
      const localMoneyTol = (...entries: CellNumericEntry[]) => {
        const maxScale = Math.max(1, ...entries.map((e) => e.unitScale));
        const maxAbs = Math.max(0, ...entries.map((e) => Math.abs(e.value)));
        return Math.max(customMat, 0.5 * maxScale, 0.005 * maxAbs, 100);
      };
      const entryRefs = (e: CellNumericEntry): MiningCellRef[] => [e.ref, ...(e.extraRefs ?? [])];
      const periodFailedKeys = new Set<string>();

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: MiningCheckUnit,
        status: MiningCheckStatus,
        detail: string,
        refs: MiningCellRef[],
        variance?: number,
        ccy = periodCcy,
      ) => {
        checkSeq++;
        if (status === "FAIL") periodFailedKeys.add(accountKey);
        allChecks.push({
          id: `MIN-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          accountKey,
          label,
          expected,
          actual,
          variance,
          unit,
          currency: ccy,
          status,
          detail,
          refs,
        });
      };

      const hasCurrencyMismatch = (proofLabel: string, unit: MiningCheckUnit, entries: CellNumericEntry[]): boolean => {
        const ccys = new Set(entries.map((e) => e.ccy));
        if (ccys.size > 1) {
          pushCheck(
            "MIN_CURRENCY_MISMATCH",
            `Mixed Currencies in ${proofLabel} (${pc.label})`,
            "Single consistent currency",
            Array.from(ccys).join(" / "),
            unit,
            "FAIL",
            `Mixed currencies (${Array.from(ccys).join(", ")}) detected across ${proofLabel}.`,
            entries.flatMap((e) => entryRefs(e)),
            undefined,
            "MIXED",
          );
          return true;
        }
        return false;
      };

      const oreE = vals.get("ORE_MILLED_TONNES");
      const wasteE = vals.get("WASTE_MINED_TONNES");
      const stripE = vals.get("STRIP_RATIO_X");
      const gradeGptE = vals.get("HEAD_GRADE_GPT");
      const gradePctE = vals.get("HEAD_GRADE_PCT");
      const recE = vals.get("RECOVERY_RATE_PCT");
      const auRecE = vals.get("AU_RECOVERY_RATE_PCT") ?? recE;
      const cuRecE = vals.get("CU_RECOVERY_RATE_PCT") ?? recE;
      const auOzE = vals.get("PAYABLE_GOLD_OZ");
      const auPriceE = vals.get("REALIZED_GOLD_PRICE");
      const cuLbsE = vals.get("PAYABLE_COPPER_LBS");
      const cuPriceE = vals.get("REALIZED_COPPER_PRICE");
      const grossRevE = vals.get("GROSS_METAL_REV");
      const tcRcE = vals.get("TC_RC_DEDUCTIONS");
      const netRevE = vals.get("NET_REVENUE");
      const geosE = vals.get("GEOS_SOLD");
      const streamCostE = vals.get("STREAM_DELIVERY_COST_OZ");
      const streamPctE = vals.get("STREAM_DELIVERY_PCT_SPOT");
      const cashCostOzE = vals.get("CASH_COST_PER_OZ");
      const sustCapOzE = vals.get("SUSTAINING_CAPEX_PER_OZ");
      const gaExplOzE = vals.get("GA_EXPL_PER_OZ");
      const aiscE = vals.get("AISC_PER_OZ");
      const aiscMgnE = vals.get("AISC_MARGIN_PER_OZ");
      const cashCostCuE = vals.get("CASH_COST_PER_LB_CU");
      const opCostE = vals.get("OPERATING_COSTS");
      const ebitdaE = vals.get("EBITDA");
      const ebitdaMgnE = vals.get("EBITDA_MARGIN_PCT");
      const ddaE = vals.get("DDA_EXPENSE");
      const ebitE = vals.get("EBIT");
      const sustCapE = vals.get("SUSTAINING_CAPEX");
      const growthCapE = vals.get("GROWTH_CAPEX");
      const totCapE = vals.get("TOTAL_CAPEX");
      const ocfE = vals.get("OCF");
      const fcfE = vals.get("FCF");
      const debtE = vals.get("TOTAL_DEBT");
      const cashE = vals.get("CASH_EQUIV");
      const netDebtE = vals.get("NET_DEBT");
      const netLevE = vals.get("NET_LEVERAGE_X");
      const begResE = vals.get("BEG_RESERVES_OZ");
      const addResE = vals.get("RESERVE_ADDITIONS_OZ");
      const depResE = vals.get("RESERVE_DEPLETION_OZ");
      const endResE = vals.get("END_RESERVES_OZ");
      const rliE = vals.get("RESERVE_LIFE_YEARS");

      for (const [k, refs] of additiveSignConflicts.entries()) {
        pushCheck(`MIN_${k}_SIGN_ERR`, `Mixed Sign Convention Across ${k} (${pc.label})`, "Consistent signs", vals.get(k)!.value, "CURRENCY", "FAIL", `Additive ${k} rows mix positive and negative signs.`, refs, undefined, vals.get(k)!.ccy);
      }
      const hasOpErr = additiveMismatchKeys.has("OPERATING_COSTS") || additiveSignConflicts.has("OPERATING_COSTS");
      const hasCapErr = additiveSignConflicts.has("SUSTAINING_CAPEX") || additiveSignConflicts.has("GROWTH_CAPEX");
      const hasDebtErr = additiveMismatchKeys.has("TOTAL_DEBT") || additiveSignConflicts.has("TOTAL_DEBT");

      // Domain Guards (RT95-08: validate Au/Cu/generic recovery!)
      for (const rEnt of [recE, vals.get("AU_RECOVERY_RATE_PCT"), vals.get("CU_RECOVERY_RATE_PCT")]) {
        if (rEnt && (rEnt.value <= 0 || rEnt.value > 1.0)) {
          pushCheck("MIN_RECOVERY_DOMAIN_ERR", `Metallurgical Recovery Out of Domain (${pc.label})`, "(0%, 100%]", rEnt.value, "PERCENT", "FAIL", `Recovery rate (${(rEnt.value * 100).toFixed(2)}%) is outside physical (0%, 100%] bounds.`, [rEnt.ref]);
        }
      }
      if (gradeGptE && gradeGptE.value <= 0) {
        pushCheck("MIN_GRADE_DOMAIN_ERR", `Non-Positive Head Grade (${pc.label})`, "> 0 g/t", gradeGptE.value, "MULTIPLE", "FAIL", `Head grade (${gradeGptE.value} g/t) must be strictly positive.`, [gradeGptE.ref]);
      }
      if (auOzE && auOzE.value <= 0) {
        pushCheck("MIN_GOLD_VOL_DOMAIN_ERR", `Non-Positive Gold Production (${pc.label})`, "> 0 oz", auOzE.value, "VOLUME", "FAIL", `Payable Gold (${auOzE.value} oz) must be strictly positive.`, [auOzE.ref]);
      }
      if (cuLbsE && cuLbsE.value <= 0) {
        pushCheck("MIN_COPPER_VOL_DOMAIN_ERR", `Non-Positive Copper Production (${pc.label})`, "> 0 lbs", cuLbsE.value, "VOLUME", "FAIL", `Payable Copper (${cuLbsE.value} lbs) must be strictly positive.`, [cuLbsE.ref]);
      }
      if (netRevE && netRevE.value <= 0) {
        pushCheck("MIN_REV_DOMAIN_ERR", `Non-Positive Metal Revenue (${pc.label})`, "> 0", netRevE.value, "CURRENCY", "FAIL", `Net Metal Revenue (${formatMiningMoney(netRevE.value, netRevE.ccy)}) must be strictly positive.`, [netRevE.ref], undefined, netRevE.ccy);
      }
      if (debtE && debtE.value < 0) {
        pushCheck("MIN_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt (${formatMiningMoney(debtE.value, debtE.ccy)}) cannot be negative.`, entryRefs(debtE), undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        pushCheck("MIN_CASH_DOMAIN_ERR", `Negative Cash Balance (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash (${formatMiningMoney(cashE.value, cashE.ccy)}) cannot be negative.`, [cashE.ref], undefined, cashE.ccy);
      }

      const annFactor = pc.monthsInPeriod > 0 && pc.monthsInPeriod < 12 ? 12 / pc.monthsInPeriod : 1;

      // Proof 1: Strip Ratio = Waste Mined ÷ Ore Milled
      if (wasteE && oreE && oreE.value > 0 && stripE) {
        const expStrip = wasteE.value / oreE.value;
        const diff = stripE.value - expStrip;
        pushCheck(
          "MIN_STRIP_RATIO_PROOF",
          `Strip Ratio Proof (Waste Mined ÷ Ore Milled) (${pc.label})`,
          expStrip,
          stripE.value,
          "MULTIPLE",
          Math.abs(diff) <= Math.max(0.05, 0.02 * Math.abs(expStrip)) ? "PASS" : "FAIL",
          `Waste (${(wasteE.value / 1e6).toFixed(2)}Mt) / Ore (${(oreE.value / 1e6).toFixed(2)}Mt) = ${expStrip.toFixed(2)}x vs reported ${stripE.value.toFixed(2)}x.`,
          [wasteE.ref, oreE.ref, stripE.ref],
          diff,
        );
      }

      // Proof 2: Gold Metallurgy = (Ore Milled tonnes × Head Grade g/t ÷ 31.1034768) × Au Recovery % = Payable Gold oz
      if (oreE && oreE.value > 0 && gradeGptE && gradeGptE.value > 0 && auRecE && auRecE.value > 0 && auRecE.value <= 1 && auOzE && auOzE.value > 0) {
        const expOz = ((oreE.value * gradeGptE.value) / GRAMS_PER_TROY_OZ) * auRecE.value;
        const diff = auOzE.value - expOz;
        const tol = Math.max(500, 0.025 * Math.abs(expOz)); // 2.5% payable factor allowance (99.5%-99.9% Au payability + rounding)
        pushCheck(
          "MIN_GOLD_METALLURGY_PROOF",
          `Gold Metallurgical Output Proof (Ore × Grade ÷ 31.1035 × Recovery) (${pc.label})`,
          expOz,
          auOzE.value,
          "VOLUME",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Implied Gold Output = ${(expOz / 1e3).toFixed(1)} koz vs reported ${(auOzE.value / 1e3).toFixed(1)} koz.`,
          [oreE.ref, gradeGptE.ref, auRecE.ref, auOzE.ref],
          diff,
        );
      }

      // Proof 3: Copper Metallurgy = (Ore Milled tonnes × Head Grade % × 2,204.6226 lbs/t) × Cu Recovery % = Payable Copper lbs
      if (oreE && oreE.value > 0 && gradePctE && gradePctE.value > 0 && cuRecE && cuRecE.value > 0 && cuRecE.value <= 1 && cuLbsE && cuLbsE.value > 0) {
        const expLbs = oreE.value * gradePctE.value * LBS_PER_METRIC_TONNE * cuRecE.value;
        const diff = cuLbsE.value - expLbs;
        const tol = Math.max(1e6, 0.04 * Math.abs(expLbs)); // 4% Cu smelter payability allowance (96.5% typical)
        pushCheck(
          "MIN_COPPER_METALLURGY_PROOF",
          `Copper Metallurgical Output Proof (Ore × Grade % × 2,204.62 × Recovery) (${pc.label})`,
          expLbs,
          cuLbsE.value,
          "VOLUME",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Implied Copper Output = ${(expLbs / 1e6).toFixed(1)}M lbs vs reported ${(cuLbsE.value / 1e6).toFixed(1)}M lbs.`,
          [oreE.ref, gradePctE.ref, cuRecE.ref, cuLbsE.ref],
          diff,
        );
      }

      // Proof 4: Metal Sales Revenue Proof (Payable Gold oz × Au Price + Payable Copper lbs × Cu Price + GEOs × Au Price)
      const revTarget = grossRevE ?? netRevE;
      if (revTarget && revTarget.value > 0) {
        const metalParts: Array<{ val: number; entries: CellNumericEntry[] }> = [];
        if (auOzE && auOzE.value > 0 && auPriceE) metalParts.push({ val: auOzE.value * auPriceE.value, entries: [auOzE, auPriceE] });
        if (cuLbsE && cuLbsE.value > 0 && cuPriceE) metalParts.push({ val: cuLbsE.value * cuPriceE.value, entries: [cuLbsE, cuPriceE] });
        if (!auOzE && geosE && geosE.value > 0 && auPriceE) metalParts.push({ val: geosE.value * auPriceE.value, entries: [geosE, auPriceE] });
        if (metalParts.length > 0) {
          const allPriceEntries = [...metalParts.map((p) => p.entries[1]!), revTarget];
          if (!hasCurrencyMismatch("Metal Revenue Proof", "CURRENCY", allPriceEntries)) {
            const expGross = metalParts.reduce((s, p) => s + p.val, 0);
            const tcOut = tcRcE ? Math.abs(tcRcE.value) : 0;
            const cands = grossRevE ? [expGross] : tcRcE ? [expGross - tcOut, expGross] : [expGross];
            let bestExp = cands[0]!;
            for (const c of cands) if (Math.abs(revTarget.value - c) < Math.abs(revTarget.value - bestExp)) bestExp = c;
            const diff = revTarget.value - bestExp;
            const tol = Math.max(localMoneyTol(revTarget), 0.015 * Math.abs(bestExp));
            pushCheck(
              "MIN_METAL_REV_PROOF",
              `Metal Revenue Proof (Payable Volume × Realized Price) (${pc.label})`,
              bestExp,
              revTarget.value,
              "CURRENCY",
              Math.abs(diff) <= tol ? "PASS" : "FAIL",
              `Implied Metal Revenue (${formatMiningMoney(bestExp, revTarget.ccy)}) vs reported ${formatMiningMoney(revTarget.value, revTarget.ccy)}.`,
              [...metalParts.flatMap((p) => p.entries.map((e) => e.ref)), revTarget.ref],
              diff,
              revTarget.ccy,
            );
          }
        }
      }

      // Proof 5: Gross Metal Revenue − TC/RC & Smelting/Royalty Deductions = Net Metal Revenue
      if (grossRevE && tcRcE && netRevE && netRevE.value > 0) {
        if (!hasCurrencyMismatch("Net Metal Revenue Bridge", "CURRENCY", [grossRevE, tcRcE, netRevE])) {
          const expNet = grossRevE.value - Math.abs(tcRcE.value);
          const diff = netRevE.value - expNet;
          const tol = localMoneyTol(grossRevE, tcRcE, netRevE);
          pushCheck(
            "MIN_NET_REV_BRIDGE_PROOF",
            `Net Metal Revenue Proof (Gross Sales − TC/RC Deductions) (${pc.label})`,
            expNet,
            netRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Gross (${formatMiningMoney(grossRevE.value, grossRevE.ccy)}) − TC/RC (${formatMiningMoney(Math.abs(tcRcE.value), tcRcE.ccy)}) = ${formatMiningMoney(expNet, netRevE.ccy)} vs Net ${formatMiningMoney(netRevE.value, netRevE.ccy)}.`,
            [grossRevE.ref, ...entryRefs(tcRcE), netRevE.ref],
            diff,
            netRevE.ccy,
          );
        }
      }

      // Proof 6: Royalty / Streaming Delivery Cost % of Spot
      if (streamCostE && auPriceE && auPriceE.value > 0 && streamPctE) {
        if (!hasCurrencyMismatch("Stream Delivery % of Spot", "PERCENT", [streamCostE, auPriceE])) {
          const expPct = Math.abs(streamCostE.value) / auPriceE.value;
          const diff = streamPctE.value - expPct;
          pushCheck(
            "MIN_STREAM_DELIVERY_PCT_PROOF",
            `Stream Delivery Cost % of Spot Proof (${pc.label})`,
            expPct,
            streamPctE.value,
            "PERCENT",
            Math.abs(diff) <= 0.005 ? "PASS" : "FAIL",
            `Delivery Cost (${ccySymbol(streamCostE.ccy)}${Math.abs(streamCostE.value).toFixed(2)}/oz) / Spot (${ccySymbol(auPriceE.ccy)}${auPriceE.value.toFixed(2)}/oz) = ${(expPct * 100).toFixed(2)}% vs reported ${(streamPctE.value * 100).toFixed(2)}%.`,
            [streamCostE.ref, auPriceE.ref, streamPctE.ref],
            diff,
            auPriceE.ccy,
          );
        }
      }

      // Proof 7 (RT95-07): WGC All-In Sustaining Cost (AISC / oz) Bridge — preserves negative by-product cash costs & sustaining capex credits!
      if (cashCostOzE && aiscE && (sustCapOzE || gaExplOzE)) {
        const aiscEntries = [cashCostOzE, aiscE, ...(sustCapOzE ? [sustCapOzE] : []), ...(gaExplOzE ? [gaExplOzE] : [])];
        if (!hasCurrencyMismatch("WGC AISC/oz Bridge", "UNIT_COST", aiscEntries)) {
          const expAisc = cashCostOzE.value + (sustCapOzE?.value ?? 0) + (gaExplOzE?.value ?? 0);
          const diff = aiscE.value - expAisc;
          const tol = Math.max(5, 0.01 * Math.abs(expAisc));
          pushCheck(
            "MIN_AISC_BRIDGE_PROOF",
            `WGC AISC/oz Bridge Proof (Cash Costs + Sustaining CapEx + G&A/Expl) (${pc.label})`,
            expAisc,
            aiscE.value,
            "UNIT_COST",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Implied AISC = ${ccySymbol(aiscE.ccy)}${expAisc.toFixed(2)}/oz vs reported ${ccySymbol(aiscE.ccy)}${aiscE.value.toFixed(2)}/oz.`,
            aiscEntries.map((e) => e.ref),
            diff,
            aiscE.ccy,
          );
        }
      }

      // Proof 8 (RT95-07): AISC Margin / oz = Realized Gold Price − AISC / oz (preserves signed polymetallic negative AISC!)
      if (auPriceE && aiscE && aiscMgnE) {
        if (!hasCurrencyMismatch("AISC Margin/oz Proof", "UNIT_COST", [auPriceE, aiscE, aiscMgnE])) {
          const expMgn = auPriceE.value - aiscE.value;
          const diff = aiscMgnE.value - expMgn;
          const tol = Math.max(3, 0.01 * Math.abs(auPriceE.value));
          pushCheck(
            "MIN_AISC_MARGIN_PROOF",
            `AISC Margin/oz Proof (Realized Gold Price − AISC) (${pc.label})`,
            expMgn,
            aiscMgnE.value,
            "UNIT_COST",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Realized (${ccySymbol(auPriceE.ccy)}${auPriceE.value.toFixed(2)}) − AISC (${ccySymbol(aiscE.ccy)}${aiscE.value.toFixed(2)}) = ${ccySymbol(aiscMgnE.ccy)}${expMgn.toFixed(2)}/oz vs reported ${ccySymbol(aiscMgnE.ccy)}${aiscMgnE.value.toFixed(2)}/oz.`,
            [auPriceE.ref, aiscE.ref, aiscMgnE.ref],
            diff,
            aiscMgnE.ccy,
          );
        }
      }

      // Proof 9 (RT95-07): Sustaining CapEx / oz Reconciliation (preserves signed sustaining capex credits!)
      if (sustCapE && auOzE && auOzE.value > 0 && sustCapOzE) {
        if (!hasCurrencyMismatch("Sustaining CapEx/oz Proof", "UNIT_COST", [sustCapE, sustCapOzE])) {
          const expPerOz = (totCapE && totCapE.value < 0 ? -sustCapE.value : sustCapE.value) / auOzE.value;
          const diff = sustCapOzE.value - expPerOz;
          const tol = Math.max(5, 0.02 * Math.abs(expPerOz));
          pushCheck(
            "MIN_SUST_CAPEX_PER_OZ_PROOF",
            `Sustaining CapEx/oz Proof (Sustaining CapEx ÷ Payable oz) (${pc.label})`,
            expPerOz,
            sustCapOzE.value,
            "UNIT_COST",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sustaining CapEx (${formatMiningMoney(sustCapE.value, sustCapE.ccy)}) / ${(auOzE.value / 1e3).toFixed(1)} koz = ${ccySymbol(sustCapOzE.ccy)}${expPerOz.toFixed(2)}/oz vs reported ${ccySymbol(sustCapOzE.ccy)}${sustCapOzE.value.toFixed(2)}/oz.`,
            [...entryRefs(sustCapE), auOzE.ref, sustCapOzE.ref],
            diff,
            sustCapOzE.ccy,
          );
        }
      }

      // Proof 10: EBITDA Bridge (Net Revenue − Operating Costs = EBITDA)
      const effRev = netRevE ?? grossRevE;
      if (effRev && effRev.value > 0 && opCostE && !hasOpErr && ebitdaE) {
        if (!hasCurrencyMismatch("EBITDA Bridge Proof", "CURRENCY", [effRev, opCostE, ebitdaE])) {
          const expEb = effRev.value - Math.abs(opCostE.value);
          const diff = ebitdaE.value - expEb;
          const tol = localMoneyTol(effRev, opCostE, ebitdaE);
          pushCheck(
            "MIN_EBITDA_BRIDGE_PROOF",
            `EBITDA Bridge Proof (Net Revenue − Operating Costs) (${pc.label})`,
            expEb,
            ebitdaE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Revenue (${formatMiningMoney(effRev.value, effRev.ccy)}) − Operating Costs (${formatMiningMoney(Math.abs(opCostE.value), opCostE.ccy)}) = ${formatMiningMoney(expEb, ebitdaE.ccy)} vs EBITDA ${formatMiningMoney(ebitdaE.value, ebitdaE.ccy)}.`,
            [effRev.ref, ...entryRefs(opCostE), ebitdaE.ref],
            diff,
            ebitdaE.ccy,
          );
        }
      }

      // Proof 11: EBITDA Margin %
      if (ebitdaE && effRev && effRev.value > 0 && ebitdaMgnE) {
        if (!hasCurrencyMismatch("EBITDA Margin %", "PERCENT", [ebitdaE, effRev])) {
          const expMgn = ebitdaE.value / effRev.value;
          const diff = ebitdaMgnE.value - expMgn;
          pushCheck(
            "MIN_EBITDA_MARGIN_PROOF",
            `EBITDA Margin Proof (EBITDA ÷ Net Revenue) (${pc.label})`,
            expMgn,
            ebitdaMgnE.value,
            "PERCENT",
            Math.abs(diff) <= 0.004 ? "PASS" : "FAIL",
            `EBITDA / Revenue = ${(expMgn * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, effRev.ref, ebitdaMgnE.ref],
            diff,
            effRev.ccy,
          );
        }
      }

      // Proof 12: Operating Income (EBIT) Bridge = EBITDA − DD&A
      if (ebitdaE && ddaE && ebitE) {
        if (!hasCurrencyMismatch("EBIT Bridge Proof", "CURRENCY", [ebitdaE, ddaE, ebitE])) {
          const expEbit = ebitdaE.value - Math.abs(ddaE.value);
          const diff = ebitE.value - expEbit;
          const tol = localMoneyTol(ebitdaE, ddaE, ebitE);
          pushCheck(
            "MIN_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (EBITDA − DD&A) (${pc.label})`,
            expEbit,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `EBITDA (${formatMiningMoney(ebitdaE.value, ebitdaE.ccy)}) − DD&A (${formatMiningMoney(Math.abs(ddaE.value), ddaE.ccy)}) = ${formatMiningMoney(expEbit, ebitE.ccy)} vs EBIT ${formatMiningMoney(ebitE.value, ebitE.ccy)}.`,
            [ebitdaE.ref, ddaE.ref, ebitE.ref],
            diff,
            ebitE.ccy,
          );
        }
      }

      // Proof 13 (RT95-07): CapEx Split (Sustaining + Growth/Development = Total CapEx — preserves signed credits!)
      if (sustCapE && growthCapE && totCapE && !hasCapErr) {
        if (!hasCurrencyMismatch("CapEx Split Proof", "CURRENCY", [sustCapE, growthCapE, totCapE])) {
          const expCap = sustCapE.value + growthCapE.value;
          const actCap = totCapE.value;
          const diff = actCap - expCap;
          const tol = localMoneyTol(sustCapE, growthCapE, totCapE);
          pushCheck(
            "MIN_CAPEX_MIX_PROOF",
            `CapEx Split Proof (Sustaining + Growth CapEx) (${pc.label})`,
            expCap,
            actCap,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sustaining (${formatMiningMoney(sustCapE.value, sustCapE.ccy)}) + Growth (${formatMiningMoney(growthCapE.value, growthCapE.ccy)}) = ${formatMiningMoney(expCap, totCapE.ccy)} vs Total CapEx ${formatMiningMoney(actCap, totCapE.ccy)}.`,
            [...entryRefs(sustCapE), ...entryRefs(growthCapE), totCapE.ref],
            diff,
            totCapE.ccy,
          );
        }
      }

      // Proof 14: Free Cash Flow Bridge (OCF − Total CapEx = FCF)
      if (ocfE && totCapE && fcfE) {
        if (!hasCurrencyMismatch("FCF Bridge Proof", "CURRENCY", [ocfE, totCapE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(totCapE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, totCapE, fcfE);
          pushCheck(
            "MIN_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − Total CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatMiningMoney(ocfE.value, ocfE.ccy)}) − CapEx (${formatMiningMoney(Math.abs(totCapE.value), totCapE.ccy)}) = ${formatMiningMoney(expFcf, fcfE.ccy)} vs FCF ${formatMiningMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, totCapE.ref, fcfE.ref],
            diff,
            fcfE.ccy,
          );
        }
      }

      // Proof 15: Net Debt Proof (Total Debt − Cash)
      if (debtE && !hasDebtErr && debtE.value >= 0 && cashE && cashE.value >= 0 && netDebtE) {
        if (!hasCurrencyMismatch("Net Debt Proof", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "MIN_NET_DEBT_PROOF",
            `Net Debt Proof (Total Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Debt (${formatMiningMoney(debtE.value, debtE.ccy)}) − Cash (${formatMiningMoney(cashE.value, cashE.ccy)}) = ${formatMiningMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatMiningMoney(netDebtE.value, netDebtE.ccy)}.`,
            [...entryRefs(debtE), cashE.ref, netDebtE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }

      // Proof 16: Net Leverage Proof (Net Debt ÷ Annualized EBITDA)
      if (netDebtE && ebitdaE && ebitdaE.value > 0 && netLevE) {
        if (!hasCurrencyMismatch("Net Leverage Proof", "MULTIPLE", [netDebtE, ebitdaE])) {
          const expLev = netDebtE.value / (ebitdaE.value * annFactor);
          const diff = netLevE.value - expLev;
          pushCheck(
            "MIN_NET_LEVERAGE_PROOF",
            `Net Leverage Proof (Net Debt ÷ Annualized EBITDA) (${pc.label})`,
            expLev,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= Math.max(0.06, 0.02 * Math.abs(expLev)) ? "PASS" : "FAIL",
            `Net Debt / Annualized EBITDA = ${expLev.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [netDebtE.ref, ebitdaE.ref, netLevE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }

      // Proof 17: Proven & Probable Mineral Reserves Rollforward (Beg + Additions − Depletion = Ending Reserves)
      if (begResE && endResE && (addResE || depResE)) {
        const expEnd = begResE.value + (addResE ? addResE.value : 0) - (depResE ? Math.abs(depResE.value) : 0);
        const diff = endResE.value - expEnd;
        const tol = Math.max(10_000, 0.01 * Math.abs(expEnd));
        pushCheck(
          "MIN_RESERVES_ROLLFORWARD",
          `P&P Mineral Reserves Rollforward Proof (${pc.label})`,
          expEnd,
          endResE.value,
          "VOLUME",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Beg (${(begResE.value / 1e6).toFixed(2)} Moz) + Add (${((addResE?.value ?? 0) / 1e6).toFixed(2)} Moz) − Depl (${(Math.abs(depResE?.value ?? 0) / 1e6).toFixed(2)} Moz) = ${(expEnd / 1e6).toFixed(2)} Moz vs End ${(endResE.value / 1e6).toFixed(2)} Moz.`,
          [begResE.ref, ...(addResE ? entryRefs(addResE) : []), ...(depResE ? entryRefs(depResE) : []), endResE.ref],
          diff,
        );
      }

      // Proof 18: Reserve Life Index (RLI = Ending P&P Reserves ÷ Annualized Payable Production)
      const annProdOz = auOzE && auOzE.value > 0 ? auOzE.value * annFactor : geosE && geosE.value > 0 ? geosE.value * annFactor : undefined;
      if (endResE && endResE.value > 0 && annProdOz && annProdOz > 0 && rliE) {
        const expRli = endResE.value / annProdOz;
        const diff = rliE.value - expRli;
        pushCheck(
          "MIN_RESERVE_LIFE_PROOF",
          `Reserve Life Index (RLI = P&P Reserves ÷ Annual Output) (${pc.label})`,
          expRli,
          rliE.value,
          "YEARS",
          Math.abs(diff) <= Math.max(0.3, 0.025 * Math.abs(expRli)) ? "PASS" : "FAIL",
          `Reserves (${(endResE.value / 1e6).toFixed(2)} Moz) / Annual Output (${(annProdOz / 1e6).toFixed(2)} Moz/yr) = ${expRli.toFixed(1)} yrs vs reported ${rliE.value.toFixed(1)} yrs.`,
          [endResE.ref, (auOzE ?? geosE)!.ref, rliE.ref],
          diff,
        );
      }

      // 5 Peer-Tiered AMBER Watches (RT95-09: USD-only $1,650/oz AISC watch; RT95-20: suppress watches when prerequisite bridge failed!)
      if (aiscE && aiscE.ccy === "USD" && aiscE.value > 1650 && !periodFailedKeys.has("MIN_AISC_BRIDGE_PROOF")) {
        pushCheck("MIN_AISC_WATCH", `Elevated Gold AISC Watch (${pc.label})`, "<= $1,650/oz", aiscE.value, "UNIT_COST", "WARNING", `AISC (${ccySymbol(aiscE.ccy)}${aiscE.value.toFixed(0)}/oz) exceeds $1,650/oz 75th-percentile global gold cost curve watch.`, [aiscE.ref], undefined, aiscE.ccy);
      }
      const watchRecE = auRecE ?? cuRecE;
      if (watchRecE && watchRecE.value > 0 && watchRecE.value < 0.8 && !periodFailedKeys.has("MIN_RECOVERY_DOMAIN_ERR")) {
        pushCheck("MIN_RECOVERY_WATCH", `Low Metallurgical Recovery Watch (${pc.label})`, ">= 80.0%", watchRecE.value, "PERCENT", "WARNING", `Metallurgical recovery (${(watchRecE.value * 100).toFixed(1)}%) is below 80.0% plant efficiency benchmark.`, [watchRecE.ref]);
      }
      const effEbitdaMgn = ebitdaMgnE?.value ?? (ebitdaE && effRev && effRev.value > 0 ? ebitdaE.value / effRev.value : undefined);
      const ebitdaFloor = subSector === "ROYALTY_STREAM" ? 0.75 : 0.35;
      if (effEbitdaMgn !== undefined && effEbitdaMgn < ebitdaFloor && !periodFailedKeys.has("MIN_EBITDA_MARGIN_PROOF") && !periodFailedKeys.has("MIN_EBITDA_BRIDGE_PROOF")) {
        pushCheck("MIN_EBITDA_MARGIN_WATCH", `Mining EBITDA Margin Watch (${subSector}, ${pc.label})`, `>= ${(ebitdaFloor * 100).toFixed(0)}%`, effEbitdaMgn, "PERCENT", "WARNING", `EBITDA Margin (${(effEbitdaMgn * 100).toFixed(1)}%) is below ${(ebitdaFloor * 100).toFixed(0)}% ${subSector} institutional peer floor.`, [...(ebitdaMgnE ? [ebitdaMgnE.ref] : []), ...(ebitdaE ? [ebitdaE.ref] : [])]);
      }
      const effNetLev = netLevE?.value ?? (netDebtE && ebitdaE && ebitdaE.value > 0 ? netDebtE.value / (ebitdaE.value * annFactor) : undefined);
      if (effNetLev !== undefined && effNetLev > 2.5 && !periodFailedKeys.has("MIN_NET_LEVERAGE_PROOF") && !periodFailedKeys.has("MIN_NET_DEBT_PROOF") && !periodFailedKeys.has("MIN_EBITDA_BRIDGE_PROOF")) {
        pushCheck("MIN_NET_LEVERAGE_WATCH", `Mining Net Leverage Watch (${pc.label})`, "<= 2.50x", effNetLev, "MULTIPLE", "WARNING", `Net Debt / EBITDA (${effNetLev.toFixed(2)}x) exceeds 2.50x cyclical commodity credit ceiling.`, [...(netLevE ? [netLevE.ref] : []), ...(netDebtE ? [netDebtE.ref] : [])]);
      }
      const effRli = rliE?.value ?? (endResE && annProdOz && annProdOz > 0 ? endResE.value / annProdOz : undefined);
      if (effRli !== undefined && effRli < 8.0 && !periodFailedKeys.has("MIN_RESERVE_LIFE_PROOF") && !periodFailedKeys.has("MIN_RESERVES_ROLLFORWARD")) {
        pushCheck("MIN_RESERVE_LIFE_WATCH", `Reserve Depletion Cliff Watch (${pc.label})`, ">= 8.0 yrs", effRli, "YEARS", "WARNING", `Reserve Life Index (${effRli.toFixed(1)} yrs) is under 8.0 years — elevated mine replacement capex risk.`, [...(rliE ? [rliE.ref] : []), ...(endResE ? [endResE.ref] : [])]);
      }

      const schedItem: MiningPeriodSchedule = {
        sheet: sheet.name,
        period: pc.label,
        currency: periodCcy,
        monthsInPeriod: pc.monthsInPeriod,
        moneyTol,
        subSector,
        oreMilledTonnes: oreE?.value,
        wasteMinedTonnes: wasteE?.value,
        stripRatioX: stripE?.value,
        headGradeGpt: gradeGptE?.value,
        headGradePct: gradePctE?.value,
        recoveryRatePct: (auRecE ?? cuRecE)?.value,
        payableGoldOz: auOzE?.value,
        realizedGoldPricePerOz: auPriceE?.value,
        payableCopperLbs: cuLbsE?.value,
        realizedCopperPricePerLb: cuPriceE?.value,
        grossMetalRevenue: grossRevE?.value,
        tcRcDeductions: tcRcE?.value,
        netRevenue: netRevE?.value,
        geosSold: geosE?.value,
        streamDeliveryCostPerOz: streamCostE?.value,
        streamDeliveryPctSpot: streamPctE?.value,
        cashCostPerOz: cashCostOzE?.value,
        sustainingCapexPerOz: sustCapOzE?.value,
        gaExplPerOz: gaExplOzE?.value,
        aiscPerOz: aiscE?.value,
        aiscMarginPerOz: aiscMgnE?.value,
        cashCostPerLbCu: cashCostCuE?.value,
        operatingCosts: opCostE?.value,
        ebitda: ebitdaE?.value,
        ebitdaMarginPct: ebitdaMgnE?.value,
        ddaExpense: ddaE?.value,
        ebit: ebitE?.value,
        sustainingCapex: sustCapE?.value,
        growthCapex: growthCapE?.value,
        totalCapex: totCapE?.value,
        ocf: ocfE?.value,
        fcf: fcfE?.value,
        totalDebt: debtE?.value,
        cashEquiv: cashE?.value,
        netDebt: netDebtE?.value,
        netLeverageX: netLevE?.value,
        begReservesOz: begResE?.value,
        reserveAdditionsOz: addResE?.value,
        reserveDepletionOz: depResE?.value,
        endReservesOz: endResE?.value,
        reserveLifeYears: rliE?.value,
      };
      sheetSchedules.push({ ...schedItem, _begResRef: begResE?.ref, _endResRef: endResE?.ref });
      allSchedule.push(schedItem);
    }

    // Proof 19: Cross-Period P&P Mineral Reserves Carryforward (Prior Ending Reserves === Current Beginning Reserves)
    for (let i = 1; i < sheetSchedules.length; i++) {
      const prev = sheetSchedules[i - 1]!;
      const cur = sheetSchedules[i]!;
      if (prev.endReservesOz !== undefined && cur.begReservesOz !== undefined) {
        const diff = cur.begReservesOz - prev.endReservesOz;
        const tol = Math.max(5_000, 0.005 * Math.abs(prev.endReservesOz));
        checkSeq++;
        allChecks.push({
          id: `MIN-${checkSeq}`,
          sheet: sheet.name,
          period: cur.period,
          accountKey: "MIN_RESERVES_CARRYFORWARD",
          label: `P&P Mineral Reserves Carryforward (${prev.period} End → ${cur.period} Beg)`,
          expected: prev.endReservesOz,
          actual: cur.begReservesOz,
          variance: diff,
          unit: "VOLUME",
          currency: cur.currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Prior End Reserves (${(prev.endReservesOz / 1e6).toFixed(2)} Moz) vs Current Beg Reserves (${(cur.begReservesOz / 1e6).toFixed(2)} Moz).`,
          refs: [...(prev._endResRef ? [prev._endResRef] : []), ...(cur._begResRef ? [cur._begResRef] : [])],
        });
      }
    }
  }

  if (detectedSheets.length === 0 || allSchedule.length === 0 || allChecks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "NOT_DETECTED",
      detectedSheets: [],
      schedule: [],
      checks: [],
      metrics: emptyMetrics,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  const passCount = allChecks.filter((c) => c.status === "PASS").length;
  const warningCount = allChecks.filter((c) => c.status === "WARNING").length;
  const failCount = allChecks.filter((c) => c.status === "FAIL").length;
  const overallStatus = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const latest = allSchedule[allSchedule.length - 1]!;
  const latestNetRev = latest.netRevenue ?? latest.grossMetalRevenue;
  const latestEbitdaMarginPct =
    latest.ebitdaMarginPct ?? (latest.ebitda !== undefined && latestNetRev && latestNetRev > 0 ? latest.ebitda / latestNetRev : undefined);
  const latestAiscMarginPerOz =
    latest.aiscMarginPerOz ?? (latest.realizedGoldPricePerOz !== undefined && latest.aiscPerOz !== undefined ? latest.realizedGoldPricePerOz - latest.aiscPerOz : undefined);
  // RT95-10: Annualize latest interim EBITDA when computing fallback latestNetLeverageX!
  const latestAnnFactor = latest.monthsInPeriod > 0 && latest.monthsInPeriod < 12 ? 12 / latest.monthsInPeriod : 1;
  const latestNetLeverageX =
    latest.netLeverageX ?? (latest.netDebt !== undefined && latest.ebitda && latest.ebitda > 0 ? latest.netDebt / (latest.ebitda * latestAnnFactor) : undefined);

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    detectedSheets,
    schedule: allSchedule,
    checks: allChecks,
    metrics: {
      periodsAnalyzed: allSchedule.length,
      sheetsDetected: detectedSheets.length,
      latestPeriod: latest.period,
      latestCurrency: latest.currency,
      latestSubSector: latest.subSector,
      latestPayableGoldOz: latest.payableGoldOz ?? latest.geosSold,
      latestPayableCopperLbs: latest.payableCopperLbs,
      latestRealizedGoldPrice: latest.realizedGoldPricePerOz,
      latestAiscPerOz: latest.aiscPerOz,
      latestAiscMarginPerOz,
      latestNetRevenue: latestNetRev,
      latestEbitda: latest.ebitda,
      latestEbitdaMarginPct,
      latestFcf: latest.fcf,
      latestNetDebt: latest.netDebt,
      latestNetLeverageX,
      latestReserveLifeYears: latest.reserveLifeYears,
    },
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function buildMiningMetalsRoyaltiesAuditMemoMarkdown(report: MiningAuditReport): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Institutional Metals, Mining, Gold/Copper & Royalty/Streaming Audit Memo");
  lines.push("");
  lines.push(`- **Source:** \`${report.sourceName}\``);
  lines.push(`- **Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(`- **Sheets Detected:** ${report.detectedSheets.join(", ") || "None"} (${report.metrics.periodsAnalyzed} periods)`);
  const ccy = report.metrics.latestCurrency || "USD";
  if (report.metrics.latestNetRevenue !== undefined || report.metrics.latestAiscPerOz !== undefined) {
    lines.push(
      `- **Latest Period (${report.metrics.latestPeriod ?? "Latest"} · ${report.metrics.latestSubSector ?? "MINING"} · ${ccy}):**` +
        (report.metrics.latestNetRevenue !== undefined ? ` Revenue ${formatMiningMoney(report.metrics.latestNetRevenue, ccy)}` : "") +
        (report.metrics.latestAiscPerOz !== undefined ? ` · AISC ${ccySymbol(ccy)}${report.metrics.latestAiscPerOz.toFixed(0)}/oz` : "") +
        (report.metrics.latestEbitdaMarginPct !== undefined ? ` · EBITDA Margin ${(report.metrics.latestEbitdaMarginPct * 100).toFixed(1)}%` : "") +
        (report.metrics.latestReserveLifeYears !== undefined ? ` · RLI ${report.metrics.latestReserveLifeYears.toFixed(1)} yrs` : ""),
    );
  }
  lines.push("");
  if (report.checks.length > 0) {
    lines.push("## Mining, Metallurgy, AISC & Reserves Proofs");
    lines.push("| ID | Period | Check | Status | Detail |");
    lines.push("| --- | --- | --- | --- | --- |");
    for (const c of report.checks) {
      lines.push(`| ${c.id} | ${c.period} | ${c.label} | **${c.status}** | ${c.detail.replace(/\|/g, "\\|")} |`);
    }
    lines.push("");
  }
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload institutional metals, mining & royalty engine)._`);
  return lines.join("\n");
}

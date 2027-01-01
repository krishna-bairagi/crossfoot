/**
 * Crossfoot v19.7.0 — 72nd Enterprise Super-Engine (2,070 Canonical Functions!!):
 * Institutional LNG-Liquefaction, FSRU Regasification & Energy-Export Terminal Project-Finance Engine.
 *
 * Audits commercial LNG liquefaction terminals & FSRUs (Cheniere Sabine Pass / Corpus Christi, Venture Global
 * Plaquemines / CP2, Sempra Port Arthur, NextDecade Rio Grande LNG, QatarEnergy North Field, Excelerate FSRU) across:
 *   - Train Throughput & Availability Physics: Annual LNG Export Volume (MTPA) = Nameplate Capacity (MTPA) × Plant Availability / Utilization (%) (LNG-01A)
 *   - Plant Availability / Reliability Floor (>= 90.0% / Reliability Distress < 80.0% · LNG-01B)
 *   - EPC CapEx Stack Bridge: Total Project CapEx = EPC LSTK CapEx + Pipeline & Marine Jetty CapEx + Owner's Cost / IDC & Contingency (LNG-02A)
 *   - Unit Liquefaction CapEx ($/tpa) = Total Project CapEx / (Nameplate MTPA × 1,000,000) (<= $1,400/tpa / Cost Overrun > $1,850/tpa · LNG-02C)
 *   - Funding Stack & Sources/Uses Tie: Project Debt + Sponsor Equity + Commissioning / Pre-Completion Cash = Total Funding = Total CapEx (LNG-02B / LNG-02D)
 *   - Fixed Liquefaction Toll Revenue Bridge: Contracted SPA MTPA × 51.7M MMBtu/MTPA × Fixed Liquefaction Fee ($/MMBtu) = Fixed Toll Revenue (LNG-03A) & CFADS = Terminal Revenue − O&M (LNG-03B)
 *   - Long-Term SPA Take-or-Pay Coverage (>= 80.0% of Nameplate / Merchant Breach < 65.0% · LNG-04), SPA WALT (>= 15.0 yrs / < 10.0 yrs FAIL · LNG-04B) & IG Offtaker Share (>= 75.0% / < 55.0% FAIL · LNG-04C)
 *   - Project Debt Coverage: DSCR = CFADS / Annual Debt Service (>= 1.40x / < 1.15x FAIL · LNG-05A / LNG-05) & LLCR (>= 1.50x / < 1.20x FAIL · LNG-05B)
 *   - SPA Buyer Schedule MTPA Tie (LNG-06A), Single-Buyer Concentration (<= 35.0% / Hard Cap > 50.0% · LNG-06B) & Share Sum <= 100.5% (LNG-06C)
 *   - Fail-Closed Formula Error Gate (LNG-ERR) & Non-Negative Bounds Guard (LNG-NEG)
 */

import { detectRowScaleOverride, parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export interface LngLiquefactionCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
  page?: number;
}

export type LngLiquefactionCheckKind =
  | "LNG_CAPACITY_PHYSICS"
  | "LNG_CAPEX_FUNDING"
  | "LNG_TOLL_CFADS"
  | "LNG_SPA_CREDIT"
  | "LNG_DSCR_LLCR"
  | "LNG_BUYER_SCHEDULE"
  | "LNG_FORMULA_INTEGRITY";

export interface LngLiquefactionAuditOptions {
  /** Dollar materiality tolerance for monetary tie-outs (default $1). */
  materialityDollars?: number;
  /** Minimum liquefaction train availability % (default 90.0%; hard breach < 80.0%). */
  minAvailabilityPct?: number;
  /** Maximum unit liquefaction CapEx in $/tpa (default $1,400/tpa; hard overrun > $1,850/tpa). */
  maxCapexPerTpa?: number;
  /** Minimum contracted long-term SPA share % of nameplate (default 80.0%; hard merchant breach < 65.0%). */
  minSpaCoveragePct?: number;
  /** Minimum SPA weighted-average remaining term in years (default 15.0 yrs; hard breach < 10.0 yrs). */
  minSpaWaltYears?: number;
  /** Minimum Investment-Grade (IG) buyer share % (default 75.0%; hard breach < 55.0%). */
  minIgBuyerSharePct?: number;
  /** Minimum project DSCR (default 1.40x; hard default breach < 1.15x). */
  minProjectDscrX?: number;
  /** Maximum single SPA buyer concentration % (default 35.0%; hard cap > 50.0%). */
  maxSingleBuyerPct?: number;
  /** Explicit ISO-4217 currency override. */
  currency?: string;
}

export interface LngLiquefactionCheck {
  id: string;
  kind: LngLiquefactionCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "MTPA" | "PER_TPA" | "PER_MMBTU" | "COUNT";
  detail: string;
  refs: LngLiquefactionCellRef[];
}

export interface LngSpaBuyer {
  buyerName: string;
  buyerGroup?: string;
  creditRating?: string;
  contractedMtpa?: number;
  annualTollRevenue?: number;
  portfolioSharePct?: number;
  _singleBareOneShare?: boolean;
  contractTermYrs?: number;
  tableIdx?: number;
  refs: LngLiquefactionCellRef[];
}

export interface LngLiquefactionMetrics {
  trainCount?: number;
  nameplateCapacityMtpa?: number;
  plantAvailabilityPct?: number;
  annualLngExportMtpa?: number;
  epcLstkCapex?: number;
  pipelineMarineCapex?: number;
  ownersIdcCapex?: number;
  totalProjectCapex?: number;
  unitCapexPerTpa?: number;
  projectDebtDrawn?: number;
  sponsorEquity?: number;
  commissioningCash?: number;
  totalFundingSources?: number;
  contractedSpaMtpa?: number;
  fixedLiquefactionFeePerMmbtu?: number;
  fixedTollRevenue?: number;
  totalTerminalRevenue?: number;
  annualOmExpense?: number;
  projectCfads?: number;
  contractedSpaCoveragePct?: number;
  spaWaltYears?: number;
  igOfftakerSharePct?: number;
  annualDebtService?: number;
  projectDscrX?: number;
  projectLlcrX?: number;
  buyerCount: number;
  scheduleSumMtpa?: number;
  scheduleSumRevenue?: number;
  maxBuyerSharePct?: number;
  lngScore: number;
  lngGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface LngLiquefactionReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LngLiquefactionMetrics;
  buyers: LngSpaBuyer[];
  checks: LngLiquefactionCheck[];
  warnings: string[];
}

interface MetricPoint {
  value: number;
  ref: LngLiquefactionCellRef;
  rawText?: string;
  numFmt?: string;
  isPctFormatted?: boolean;
  isBpsLabeled?: boolean;
  isMonthsLabeled?: boolean;
  mtpaMultiplier?: number;
  hasExplicitScale?: boolean;
}

const EXCEL_ERROR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|FIELD!|CONNECT!|BLOCKED!|UNKNOWN!)$/i;
const MMBTU_PER_MTPA = 51_700_000; // Institutional LNG standard: 1 MTPA LNG ≈ 51.7 million MMBtu/yr

const CURRENCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  KRW: "₩",
  CHF: "CHF ",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  HKD: "HK$",
  SGD: "S$",
  INR: "₹",
  CNY: "CN¥",
  BRL: "R$",
  MXN: "MX$",
  SEK: "SEK ",
  NOK: "NOK ",
  DKK: "DKK ",
  ZAR: "ZAR ",
  TWD: "NT$",
  PLN: "PLN ",
  AED: "AED ",
  SAR: "SAR ",
};

const DIMENSIONLESS_KEYS = new Set<string>([
  "trainCount",
  "nameplateCapacityMtpa",
  "plantAvailabilityPct",
  "annualLngExportMtpa",
  "unitCapexPerTpa",
  "contractedSpaMtpa",
  "fixedLiquefactionFeePerMmbtu",
  "contractedSpaCoveragePct",
  "spaWaltYears",
  "igOfftakerSharePct",
  "projectDscrX",
  "projectLlcrX",
]);

const PCT_KEYS = new Set<string>([
  "plantAvailabilityPct",
  "contractedSpaCoveragePct",
  "igOfftakerSharePct",
]);

const SCALE_CCY_PREFIX =
  "(?:(?:us|ca|au|nz|nt|hk|sg|mx|cn|jp|c|a|s|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|rmb|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)";

const SCALE_BILLIONS_RE = new RegExp(
  `\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:billions?|bn?)(?:\\s*[,;/][^)]*)?\\s*\\)|\\bin\\s+billions?\\b`,
  "i",
);
const SCALE_MILLIONS_RE = new RegExp(
  `\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:millions?|mm|m)(?:\\s*[,;/][^)]*)?\\s*\\)|\\bin\\s+millions?\\b`,
  "i",
);
const SCALE_THOUSANDS_RE = new RegExp(
  `\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:thousands?|'?000'?s?|k)(?:\\s*[,;/][^)]*)?\\s*\\)|\\bin\\s+thousands?\\b`,
  "i",
);
const ROW_BILLIONS_RE = new RegExp(`\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:billions?|bn?)(?:\\s*[,;/][^)]*)?\\s*\\)`, "i");
const ROW_MILLIONS_RE = new RegExp(`\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:millions?|mm|m)(?:\\s*[,;/][^)]*)?\\s*\\)`, "i");
const ROW_THOUSANDS_RE = new RegExp(`\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:thousands?|'?000'?s?|k)(?:\\s*[,;/][^)]*)?\\s*\\)`, "i");
const ROW_BARE_CCY_RE = new RegExp(`\\(\\s*${SCALE_CCY_PREFIX}(?:\\s*[,;/][^)]*)?\\s*\\)`, "i");

function sanitizeText(v: unknown, maxLen = 200): string {
  return String(v ?? "")
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, maxLen);
}

function escapeMd(s: string): string {
  return sanitizeText(s, 300)
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]");
}

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const rem = (c - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out || "A";
}

function formatMoney(v: number, ccy: string): string {
  const sym = CURRENCY_SYMBOLS[ccy] ?? `${ccy} `;
  const neg = v < 0;
  const abs = Math.abs(v);
  let body: string;
  if (abs >= 1e9) body = `${(abs / 1e9).toFixed(2)}B`;
  else if (abs >= 1e6) body = `${(abs / 1e6).toFixed(2)}M`;
  else if (abs >= 1e3) body = `${(abs / 1e3).toFixed(1)}K`;
  else body = ccy === "JPY" || ccy === "KRW" ? `${Math.round(abs)}` : abs.toFixed(2);
  return neg ? `-${sym}${body}` : `${sym}${body}`;
}

function formatVal(v: number | undefined, unit: LngLiquefactionCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = CURRENCY_SYMBOLS[ccy] ?? `${ccy} `;
  if (unit === "MONEY") return formatMoney(v, ccy);
  if (unit === "PCT") return `${v.toFixed(2)}%`;
  if (unit === "MULTIPLE") return `${v.toFixed(2)}x`;
  if (unit === "YEARS") return `${v.toFixed(2)} yrs`;
  if (unit === "MTPA") return `${v.toFixed(2)} MTPA`;
  if (unit === "PER_TPA") return `${sym}${Math.round(v).toLocaleString("en-US")}/tpa`;
  if (unit === "PER_MMBTU") return `${sym}${v.toFixed(2)}/MMBtu`;
  return Math.round(v).toLocaleString("en-US");
}

function detectCurrency(text: string, override?: string): string {
  if (override && CURRENCY_SYMBOLS[override.toUpperCase()]) return override.toUpperCase();
  const s = text.slice(0, 4000);
  const lead = s.match(/\(\s*(?:in\s+)?(USD|EUR|GBP|CAD|AUD|NZD|CHF|JPY|KRW|CNY|INR|SGD|HKD|BRL|MXN|SEK|NOK|DKK|ZAR|TWD|PLN|AED|SAR)\b/i);
  if (lead) return lead[1]!.toUpperCase();
  const patterns: Array<[RegExp, string]> = [
    [/\bCAD\b|\bC\$|\bCA\$/i, "CAD"],
    [/\bAUD\b|\bA\$|\bAU\$/i, "AUD"],
    [/\bNZD\b|\bNZ\$/i, "NZD"],
    [/\bSGD\b|\bS\$|\bSG\$/i, "SGD"],
    [/\bHKD\b|\bHK\$/i, "HKD"],
    [/\bEUR\b|€/, "EUR"],
    [/\bGBP\b|£/, "GBP"],
    [/\bCHF\b/, "CHF"],
    [/\bJPY\b|¥/, "JPY"],
    [/\bKRW\b|₩/, "KRW"],
    [/\bINR\b|₹/, "INR"],
    [/\bCNY\b|\bRMB\b/, "CNY"],
    [/\bBRL\b|\bR\$/, "BRL"],
    [/\bMXN\b|\bMX\$/, "MXN"],
    [/\bUSD\b|\bUS\$|\$/, "USD"],
  ];
  for (const [re, code] of patterns) {
    if (re.test(s)) return code;
  }
  return "USD";
}

function detectSheetScale(text: string): bigint {
  if (SCALE_BILLIONS_RE.test(text)) return 1_000_000_000n;
  if (SCALE_MILLIONS_RE.test(text)) return 1_000_000n;
  if (SCALE_THOUSANDS_RE.test(text)) return 1_000n;
  return 1n;
}

function detectRowExplicitMonetaryScale(label: string): bigint | undefined {
  if (ROW_BILLIONS_RE.test(label)) return 1_000_000_000n;
  if (ROW_MILLIONS_RE.test(label)) return 1_000_000n;
  if (ROW_THOUSANDS_RE.test(label)) return 1_000n;
  if (ROW_BARE_CCY_RE.test(label)) return 1n;
  return undefined;
}

function detectMtpaMultiplier(label: string): number {
  const s = label.toLowerCase();
  if (/\b(?:bcf\s*\/\s*d|bcfd)\b/.test(s)) return 1 / 0.1315; // 1 Bcf/d ≈ 7.60 MTPA
  if (/\b(?:ktpa|000s?\s*tpa|k\s*tpa)\b/.test(s)) return 0.001;
  if (/\b(?:tpa|tonnes?\s*\/\s*yr|metric\s+tonnes?)\b/.test(s) && !/\bmtpa\b/.test(s)) return 1e-6;
  return 1;
}

function detectMtpaOverride(rawText: string, fallbackMult: number): number {
  const s = rawText.toLowerCase();
  if (/\b(?:bcf\s*\/\s*d|bcfd)\b/.test(s)) return 1 / 0.1315;
  if (/\b(?:ktpa|k\s*tpa)\b/.test(s)) return 0.001;
  if (/\bmtpa\b/.test(s)) return 1;
  if (/\b(?:tpa|tonnes?\s*\/\s*yr|metric\s+tonnes?)\b/.test(s)) return 1e-6;
  return fallbackMult;
}

function stripLngDimensionlessUnits(rawStr: string): string {
  // RT184-01: Strip Bcf/d BEFORE the generic /d suffix so "1.5 Bcf/d" parses cleanly as 1.5!
  return rawStr
    .replace(/\s*\b(?:bcf\s*\/\s*d|bcfd)\b/gi, "")
    .replace(/\s*\/\s*(?:tpa|mmbtu|mcf|yr|y|pa|d|day)\b/gi, "")
    .replace(/\s*(?:years?|yrs?|months?|mos?|mtpa|ktpa|tpa|trains?|units?)\s*$/i, "")
    .trim();
}

function isInvestmentGradeRating(rating: string | undefined): boolean | undefined {
  if (!rating) return undefined;
  const r = rating.trim().toUpperCase().replace(/\s+/g, "");
  if (!r || /^(?:-|–|—|N\/A|NA|NR|UNRATED)$/.test(r)) return undefined;
  if (/^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|AA[1-3]|A[1-3]|BAA[1-3])$/.test(r)) return true;
  if (/^(?:BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|BA[1-3]|B[1-3]|CAA[1-3]|CA)$/.test(r)) return false;
  return undefined;
}

function isPlaceholderName(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return !s || /^(?:-|–|—|n\/a|na|tbd|tba|none|unknown|other\s*\/\s*tbd|null|blank|\.+)$/.test(s);
}

function isAggregateBucket(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return /^(?:all\s+other|others?|other\s+(?:buyers?|offtakers?|utilities|portfolios?)|various|misc(?:ellaneous)?|spot\s+(?:cargoes?|market|sales)|merchant)$/.test(s);
}

function matchKnownLngBuyerGroup(raw: string): string | undefined {
  const cleaned = sanitizeText(raw, 80);
  const low = cleaned.toLowerCase();
  if (!low) return undefined;
  if (/\bshell\b/.test(low)) return "Shell";
  if (/\btotalenergies\b|\btotal\s+gas\b/.test(low)) return "TotalEnergies";
  if (/\bchevron\b/.test(low)) return "Chevron";
  if (/\bexxon\b/.test(low)) return "ExxonMobil";
  if (/\bbp\b|\bbritish\s+petroleum\b/.test(low)) return "BP";
  if (/\bjera\b/.test(low)) return "JERA";
  if (/\bkogas\b|\bkorea\s+gas\b/.test(low)) return "KOGAS";
  if (/\btokyo\s+gas\b/.test(low)) return "Tokyo Gas";
  if (/\bosaka\s+gas\b/.test(low)) return "Osaka Gas";
  if (/\bsinopec\b/.test(low)) return "Sinopec";
  if (/\bpetrochina\b|\bcnpc\b/.test(low)) return "PetroChina";
  if (/\bcnooc\b/.test(low)) return "CNOOC";
  if (/\benn\b/.test(low)) return "ENN";
  if (/\bgail\b/.test(low)) return "GAIL";
  if (/\bengie\b/.test(low)) return "Engie";
  if (/\benbw\b/.test(low)) return "EnBW";
  if (/\bsefe\b/.test(low)) return "SEFE";
  if (/\brwe\b/.test(low)) return "RWE";
  if (/\bnaturgy\b/.test(low)) return "Naturgy";
  if (/\bcentrica\b/.test(low)) return "Centrica";
  if (/\bconoco\b/.test(low)) return "ConocoPhillips";
  if (/\bpetronas\b/.test(low)) return "Petronas";
  if (/\bqatarenergy\b/.test(low)) return "QatarEnergy";
  if (/\bcpc\s+corp\b|\bcpc\s+taiwan\b/.test(low)) return "CPC Taiwan";
  if (/\bpge\b|\bpgnig\b|\borlen\b/.test(low)) return "ORLEN";
  return undefined;
}

function normalizeLngBuyerGroup(raw: string, fallbackName?: string): string {
  const p = matchKnownLngBuyerGroup(raw);
  if (p) return p;
  if (fallbackName) {
    const fb = matchKnownLngBuyerGroup(fallbackName);
    if (fb) return fb;
  }
  return sanitizeText(raw || fallbackName || "", 80);
}

function normalizePct(
  pt: MetricPoint | undefined,
  opts?: { pureDecimalSheet?: boolean },
): number | undefined {
  if (!pt || !Number.isFinite(pt.value)) return undefined;
  const v = pt.value;
  const raw = pt.rawText ?? "";
  if (/%/.test(raw)) return v;
  if (pt.isPctFormatted) return v * 100;
  if (pt.isBpsLabeled) return v / 100;
  if (opts?.pureDecimalSheet && Math.abs(v) > 0 && Math.abs(v) <= 1.0) return v * 100;
  return v;
}

function normalizeYears(pt: MetricPoint | undefined): number | undefined {
  if (!pt || !Number.isFinite(pt.value)) return undefined;
  return pt.isMonthsLabeled ? pt.value / 12 : pt.value;
}

interface ParsedLngData {
  sourceName: string;
  periodLabel: string;
  currency: string;
  pureDecimalSheet: boolean;
  hasLngAnchor: boolean;
  formulaErrors: LngLiquefactionCellRef[];
  metrics: {
    trainCount?: MetricPoint;
    nameplateCapacityMtpa?: MetricPoint;
    plantAvailabilityPct?: MetricPoint;
    annualLngExportMtpa?: MetricPoint;
    epcLstkCapex?: MetricPoint;
    pipelineMarineCapex?: MetricPoint;
    ownersIdcCapex?: MetricPoint;
    totalProjectCapex?: MetricPoint;
    unitCapexPerTpa?: MetricPoint;
    projectDebtDrawn?: MetricPoint;
    sponsorEquity?: MetricPoint;
    commissioningCash?: MetricPoint;
    totalFundingSources?: MetricPoint;
    contractedSpaMtpa?: MetricPoint;
    fixedLiquefactionFeePerMmbtu?: MetricPoint;
    fixedTollRevenue?: MetricPoint;
    totalTerminalRevenue?: MetricPoint;
    annualOmExpense?: MetricPoint;
    projectCfads?: MetricPoint;
    contractedSpaCoveragePct?: MetricPoint;
    spaWaltYears?: MetricPoint;
    igOfftakerSharePct?: MetricPoint;
    annualDebtService?: MetricPoint;
    projectDscrX?: MetricPoint;
    projectLlcrX?: MetricPoint;
  };
  buyers: LngSpaBuyer[];
  buyerTableIndices?: Set<number>;
  warnings: string[];
}

function matchLngMetricKey(rawLabel: string): keyof ParsedLngData["metrics"] | null {
  const s = sanitizeText(rawLabel, 180).toLowerCase();
  if (!s || s.length < 3) return null;

  if (
    /\b(?:note|footnote|assumption\s+header|covenant\s+(?:floor|min|max|trigger|threshold)|minimum\s+covenant|maximum\s+covenant|breach\s+threshold|guideline|target|bonus|guidance|growth|change|delta|variance|improvement|haircut|cushion|lock[\s-]*up|sweep|shortfall|savings|irr|npv|wacc|discount\s+rate)\b/.test(
      s,
    )
  ) {
    return null;
  }

  // 1. Capacity & Availability Physics
  if (/\b(?:(?:liquefaction\s+)?trains?|train\s+count|number\s+of\s+trains?)\b/.test(s) && !/\b(?:capacity|mtpa|capex|cost|availability|utilization|rev|fee)\b/.test(s)) {
    return "trainCount";
  }
  if (/\b(?:(?:nameplate|installed|design|base)\s+(?:liquefaction|lng|regasification|terminal)\s+capacity|liquefaction\s+nameplate\s+capacity|total\s+nameplate\s+mtpa)\b/.test(s) && !/\b(?:capex|cost|%|pct|share)\b/.test(s)) {
    return "nameplateCapacityMtpa";
  }
  if (/\b(?:(?:plant|train|liquefaction|terminal|fsru)\s+(?:availability|utilization)(?:\s+rate)?|availability\s+factor)\b/.test(s)) {
    return "plantAvailabilityPct";
  }
  if (/\b(?:(?:annual\s+)?lng\s+(?:export|production|output|sendout)\s*(?:volume)?|annual\s+liquefaction\s+(?:volume|output))\b/.test(s) && !/\b(?:rev|price|fee|cost|capex|share|%)\b/.test(s)) {
    return "annualLngExportMtpa";
  }

  // 2. EPC CapEx, Unit $/tpa & Funding Stack
  if (/\b(?:epc(?:\s+lstk)?|lump[\s-]*sum\s+turnkey|liquefaction\s+epc|bechtel\s+epc)\s+(?:capex|contract\s+cost|cost)\b/.test(s)) {
    return "epcLstkCapex";
  }
  if (/\b(?:(?:feedgas\s+)?pipeline(?:\s*(?:&|and|\/)\s*marine(?:\s+jetty)?)?|marine\s+jetty(?:\s*(?:&|and|\/)\s*tanks?)?|lng\s+storage\s+tanks?)\s+(?:capex|costs?)\b/.test(s) && !/\b(?:operating|opex|maintenance)\b/.test(s)) {
    return "pipelineMarineCapex";
  }
  if (
    /\b(?:owner'?s?'?\s+costs?(?:\s*(?:&|and|\/)\s*(?:idc|contingency))?|idc\s*(?:&|and|\+|\/)\s*contingency|(?:construction|project|epc|capex)\s+contingency(?:\s*(?:&|and|\/)\s*idc)?)\b/.test(s) &&
    !/\b(?:operating|opex|maintenance|insurance|tax|litigation|debt\s+service)\b/.test(s)
  ) {
    return "ownersIdcCapex";
  }
  if (/\b(?:unit\s+(?:liquefaction\s+)?capex|capex\s*(?:per|\/)\s*tpa|installed\s+cost\s*(?:per|\/)\s*tpa)\b/.test(s)) {
    return "unitCapexPerTpa";
  }
  if (/\b(?:total\s+(?:project\s+|terminal\s+|liquefaction\s+)?capex|total\s+capital\s+cost|total\s+project\s+cost)\b/.test(s) && !/\b(?:per\s+tpa|\/\s*tpa|%|share)\b/.test(s)) {
    return "totalProjectCapex";
  }
  if (/\b(?:(?:senior\s+)?(?:bank|bond|project)\s+(?:finance\s+)?debt(?:\s+drawn)?|senior\s+secured\s+(?:debt|notes|facilities)|project\s+debt)\b/.test(s) && !/\b(?:service|dscr|llcr|ratio|interest|rate)\b/.test(s)) {
    return "projectDebtDrawn";
  }
  if (/\b(?:sponsor\s+equity|project\s+equity|equity\s+contribution)\b/.test(s) && !/%|\b(?:share|pct|percent|irr|return)\b/.test(s)) {
    return "sponsorEquity";
  }
  if (/\b(?:(?:pre[\s-]*completion|commissioning)\s+(?:cargo\s+)?(?:cash|revenue|proceeds))\b/.test(s)) {
    return "commissioningCash";
  }
  if (/\b(?:total\s+funding(?:\s+sources)?|total\s+sources(?:\s+of\s+funds)?|total\s+capital\s+sources)\b/.test(s)) {
    return "totalFundingSources";
  }

  // 3. Fixed Liquefaction Toll Revenue & CFADS
  if (/\b(?:contracted\s+(?:long[\s-]*term\s+)?spa\s+(?:volume|capacity|mtpa)|total\s+contracted\s+spa\s*(?:\(\s*mtpa\s*\))?)\b/.test(s) && !/%|\b(?:share|pct|percent|coverage)\b/.test(s)) {
    return "contractedSpaMtpa";
  }
  if (/\b(?:fixed\s+liquefaction\s+(?:fee|toll)|liquefaction\s+(?:tolling\s+)?fee|spa\s+fixed\s+fee|regas(?:ification)?\s+tariff)\b/.test(s) && !/\b(?:total\s+|annual\s+)?rev(?:enue)?\b/.test(s)) {
    return "fixedLiquefactionFeePerMmbtu";
  }
  if (/\b(?:(?:annual\s+)?fixed\s+(?:liquefaction\s+)?(?:toll|fee)\s+rev(?:enue)?|contracted\s+spa\s+(?:toll\s+)?rev(?:enue)?)\b/.test(s)) {
    return "fixedTollRevenue";
  }
  if (/\b(?:total\s+(?:terminal|liquefaction|lng|project)\s+rev(?:enue)?s?)\b/.test(s) && !/%|\b(?:share|pct|margin)\b/.test(s)) {
    return "totalTerminalRevenue";
  }
  if (/\b(?:(?:annual\s+)?(?:terminal\s+|plant\s+)?(?:o&m|operating\s*(?:&|and)\s*maintenance|opex)(?:\s+(?:expense|cost|costs))?|fixed\s+o&m)\b/.test(s)) {
    return "annualOmExpense";
  }
  if (/\b(?:(?:project\s+|annual\s+|terminal\s+)?cfads|cash\s+flow\s+available\s+for\s+debt\s+service)\b/.test(s)) {
    return "projectCfads";
  }

  // 4. SPA Coverage, WALT & IG Buyer Share
  if (/\b(?:contracted\s+(?:long[\s-]*term\s+)?spa\s+(?:share|coverage|%|pct|percent)|spa\s+take[\s-]*or[\s-]*pay\s+(?:coverage|share)|take[\s-]*or[\s-]*pay\s+spa\s+(?:coverage|share))\b/.test(s)) {
    return "contractedSpaCoveragePct";
  }
  if (/\b(?:spa\s+(?:contract\s+)?(?:walt|remaining\s+(?:term|tenor))|(?:weighted[\s-]+(?:average|avg\.?)|wa)\s+(?:remaining\s+)?spa\s+(?:term|tenor))\b/.test(s)) {
    return "spaWaltYears";
  }
  if (/\b(?:(?:investment[\s-]*grade|\big\b)\s+(?:spa\s+)?(?:offtaker|buyer|counterparty)\s+(?:share|mix|percentage|coverage))\b/.test(s)) {
    return "igOfftakerSharePct";
  }

  // 5. Project Debt Coverage (DSCR & LLCR)
  if (/\b(?:(?:project|lng|terminal)\s+dscr|debt\s+service\s+coverage(?:\s+ratio)?(?:\s*\(\s*dscr\s*\))?)\b/.test(s)) {
    return "projectDscrX";
  }
  if (/\b(?:(?:project|lng|terminal)\s+llcr|loan[\s-]*life\s+coverage(?:\s+ratio)?(?:\s*\(\s*llcr\s*\))?)\b/.test(s)) {
    return "projectLlcrX";
  }
  if (/\b(?:annual\s+)?(?:project\s+|senior\s+)?debt\s+service\b/.test(s) && !/\b(?:coverage|dscr|llcr|reserve|dsra|ratio)\b/.test(s)) {
    return "annualDebtService";
  }

  return null;
}

function hasExplicitLngSignal(allText: string, hasDedicatedMetricRow: boolean): boolean {
  const low = allText.toLowerCase();
  // RT184-05: Require genuine LNG liquefaction / FSRU / regasification / terminal anchor — NEVER match Crude Oil Pipelines, Upstream E&P, Gas Utilities, or LNG Carrier Shipping Fleets!
  const hasDedicatedLngTerm =
    /\b(?:lng\s+(?:liquefaction|terminal|export\s+(?:terminal|facility|project)|train|spa|facility)|liquefaction\s+(?:train|terminal|fee|toll|capex|capacity)|fsru|regasification|sabine\s+pass|corpus\s+christi\s+lng|plaquemines\s+lng|rio\s+grande\s+lng|port\s+arthur\s+lng)\b/.test(
      low,
    );
  const hasExclusion =
    /\b(?:saas\b|arr\b|data\s+center|telecom[\s-]*tower|tenancy\s+ratio|battery\s+energy\s+storage|\bbess\b|green\s+hydrogen|electrolyzer|§?\s*45v\b|semiconductor\s+fab|jet\s+engine|aircraft\s+engine|lease\s+rate\s+factor|\blrf\b|lithium|spodumene|head\s+grade|metallurgical\s+recovery|\baisc\b|crude\s+oil|oil\s+pipeline|upstream\s+(?:gas|oil|e&p)|\be&p\b|carrier\s+(?:shipping\s+)?fleet|lng\s+carrier|shipping\s+fleet|charter\s+rate|gas\s+utility)\b/.test(
      low,
    );
  if (hasExclusion && !hasDedicatedLngTerm) return false;
  if (!hasDedicatedLngTerm) return false;

  let hits = 2;
  if (/\b(?:fixed\s+liquefaction|liquefaction\s+toll|spa\s+(?:buyer|offtaker|walt|volume|coverage)|epc\s+lstk|marine\s+jetty|commissioning\s+cargo|feedgas|\bmtpa\b|\/\s*tpa\b|\/\s*mmbtu\b)\b/.test(low)) hits += 2;
  if (/\b(?:cfads|dscr|llcr|investment[\s-]*grade|take[\s-]*or[\s-]*pay)\b/.test(low) || hasDedicatedMetricRow) hits += 1;
  return hasExclusion ? hits >= 4 : hits >= 2;
}

function getCellEffectiveValue(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.evaluatedValue !== undefined && cell.evaluatedValue !== null) return cell.evaluatedValue;
  return cell.cachedValue;
}

function parseCellNumeric(
  cell: XlsxCellModel,
  rowLabel: string,
  sheetScale: bigint,
  isDimensionless: boolean,
): { num: number; rawText: string; isPctFormatted: boolean; isBpsFormatted: boolean; hasExplicitScale: boolean } | null {
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return null;
  if (isDimensionless && cell.isZeroDash) return null;
  const effVal = getCellEffectiveValue(cell);
  const rawStr = effVal === null || effVal === undefined ? "" : String(effVal).trim();
  const isPctFmt = Boolean(cell.isPercentFmt || /%/.test(cell.numFmt ?? ""));
  const isBpsFmt = Boolean(cell.isBpsFmt || /\bbps\b/i.test(cell.numFmt ?? ""));

  const rowExplicitMoney = !isDimensionless ? detectRowExplicitMonetaryScale(rowLabel) : undefined;
  const rowOverride = detectRowScaleOverride(rowLabel);
  const effScale = isDimensionless
    ? 1n
    : cell.inlineSuffixScaled
      ? 1n
      : rowExplicitMoney !== undefined
        ? rowExplicitMoney
        : rowOverride !== undefined
          ? rowOverride
          : sheetScale;

  if (typeof effVal === "number" && Number.isFinite(effVal)) {
    const scaled = isPctFmt || isBpsFmt || isDimensionless ? effVal : effVal * Number(effScale);
    return {
      num: scaled,
      rawText: rawStr,
      isPctFormatted: isPctFmt,
      isBpsFormatted: isBpsFmt,
      hasExplicitScale: rowExplicitMoney !== undefined || Boolean(cell.inlineSuffixScaled),
    };
  }
  if (typeof effVal === "string" && rawStr) {
    if (EXCEL_ERROR_RE.test(rawStr)) return null;
    const cleanedStr = isDimensionless ? stripLngDimensionlessUnits(rawStr) : rawStr;
    const parsed = parseFinancialNumber(cleanedStr || rawStr, {
      bannerScale: /%|\bbps\b/i.test(rawStr) ? 1n : effScale,
      allowYearLikeNumber: true,
    });
    if (!parsed) return null;
    if (isDimensionless && parsed.isZeroDash) return null;
    const val = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(val)) return null;
    return {
      num: val,
      rawText: rawStr,
      isPctFormatted: isPctFmt || parsed.isPercent,
      isBpsFormatted: isBpsFmt || parsed.isBps,
      hasExplicitScale: rowExplicitMoney !== undefined || parsed.scaleMultiplier > 1n,
    };
  }
  return null;
}

function extractBuyersFromSheet(
  sheet: XlsxSheetModel,
  sheetScale: bigint,
  startTableIdx: number,
): { buyers: LngSpaBuyer[]; nextTableIdx: number; buyerTableIndices: Set<number> } {
  const buyers: LngSpaBuyer[] = [];
  const buyerTableIndices = new Set<number>();
  let tableIdx = startTableIdx;
  const maxR = Math.min(sheet.rowCount, 300);
  const maxC = Math.min(sheet.colCount, 30);
  const getCell = (r: number, c: number) => sheet.cells.get(`${colToLetter(c)}${r}`);

  for (let r = 1; r <= maxR; r++) {
    let colName = -1;
    let colGroup = -1;
    let colRating = -1;
    let colMtpa = -1;
    let colRev = -1;
    let colShare = -1;
    let colTerm = -1;
    let mtpaMult = 1;
    let revScale = sheetScale;
    let shareColBps = false;
    let termColMos = false;
    let hasExplicitSpaHdr = false;

    for (let c = 1; c <= maxC; c++) {
      const val = getCellEffectiveValue(getCell(r, c));
      if (typeof val !== "string") continue;
      const h = sanitizeText(val, 80).toLowerCase();
      if (!h) continue;
      if (colName < 0 && /\b(?:spa\s+buyer|lng\s+buyer|offtaker(?:\s+name)?|buyer(?:\s+name)?|counterparty|customer(?:\s+name)?)\b/.test(h) && !/\b(?:group|rating|share|mtpa|volume|revenue|term|walt)\b/.test(h)) {
        colName = c;
        if (/\b(?:spa|lng|offtaker|buyer)\b/.test(h)) hasExplicitSpaHdr = true;
      } else if (colGroup < 0 && /\b(?:buyer\s+group|parent|group)\b/.test(h)) {
        colGroup = c;
      } else if (colRating < 0 && /\b(?:credit\s+rating|rating|s&p|moody|fitch)\b/.test(h)) {
        colRating = c;
      } else if (colMtpa < 0 && /\b(?:mtpa|contracted\s+volume|spa\s+volume|volume|capacity)\b/.test(h) && !/%|\b(?:share|pct|percent|rev|fee)\b/.test(h)) {
        colMtpa = c;
        mtpaMult = detectMtpaMultiplier(h);
      } else if (colRev < 0 && /\b(?:annual\s+(?:toll\s+)?rev(?:enue)?|toll\s+rev(?:enue)?|revenue)\b/.test(h) && !/%|\b(?:share|pct|percent)\b/.test(h)) {
        colRev = c;
        const exp = detectRowExplicitMonetaryScale(h);
        if (exp !== undefined) revScale = exp;
      } else if (colShare < 0 && /\b(?:share|mix|concentration|weight|allocation\s*(?:\(%\)|%))\b|%/.test(h)) {
        colShare = c;
        if (/\bbps\b|basis\s+points?/i.test(h)) shareColBps = true;
      } else if (colTerm < 0 && /\b(?:walt|remaining\s+term|spa\s+term|contract\s+term|term|tenor)\b/.test(h)) {
        colTerm = c;
        if (/\b(?:mos?|months?)\b/i.test(h)) termColMos = true;
      }
    }

    if (colName > 0 && (colMtpa > 0 || colRev > 0 || colShare > 0)) {
      const curT = tableIdx++;
      if (hasExplicitSpaHdr) buyerTableIndices.add(curT);
      const parsedRows: Array<{ row: LngSpaBuyer; shareRaw?: { num: number; rawText: string; isPctFmt: boolean; isBpsFmt: boolean } }> = [];
      let rr = r + 1;
      for (; rr <= maxR; rr++) {
        const nmVal = getCellEffectiveValue(getCell(rr, colName));
        const nm = nmVal != null ? sanitizeText(nmVal, 100) : "";
        if (!nm) break;
        if (/^(?:total|subtotal|grand\s+total|combined\s+total|overall\s+total|contracted\s+total|total\s+(?:contracted|spa|mtpa|volume)|aggregate|all\s+(?:buyers|offtakers)|sum)\b/i.test(nm)) break;

        const refs: LngLiquefactionCellRef[] = [{ sheet: sheet.name, address: `${colToLetter(colName)}${rr}`, label: nm, sourceKind: "xlsx" }];
        const grpRaw = colGroup > 0 && getCellEffectiveValue(getCell(rr, colGroup)) != null ? sanitizeText(getCellEffectiveValue(getCell(rr, colGroup)), 80) : "";
        const ratVal = colRating > 0 && getCellEffectiveValue(getCell(rr, colRating)) != null ? sanitizeText(getCellEffectiveValue(getCell(rr, colRating)), 24) : undefined;

        let contractedMtpa: number | undefined;
        if (colMtpa > 0) {
          const vc = getCell(rr, colMtpa);
          if (vc) {
            const p = parseCellNumeric(vc, "MTPA", 1n, true);
            if (p) {
              const cellMult = detectMtpaOverride(p.rawText, mtpaMult);
              contractedMtpa = p.num * cellMult;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colMtpa)}${rr}`, label: `${nm} MTPA`, sourceKind: "xlsx" });
            }
          }
        }
        let annualTollRevenue: number | undefined;
        if (colRev > 0) {
          const rc = getCell(rr, colRev);
          if (rc) {
            const p = parseCellNumeric(rc, "Annual Toll Revenue", revScale, false);
            if (p) {
              annualTollRevenue = p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colRev)}${rr}`, label: `${nm} Revenue`, sourceKind: "xlsx" });
            }
          }
        }
        let shareRaw: { num: number; rawText: string; isPctFmt: boolean; isBpsFmt: boolean } | undefined;
        if (colShare > 0) {
          const sc = getCell(rr, colShare);
          if (sc) {
            const p = parseCellNumeric(sc, "SPA Share (%)", 1n, true);
            if (p) {
              shareRaw = { num: p.num, rawText: p.rawText, isPctFmt: p.isPctFormatted, isBpsFmt: p.isBpsFormatted || shareColBps };
              refs.push({ sheet: sheet.name, address: `${colToLetter(colShare)}${rr}`, label: `${nm} Share`, sourceKind: "xlsx" });
            }
          }
        }
        let contractTermYrs: number | undefined;
        if (colTerm > 0) {
          const tc = getCell(rr, colTerm);
          if (tc) {
            const p = parseCellNumeric(tc, "SPA Term (Years)", 1n, true);
            if (p) {
              const isMos = termColMos || /\b(?:mos?|months?)\b/i.test(p.rawText);
              contractTermYrs = isMos ? p.num / 12 : p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colTerm)}${rr}`, label: `${nm} Term`, sourceKind: "xlsx" });
            }
          }
        }

        if (contractedMtpa === undefined && annualTollRevenue === undefined && shareRaw === undefined) continue;
        const effGrpRaw = !isPlaceholderName(grpRaw) ? grpRaw : "";
        const effNameFallback = !isPlaceholderName(nm) ? nm : "";
        parsedRows.push({
          row: {
            buyerName: nm,
            buyerGroup: effGrpRaw || effNameFallback ? normalizeLngBuyerGroup(effGrpRaw, effNameFallback) : undefined,
            creditRating: ratVal || undefined,
            contractedMtpa,
            annualTollRevenue,
            contractTermYrs,
            tableIdx: curT,
            refs,
          },
          shareRaw,
        });
      }

      const rawShares = parsedRows.map((x) => x.shareRaw).filter((x): x is NonNullable<typeof x> => x !== undefined);
      const anyPctStr = rawShares.some((x) => /%/.test(x.rawText));
      const anyPctFmt = rawShares.some((x) => x.isPctFmt);
      const anyBps = rawShares.some((x) => x.isBpsFmt);
      const maxBare = rawShares.reduce((mx, x) => (!/%/.test(x.rawText) && !x.isPctFmt && !x.isBpsFmt ? Math.max(mx, Math.abs(x.num)) : mx), 0);
      const sumBare = rawShares.reduce((s, x) => (!/%/.test(x.rawText) && !x.isPctFmt && !x.isBpsFmt ? s + Math.abs(x.num) : s), 0);
      const isDecimalSchedule =
        !anyPctStr &&
        !anyPctFmt &&
        !anyBps &&
        rawShares.length > 0 &&
        maxBare <= 1.0 &&
        maxBare > 0 &&
        (rawShares.length === 1 || sumBare <= 1.05);

      for (const item of parsedRows) {
        if (item.shareRaw) {
          const sr = item.shareRaw;
          if (/%/.test(sr.rawText)) {
            item.row.portfolioSharePct = sr.num;
          } else if (sr.isPctFmt) {
            item.row.portfolioSharePct = sr.num * 100;
          } else if (sr.isBpsFmt) {
            item.row.portfolioSharePct = sr.num / 100;
          } else if (isDecimalSchedule) {
            item.row.portfolioSharePct = sr.num * 100;
            if (rawShares.length === 1 && Math.abs(sr.num - 1) <= 1e-9) item.row._singleBareOneShare = true;
          } else {
            item.row.portfolioSharePct = sr.num;
          }
        }
        buyers.push(item.row);
      }
      r = Math.max(r, rr - 1);
    }
  }

  return { buyers, nextTableIdx: tableIdx, buyerTableIndices };
}

function parseWorkbookLng(wb: XlsxWorkbookModel, currencyOverride?: string): ParsedLngData {
  const formulaErrors: LngLiquefactionCellRef[] = [];
  const metrics: ParsedLngData["metrics"] = {};
  const buyers: LngSpaBuyer[] = [];
  const buyerTableIndices = new Set<number>();
  const warnings: string[] = [];

  let allHeaderText = `${wb.fileName} `;
  let periodLabel = "Current Period";
  let tableIdx = 0;
  let decimalPctCandidates = 0;
  let totalPctCandidates = 0;
  let firstSheetCurrency: string | undefined;

  for (const sheet of wb.sheets) {
    let sheetBannerText = `${sheet.name} `;
    const maxR = Math.min(sheet.rowCount, 300);
    const maxC = Math.min(sheet.colCount, 30);

    for (let r = 1; r <= Math.min(maxR, 12); r++) {
      let rowHasNumericData = false;
      let rowText = "";
      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        if (!cell) continue;
        const v = getCellEffectiveValue(cell);
        if (typeof v === "number") rowHasNumericData = true;
        if (typeof v === "string") rowText += " " + v;
      }
      if (!rowHasNumericData) sheetBannerText += " " + rowText;
      if (periodLabel === "Current Period") {
        const pm = rowText.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2}[A-Z]?)|(?:20\d{2}\s*E?))\b/i);
        if (pm) periodLabel = pm[1]!.toUpperCase();
      }
    }

    const sheetScale = detectSheetScale(sheetBannerText);
    if (!firstSheetCurrency && !currencyOverride) {
      const det = detectCurrency(sheetBannerText);
      if (det !== "USD" || /\$|usd/i.test(sheetBannerText)) firstSheetCurrency = det;
    }
    allHeaderText += " " + sheetBannerText;

    for (const [addr, cell] of sheet.cells.entries()) {
      const eff = getCellEffectiveValue(cell);
      const isErr =
        cell.rawType === "error" ||
        cell.staleCheckStatus === "EVAL_ERROR" ||
        (typeof eff === "string" && EXCEL_ERROR_RE.test(eff.trim()));
      if (isErr) {
        formulaErrors.push({
          sheet: sheet.name,
          address: addr,
          label: `${sheet.name}!${addr} (${typeof eff === "string" ? eff : "#ERROR"})`,
          sourceKind: "xlsx",
        });
      }
    }

    const sched = extractBuyersFromSheet(sheet, sheetScale, tableIdx);
    buyers.push(...sched.buyers);
    for (const idx of sched.buyerTableIndices) buyerTableIndices.add(idx);
    tableIdx = sched.nextTableIdx;

    for (let r = 1; r <= maxR; r++) {
      for (let labelCol = 1; labelCol <= maxC; labelCol++) {
        const lVal = getCellEffectiveValue(sheet.cells.get(`${colToLetter(labelCol)}${r}`));
        if (typeof lVal !== "string") continue;
        const labelStr = sanitizeText(lVal, 180);
        if (!labelStr) continue;
        allHeaderText += " " + labelStr;

        const key = matchLngMetricKey(labelStr);
        if (!key) continue;

        const isDim = DIMENSIONLESS_KEYS.has(key);
        const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
        const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);
        const mtpaMult =
          key === "nameplateCapacityMtpa" || key === "annualLngExportMtpa" || key === "contractedSpaMtpa"
            ? detectMtpaMultiplier(labelStr)
            : 1;

        let chosen: MetricPoint | undefined;
        let chosenFromNumber = false;
        for (let vc = labelCol + 1; vc <= Math.min(labelCol + 8, maxC); vc++) {
          const vCell = sheet.cells.get(`${colToLetter(vc)}${r}`);
          if (!vCell) continue;
          const vEff = getCellEffectiveValue(vCell);
          if (vEff === null || vEff === undefined) continue;
          if (typeof vEff === "string") {
            const vTrim = sanitizeText(vEff, 120);
            if (!vTrim) continue;
            // RT184-12: Do NOT overwrite an already-parsed numeric value with a trailing string target/annotation (e.g. [94.0, "90%"])!
            if (chosenFromNumber) continue;
            const pTest = parseCellNumeric(vCell, labelStr, sheetScale, isDim);
            if (!pTest) {
              if (
                /[A-Za-z]{2,}/.test(vTrim) &&
                !/^(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|jpy|chf|us|ca|au|nz|sg|hk|bps|yrs?|years?|yr|mos?|months?|mo|mm|bn|mtpa|ktpa|tpa|bcfd|bcf\/d|mmbtu|n\/a|na|tbd)$/i.test(vTrim)
              ) {
                break;
              }
              continue;
            }
            const cellMult =
              key === "nameplateCapacityMtpa" || key === "annualLngExportMtpa" || key === "contractedSpaMtpa"
                ? detectMtpaOverride(pTest.rawText, mtpaMult)
                : 1;
            chosen = {
              value: pTest.num,
              ref: { sheet: sheet.name, address: `${colToLetter(vc)}${r}`, label: labelStr, sourceKind: "xlsx" },
              rawText: pTest.rawText,
              numFmt: vCell.numFmt,
              isPctFormatted: pTest.isPctFormatted,
              isBpsLabeled: isBps || pTest.isBpsFormatted,
              isMonthsLabeled: isMos || /\b(?:mos?|months?)\b/i.test(pTest.rawText),
              mtpaMultiplier: cellMult,
              hasExplicitScale: pTest.hasExplicitScale,
            };
            continue;
          }
          const p = parseCellNumeric(vCell, labelStr, sheetScale, isDim);
          if (!p) continue;
          chosen = {
            value: p.num,
            ref: { sheet: sheet.name, address: `${colToLetter(vc)}${r}`, label: labelStr, sourceKind: "xlsx" },
            rawText: p.rawText,
            numFmt: vCell.numFmt,
            isPctFormatted: p.isPctFormatted,
            isBpsLabeled: isBps || p.isBpsFormatted,
            isMonthsLabeled: isMos,
            mtpaMultiplier: mtpaMult,
            hasExplicitScale: p.hasExplicitScale,
          };
          chosenFromNumber = true;
        }

        if (chosen && !metrics[key]) {
          metrics[key] = chosen;
          if (PCT_KEYS.has(key) && !chosen.isBpsLabeled && !/%/.test(chosen.rawText ?? "") && !chosen.isPctFormatted) {
            totalPctCandidates++;
            if (Math.abs(chosen.value) > 0 && Math.abs(chosen.value) <= 1.0) decimalPctCandidates++;
          }
        }
      }
    }
  }

  const hasDedicatedRow = Boolean(
    metrics.nameplateCapacityMtpa ||
      metrics.annualLngExportMtpa ||
      metrics.fixedLiquefactionFeePerMmbtu ||
      metrics.contractedSpaMtpa ||
      metrics.unitCapexPerTpa ||
      metrics.epcLstkCapex,
  );
  const hasLngAnchor = hasExplicitLngSignal(allHeaderText, hasDedicatedRow);
  const pureDecimalSheet = totalPctCandidates >= 2 && decimalPctCandidates === totalPctCandidates;
  const currency = currencyOverride ? currencyOverride.toUpperCase() : firstSheetCurrency ?? detectCurrency(allHeaderText);

  return {
    sourceName: wb.fileName,
    periodLabel,
    currency,
    pureDecimalSheet,
    hasLngAnchor,
    formulaErrors,
    metrics,
    buyers,
    buyerTableIndices,
    warnings,
  };
}

function parsePdfLng(pdf: PdfExtractionResult, currencyOverride?: string): ParsedLngData {
  const metrics: ParsedLngData["metrics"] = {};
  const buyers: LngSpaBuyer[] = [];
  const buyerTableIndices = new Set<number>();
  const warnings: string[] = [];

  const allText = [
    pdf.fileName,
    ...pdf.tables.map((t) => `${t.title ?? ""} ${t.bannerText ?? ""} ${t.headers.join(" ")} ${t.rows.map((r) => r.label).join(" ")}`),
    ...pdf.narrativeClaims.map((c) => `${c.label} ${c.rawText} ${c.contextSnippet}`),
  ].join(" ");

  const currency = detectCurrency(allText, currencyOverride);
  const docScale = detectSheetScale(allText);
  const pm = allText.match(/\b((?:Q[1-4]\s*20\d{2})|(?:FY\s*20\d{2}[A-Z]?)|(?:20\d{2}\s*E?))\b/i);
  const periodLabel = pm ? pm[1]!.toUpperCase() : "Current Period";
  let pdfTblIdx = 0;
  let totalPctCandidates = 0;
  let decimalPctCandidates = 0;

  for (const tbl of pdf.tables) {
    const tblHeaderText = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    const tblScale =
      tbl.bannerScale > 1n
        ? tbl.bannerScale
        : detectSheetScale(tblHeaderText) !== 1n
          ? detectSheetScale(tblHeaderText)
          : docScale;

    const hdrLow = tbl.headers.map((h) => sanitizeText(h, 80).toLowerCase());
    const firstColHdr = hdrLow[0] ?? "";
    const isBuyerTbl =
      /\b(?:spa\s+buyer|lng\s+buyer|buyer|offtaker|counterparty|customer)\b/.test(firstColHdr) &&
      hdrLow.slice(1).some((h) => /\b(?:mtpa|volume|revenue|share|concentration)\b|%/.test(h));
    if (isBuyerTbl && tbl.rows.length > 0) {
      const curT = pdfTblIdx++;
      if (/\b(?:spa|lng|buyer|offtaker)\b/.test(firstColHdr)) buyerTableIndices.add(curT);
      const colKinds = tbl.headers.slice(1).map((h) => {
        const hl = sanitizeText(h, 80).toLowerCase();
        if (/\b(?:share|mix|concentration|weight)\b|%/.test(hl)) return { kind: "share" as const, bps: /\bbps\b/i.test(hl), scale: 1 };
        if (/\b(?:mtpa|volume|capacity)\b/.test(hl)) return { kind: "mtpa" as const, bps: false, scale: detectMtpaMultiplier(h) };
        if (/\b(?:rev(?:enue)?|toll)\b/.test(hl)) return { kind: "rev" as const, bps: false, scale: Number(detectRowExplicitMonetaryScale(hl) ?? tblScale) };
        if (/\b(?:walt|term|tenor)\b/.test(hl)) return { kind: "term" as const, bps: /\b(?:mos?|months?)\b/i.test(hl), scale: 1 };
        return { kind: "other" as const, bps: false, scale: 1 };
      });
      const pdfParsedRows: Array<{ row: LngSpaBuyer; shareRaw?: { num: number; rawText: string; isBps: boolean } }> = [];
      for (const row of tbl.rows) {
        const nm = sanitizeText(row.label, 100);
        if (!nm || /^(?:total|subtotal|grand\s+total|combined\s+total|overall\s+total|contracted\s+total|total\s+(?:contracted|spa|mtpa|volume)|aggregate|all\s+(?:buyers|offtakers)|sum)\b/i.test(nm)) continue;
        if (matchLngMetricKey(nm) !== null) continue;
        let contractedMtpa: number | undefined;
        let annualTollRevenue: number | undefined;
        let shareRaw: { num: number; rawText: string; isBps: boolean } | undefined;
        let contractTermYrs: number | undefined;
        row.cells.forEach((c, ci) => {
          const meta = colKinds[ci];
          if (!meta || meta.kind === "other" || c.parsed?.isZeroDash) return;
          const raw = sanitizeText(c.rawText, 64);
          const cleaned = meta.kind === "mtpa" || meta.kind === "term" || meta.kind === "share" ? stripLngDimensionlessUnits(raw) : raw;
          const rep = parseFinancialNumber(cleaned || raw, { bannerScale: 1n, allowYearLikeNumber: true });
          const base = rep ? Number(rep.valueMicro) / 1_000_000 : c.parsed ? Number(c.parsed.valueMicro) / 1_000_000 : undefined;
          if (base === undefined || !Number.isFinite(base)) return;
          if (meta.kind === "mtpa") {
            const cMult = detectMtpaOverride(raw, meta.scale);
            contractedMtpa = base * cMult;
          } else if (meta.kind === "rev") {
            annualTollRevenue = c.scaleSource === "suffix" && c.parsed ? Number(c.parsed.valueMicro) / 1_000_000 : base * meta.scale;
          } else if (meta.kind === "share") {
            shareRaw = { num: base, rawText: raw, isBps: meta.bps || /\bbps\b/i.test(raw) };
          } else if (meta.kind === "term") {
            contractTermYrs = meta.bps || /\b(?:mos?|months?)\b/i.test(raw) ? base / 12 : base;
          }
        });
        if (contractedMtpa === undefined && annualTollRevenue === undefined && shareRaw === undefined) continue;
        pdfParsedRows.push({
          row: {
            buyerName: nm,
            buyerGroup: !isPlaceholderName(nm) ? normalizeLngBuyerGroup(nm) : undefined,
            contractedMtpa,
            annualTollRevenue,
            contractTermYrs,
            tableIdx: curT,
            refs: [{ sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page} ${tbl.title || "Buyers"}`, label: nm, sourceKind: "pdf", page: tbl.page }],
          },
          shareRaw,
        });
      }
      const pdfRawShares = pdfParsedRows.map((x) => x.shareRaw).filter((x): x is NonNullable<typeof x> => x !== undefined);
      const anyPdfPctStr = pdfRawShares.some((x) => /%/.test(x.rawText));
      const anyPdfBps = pdfRawShares.some((x) => x.isBps);
      const maxPdfBare = pdfRawShares.reduce((mx, x) => (!/%/.test(x.rawText) && !x.isBps ? Math.max(mx, Math.abs(x.num)) : mx), 0);
      const sumPdfBare = pdfRawShares.reduce((s, x) => (!/%/.test(x.rawText) && !x.isBps ? s + Math.abs(x.num) : s), 0);
      const isPdfDecimalSched =
        !anyPdfPctStr &&
        !anyPdfBps &&
        pdfRawShares.length > 0 &&
        maxPdfBare <= 1.0 &&
        maxPdfBare > 0 &&
        (pdfRawShares.length === 1 || sumPdfBare <= 1.05);
      for (const item of pdfParsedRows) {
        if (item.shareRaw) {
          const sr = item.shareRaw;
          if (/%/.test(sr.rawText)) {
            item.row.portfolioSharePct = sr.num;
          } else if (sr.isBps) {
            item.row.portfolioSharePct = sr.num / 100;
          } else if (isPdfDecimalSched) {
            item.row.portfolioSharePct = sr.num * 100;
            if (pdfRawShares.length === 1 && Math.abs(sr.num - 1) <= 1e-9) item.row._singleBareOneShare = true;
          } else {
            item.row.portfolioSharePct = sr.num;
          }
        }
        buyers.push(item.row);
      }
    }

    for (const row of tbl.rows) {
      const labelStr = sanitizeText(row.label, 180);
      if (!labelStr) continue;
      const key = matchLngMetricKey(labelStr);
      if (!key || metrics[key]) continue;
      const isDim = DIMENSIONLESS_KEYS.has(key);
      const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
      const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);
      const mtpaMult =
        key === "nameplateCapacityMtpa" || key === "annualLngExportMtpa" || key === "contractedSpaMtpa"
          ? detectMtpaMultiplier(labelStr)
          : 1;
      const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
      const effScale = isDim ? 1n : explicitScale ?? detectRowScaleOverride(labelStr) ?? tblScale;

      for (let i = row.cells.length - 1; i >= 0; i--) {
        const c = row.cells[i]!;
        const raw = sanitizeText(c.rawText, 64);
        if (!raw) continue;
        if (isDim && (c.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
        const isCellBps = isBps || c.parsed?.isBps || /\bbps\b/i.test(raw);
        const isCellMos = isMos || /\b(?:mos?|months?)\b/i.test(raw);
        const cleanedRaw = isDim ? stripLngDimensionlessUnits(raw) : raw;
        let val: number | undefined;
        if (c.parsed != null) {
          const parsedVal = Number(c.parsed.valueMicro) / 1_000_000;
          if (isDim || /%|\bbps\b/i.test(raw)) {
            const reparsed = parseFinancialNumber(cleanedRaw || raw, { bannerScale: 1n, allowYearLikeNumber: true });
            if (reparsed && isDim && reparsed.isZeroDash) continue;
            val = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : parsedVal;
          } else if (c.scaleSource === "suffix") {
            val = parsedVal;
          } else {
            const reparsed = parseFinancialNumber(raw, { bannerScale: effScale, allowYearLikeNumber: true });
            val = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : parsedVal;
          }
        } else {
          const reparsed = parseFinancialNumber(cleanedRaw || raw, { bannerScale: /%|\bbps\b/i.test(raw) ? 1n : effScale, allowYearLikeNumber: true });
          if (reparsed && isDim && reparsed.isZeroDash) continue;
          if (reparsed) val = Number(reparsed.valueMicro) / 1_000_000;
        }
        if (val !== undefined && Number.isFinite(val)) {
          const cellMult =
            key === "nameplateCapacityMtpa" || key === "annualLngExportMtpa" || key === "contractedSpaMtpa"
              ? detectMtpaOverride(raw, mtpaMult)
              : 1;
          metrics[key] = {
            value: val,
            ref: { sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page} ${tbl.title || "Table"}`, label: labelStr, sourceKind: "pdf", page: tbl.page },
            rawText: raw,
            isBpsLabeled: isCellBps,
            isMonthsLabeled: isCellMos,
            mtpaMultiplier: cellMult,
            hasExplicitScale: explicitScale !== undefined || c.scaleSource === "suffix",
          };
          if (PCT_KEYS.has(key) && !isCellBps && !/%/.test(raw)) {
            totalPctCandidates++;
            if (Math.abs(val) > 0 && Math.abs(val) <= 1.0) decimalPctCandidates++;
          }
          break;
        }
      }
    }
  }

  for (const nc of pdf.narrativeClaims) {
    const labelStr = sanitizeText(nc.label, 180);
    if (!labelStr) continue;
    const key = matchLngMetricKey(labelStr);
    if (!key || metrics[key]) continue;
    const isDim = DIMENSIONLESS_KEYS.has(key);
    const raw = sanitizeText(nc.rawText, 64);
    if (isDim && (nc.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
    const isBps = /\bbps\b|basis\s+points?/i.test(labelStr) || /\bbps\b/i.test(raw) || Boolean(nc.parsed?.isBps);
    const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr) || /\b(?:mos?|months?)\b/i.test(raw);
    const mtpaMult =
      key === "nameplateCapacityMtpa" || key === "annualLngExportMtpa" || key === "contractedSpaMtpa"
        ? detectMtpaMultiplier(`${labelStr} ${raw}`)
        : 1;
    const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
    const effScale = isDim ? 1n : explicitScale ?? detectRowScaleOverride(labelStr) ?? docScale;
    const cleanedNar = isDim ? stripLngDimensionlessUnits(raw) : raw;
    const reparsed = parseFinancialNumber(cleanedNar || raw, { bannerScale: /%|\bbps\b/i.test(raw) ? 1n : effScale, allowYearLikeNumber: true });
    if (reparsed && isDim && reparsed.isZeroDash) continue;
    const val = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : nc.parsed ? Number(nc.parsed.valueMicro) / 1_000_000 : undefined;
    if (val !== undefined && Number.isFinite(val)) {
      metrics[key] = {
        value: val,
        ref: { sheet: `PDF p.${nc.page}`, address: `p.${nc.page}`, label: labelStr, sourceKind: "pdf", page: nc.page },
        rawText: raw,
        isBpsLabeled: isBps,
        isMonthsLabeled: isMos,
        mtpaMultiplier: mtpaMult,
      };
      if (PCT_KEYS.has(key) && !isBps && !/%/.test(raw)) {
        totalPctCandidates++;
        if (Math.abs(val) > 0 && Math.abs(val) <= 1.0) decimalPctCandidates++;
      }
    }
  }

  const hasDedicatedRow = Boolean(
    metrics.nameplateCapacityMtpa ||
      metrics.annualLngExportMtpa ||
      metrics.fixedLiquefactionFeePerMmbtu ||
      metrics.contractedSpaMtpa ||
      metrics.unitCapexPerTpa ||
      metrics.epcLstkCapex,
  );
  const hasLngAnchor = hasExplicitLngSignal(allText, hasDedicatedRow);
  const pureDecimalSheet = totalPctCandidates >= 2 && decimalPctCandidates === totalPctCandidates;

  return {
    sourceName: pdf.fileName,
    periodLabel,
    currency,
    pureDecimalSheet,
    hasLngAnchor,
    formulaErrors: [],
    metrics,
    buyers,
    buyerTableIndices,
    warnings,
  };
}

function isWorkbook(x: XlsxWorkbookModel | PdfExtractionResult): x is XlsxWorkbookModel {
  return "sheets" in x && Array.isArray(x.sheets);
}

export function runLngLiquefactionAudit(
  input: XlsxWorkbookModel | PdfExtractionResult,
  opts?: LngLiquefactionAuditOptions,
): LngLiquefactionReport {
  const mat = opts?.materialityDollars !== undefined && Number.isFinite(opts.materialityDollars) && opts.materialityDollars >= 0 ? opts.materialityDollars : 1;
  const minAvail = opts?.minAvailabilityPct !== undefined && Number.isFinite(opts.minAvailabilityPct) ? Math.min(100, Math.max(60, opts.minAvailabilityPct)) : 90.0;
  const maxCapexTpa = opts?.maxCapexPerTpa !== undefined && Number.isFinite(opts.maxCapexPerTpa) ? Math.min(4000, Math.max(400, opts.maxCapexPerTpa)) : 1400;
  const minSpaCov = opts?.minSpaCoveragePct !== undefined && Number.isFinite(opts.minSpaCoveragePct) ? Math.min(100, Math.max(30, opts.minSpaCoveragePct)) : 80.0;
  const minWalt = opts?.minSpaWaltYears !== undefined && Number.isFinite(opts.minSpaWaltYears) ? Math.min(30, Math.max(3, opts.minSpaWaltYears)) : 15.0;
  const minIg = opts?.minIgBuyerSharePct !== undefined && Number.isFinite(opts.minIgBuyerSharePct) ? Math.min(100, Math.max(20, opts.minIgBuyerSharePct)) : 75.0;
  const minDscr = opts?.minProjectDscrX !== undefined && Number.isFinite(opts.minProjectDscrX) ? Math.min(4.0, Math.max(1.05, opts.minProjectDscrX)) : 1.4;
  const maxBuyer = opts?.maxSingleBuyerPct !== undefined && Number.isFinite(opts.maxSingleBuyerPct) ? Math.min(90, Math.max(10, opts.maxSingleBuyerPct)) : 35.0;

  const parsed = isWorkbook(input) ? parseWorkbookLng(input, opts?.currency) : parsePdfLng(input, opts?.currency);
  const ccy = parsed.currency;
  const m = parsed.metrics;
  const checks: LngLiquefactionCheck[] = [];
  const warnings = [...parsed.warnings];

  const trainCount = m.trainCount?.value;
  const nameplateCapacityMtpa = m.nameplateCapacityMtpa !== undefined ? m.nameplateCapacityMtpa.value * (m.nameplateCapacityMtpa.mtpaMultiplier ?? 1) : undefined;
  const plantAvailabilityPct = normalizePct(m.plantAvailabilityPct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const annualLngExportMtpa = m.annualLngExportMtpa !== undefined ? m.annualLngExportMtpa.value * (m.annualLngExportMtpa.mtpaMultiplier ?? 1) : undefined;
  const epcLstkCapex = m.epcLstkCapex?.value;
  const pipelineMarineCapex = m.pipelineMarineCapex?.value;
  const ownersIdcCapex = m.ownersIdcCapex?.value;
  const totalProjectCapex = m.totalProjectCapex?.value;
  const reportedUnitCapexPerTpa = m.unitCapexPerTpa?.value;
  const projectDebtDrawn = m.projectDebtDrawn?.value;
  const sponsorEquity = m.sponsorEquity?.value;
  const commissioningCash = m.commissioningCash?.value;
  const totalFundingSources = m.totalFundingSources?.value;
  const contractedSpaMtpa = m.contractedSpaMtpa !== undefined ? m.contractedSpaMtpa.value * (m.contractedSpaMtpa.mtpaMultiplier ?? 1) : undefined;
  const fixedLiquefactionFeePerMmbtu = m.fixedLiquefactionFeePerMmbtu?.value;
  const fixedTollRevenue = m.fixedTollRevenue?.value;
  const totalTerminalRevenue = m.totalTerminalRevenue?.value;
  const annualOmExpense = m.annualOmExpense !== undefined ? Math.abs(m.annualOmExpense.value) : undefined;
  const projectCfads = m.projectCfads?.value;
  const reportedSpaCoveragePct = normalizePct(m.contractedSpaCoveragePct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const spaWaltYears = normalizeYears(m.spaWaltYears);
  const igOfftakerSharePct = normalizePct(m.igOfftakerSharePct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const annualDebtService = m.annualDebtService?.value;
  const reportedDscr = m.projectDscrX?.value;
  const projectLlcrX = m.projectLlcrX?.value;

  const hasAnyMetric =
    nameplateCapacityMtpa !== undefined ||
    plantAvailabilityPct !== undefined ||
    annualLngExportMtpa !== undefined ||
    totalProjectCapex !== undefined ||
    fixedLiquefactionFeePerMmbtu !== undefined ||
    reportedSpaCoveragePct !== undefined ||
    spaWaltYears !== undefined ||
    igOfftakerSharePct !== undefined ||
    reportedDscr !== undefined ||
    projectLlcrX !== undefined ||
    parsed.buyers.length > 0;

  if (!parsed.hasLngAnchor || !hasAnyMetric) {
    warnings.push(
      "No LNG-Liquefaction, FSRU Regasification, or Energy-Export Terminal anchors detected (expected Nameplate MTPA, Plant Availability %, EPC CapEx / $/tpa, Fixed Liquefaction Toll $/MMBtu, SPA Take-or-Pay %, SPA WALT, IG Buyer Share, DSCR/LLCR, or SPA Buyer Schedule).",
    );
    return {
      version: CROSSFOOT_VERSION,
      sourceName: parsed.sourceName,
      periodLabel: parsed.periodLabel,
      currency: ccy,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        buyerCount: 0,
        lngScore: 0,
        lngGrade: "N/A",
      },
      buyers: [],
      checks: [],
      warnings,
    };
  }

  // ── 0. Formula Error Gate & Non-Negative Bounds Guard ──
  if (parsed.formulaErrors.length > 0) {
    checks.push({
      id: "LNG-ERR",
      kind: "LNG_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Zero Spreadsheet Formula Errors Across LNG Liquefaction Project Model",
      status: "FAIL",
      expectedValue: 0,
      actualValue: parsed.formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${parsed.formulaErrors.length} formula error cell(s) (${parsed.formulaErrors.slice(0, 5).map((r) => r.label).join(", ")}). Fail-closed audit gate triggered.`,
      refs: parsed.formulaErrors.slice(0, 8),
    });
  }

  const negRefs: LngLiquefactionCellRef[] = [];
  const negPairs: Array<MetricPoint | undefined> = [
    m.trainCount,
    m.nameplateCapacityMtpa,
    m.annualLngExportMtpa,
    m.epcLstkCapex,
    m.pipelineMarineCapex,
    m.ownersIdcCapex,
    m.totalProjectCapex,
    m.unitCapexPerTpa,
    m.projectDebtDrawn,
    m.sponsorEquity,
    m.commissioningCash,
    m.totalFundingSources,
    m.contractedSpaMtpa,
    m.fixedLiquefactionFeePerMmbtu,
    m.fixedTollRevenue,
    m.totalTerminalRevenue,
    m.annualDebtService,
    m.spaWaltYears,
    m.projectLlcrX,
  ];
  for (const pt of negPairs) {
    if (pt && pt.value < 0) negRefs.push(pt.ref);
  }
  if (reportedDscr !== undefined && reportedDscr < 0 && (projectCfads === undefined || projectCfads >= 0) && m.projectDscrX) {
    negRefs.push(m.projectDscrX.ref);
  }
  if (plantAvailabilityPct !== undefined && (plantAvailabilityPct < 0 || plantAvailabilityPct > 108.0) && m.plantAvailabilityPct) negRefs.push(m.plantAvailabilityPct.ref);
  if (reportedSpaCoveragePct !== undefined && (reportedSpaCoveragePct < 0 || reportedSpaCoveragePct > 108.0) && m.contractedSpaCoveragePct) negRefs.push(m.contractedSpaCoveragePct.ref);
  if (igOfftakerSharePct !== undefined && (igOfftakerSharePct < 0 || igOfftakerSharePct > 100.5) && m.igOfftakerSharePct) negRefs.push(m.igOfftakerSharePct.ref);
  for (const b of parsed.buyers) {
    if (
      (b.contractedMtpa !== undefined && b.contractedMtpa < 0) ||
      (b.annualTollRevenue !== undefined && b.annualTollRevenue < 0) ||
      (b.portfolioSharePct !== undefined && b.portfolioSharePct < 0) ||
      (b.contractTermYrs !== undefined && b.contractTermYrs < 0)
    ) {
      if (b.refs[0]) negRefs.push(b.refs[0]);
    }
  }
  if (negRefs.length > 0) {
    checks.push({
      id: "LNG-NEG",
      kind: "LNG_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Non-Negative & Physical Bounds Guard on LNG Liquefaction Metrics",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negRefs.length,
      unit: "COUNT",
      detail: `Detected ${negRefs.length} out-of-bounds or negative LNG terminal input(s).`,
      refs: negRefs.slice(0, 8),
    });
  }

  // ── 1. Capacity & Availability Physics ──
  if (nameplateCapacityMtpa !== undefined && plantAvailabilityPct !== undefined && annualLngExportMtpa !== undefined && nameplateCapacityMtpa > 0 && plantAvailabilityPct > 0) {
    const impliedMtpa = nameplateCapacityMtpa * (plantAvailabilityPct / 100);
    const tol = Math.max(0.05, impliedMtpa * 0.025);
    const diff = Math.abs(annualLngExportMtpa - impliedMtpa);
    const pass = diff <= tol;
    checks.push({
      id: "LNG-01A",
      kind: "LNG_CAPACITY_PHYSICS",
      category: "Liquefaction Train Capacity & Availability",
      title: "Annual LNG Export Volume (MTPA) = Nameplate Capacity (MTPA) × Plant Availability (%)",
      status: pass ? "PASS" : "FAIL",
      expectedValue: impliedMtpa,
      actualValue: annualLngExportMtpa,
      unit: "MTPA",
      detail: pass
        ? `Annual LNG output (${annualLngExportMtpa.toFixed(2)} MTPA) ties cleanly to Nameplate × Availability (${impliedMtpa.toFixed(2)} MTPA).`
        : `Throughput physics break: reported ${annualLngExportMtpa.toFixed(2)} MTPA vs implied ${impliedMtpa.toFixed(2)} MTPA (Δ=${diff.toFixed(2)} MTPA).`,
      refs: [m.annualLngExportMtpa!.ref, m.nameplateCapacityMtpa!.ref, m.plantAvailabilityPct!.ref],
    });
  }

  if (plantAvailabilityPct !== undefined) {
    const hardFloor = Math.min(80.0, minAvail);
    const status: "PASS" | "WARN" | "FAIL" =
      plantAvailabilityPct < hardFloor || plantAvailabilityPct > 108.0 ? "FAIL" : plantAvailabilityPct < minAvail ? "WARN" : "PASS";
    checks.push({
      id: "LNG-01B",
      kind: "LNG_CAPACITY_PHYSICS",
      category: "Liquefaction Train Capacity & Availability",
      title: `Liquefaction Plant Availability (>= ${minAvail.toFixed(1)}% / Reliability Distress < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minAvail,
      actualValue: plantAvailabilityPct,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Liquefaction plant availability (${plantAvailabilityPct.toFixed(1)}%) meets institutional reliability standard (>= ${minAvail.toFixed(1)}%).`
          : status === "WARN"
            ? `Plant availability (${plantAvailabilityPct.toFixed(1)}%) trails ${minAvail.toFixed(1)}% benchmark (elevated unscheduled downtime).`
            : `CRITICAL: Low plant availability (${plantAvailabilityPct.toFixed(1)}% < ${hardFloor.toFixed(1)}%) threatens SPA cargo delivery obligations.`,
      refs: [m.plantAvailabilityPct!.ref],
    });
  }

  // ── 2. EPC CapEx, Unit $/tpa & Funding Stack ──
  const capexParts = [epcLstkCapex, pipelineMarineCapex, ownersIdcCapex].filter((v): v is number => v !== undefined);
  let effCapex = totalProjectCapex;
  if (totalProjectCapex !== undefined && capexParts.length >= 2) {
    const calcCapex = capexParts.reduce((a, b) => a + b, 0);
    const tol = Math.max(mat, Math.abs(totalProjectCapex) * 0.005);
    const diff = Math.abs(totalProjectCapex - calcCapex);
    const pass = diff <= tol;
    checks.push({
      id: "LNG-02A",
      kind: "LNG_CAPEX_FUNDING",
      category: "EPC CapEx, $/tpa & Funding Stack",
      title: "Total Project CapEx = EPC LSTK + Pipeline/Marine Jetty + Owner's Cost/IDC",
      status: pass ? "PASS" : "FAIL",
      expectedValue: calcCapex,
      actualValue: totalProjectCapex,
      unit: "MONEY",
      detail: pass
        ? `Total Project CapEx (${formatMoney(totalProjectCapex, ccy)}) reconciles cleanly to component sum (${formatMoney(calcCapex, ccy)}).`
        : `EPC CapEx stack break: reported ${formatMoney(totalProjectCapex, ccy)} vs sum ${formatMoney(calcCapex, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs: [
        m.totalProjectCapex!.ref,
        ...(m.epcLstkCapex ? [m.epcLstkCapex.ref] : []),
        ...(m.pipelineMarineCapex ? [m.pipelineMarineCapex.ref] : []),
        ...(m.ownersIdcCapex ? [m.ownersIdcCapex.ref] : []),
      ],
    });
  } else if (effCapex === undefined && capexParts.length >= 2) {
    effCapex = capexParts.reduce((a, b) => a + b, 0);
  }

  let effUnitCapexPerTpa = reportedUnitCapexPerTpa;
  if (effCapex !== undefined && nameplateCapacityMtpa !== undefined && nameplateCapacityMtpa > 0) {
    const calcUnitTpa = effCapex / (nameplateCapacityMtpa * 1_000_000);
    effUnitCapexPerTpa = calcUnitTpa;
    if (reportedUnitCapexPerTpa !== undefined) {
      const tol = Math.max(5, calcUnitTpa * 0.01);
      const diff = Math.abs(reportedUnitCapexPerTpa - calcUnitTpa);
      const pass = diff <= tol;
      checks.push({
        id: "LNG-02E",
        kind: "LNG_CAPEX_FUNDING",
        category: "EPC CapEx, $/tpa & Funding Stack",
        title: "Unit Liquefaction CapEx ($/tpa) = Total Project CapEx / (Nameplate MTPA × 1,000,000)",
        status: pass ? "PASS" : "FAIL",
        expectedValue: calcUnitTpa,
        actualValue: reportedUnitCapexPerTpa,
        unit: "PER_TPA",
        detail: pass
          ? `Reported Unit CapEx (${formatVal(reportedUnitCapexPerTpa, "PER_TPA", ccy)}) reconciles to CapEx / Nameplate (${formatVal(calcUnitTpa, "PER_TPA", ccy)}).`
          : `Unit CapEx break: reported ${formatVal(reportedUnitCapexPerTpa, "PER_TPA", ccy)} vs calculated ${formatVal(calcUnitTpa, "PER_TPA", ccy)}.`,
        refs: [m.unitCapexPerTpa!.ref, ...(m.totalProjectCapex ? [m.totalProjectCapex.ref] : []), m.nameplateCapacityMtpa!.ref],
      });
    }
  }

  if (effUnitCapexPerTpa !== undefined) {
    // RT184-03: Only enforce USD $1,400/$1,850/tpa benchmark on USD models OR when caller explicitly specifies --max-capex-tpa!
    const enforceCapexBench = ccy === "USD" || opts?.maxCapexPerTpa !== undefined;
    if (enforceCapexBench) {
      const hardCap = Math.max(opts?.maxCapexPerTpa !== undefined ? maxCapexTpa * 1.32 : 1850, maxCapexTpa);
      const status: "PASS" | "WARN" | "FAIL" =
        effUnitCapexPerTpa > hardCap ? "FAIL" : effUnitCapexPerTpa > maxCapexTpa ? "WARN" : "PASS";
      checks.push({
        id: "LNG-02C",
        kind: "LNG_CAPEX_FUNDING",
        category: "EPC CapEx, $/tpa & Funding Stack",
        title: `Unit Liquefaction CapEx Benchmark (<= ${formatVal(maxCapexTpa, "PER_TPA", ccy)} / Overrun > ${formatVal(hardCap, "PER_TPA", ccy)})`,
        status,
        expectedValue: maxCapexTpa,
        actualValue: effUnitCapexPerTpa,
        unit: "PER_TPA",
        detail:
          status === "PASS"
            ? `Unit liquefaction CapEx (${formatVal(effUnitCapexPerTpa, "PER_TPA", ccy)}) is competitive with Gulf Coast / global brownfield benchmarks.`
            : status === "WARN"
              ? `Unit liquefaction CapEx (${formatVal(effUnitCapexPerTpa, "PER_TPA", ccy)}) exceeds ${formatVal(maxCapexTpa, "PER_TPA", ccy)} target.`
              : `CRITICAL: Unit liquefaction CapEx (${formatVal(effUnitCapexPerTpa, "PER_TPA", ccy)} > ${formatVal(hardCap, "PER_TPA", ccy)}) signals severe EPC cost overrun.`,
        refs: [
          ...(m.unitCapexPerTpa ? [m.unitCapexPerTpa.ref] : []),
          ...(m.totalProjectCapex ? [m.totalProjectCapex.ref] : []),
          ...(m.nameplateCapacityMtpa ? [m.nameplateCapacityMtpa.ref] : []),
        ],
      });
    } else {
      warnings.push(
        `Unit liquefaction CapEx (${formatVal(effUnitCapexPerTpa, "PER_TPA", ccy)}) is denominated in ${ccy}; skipped default USD $1,400/tpa benchmark (pass --max-capex-tpa in ${ccy} to enforce).`,
      );
    }
  }

  const fundingParts = [projectDebtDrawn, sponsorEquity, commissioningCash].filter((v): v is number => v !== undefined);
  if (totalFundingSources !== undefined && fundingParts.length >= 2) {
    const calcFund = fundingParts.reduce((a, b) => a + b, 0);
    const tol = Math.max(mat, Math.abs(totalFundingSources) * 0.005);
    const diff = Math.abs(totalFundingSources - calcFund);
    const pass = diff <= tol;
    checks.push({
      id: "LNG-02D",
      kind: "LNG_CAPEX_FUNDING",
      category: "EPC CapEx, $/tpa & Funding Stack",
      title: "Total Funding Sources = Project Debt + Sponsor Equity + Pre-Completion Commissioning Cash",
      status: pass ? "PASS" : "FAIL",
      expectedValue: calcFund,
      actualValue: totalFundingSources,
      unit: "MONEY",
      detail: pass
        ? `Total Funding Sources (${formatMoney(totalFundingSources, ccy)}) ties cleanly to capital-stack components (${formatMoney(calcFund, ccy)}).`
        : `Funding stack break: reported ${formatMoney(totalFundingSources, ccy)} vs sum ${formatMoney(calcFund, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs: [
        m.totalFundingSources!.ref,
        ...(m.projectDebtDrawn ? [m.projectDebtDrawn.ref] : []),
        ...(m.sponsorEquity ? [m.sponsorEquity.ref] : []),
        ...(m.commissioningCash ? [m.commissioningCash.ref] : []),
      ],
    });
  }

  const effFunding = totalFundingSources ?? (fundingParts.length >= 2 ? fundingParts.reduce((a, b) => a + b, 0) : undefined);
  if (effCapex !== undefined && effFunding !== undefined) {
    const tol = Math.max(mat, Math.abs(effCapex) * 0.005);
    const diff = Math.abs(effFunding - effCapex);
    const pass = effFunding >= effCapex - tol && diff <= tol;
    checks.push({
      id: "LNG-02B",
      kind: "LNG_CAPEX_FUNDING",
      category: "EPC CapEx, $/tpa & Funding Stack",
      title: "Sources & Uses Tie: Total Funding Sources Reconciles to Total Project CapEx",
      status: effFunding < effCapex - tol ? "FAIL" : pass ? "PASS" : "WARN",
      expectedValue: effCapex,
      actualValue: effFunding,
      unit: "MONEY",
      detail:
        effFunding < effCapex - tol
          ? `CRITICAL: Unfunded LNG CapEx shortfall of ${formatMoney(effCapex - effFunding, ccy)}.`
          : pass
            ? `Project funding stack (${formatMoney(effFunding, ccy)}) reconciles cleanly to Total Project CapEx (${formatMoney(effCapex, ccy)}).`
            : `Funding surplus of ${formatMoney(effFunding - effCapex, ccy)} above Total CapEx (verify DSRA / working capital reserve).`,
      refs: [...(m.totalFundingSources ? [m.totalFundingSources.ref] : []), ...(m.totalProjectCapex ? [m.totalProjectCapex.ref] : [])],
    });
  }

  // ── 3. Fixed Liquefaction Toll Revenue & CFADS Bridge ──
  const effSpaMtpa =
    contractedSpaMtpa ??
    (nameplateCapacityMtpa !== undefined && reportedSpaCoveragePct !== undefined ? nameplateCapacityMtpa * (reportedSpaCoveragePct / 100) : undefined);
  if (effSpaMtpa !== undefined && fixedLiquefactionFeePerMmbtu !== undefined && fixedTollRevenue !== undefined && effSpaMtpa > 0 && fixedLiquefactionFeePerMmbtu > 0) {
    const impliedTollRev = effSpaMtpa * MMBTU_PER_MTPA * fixedLiquefactionFeePerMmbtu;
    const tol = Math.max(mat, impliedTollRev * 0.03); // 3% allows 51.7 vs 52.0 MMBtu/t LNG HHV conventions
    const diff = Math.abs(fixedTollRevenue - impliedTollRev);
    const pass = diff <= tol;
    checks.push({
      id: "LNG-03A",
      kind: "LNG_TOLL_CFADS",
      category: "Fixed Liquefaction Toll & CFADS",
      title: "Fixed Liquefaction Toll Revenue = Contracted SPA MTPA × 51.7M MMBtu/MTPA × Fixed Fee ($/MMBtu)",
      status: pass ? "PASS" : "FAIL",
      expectedValue: impliedTollRev,
      actualValue: fixedTollRevenue,
      unit: "MONEY",
      detail: pass
        ? `Fixed liquefaction toll revenue (${formatMoney(fixedTollRevenue, ccy)}) reconciles to SPA MTPA × 51.7M MMBtu × ${formatVal(fixedLiquefactionFeePerMmbtu, "PER_MMBTU", ccy)} (${formatMoney(impliedTollRev, ccy)}).`
        : `Toll revenue break: reported ${formatMoney(fixedTollRevenue, ccy)} vs implied ${formatMoney(impliedTollRev, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs: [
        m.fixedTollRevenue!.ref,
        ...(m.contractedSpaMtpa ? [m.contractedSpaMtpa.ref] : []),
        m.fixedLiquefactionFeePerMmbtu!.ref,
      ],
    });
  }

  const effTermRev = totalTerminalRevenue ?? fixedTollRevenue;
  if (effTermRev !== undefined && annualOmExpense !== undefined && projectCfads !== undefined) {
    // RT184-04: When Total Terminal Revenue includes 115% Henry Hub feedgas pass-through (> fixedTollRevenue * 1.1) and CFADS ties cleanly to Fixed Toll Revenue − O&M, reconcile on net fixed-toll margin!
    const tollCfads = fixedTollRevenue !== undefined ? fixedTollRevenue - annualOmExpense : undefined;
    const isFeedgasPassThrough =
      totalTerminalRevenue !== undefined &&
      fixedTollRevenue !== undefined &&
      totalTerminalRevenue > fixedTollRevenue * 1.1 &&
      tollCfads !== undefined &&
      Math.abs(projectCfads - tollCfads) <= Math.max(mat, Math.abs(fixedTollRevenue) * 0.01);
    const revBase = isFeedgasPassThrough ? fixedTollRevenue! : effTermRev;
    const calcCfads = revBase - annualOmExpense;
    const tol = Math.max(mat, Math.abs(revBase) * 0.01);
    const diff = Math.abs(projectCfads - calcCfads);
    const pass = diff <= tol;
    if (isFeedgasPassThrough) {
      warnings.push(
        `Total Terminal Revenue (${formatMoney(totalTerminalRevenue!, ccy)}) exceeds Fixed Liquefaction Toll Revenue (${formatMoney(fixedTollRevenue!, ccy)}) — consistent with 115% Henry Hub feedgas pass-through; CFADS reconciled cleanly to Fixed Toll − O&M.`,
      );
    }
    checks.push({
      id: "LNG-03B",
      kind: "LNG_TOLL_CFADS",
      category: "Fixed Liquefaction Toll & CFADS",
      title: isFeedgasPassThrough ? "Project CFADS = Fixed Liquefaction Toll Revenue − Annual O&M (Net of Feedgas Pass-Through)" : "Project CFADS = Terminal Revenue − Annual O&M Expense",
      status: pass ? "PASS" : "FAIL",
      expectedValue: calcCfads,
      actualValue: projectCfads,
      unit: "MONEY",
      detail: pass
        ? `Project CFADS (${formatMoney(projectCfads, ccy)}) reconciles cleanly to ${isFeedgasPassThrough ? "Fixed Toll" : "Revenue"} − O&M (${formatMoney(calcCfads, ccy)}).`
        : `CFADS bridge break: reported ${formatMoney(projectCfads, ccy)} vs Revenue − O&M ${formatMoney(calcCfads, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs: [
        m.projectCfads!.ref,
        ...(isFeedgasPassThrough ? [m.fixedTollRevenue!.ref] : m.totalTerminalRevenue ? [m.totalTerminalRevenue.ref] : m.fixedTollRevenue ? [m.fixedTollRevenue.ref] : []),
        m.annualOmExpense!.ref,
      ],
    });
  }

  // ── 4. Long-Term SPA Coverage, WALT & IG Buyer Mix ──
  // RT184-08: Cross-check reported SPA Coverage % vs Contracted SPA MTPA / Nameplate Capacity!
  if (reportedSpaCoveragePct !== undefined && contractedSpaMtpa !== undefined && nameplateCapacityMtpa !== undefined && nameplateCapacityMtpa > 0) {
    const calcSpaCov = (contractedSpaMtpa / nameplateCapacityMtpa) * 100;
    const diff = Math.abs(reportedSpaCoveragePct - calcSpaCov);
    const pass = diff <= 2.0 + 1e-9;
    checks.push({
      id: "LNG-04A",
      kind: "LNG_SPA_CREDIT",
      category: "Long-Term SPA Coverage & Offtaker Credit",
      title: "SPA Coverage (%) = Contracted SPA Volume (MTPA) / Nameplate Capacity (MTPA)",
      status: pass ? "PASS" : "FAIL",
      expectedValue: calcSpaCov,
      actualValue: reportedSpaCoveragePct,
      unit: "PCT",
      detail: pass
        ? `Reported SPA coverage (${reportedSpaCoveragePct.toFixed(1)}%) reconciles to Contracted SPA / Nameplate (${calcSpaCov.toFixed(1)}%).`
        : `SPA coverage mismatch: reported ${reportedSpaCoveragePct.toFixed(1)}% vs Contracted SPA / Nameplate ${calcSpaCov.toFixed(1)}% (Δ=${diff.toFixed(1)} pp).`,
      refs: [m.contractedSpaCoveragePct!.ref, m.contractedSpaMtpa!.ref, m.nameplateCapacityMtpa!.ref],
    });
  }
  const effSpaCovPct =
    reportedSpaCoveragePct ??
    (contractedSpaMtpa !== undefined && nameplateCapacityMtpa !== undefined && nameplateCapacityMtpa > 0
      ? (contractedSpaMtpa / nameplateCapacityMtpa) * 100
      : undefined);
  if (effSpaCovPct !== undefined) {
    const hardFloor = Math.min(65.0, minSpaCov);
    const status: "PASS" | "WARN" | "FAIL" =
      effSpaCovPct < hardFloor || effSpaCovPct > 108.0 ? "FAIL" : effSpaCovPct < minSpaCov ? "WARN" : "PASS";
    checks.push({
      id: "LNG-04",
      kind: "LNG_SPA_CREDIT",
      category: "Long-Term SPA Coverage & Offtaker Credit",
      title: `Long-Term SPA Take-or-Pay Coverage (>= ${minSpaCov.toFixed(1)}% / Merchant Exposure Breach < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minSpaCov,
      actualValue: effSpaCovPct,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Contracted SPA coverage (${effSpaCovPct.toFixed(1)}% of nameplate) satisfies LNG project-finance bankability floor (>= ${minSpaCov.toFixed(1)}%).`
          : status === "WARN"
            ? `Contracted SPA coverage (${effSpaCovPct.toFixed(1)}%) trails ${minSpaCov.toFixed(1)}% target (elevated JKM/TTF merchant cargo exposure).`
            : `CRITICAL: Uncontracted merchant exposure — SPA coverage (${effSpaCovPct.toFixed(1)}%) breaches ${hardFloor.toFixed(1)}% hard floor.`,
      refs: [
        ...(m.contractedSpaCoveragePct ? [m.contractedSpaCoveragePct.ref] : []),
        ...(m.contractedSpaMtpa ? [m.contractedSpaMtpa.ref] : []),
        ...(m.nameplateCapacityMtpa ? [m.nameplateCapacityMtpa.ref] : []),
      ],
    });
  }

  if (spaWaltYears !== undefined) {
    const hardFloor = Math.min(10.0, minWalt);
    const status: "PASS" | "WARN" | "FAIL" =
      spaWaltYears < hardFloor ? "FAIL" : spaWaltYears < minWalt ? "WARN" : "PASS";
    checks.push({
      id: "LNG-04B",
      kind: "LNG_SPA_CREDIT",
      category: "Long-Term SPA Coverage & Offtaker Credit",
      title: `SPA Weighted-Average Remaining Term (>= ${minWalt.toFixed(1)} yrs / Debt-Tail Mismatch < ${hardFloor.toFixed(1)} yrs)`,
      status,
      expectedValue: minWalt,
      actualValue: spaWaltYears,
      unit: "YEARS",
      detail:
        status === "PASS"
          ? `SPA contract WALT (${spaWaltYears.toFixed(1)} yrs) fully covers long-term senior project bond / bank amortization (>= ${minWalt.toFixed(1)} yrs).`
          : status === "WARN"
            ? `SPA contract WALT (${spaWaltYears.toFixed(1)} yrs) sits below ${minWalt.toFixed(1)} yr institutional target.`
            : `CRITICAL: Short SPA WALT (${spaWaltYears.toFixed(1)} yrs < ${hardFloor.toFixed(1)} yrs) creates severe re-contracting tail risk.`,
      refs: [m.spaWaltYears!.ref],
    });
  }

  // Pre-select primary SPA buyers table so IG Buyer Share (LNG-04C) can be derived from buyer ratings when omitted!
  const tablesByIdx = new Map<number, LngSpaBuyer[]>();
  for (const b of parsed.buyers) {
    const k = b.tableIdx ?? 0;
    const arr = tablesByIdx.get(k) ?? [];
    arr.push(b);
    tablesByIdx.set(k, arr);
  }
  let preferredTblIdx = 0;
  let bestTblScore = -1;
  for (const [idx, rows] of tablesByIdx.entries()) {
    const hasExplicitSpaHdr = parsed.buyerTableIndices?.has(idx) ? 10 : 0;
    const knownHits = rows.filter((b) => matchKnownLngBuyerGroup(b.buyerGroup ?? "") || matchKnownLngBuyerGroup(b.buyerName)).length;
    const hasMtpaOrShare = rows.some((b) => b.contractedMtpa !== undefined || b.portfolioSharePct !== undefined) ? 3 : 0;
    const scoreTbl = hasExplicitSpaHdr + knownHits * 2 + hasMtpaOrShare + Math.min(rows.length, 5);
    if (scoreTbl > bestTblScore) {
      bestTblScore = scoreTbl;
      preferredTblIdx = idx;
    }
  }
  const primaryBuyers = tablesByIdx.get(preferredTblIdx) ?? [];

  // RT184-09: Derive Investment-Grade (IG) buyer share from SPA_Buyers credit ratings when summary row is omitted!
  let effIgOfftakerSharePct = igOfftakerSharePct;
  let derivedIgFromBuyers = false;
  if (effIgOfftakerSharePct === undefined && primaryBuyers.length > 0) {
    let ratedWeight = 0;
    let igWeight = 0;
    for (const b of primaryBuyers) {
      const igFlag = isInvestmentGradeRating(b.creditRating);
      if (igFlag === undefined) continue;
      const w = b.contractedMtpa ?? b.annualTollRevenue ?? b.portfolioSharePct ?? 1;
      if (w <= 0) continue;
      ratedWeight += w;
      if (igFlag) igWeight += w;
    }
    if (ratedWeight > 0) {
      effIgOfftakerSharePct = (igWeight / ratedWeight) * 100;
      derivedIgFromBuyers = true;
    }
  }

  if (effIgOfftakerSharePct !== undefined) {
    const hardFloor = Math.min(55.0, minIg);
    const status: "PASS" | "WARN" | "FAIL" =
      effIgOfftakerSharePct < hardFloor || effIgOfftakerSharePct > 100.5 ? "FAIL" : effIgOfftakerSharePct < minIg ? "WARN" : "PASS";
    checks.push({
      id: "LNG-04C",
      kind: "LNG_SPA_CREDIT",
      category: "Long-Term SPA Coverage & Offtaker Credit",
      title: `Investment-Grade (IG) Offtaker Mix (>= ${minIg.toFixed(1)}% / Sub-IG Credit Breach < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minIg,
      actualValue: effIgOfftakerSharePct,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Investment-Grade SPA buyer share (${effIgOfftakerSharePct.toFixed(1)}%${derivedIgFromBuyers ? ", derived from buyer ratings" : ""}) meets Moody's/S&P BBB- project-bond threshold (>= ${minIg.toFixed(1)}%).`
          : status === "WARN"
            ? `IG buyer share (${effIgOfftakerSharePct.toFixed(1)}%${derivedIgFromBuyers ? ", derived from buyer ratings" : ""}) trails ${minIg.toFixed(1)}% target.`
            : `CRITICAL: Weak counterparty credit — IG buyer share (${effIgOfftakerSharePct.toFixed(1)}%${derivedIgFromBuyers ? ", derived from buyer ratings" : ""}) breaches ${hardFloor.toFixed(1)}% floor.`,
      refs: m.igOfftakerSharePct ? [m.igOfftakerSharePct.ref] : primaryBuyers.flatMap((b) => b.refs.slice(0, 1)).slice(0, 6),
    });
  }

  // ── 5. Project Debt Coverage (DSCR & LLCR) ──
  let effDscr = reportedDscr;
  let invalidDebtService = false;
  if (projectCfads !== undefined && annualDebtService !== undefined) {
    if (annualDebtService <= 0) {
      invalidDebtService = true;
      effDscr = undefined;
      checks.push({
        id: "LNG-05A",
        kind: "LNG_DSCR_LLCR",
        category: "Project Debt Coverage (DSCR & LLCR)",
        title: "Project DSCR = Project CFADS / Annual Debt Service",
        status: "FAIL",
        expectedValue: minDscr,
        actualValue: undefined,
        unit: "MULTIPLE",
        detail: `Annual Debt Service is non-positive (${formatMoney(annualDebtService, ccy)}); fail-closed DSCR breach.`,
        refs: [m.annualDebtService!.ref],
      });
    } else {
      const calcDscr = projectCfads / annualDebtService;
      effDscr = calcDscr;
      if (reportedDscr !== undefined) {
        const diff = Math.abs(reportedDscr - calcDscr);
        const pass = diff <= 0.03 + 1e-9;
        checks.push({
          id: "LNG-05A",
          kind: "LNG_DSCR_LLCR",
          category: "Project Debt Coverage (DSCR & LLCR)",
          title: "Project DSCR = Project CFADS / Annual Debt Service",
          status: pass ? "PASS" : "FAIL",
          expectedValue: calcDscr,
          actualValue: reportedDscr,
          unit: "MULTIPLE",
          detail: pass
            ? `Reported Project DSCR (${reportedDscr.toFixed(2)}x) reconciles cleanly to CFADS / Debt Service (${calcDscr.toFixed(2)}x).`
            : `Project DSCR break: reported ${reportedDscr.toFixed(2)}x vs calculated ${calcDscr.toFixed(2)}x (Δ=${diff.toFixed(2)}x).`,
          refs: [m.projectDscrX!.ref, m.projectCfads!.ref, m.annualDebtService!.ref],
        });
      }
    }
  }

  if (effDscr !== undefined && !invalidDebtService) {
    const hardFloor = Math.min(1.15, minDscr);
    const status: "PASS" | "WARN" | "FAIL" =
      effDscr < hardFloor ? "FAIL" : effDscr < minDscr ? "WARN" : "PASS";
    checks.push({
      id: "LNG-05",
      kind: "LNG_DSCR_LLCR",
      category: "Project Debt Coverage (DSCR & LLCR)",
      title: `LNG Project DSCR Covenant (>= ${minDscr.toFixed(2)}x / Default Breach < ${hardFloor.toFixed(2)}x)`,
      status,
      expectedValue: minDscr,
      actualValue: effDscr,
      unit: "MULTIPLE",
      detail:
        status === "PASS"
          ? `Project DSCR (${effDscr.toFixed(2)}x) clears distribution lock-up covenant (>= ${minDscr.toFixed(2)}x).`
          : status === "WARN"
            ? `Project DSCR (${effDscr.toFixed(2)}x) triggers cash-sweep lock-up below ${minDscr.toFixed(2)}x.`
            : `CRITICAL: Project DSCR (${effDscr.toFixed(2)}x) breaches event-of-default trigger (< ${hardFloor.toFixed(2)}x).`,
      refs: [
        ...(m.projectDscrX ? [m.projectDscrX.ref] : []),
        ...(m.projectCfads ? [m.projectCfads.ref] : []),
        ...(m.annualDebtService ? [m.annualDebtService.ref] : []),
      ],
    });
  }

  if (projectLlcrX !== undefined) {
    const status: "PASS" | "WARN" | "FAIL" =
      projectLlcrX < 1.2 ? "FAIL" : projectLlcrX < 1.5 ? "WARN" : "PASS";
    checks.push({
      id: "LNG-05B",
      kind: "LNG_DSCR_LLCR",
      category: "Project Debt Coverage (DSCR & LLCR)",
      title: "Loan Life Coverage Ratio (LLCR >= 1.50x / Hard Breach < 1.20x)",
      status,
      expectedValue: 1.5,
      actualValue: projectLlcrX,
      unit: "MULTIPLE",
      detail:
        status === "PASS"
          ? `Project LLCR (${projectLlcrX.toFixed(2)}x) confirms NPV of SPA cash flows covers senior debt (>= 1.50x).`
          : status === "WARN"
            ? `Project LLCR (${projectLlcrX.toFixed(2)}x) trails 1.50x project-bond guideline.`
            : `CRITICAL: Project LLCR (${projectLlcrX.toFixed(2)}x < 1.20x) breaches bankability floor.`,
      refs: [m.projectLlcrX!.ref],
    });
  }

  // ── 6. SPA Buyer Schedule Tie & Concentration ──
  let scheduleSumMtpa: number | undefined;
  let scheduleSumRevenue: number | undefined;
  let maxBuyerSharePct: number | undefined;

  for (const b of primaryBuyers) {
    if (b._singleBareOneShare) {
      const denomMtpa = effSpaMtpa ?? nameplateCapacityMtpa;
      if (
        (b.contractedMtpa !== undefined && denomMtpa !== undefined && denomMtpa > 0 && b.contractedMtpa / denomMtpa < 0.2) ||
        (b.contractedMtpa === undefined && b.annualTollRevenue !== undefined && fixedTollRevenue !== undefined && fixedTollRevenue > 0 && b.annualTollRevenue / fixedTollRevenue < 0.2)
      ) {
        b.portfolioSharePct = 1.0;
      }
      delete b._singleBareOneShare;
    }
  }

  if (primaryBuyers.length > 0) {
    const mtpaVals = primaryBuyers.map((b) => b.contractedMtpa).filter((v): v is number => v !== undefined);
    const revVals = primaryBuyers.map((b) => b.annualTollRevenue).filter((v): v is number => v !== undefined);
    if (revVals.length > 0) scheduleSumRevenue = revVals.reduce((a, b) => a + b, 0);
    if (mtpaVals.length > 0) {
      scheduleSumMtpa = mtpaVals.reduce((a, b) => a + b, 0);
      const targetMtpa = effSpaMtpa ?? nameplateCapacityMtpa;
      if (targetMtpa !== undefined && targetMtpa > 0) {
        const capCeiling = nameplateCapacityMtpa !== undefined && nameplateCapacityMtpa > 0 ? nameplateCapacityMtpa * 1.08 : targetMtpa * 1.05;
        const exceedsCap = scheduleSumMtpa > capCeiling + 0.05;
        const tol = Math.max(0.05, targetMtpa * 0.03);
        const tiesTarget = Math.abs(scheduleSumMtpa - targetMtpa) <= tol;
        const tiesNameplate = nameplateCapacityMtpa !== undefined && Math.abs(scheduleSumMtpa - nameplateCapacityMtpa) <= Math.max(0.05, nameplateCapacityMtpa * 0.03);
        const pass = !exceedsCap && (tiesTarget || tiesNameplate);
        if (primaryBuyers.length >= 2 || exceedsCap || (primaryBuyers[0]!.portfolioSharePct ?? 0) >= 95) {
          checks.push({
            id: "LNG-06A",
            kind: "LNG_BUYER_SCHEDULE",
            category: "SPA Buyer Schedule & Concentration",
            title: "SPA Buyer Schedule MTPA Reconciles to Contracted SPA / Nameplate Capacity",
            status: exceedsCap ? "FAIL" : pass ? "PASS" : "FAIL",
            expectedValue: targetMtpa,
            actualValue: scheduleSumMtpa,
            unit: "MTPA",
            detail: exceedsCap
              ? `CRITICAL: SPA buyer schedule over-allocates ${scheduleSumMtpa.toFixed(2)} MTPA above terminal capacity (${capCeiling.toFixed(2)} MTPA).`
              : pass
                ? `SPA buyer schedule (${scheduleSumMtpa.toFixed(2)} MTPA) reconciles cleanly to contracted volume (${targetMtpa.toFixed(2)} MTPA).`
                : `SPA volume mismatch: schedule sums to ${scheduleSumMtpa.toFixed(2)} MTPA vs expected ${targetMtpa.toFixed(2)} MTPA.`,
            refs: [
              ...(m.contractedSpaMtpa ? [m.contractedSpaMtpa.ref] : m.nameplateCapacityMtpa ? [m.nameplateCapacityMtpa.ref] : []),
              ...primaryBuyers.flatMap((b) => b.refs.slice(0, 1)).slice(0, 6),
            ],
          });
        }
      }
    } else if (scheduleSumRevenue !== undefined && fixedTollRevenue !== undefined && fixedTollRevenue > 0) {
      // RT184-10: Revenue-only SPA buyer schedule reconciliation against Fixed Liquefaction Toll Revenue!
      const tol = Math.max(mat, fixedTollRevenue * 0.03);
      const exceedsRev = scheduleSumRevenue > fixedTollRevenue + tol;
      const diff = Math.abs(scheduleSumRevenue - fixedTollRevenue);
      const pass = !exceedsRev && diff <= tol;
      if (primaryBuyers.length >= 2 || exceedsRev || (primaryBuyers[0]!.portfolioSharePct ?? 0) >= 95) {
        checks.push({
          id: "LNG-06A",
          kind: "LNG_BUYER_SCHEDULE",
          category: "SPA Buyer Schedule & Concentration",
          title: "SPA Buyer Schedule Revenue Reconciles to Fixed Liquefaction Toll Revenue",
          status: exceedsRev ? "FAIL" : pass ? "PASS" : "FAIL",
          expectedValue: fixedTollRevenue,
          actualValue: scheduleSumRevenue,
          unit: "MONEY",
          detail: exceedsRev
            ? `CRITICAL: SPA buyer revenue schedule (${formatMoney(scheduleSumRevenue, ccy)}) exceeds Fixed Liquefaction Toll Revenue (${formatMoney(fixedTollRevenue, ccy)}).`
            : pass
              ? `SPA buyer revenue schedule (${formatMoney(scheduleSumRevenue, ccy)}) reconciles cleanly to Fixed Liquefaction Toll Revenue.`
              : `SPA buyer revenue mismatch: schedule sums to ${formatMoney(scheduleSumRevenue, ccy)} vs Fixed Toll Revenue ${formatMoney(fixedTollRevenue, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
          refs: [m.fixedTollRevenue!.ref, ...primaryBuyers.flatMap((b) => b.refs.slice(0, 1)).slice(0, 6)],
        });
      }
    }

    const mtpaDenom = nameplateCapacityMtpa !== undefined && nameplateCapacityMtpa > 0 ? nameplateCapacityMtpa : scheduleSumMtpa && scheduleSumMtpa > 0 ? scheduleSumMtpa : undefined;
    const revDenom = fixedTollRevenue !== undefined && fixedTollRevenue > 0 ? fixedTollRevenue : scheduleSumRevenue && scheduleSumRevenue > 0 ? scheduleSumRevenue : undefined;
    const groupShares = new Map<string, { share: number; refs: LngLiquefactionCellRef[] }>();
    let totalExplicitShare = 0;
    let hasExplicitShare = false;
    for (const b of primaryBuyers) {
      let sh = b.portfolioSharePct;
      if (sh !== undefined) {
        totalExplicitShare += sh;
        hasExplicitShare = true;
      } else if (b.contractedMtpa !== undefined && mtpaDenom !== undefined) {
        sh = (b.contractedMtpa / mtpaDenom) * 100;
      } else if (b.annualTollRevenue !== undefined && revDenom !== undefined) {
        sh = (b.annualTollRevenue / revDenom) * 100;
      }
      if (sh === undefined || !Number.isFinite(sh)) continue;
      if (isAggregateBucket(b.buyerName)) continue;
      const grpKey = (b.buyerGroup || b.buyerName).trim();
      const prev = groupShares.get(grpKey) ?? { share: 0, refs: [] };
      prev.share += sh;
      if (b.refs[0]) prev.refs.push(b.refs[0]);
      groupShares.set(grpKey, prev);
    }

    if (hasExplicitShare && totalExplicitShare > 100.5) {
      checks.push({
        id: "LNG-06C",
        kind: "LNG_BUYER_SCHEDULE",
        category: "SPA Buyer Schedule & Concentration",
        title: "SPA Buyer Allocation Shares Do Not Exceed 100%",
        status: "FAIL",
        expectedValue: 100,
        actualValue: totalExplicitShare,
        unit: "PCT",
        detail: `SPA buyer schedule shares sum to ${totalExplicitShare.toFixed(2)}% (> 100%), indicating double-counted liquefaction capacity.`,
        refs: primaryBuyers.flatMap((b) => b.refs.slice(0, 1)).slice(0, 6),
      });
    }

    let topName = "";
    let topShare = -1;
    let topRefs: LngLiquefactionCellRef[] = [];
    for (const [grp, info] of groupShares.entries()) {
      if (info.share > topShare) {
        topShare = info.share;
        topName = grp;
        topRefs = info.refs;
      }
    }
    if (topShare >= 0) {
      maxBuyerSharePct = topShare;
      const hardCap = Math.max(50.0, maxBuyer);
      const status: "PASS" | "WARN" | "FAIL" =
        topShare > hardCap ? "FAIL" : topShare > maxBuyer ? "WARN" : "PASS";
      checks.push({
        id: "LNG-06B",
        kind: "LNG_BUYER_SCHEDULE",
        category: "SPA Buyer Schedule & Concentration",
        title: `Single-SPA Buyer Concentration (<= ${maxBuyer.toFixed(1)}% / Hard Cap > ${hardCap.toFixed(1)}%)`,
        status,
        expectedValue: maxBuyer,
        actualValue: topShare,
        unit: "PCT",
        detail:
          status === "PASS"
            ? `Largest SPA buyer (${topName}: ${topShare.toFixed(1)}%) complies with single-buyer diversification cap (<= ${maxBuyer.toFixed(1)}%).`
            : status === "WARN"
              ? `Single-buyer concentration (${topName}: ${topShare.toFixed(1)}%) exceeds ${maxBuyer.toFixed(1)}% guideline.`
              : `CRITICAL: Single-buyer concentration (${topName}: ${topShare.toFixed(1)}% > ${hardCap.toFixed(1)}%) creates severe offtaker dependency.`,
        refs: topRefs.slice(0, 4),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: LngLiquefactionReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let score = 100 - failCount * 16 - warningCount * 6;
  if (failCount > 0) score = Math.min(score, 65);
  if (parsed.formulaErrors.length > 0 || negRefs.length > 0) score = Math.min(score, 40);
  score = Math.max(0, Math.min(100, Math.round(score)));
  const grade: LngLiquefactionMetrics["lngGrade"] =
    checks.length === 0
      ? "N/A"
      : score >= 95
        ? "A+"
        : score >= 88
          ? "A"
          : score >= 78
            ? "B"
            : score >= 68
              ? "C"
              : score >= 55
                ? "D"
                : "F";

  return {
    version: CROSSFOOT_VERSION,
    sourceName: parsed.sourceName,
    periodLabel: parsed.periodLabel,
    currency: ccy,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      trainCount,
      nameplateCapacityMtpa,
      plantAvailabilityPct,
      annualLngExportMtpa,
      epcLstkCapex,
      pipelineMarineCapex,
      ownersIdcCapex,
      totalProjectCapex: effCapex,
      unitCapexPerTpa: effUnitCapexPerTpa,
      projectDebtDrawn,
      sponsorEquity,
      commissioningCash,
      totalFundingSources: effFunding,
      contractedSpaMtpa: effSpaMtpa,
      fixedLiquefactionFeePerMmbtu,
      fixedTollRevenue,
      totalTerminalRevenue: effTermRev,
      annualOmExpense,
      projectCfads,
      contractedSpaCoveragePct: effSpaCovPct,
      spaWaltYears,
      igOfftakerSharePct: effIgOfftakerSharePct,
      annualDebtService,
      projectDscrX: effDscr,
      projectLlcrX,
      buyerCount: primaryBuyers.length,
      scheduleSumMtpa,
      scheduleSumRevenue,
      maxBuyerSharePct,
      lngScore: score,
      lngGrade: grade,
    },
    buyers: primaryBuyers,
    checks,
    warnings,
  };
}

export function renderLngLiquefactionMarkdown(
  report: LngLiquefactionReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional LNG-Liquefaction, FSRU & Energy-Export Terminal Audit Memo`,
    ``,
    `- **Engine Version:** v${report.version}`,
    `- **Terminal / Sponsor:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period / Currency:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} (${ccy})`,
    `- **Overall Verdict:** **${report.overallStatus}** — LNG Terminal Integrity Score **${m.lngScore}/100 (${m.lngGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    ``,
    `## Key Liquefaction, EPC CapEx, SPA & Coverage Metrics (${ccy})`,
    ``,
    `| Metric | Value |`,
    `| --- | --- |`,
    `| Trains / Nameplate Capacity / Availability / Export Output | ${m.trainCount !== undefined ? Math.round(m.trainCount) : "—"} / ${m.nameplateCapacityMtpa !== undefined ? `${m.nameplateCapacityMtpa.toFixed(2)} MTPA` : "—"} / ${m.plantAvailabilityPct !== undefined ? `${m.plantAvailabilityPct.toFixed(1)}%` : "—"} / ${m.annualLngExportMtpa !== undefined ? `${m.annualLngExportMtpa.toFixed(2)} MTPA` : "—"} |`,
    `| Total Project CapEx / Unit CapEx ($/tpa) / Total Funding | ${m.totalProjectCapex !== undefined ? formatMoney(m.totalProjectCapex, ccy) : "—"} / ${formatVal(m.unitCapexPerTpa, "PER_TPA", ccy)} / ${m.totalFundingSources !== undefined ? formatMoney(m.totalFundingSources, ccy) : "—"} |`,
    `| Fixed Toll Fee / Fixed Toll Revenue / Project CFADS | ${formatVal(m.fixedLiquefactionFeePerMmbtu, "PER_MMBTU", ccy)} / ${m.fixedTollRevenue !== undefined ? formatMoney(m.fixedTollRevenue, ccy) : "—"} / ${m.projectCfads !== undefined ? formatMoney(m.projectCfads, ccy) : "—"} |`,
    `| SPA Coverage / SPA WALT / IG Buyer Mix | ${m.contractedSpaCoveragePct !== undefined ? `${m.contractedSpaCoveragePct.toFixed(1)}%` : "—"} / ${m.spaWaltYears !== undefined ? `${m.spaWaltYears.toFixed(1)} yrs` : "—"} / ${m.igOfftakerSharePct !== undefined ? `${m.igOfftakerSharePct.toFixed(1)}%` : "—"} |`,
    `| Project DSCR / LLCR / Max Single-Buyer Share | ${m.projectDscrX !== undefined ? `${m.projectDscrX.toFixed(2)}x` : "—"} / ${m.projectLlcrX !== undefined ? `${m.projectLlcrX.toFixed(2)}x` : "—"} / ${m.maxBuyerSharePct !== undefined ? `${m.maxBuyerSharePct.toFixed(1)}%` : "—"} |`,
    ``,
    `## Deterministic Audit Proofs (${report.checks.length} Checks)`,
    ``,
    `| ID | Category | Proof | Expected | Actual | Status | Cells |`,
    `| --- | --- | --- | --- | --- | --- | --- |`,
  ];

  for (const c of report.checks) {
    const refs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))].join(", ") || "—";
    lines.push(
      `| ${escapeMd(c.id)} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | ${escapeMd(formatVal(c.expectedValue, c.unit, ccy))} | ${escapeMd(formatVal(c.actualValue, c.unit, ccy))} | **${c.status === "WARN" ? "WATCH" : c.status}** | ${escapeMd(refs)} |`,
    );
  }

  if (report.buyers.length > 0) {
    lines.push(``, `## Long-Term SPA Offtaker Schedule (${report.buyers.length} Buyers)`, ``);
    lines.push(`| SPA Buyer | Group | Rating | Contracted MTPA | Annual Toll Rev (${ccy}) | Share (%) | Term (Yrs) |`);
    lines.push(`| --- | --- | --- | --- | --- | --- | --- |`);
    for (const b of report.buyers) {
      lines.push(
        `| ${escapeMd(b.buyerName)} | ${escapeMd(b.buyerGroup ?? "—")} | ${escapeMd(b.creditRating ?? "—")} | ${b.contractedMtpa !== undefined ? `${b.contractedMtpa.toFixed(2)} MTPA` : "—"} | ${b.annualTollRevenue !== undefined ? formatMoney(b.annualTollRevenue, ccy) : "—"} | ${b.portfolioSharePct !== undefined ? `${b.portfolioSharePct.toFixed(2)}%` : "—"} | ${b.contractTermYrs !== undefined ? b.contractTermYrs.toFixed(1) : "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Audit Warnings & Scope Notes`, ``);
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
  }

  return lines.join("\n");
}

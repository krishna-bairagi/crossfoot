/**
 * Crossfoot v19.6.0 — 71st Enterprise Super-Engine (2,060 Canonical Functions!!):
 * Institutional Critical-Minerals, Lithium-Brine / Copper-Smelter & Strategic-Metal Offtake / Streaming Project-Finance Engine.
 *
 * Audits battery-supply-chain & critical-minerals project financings (Thacker Pass DOE LPO, Albemarle / SQM / Arcadium Lithium,
 * MP Materials Rare Earths, Ivanhoe Kamoa-Kakula Copper, Franco-Nevada / Wheaton Precious Metals streaming) across:
 *   - Mass-Balance / Metallurgical Recovery Physics: Annual Payable Metal Output = Ore/Feed Throughput × Head Grade (%) × Metallurgical Recovery Rate (%) (MIN-01A)
 *   - Metallurgical Recovery Efficiency Gate (>= 80.0% / Process Risk Breach < 65.0% · MIN-01B)
 *   - Project CapEx Stack Bridge: Total Project CapEx = Mine & Concentrator CapEx + Refinery / Hydromet CapEx + Infrastructure & Contingency (MIN-02A)
 *   - Sources & Uses Funding Tie: Total Funding Sources = Project Debt + DOE/Sovereign Grant + OEM Prepayment / Stream Deposit + Sponsor Equity = Total CapEx (MIN-02B)
 *   - All-In Sustaining Cost (AISC) Unit Economics & Cost-Curve Competitiveness: Net Margin = Realized Offtake Price − AISC; AISC / Price <= 65.0% (> 85.0% Squeeze FAIL · MIN-02C)
 *   - Streaming / Royalty Encumbrance Ceiling: Stream & Royalty Burden (% of Revenue) <= 15.0% (> 25.0% Excessive Encumbrance FAIL · MIN-03)
 *   - Take-or-Pay Battery-OEM / Strategic Offtake Floor (>= 70.0% / Unhedged Spot Breach < 45.0% · MIN-04)
 *   - Offtake Contract WALT (>= 5.0 yrs / Re-Contracting Cliff < 2.5 yrs · MIN-04B) & Reserve Life / LOM (>= 12.0 yrs / Depletion Cliff < 7.0 yrs · MIN-04C)
 *   - Project Debt DSCR = CFADS / Annual Debt Service (>= 1.40x / Default Breach < 1.15x · MIN-05A / MIN-05) & Loan Life Coverage Ratio LLCR (>= 1.50x / < 1.20x FAIL · MIN-05B)
 *   - OEM / Strategic Offtaker Schedule Volume & Revenue Tie (MIN-06A), Single-Offtaker Concentration (<= 45.0% / Hard Cap > 65.0% · MIN-06B) & Share Sum <= 100.5% (MIN-06C)
 *   - Fail-Closed Formula Error Gate (MIN-ERR) & Non-Negative Bounds Guard (MIN-NEG)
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

export interface CriticalMineralsCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
  page?: number;
}

export type CriticalMineralsCheckKind =
  | "MIN_METALLURGY_PHYSICS"
  | "MIN_CAPEX_FUNDING"
  | "MIN_AISC_MARGIN"
  | "MIN_STREAM_ROYALTY"
  | "MIN_OFFTAKE_RESERVES"
  | "MIN_DSCR_LLCR"
  | "MIN_OFFTAKER_SCHEDULE"
  | "MIN_FORMULA_INTEGRITY";

export interface CriticalMineralsAuditOptions {
  /** Dollar materiality tolerance for monetary tie-outs (default $1). */
  materialityDollars?: number;
  /** Minimum metallurgical recovery rate % (default 80.0%; hard breach < 65.0%). */
  minRecoveryPct?: number;
  /** Maximum AISC-to-Realized-Price ratio % (default 65.0%; hard cost-curve breach > 85.0%). */
  maxAiscToPricePct?: number;
  /** Maximum streaming + royalty burden % of revenue (default 15.0%; hard breach > 25.0%). */
  maxStreamBurdenPct?: number;
  /** Minimum contracted take-or-pay OEM offtake share % (default 70.0%; hard breach < 45.0%). */
  minOfftakeSharePct?: number;
  /** Minimum remaining offtake contract WALT in years (default 5.0 yrs; hard breach < 2.5 yrs). */
  minOfftakeWaltYears?: number;
  /** Minimum proven/probable reserve life (LOM) in years (default 12.0 yrs; hard breach < 7.0 yrs). */
  minReserveLifeYears?: number;
  /** Minimum project DSCR (default 1.40x; hard default breach < 1.15x). */
  minProjectDscrX?: number;
  /** Maximum single-OEM offtaker concentration % (default 45.0%; hard cap > 65.0%). */
  maxSingleOfftakerPct?: number;
  /** Explicit ISO-4217 currency override. */
  currency?: string;
}

export interface CriticalMineralsCheck {
  id: string;
  kind: CriticalMineralsCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "TONNES" | "PER_TONNE" | "COUNT";
  detail: string;
  refs: CriticalMineralsCellRef[];
}

export interface CriticalMineralsOfftaker {
  offtakerName: string;
  oemGroup?: string;
  creditRating?: string;
  annualVolumeTonnes?: number;
  annualRevenue?: number;
  portfolioSharePct?: number;
  _singleBareOneShare?: boolean;
  contractTermYrs?: number;
  tableIdx?: number;
  refs: CriticalMineralsCellRef[];
}

export interface CriticalMineralsMetrics {
  oreThroughputTonnes?: number;
  headGradePct?: number;
  recoveryRatePct?: number;
  payableMetalTonnes?: number;
  mineConcentratorCapex?: number;
  refineryHydrometCapex?: number;
  infraContingencyCapex?: number;
  totalProjectCapex?: number;
  projectDebtDrawn?: number;
  sovereignDoeGrant?: number;
  oemPrepayStreamDeposit?: number;
  sponsorEquity?: number;
  totalFundingSources?: number;
  realizedOfftakePricePerTonne?: number;
  aiscPerTonne?: number;
  unitMarginPerTonne?: number;
  aiscToPricePct?: number;
  streamSharePct?: number;
  streamRoyaltyBurdenPct?: number;
  contractedOfftakePct?: number;
  offtakeWaltYears?: number;
  reserveLifeYears?: number;
  projectCfads?: number;
  annualDebtService?: number;
  projectDscrX?: number;
  projectLlcrX?: number;
  offtakerCount: number;
  scheduleSumTonnes?: number;
  scheduleSumRevenue?: number;
  maxOfftakerSharePct?: number;
  mineralsScore: number;
  mineralsGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface CriticalMineralsReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CriticalMineralsMetrics;
  offtakers: CriticalMineralsOfftaker[];
  checks: CriticalMineralsCheck[];
  warnings: string[];
}

interface MetricPoint {
  value: number;
  ref: CriticalMineralsCellRef;
  rawText?: string;
  numFmt?: string;
  isPctFormatted?: boolean;
  isBpsLabeled?: boolean;
  isMonthsLabeled?: boolean;
  volumeMultiplier?: number;
  priceUnitMultiplier?: number;
  isPpmOrGtGrade?: boolean;
  hasExplicitScale?: boolean;
}

const EXCEL_ERROR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|FIELD!|CONNECT!|BLOCKED!|UNKNOWN!)$/i;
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
  "oreThroughputTonnes",
  "headGradePct",
  "recoveryRatePct",
  "payableMetalTonnes",
  "realizedOfftakePricePerTonne",
  "aiscPerTonne",
  "unitMarginPerTonne",
  "streamSharePct",
  "streamRoyaltyBurdenPct",
  "contractedOfftakePct",
  "offtakeWaltYears",
  "reserveLifeYears",
  "projectDscrX",
  "projectLlcrX",
]);

const PCT_KEYS = new Set<string>([
  "headGradePct",
  "recoveryRatePct",
  "streamSharePct",
  "streamRoyaltyBurdenPct",
  "contractedOfftakePct",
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

function formatTonnes(v: number): string {
  if (Math.abs(v) >= 1_000_000) return `${(v / 1_000_000).toFixed(2)} Mt`;
  if (Math.abs(v) >= 10_000) return `${(v / 1_000).toFixed(1)} kt`;
  return `${Math.round(v).toLocaleString("en-US")} t`;
}

function formatVal(v: number | undefined, unit: CriticalMineralsCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = CURRENCY_SYMBOLS[ccy] ?? `${ccy} `;
  if (unit === "MONEY") return formatMoney(v, ccy);
  if (unit === "PCT") return `${v.toFixed(2)}%`;
  if (unit === "MULTIPLE") return `${v.toFixed(2)}x`;
  if (unit === "YEARS") return `${v.toFixed(2)} yrs`;
  if (unit === "TONNES") return formatTonnes(v);
  if (unit === "PER_TONNE") return `${sym}${v.toLocaleString("en-US", { maximumFractionDigits: 2 })}/t`;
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

function detectVolumeMultiplier(label: string): number {
  const s = label.toLowerCase();
  // RT183-02: Bare "(MT)" / "(mt)" in mining/commodities means METRIC TONNES (1x), NOT megatonnes (1,000,000x)!
  // Only scale by 1e6 on explicit megatonne markers: MMT, Mtpa, M t, million t/tonnes, or mixed-case "Mt" (capital M + lowercase t).
  if (/\b(?:mmt|mtpa|million\s+t(?:onnes?|ons?)?|m\s+tonnes?)\b/.test(s) || /\(\s*Mt(?:\s*\/?\s*(?:yr|pa))?\s*\)/.test(label)) {
    return 1_000_000;
  }
  if (/\(\s*(?:kt(?:pa|\/yr)?|000s?\s*t|k\s*t(?:onnes?)?|kt\s+lce)\b|\bktpa\b|\bthousand\s+t(?:onnes?|ons?)\b/.test(s)) {
    return 1_000;
  }
  if (/\(\s*(?:lbs?|pounds?)(?:\/yr)?\s*\)|\blbs?\b|\bpounds?\b/.test(s)) {
    return 1 / 2204.62262185;
  }
  return 1;
}

function detectCellVolumeMultiplier(rawText: string, colMult: number): number {
  const s = rawText.toLowerCase();
  if (/\b(?:mmt|mtpa|million\s+t(?:onnes?|ons?)?)\b/.test(s) || /\b\d+(?:\.\d+)?\s*Mt\b/.test(rawText)) return 1_000_000;
  if (/\b(?:kt|ktpa)\b/.test(s)) return 1_000;
  if (/\b(?:lbs?|pounds?)\b/.test(s)) return 1 / 2204.62262185;
  // RT183-01: Explicit bare "t" / "tonnes" / "MT" / "dmt" / "wmt" on cell overrides column ktpa/mtpa!
  if (/\b(?:tonnes?|tons?|metric\s+tonnes?|dmt|wmt|t(?:\s*\/?\s*(?:yr|y|pa|lce))?)\b/i.test(rawText) || /\bMT\b/.test(rawText)) return 1;
  return colMult;
}

function detectPriceUnitMultiplier(label: string, rawText = ""): number {
  const combined = `${label} ${rawText}`.toLowerCase();
  if (/\/\s*(?:lb|pound)\b|\bper\s+(?:lb|pound)\b/.test(combined)) return 2204.62262185;
  if (/\/\s*kg\b|\bper\s+kg\b/.test(combined)) return 1_000;
  return 1;
}

function stripDimensionlessUnits(rawStr: string): string {
  // RT183-01 + RT183-03: Strip trailing volume/grade/unit-price suffixes BEFORE parseFinancialNumber
  // so bare "t" is NEVER misparsed as trillions (10^12) and "$8,200/t" / "$4.25/lb" parse cleanly!
  return rawStr
    .replace(/\s*\/\s*(?:t|mt|tonne?s?|ton|lce|lb|lbs|pound|kg|oz|yr|y|pa|mo)\b/gi, "")
    .replace(/\s*(?:years?|yrs?|months?|mos?|metric\s+tonnes?|tonnes?|tons?|mtpa|ktpa|mmt|kt|mt|dmt|wmt|t\s+lce|lce|lbs?|pounds?|ppm|g\/t|t)\s*$/i, "")
    .trim();
}

function isPlaceholderName(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return !s || /^(?:-|–|—|n\/a|na|tbd|tba|none|unknown|other\s*\/\s*tbd|null|blank|\.+)$/.test(s);
}

function isAggregateBucket(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return /^(?:all\s+other|others?|other\s+(?:oems?|offtakers?|buyers?|customers?)|various|misc(?:ellaneous)?|spot\s+(?:market|sales|uncontracted)|merchant)$/.test(s);
}

function matchKnownOemGroup(raw: string): string | undefined {
  const cleaned = sanitizeText(raw, 80);
  const low = cleaned.toLowerCase();
  if (!low) return undefined;
  if (/\btesla\b|^tsla$/.test(low)) return "Tesla";
  if (/\bgeneral\s+motors\b|\bgm\b|\bultium\b/.test(low)) return "General Motors";
  if (/\bford\b|\bblueoval\b/.test(low)) return "Ford Motor";
  if (/\bprime\s+planet\b/.test(low)) return "Prime Planet (Toyota/Panasonic JV)";
  if (/\btoyota\b/.test(low)) return "Toyota Motor";
  if (/\bpanasonic\b/.test(low)) return "Panasonic Energy";
  if (/\bstellantis\b/.test(low)) return "Stellantis";
  if (/\bvolkswagen\b|\bvw\b|\bpowerco\b/.test(low)) return "Volkswagen Group";
  if (/\blg\s+energy\b|\blges\b|\blg\s+chem\b/.test(low)) return "LG Energy Solution";
  if (/\bcatl\b|\bcontemporary\s+amperex\b/.test(low)) return "CATL";
  if (/\bbyd\b/.test(low)) return "BYD";
  if (/\bsamsung\s+sdi\b/.test(low)) return "Samsung SDI";
  if (/\bsk\s+on\b|\bsk\s+innovation\b/.test(low)) return "SK On";
  if (/\bglencore\b/.test(low)) return "Glencore";
  if (/\btrafigura\b/.test(low)) return "Trafigura";
  if (/\bposco\b/.test(low)) return "POSCO";
  if (/\bsumitomo\b/.test(low)) return "Sumitomo";
  if (/\bhyundai\b|\bkia\b/.test(low)) return "Hyundai Motor Group";
  return undefined;
}

function normalizeOemGroup(raw: string, fallbackName?: string): string {
  const p = matchKnownOemGroup(raw);
  if (p) return p;
  if (fallbackName) {
    const fb = matchKnownOemGroup(fallbackName);
    if (fb) return fb;
  }
  return sanitizeText(raw || fallbackName || "", 80);
}

function normalizePct(
  pt: MetricPoint | undefined,
  opts?: { isHeadGrade?: boolean; pureDecimalSheet?: boolean },
): number | undefined {
  if (!pt || !Number.isFinite(pt.value)) return undefined;
  if (pt.isPpmOrGtGrade) return pt.value / 10_000; // RT183-03: 10,000 ppm (or g/t) = 1.00%
  const v = pt.value;
  const raw = pt.rawText ?? "";
  if (/%/.test(raw)) return v;
  if (pt.isPctFormatted) return v * 100;
  if (pt.isBpsLabeled) return v / 100;
  // RT183-04: On pureDecimalSheet scale any |v| <= 1.0 by 100 (incl. 0.08 -> 8.0%); on non-decimal sheets do NOT blindly upscale low-grade REE 0.02% to 2.0%!
  if (opts?.pureDecimalSheet && Math.abs(v) > 0 && Math.abs(v) <= 1.0) return v * 100;
  return v;
}

function normalizeYears(pt: MetricPoint | undefined): number | undefined {
  if (!pt || !Number.isFinite(pt.value)) return undefined;
  return pt.isMonthsLabeled ? pt.value / 12 : pt.value;
}

interface ParsedCriticalMineralsData {
  sourceName: string;
  periodLabel: string;
  currency: string;
  pureDecimalSheet: boolean;
  hasMineralsAnchor: boolean;
  formulaErrors: CriticalMineralsCellRef[];
  metrics: {
    oreThroughputTonnes?: MetricPoint;
    headGradePct?: MetricPoint;
    recoveryRatePct?: MetricPoint;
    payableMetalTonnes?: MetricPoint;
    mineConcentratorCapex?: MetricPoint;
    refineryHydrometCapex?: MetricPoint;
    infraContingencyCapex?: MetricPoint;
    totalProjectCapex?: MetricPoint;
    projectDebtDrawn?: MetricPoint;
    sovereignDoeGrant?: MetricPoint;
    oemPrepayStreamDeposit?: MetricPoint;
    sponsorEquity?: MetricPoint;
    totalFundingSources?: MetricPoint;
    realizedOfftakePricePerTonne?: MetricPoint;
    aiscPerTonne?: MetricPoint;
    unitMarginPerTonne?: MetricPoint;
    streamSharePct?: MetricPoint;
    streamRoyaltyBurdenPct?: MetricPoint;
    contractedOfftakePct?: MetricPoint;
    offtakeWaltYears?: MetricPoint;
    reserveLifeYears?: MetricPoint;
    projectCfads?: MetricPoint;
    annualDebtService?: MetricPoint;
    projectDscrX?: MetricPoint;
    projectLlcrX?: MetricPoint;
  };
  offtakers: CriticalMineralsOfftaker[];
  offtakerTableIndices?: Set<number>;
  warnings: string[];
}

function matchMineralsMetricKey(rawLabel: string): keyof ParsedCriticalMineralsData["metrics"] | null {
  const s = sanitizeText(rawLabel, 180).toLowerCase();
  if (!s || s.length < 3) return null;

  if (
    /\b(?:note|footnote|assumption\s+header|covenant\s+(?:floor|min|max|trigger|threshold)|minimum\s+covenant|maximum\s+covenant|breach\s+threshold|guideline|target|bonus|guidance|growth|change|delta|variance|improvement|haircut|cushion|lock[\s-]*up|sweep|shortfall|savings|irr|npv|wacc|discount\s+rate|royalty\s+revenue\s+from\s+portfolio)\b/.test(
      s,
    )
  ) {
    return null;
  }

  // 1. Mass-Balance & Metallurgy Physics
  if (/\b(?:(?:annual\s+)?(?:ore|mill|plant|brine|spodumene|feed)\s+(?:throughput|processed|milled|feed(?:stock)?)|annual\s+ore\s+mined)\b/.test(s) && !/%|\b(?:grade|recovery|cost|capex|price)\b/.test(s)) {
    return "oreThroughputTonnes";
  }
  if (/\b(?:(?:mill\s+|ore\s+|average\s+|feed\s+)?head\s+grade|(?:lithium|li2o|copper|cu|nickel|ni|cobalt|co|treo|ndpr)\s+(?:head\s+)?grade|ore\s+grade)\b/.test(s)) {
    return "headGradePct";
  }
  if (/\b(?:(?:metallurgical|mill|plant|hydromet|lithium|copper|metal|concentrator|extraction)\s+recovery(?:\s+rate)?|recovery\s+rate)\b/.test(s) && !/\b(?:loan|credit|default|bankruptcy)\b/.test(s)) {
    return "recoveryRatePct";
  }
  if (/\b(?:(?:annual\s+)?(?:payable\s+)?(?:metal|lithium|lce|lithium\s+carbonate|lithium\s+hydroxide|copper|cathode|nickel|cobalt|ndpr|rare\s+earth)\s+(?:output|production|volume)|annual\s+payable\s+metal)\b/.test(s) && !/\b(?:price|cost|aisc|capex|margin|revenue|share|%|pct|percent)\b/.test(s)) {
    return "payableMetalTonnes";
  }

  // 2. CapEx & Funding Stack
  if (/\b(?:mine(?:\s*(?:&|and|\/)\s*concentrator)?|mining\s*(?:&|and|\/)\s*mill|extraction\s*(?:&|and)\s*wellfield)\s+capex\b/.test(s)) {
    return "mineConcentratorCapex";
  }
  if (/\b(?:refinery|hydromet(?:allurgical)?|chemical\s+plant|smelter|conversion\s+plant|processing\s+plant)\s+capex\b/.test(s)) {
    return "refineryHydrometCapex";
  }
  if (
    /\b(?:infrastructure(?:\s*(?:&|and|\/)\s*contingency)?|tailings(?:\s*(?:&|and|\/)\s*infra(?:structure)?)?|owner'?s?\s+cost(?:\s*(?:&|and|\/)\s*contingency)?)\b/.test(s) &&
    /\b(?:capex|contingency|capital|owner'?s?\s+cost)\b/.test(s) &&
    !/\b(?:operating|opex|maintenance|sustaining|closure|remediation|monitoring|disposal|management|admin|annual)\b/.test(s)
  ) {
    return "infraContingencyCapex";
  }
  if (/\b(?:total\s+(?:initial\s+|development\s+|project\s+)?capex|total\s+capital\s+(?:expenditure|cost)|total\s+project\s+cost)\b/.test(s) && !/%|\b(?:share|pct|percent|per\s+tonne)\b/.test(s)) {
    return "totalProjectCapex";
  }
  if (/\b(?:project\s+(?:finance\s+)?debt(?:\s+drawn)?|senior\s+project\s+debt|doe\s+lpo\s+loan|eca\s+project\s+debt)\b/.test(s) && !/\b(?:service|dscr|llcr|ratio|interest|rate)\b/.test(s)) {
    return "projectDebtDrawn";
  }
  if (/\b(?:(?:doe|federal|sovereign|government|critical[\s-]*minerals?)\s+(?:grant|subsidy)|§?\s*45x\s+grant)\b/.test(s)) {
    return "sovereignDoeGrant";
  }
  if (/\b(?:(?:oem|offtake)\s+prepay(?:ment)?(?:\s*(?:&|and|\/)\s*stream(?:\s+deposit)?)?|metal\s+stream\s+deposit|streaming\s+upfront\s+deposit)\b/.test(s)) {
    return "oemPrepayStreamDeposit";
  }
  if (/\b(?:sponsor\s+equity|project\s+equity|strategic\s+oem\s+equity|equity\s+contribution)\b/.test(s) && !/%|\b(?:share|pct|percent|irr|return)\b/.test(s)) {
    return "sponsorEquity";
  }
  if (/\b(?:total\s+funding(?:\s+sources)?|total\s+sources(?:\s+of\s+funds)?|total\s+capital\s+sources)\b/.test(s)) {
    return "totalFundingSources";
  }

  // 3. AISC Unit Economics & Streaming Burden
  if (/\b(?:(?:realized|contracted|blended|average)\s+(?:offtake\s+|metal\s+|lithium\s+|lce\s+|copper\s+)?(?:selling\s+)?price|offtake\s+(?:floor\s+|realized\s+)?price)\b/.test(s) && !/\b(?:total\s+rev|capex)\b/.test(s)) {
    return "realizedOfftakePricePerTonne";
  }
  if (/\b(?:all[\s-]*in\s+sustaining\s+cost|\baisc\b|c1\s+cash\s+cost\s*\+\s*sustaining)\b/.test(s) && !/%|\b(?:ratio|share|pct|percent)\b/.test(s)) {
    return "aiscPerTonne";
  }
  if (/\b(?:(?:net\s+)?(?:unit|realized|cash|operating)\s+margin(?:\s+per\s+(?:tonne|t|mt|lce))?|margin\s+per\s+(?:tonne|t|mt))\b/.test(s) && !/%|\b(?:pct|percent)\b/.test(s)) {
    return "unitMarginPerTonne";
  }
  if (/\b(?:(?:metal\s+)?stream(?:ing)?\s+(?:delivery\s+)?(?:share|percentage|allocation)|stream\s+%\s+of\s+output)\b/.test(s)) {
    return "streamSharePct";
  }
  if (/\b(?:(?:stream(?:ing)?\s*(?:&|and|\+|\/)\s*royalty|royalty\s*(?:&|and|\+|\/)\s*stream(?:ing)?|nsr\s+royalty)\s+(?:burden|encumbrance|share|rate|%\s+of\s+rev(?:enue)?)|total\s+royalty\s+burden)\b/.test(s)) {
    return "streamRoyaltyBurdenPct";
  }

  // 4. Offtake Coverage, WALT & Reserve Life (LOM)
  if (/\b(?:contracted\s+(?:take[\s-]*or[\s-]*pay\s+)?(?:oem\s+|strategic\s+)?offtake(?:\s+(?:share|coverage|percentage|mix))?|take[\s-]*or[\s-]*pay\s+(?:oem\s+)?offtake(?:\s+(?:share|coverage|floor))?|oem\s+offtake\s+(?:coverage|share))\b/.test(s)) {
    return "contractedOfftakePct";
  }
  if (/\b(?:offtake\s+(?:contract\s+)?(?:walt|remaining\s+(?:term|tenor))|(?:weighted[\s-]+(?:average|avg\.?)|wa)\s+(?:remaining\s+)?offtake\s+(?:term|tenor))\b/.test(s)) {
    return "offtakeWaltYears";
  }
  if (/\b(?:(?:proven\s*(?:&|and)\s*probable\s+)?reserve\s+life|life[\s-]*of[\s-]*mine|\blom\b(?:\s+years?)?|mine\s+life)\b/.test(s)) {
    return "reserveLifeYears";
  }

  // 5. Project Debt Coverage (CFADS, DSCR, LLCR)
  if (/\b(?:(?:project|minerals?|mining|refinery)\s+dscr|debt\s+service\s+coverage(?:\s+ratio)?(?:\s*\(\s*dscr\s*\))?)\b/.test(s)) {
    return "projectDscrX";
  }
  if (/\b(?:(?:project|minerals?|loan[\s-]*life)\s+llcr|loan[\s-]*life\s+coverage(?:\s+ratio)?(?:\s*\(\s*llcr\s*\))?)\b/.test(s)) {
    return "projectLlcrX";
  }
  if (/\b(?:(?:project\s+|annual\s+)?cfads|cash\s+flow\s+available\s+for\s+debt\s+service)\b/.test(s)) {
    return "projectCfads";
  }
  if (/\b(?:annual\s+)?(?:project\s+|senior\s+)?debt\s+service\b/.test(s) && !/\b(?:coverage|dscr|llcr|reserve|dsra|ratio)\b/.test(s)) {
    return "annualDebtService";
  }

  return null;
}

function hasExplicitMineralsSignal(allText: string, hasDedicatedMetricRow: boolean): boolean {
  const low = allText.toLowerCase();
  // RT183-05: Require genuine Critical-Minerals / Battery-Metal anchor — NEVER match Gold Mining ($/oz), Oil & Gas E&P, Thermal Coal, or Generic Infra Toll Roads!
  const hasCriticalMetalTerm =
    /\b(?:critical\s+minerals?|lithium[\s-]*brine|lithium\s+carbonate|lithium\s+hydroxide|\blce\b|spodumene|copper\s+(?:smelter|cathode|concentrate|project|mine)|nickel\s+(?:sulfate|laterite|project|refinery)|cobalt\s+(?:sulfate|refinery|project)|rare\s+earth|\bndpr\b|\btreo\b|graphite\s+anode|manganese\s+sulfate|hydromet(?:allurgical)?|battery[\s-]*grade|doe\s+lpo\s+critical|thacker\s+pass)\b/.test(
      low,
    );
  const hasExclusion =
    /\b(?:saas\b|arr\b|data\s+center|telecom[\s-]*tower|tenancy\s+ratio|battery\s+energy\s+storage|\bbess\b|green\s+hydrogen|electrolyzer|§?\s*45v\b|semiconductor\s+fab|jet\s+engine|aircraft\s+engine|lease\s+rate\s+factor|\blrf\b|green[\s-]*time|oil\s*(?:&|and)\s*gas|\be&p\b|permian|shale|barrels?\b|\bboe\b|gold\s+min(?:e|ing)|silver\s+min(?:e|ing)|thermal\s+coal|coal\s+mine|toll\s+road|\/\s*oz\b)\b/.test(
      low,
    );
  if (hasExclusion && !hasCriticalMetalTerm) return false;
  if (!hasCriticalMetalTerm) return false;

  let hits = 2; // hasCriticalMetalTerm
  if (/\b(?:metallurgical\s+recovery|head\s+grade|all[\s-]*in\s+sustaining\s+cost|\baisc\b|metal\s+stream|nsr\s+royalty|life[\s-]*of[\s-]*mine|reserve\s+life|payable\s+(?:metal|lithium|copper|nickel|cobalt|ndpr))\b/.test(low)) hits += 2;
  if (/\b(?:oem\s+offtake|take[\s-]*or[\s-]*pay|concentrator|refinery\s+capex|stream\s+deposit|llcr|cfads)\b/.test(low) || hasDedicatedMetricRow) hits += 1;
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
    const cleanedStr = isDimensionless ? stripDimensionlessUnits(rawStr) : rawStr;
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

function extractOfftakersFromSheet(
  sheet: XlsxSheetModel,
  sheetScale: bigint,
  startTableIdx: number,
): { offtakers: CriticalMineralsOfftaker[]; nextTableIdx: number; offtakerTableIndices: Set<number> } {
  const offtakers: CriticalMineralsOfftaker[] = [];
  const offtakerTableIndices = new Set<number>();
  let tableIdx = startTableIdx;
  const maxR = Math.min(sheet.rowCount, 300);
  const maxC = Math.min(sheet.colCount, 30);
  const getCell = (r: number, c: number) => sheet.cells.get(`${colToLetter(c)}${r}`);

  for (let r = 1; r <= maxR; r++) {
    let colName = -1;
    let colGroup = -1;
    let colRating = -1;
    let colVol = -1;
    let colRev = -1;
    let colShare = -1;
    let colTerm = -1;
    let volMult = 1;
    let revScale = sheetScale;
    let shareColBps = false;
    let termColMos = false;
    let hasExplicitOfftakerHdr = false;

    for (let c = 1; c <= maxC; c++) {
      const val = getCellEffectiveValue(getCell(r, c));
      if (typeof val !== "string") continue;
      const h = sanitizeText(val, 80).toLowerCase();
      if (!h) continue;
      if (colName < 0 && /\b(?:offtaker(?:\s+name)?|oem(?:\s+buyer)?|counterparty|customer(?:\s+name)?|buyer(?:\s+name)?)\b/.test(h) && !/\b(?:group|rating|share|volume|tonnes?|kt|revenue|term|walt)\b/.test(h)) {
        colName = c;
        hasExplicitOfftakerHdr = true;
      } else if (colGroup < 0 && /\b(?:oem\s+group|parent|group)\b/.test(h)) {
        colGroup = c;
      } else if (colRating < 0 && /\b(?:credit\s+rating|rating|s&p|moody|fitch)\b/.test(h)) {
        colRating = c;
      } else if (colVol < 0 && /\b(?:volume|tonnes?|tons?|lce|ktpa|mtpa|output|allocation\s*\(?(?:t|kt|mt))\b/.test(h) && !/%|\b(?:share|pct|percent|price|cost|rev)\b/.test(h)) {
        colVol = c;
        volMult = detectVolumeMultiplier(h);
      } else if (colRev < 0 && /\b(?:annual\s+rev(?:enue)?|offtake\s+rev(?:enue)?|revenue|contract\s+value)\b/.test(h) && !/%|\b(?:share|pct|percent)\b/.test(h)) {
        colRev = c;
        const exp = detectRowExplicitMonetaryScale(h);
        if (exp !== undefined) revScale = exp;
      } else if (colShare < 0 && /\b(?:share|mix|concentration|weight|allocation\s*(?:\(%\)|%))\b|%/.test(h)) {
        colShare = c;
        if (/\bbps\b|basis\s+points?/i.test(h)) shareColBps = true;
      } else if (colTerm < 0 && /\b(?:walt|remaining\s+term|contract\s+term|term|tenor)\b/.test(h)) {
        colTerm = c;
        if (/\b(?:mos?|months?)\b/i.test(h)) termColMos = true;
      }
    }

    if (colName > 0 && (colVol > 0 || colRev > 0 || colShare > 0)) {
      const curT = tableIdx++;
      const nameHdrText = sanitizeText(getCellEffectiveValue(getCell(r, colName)), 80).toLowerCase();
      if (hasExplicitOfftakerHdr && /\b(?:offtaker|oem)\b/.test(nameHdrText)) offtakerTableIndices.add(curT);
      const parsedRows: Array<{ row: CriticalMineralsOfftaker; shareRaw?: { num: number; rawText: string; isPctFmt: boolean; isBpsFmt: boolean } }> = [];
      let rr = r + 1;
      for (; rr <= maxR; rr++) {
        const nmVal = getCellEffectiveValue(getCell(rr, colName));
        const nm = nmVal != null ? sanitizeText(nmVal, 100) : "";
        if (!nm) break;
        if (/^(?:total|subtotal|grand\s+total|combined\s+total|overall\s+total|contracted\s+total|total\s+(?:contracted|allocation|volume|offtake)|aggregate|all\s+(?:offtakers|oems|buyers)|sum)\b/i.test(nm)) break;

        const refs: CriticalMineralsCellRef[] = [{ sheet: sheet.name, address: `${colToLetter(colName)}${rr}`, label: nm, sourceKind: "xlsx" }];
        const grpRaw = colGroup > 0 && getCellEffectiveValue(getCell(rr, colGroup)) != null ? sanitizeText(getCellEffectiveValue(getCell(rr, colGroup)), 80) : "";
        const ratVal = colRating > 0 && getCellEffectiveValue(getCell(rr, colRating)) != null ? sanitizeText(getCellEffectiveValue(getCell(rr, colRating)), 24) : undefined;

        let annualVolumeTonnes: number | undefined;
        if (colVol > 0) {
          const vc = getCell(rr, colVol);
          if (vc) {
            const p = parseCellNumeric(vc, "Volume (t)", 1n, true);
            if (p) {
              const cellMult = detectCellVolumeMultiplier(p.rawText, volMult);
              annualVolumeTonnes = p.num * cellMult;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colVol)}${rr}`, label: `${nm} Volume`, sourceKind: "xlsx" });
            }
          }
        }
        let annualRevenue: number | undefined;
        if (colRev > 0) {
          const rc = getCell(rr, colRev);
          if (rc) {
            const p = parseCellNumeric(rc, "Annual Revenue", revScale, false);
            if (p) {
              annualRevenue = p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colRev)}${rr}`, label: `${nm} Revenue`, sourceKind: "xlsx" });
            }
          }
        }
        let shareRaw: { num: number; rawText: string; isPctFmt: boolean; isBpsFmt: boolean } | undefined;
        if (colShare > 0) {
          const sc = getCell(rr, colShare);
          if (sc) {
            const p = parseCellNumeric(sc, "Offtake Share (%)", 1n, true);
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
            const p = parseCellNumeric(tc, "Term (Years)", 1n, true);
            if (p) {
              const isMos = termColMos || /\b(?:mos?|months?)\b/i.test(p.rawText);
              contractTermYrs = isMos ? p.num / 12 : p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colTerm)}${rr}`, label: `${nm} Term`, sourceKind: "xlsx" });
            }
          }
        }

        if (annualVolumeTonnes === undefined && annualRevenue === undefined && shareRaw === undefined) continue;
        const effGrpRaw = !isPlaceholderName(grpRaw) ? grpRaw : "";
        const effNameFallback = !isPlaceholderName(nm) ? nm : "";
        parsedRows.push({
          row: {
            offtakerName: nm,
            oemGroup: effGrpRaw || effNameFallback ? normalizeOemGroup(effGrpRaw, effNameFallback) : undefined,
            creditRating: ratVal || undefined,
            annualVolumeTonnes,
            annualRevenue,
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
        offtakers.push(item.row);
      }
      r = Math.max(r, rr - 1);
    }
  }

  return { offtakers, nextTableIdx: tableIdx, offtakerTableIndices };
}

function parseWorkbookMinerals(wb: XlsxWorkbookModel, currencyOverride?: string): ParsedCriticalMineralsData {
  const formulaErrors: CriticalMineralsCellRef[] = [];
  const metrics: ParsedCriticalMineralsData["metrics"] = {};
  const offtakers: CriticalMineralsOfftaker[] = [];
  const offtakerTableIndices = new Set<number>();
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

    const sched = extractOfftakersFromSheet(sheet, sheetScale, tableIdx);
    offtakers.push(...sched.offtakers);
    for (const idx of sched.offtakerTableIndices) offtakerTableIndices.add(idx);
    tableIdx = sched.nextTableIdx;

    for (let r = 1; r <= maxR; r++) {
      for (let labelCol = 1; labelCol <= maxC; labelCol++) {
        const lVal = getCellEffectiveValue(sheet.cells.get(`${colToLetter(labelCol)}${r}`));
        if (typeof lVal !== "string") continue;
        const labelStr = sanitizeText(lVal, 180);
        if (!labelStr) continue;
        allHeaderText += " " + labelStr;

        const key = matchMineralsMetricKey(labelStr);
        if (!key) continue;

        const isDim = DIMENSIONLESS_KEYS.has(key);
        const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
        const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);
        const volMult = key === "oreThroughputTonnes" || key === "payableMetalTonnes" ? detectVolumeMultiplier(labelStr) : 1;
        const priceMult = key === "realizedOfftakePricePerTonne" || key === "aiscPerTonne" || key === "unitMarginPerTonne" ? detectPriceUnitMultiplier(labelStr) : 1;
        const isPpmGrade = key === "headGradePct" && /\b(?:ppm|g\s*\/\s*t)\b/i.test(labelStr);

        let chosen: MetricPoint | undefined;
        for (let vc = labelCol + 1; vc <= Math.min(labelCol + 8, maxC); vc++) {
          const vCell = sheet.cells.get(`${colToLetter(vc)}${r}`);
          if (!vCell) continue;
          const vEff = getCellEffectiveValue(vCell);
          if (vEff === null || vEff === undefined) continue;
          if (typeof vEff === "string") {
            const vTrim = sanitizeText(vEff, 120);
            if (!vTrim) continue;
            const pTest = parseCellNumeric(vCell, labelStr, sheetScale, isDim);
            if (!pTest) {
              if (
                /[A-Za-z]{2,}/.test(vTrim) &&
                !/^(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|jpy|chf|us|ca|au|nz|sg|hk|bps|yrs?|years?|yr|mos?|months?|mo|mm|bn|kt|mt|lce|ppm|n\/a|na|tbd)$/i.test(vTrim)
              ) {
                break;
              }
              continue;
            }
            const cellMult =
              key === "oreThroughputTonnes" || key === "payableMetalTonnes"
                ? detectCellVolumeMultiplier(pTest.rawText, volMult)
                : 1;
            const cellPriceMult =
              key === "realizedOfftakePricePerTonne" || key === "aiscPerTonne" || key === "unitMarginPerTonne"
                ? detectPriceUnitMultiplier(labelStr, pTest.rawText)
                : 1;
            chosen = {
              value: pTest.num,
              ref: { sheet: sheet.name, address: `${colToLetter(vc)}${r}`, label: labelStr, sourceKind: "xlsx" },
              rawText: pTest.rawText,
              numFmt: vCell.numFmt,
              isPctFormatted: pTest.isPctFormatted,
              isBpsLabeled: isBps || pTest.isBpsFormatted,
              isMonthsLabeled: isMos || /\b(?:mos?|months?)\b/i.test(pTest.rawText),
              volumeMultiplier: cellMult,
              priceUnitMultiplier: cellPriceMult,
              isPpmOrGtGrade: isPpmGrade || (key === "headGradePct" && /\b(?:ppm|g\s*\/\s*t)\b/i.test(pTest.rawText)),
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
            volumeMultiplier: volMult,
            priceUnitMultiplier: priceMult,
            isPpmOrGtGrade: isPpmGrade,
            hasExplicitScale: p.hasExplicitScale,
          };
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
    metrics.headGradePct ||
      metrics.recoveryRatePct ||
      metrics.payableMetalTonnes ||
      metrics.aiscPerTonne ||
      metrics.streamRoyaltyBurdenPct ||
      metrics.reserveLifeYears,
  );
  const hasMineralsAnchor = hasExplicitMineralsSignal(allHeaderText, hasDedicatedRow);
  const pureDecimalSheet = totalPctCandidates >= 2 && decimalPctCandidates === totalPctCandidates;
  const currency = currencyOverride ? currencyOverride.toUpperCase() : firstSheetCurrency ?? detectCurrency(allHeaderText);

  return {
    sourceName: wb.fileName,
    periodLabel,
    currency,
    pureDecimalSheet,
    hasMineralsAnchor,
    formulaErrors,
    metrics,
    offtakers,
    offtakerTableIndices,
    warnings,
  };
}

function parsePdfMinerals(pdf: PdfExtractionResult, currencyOverride?: string): ParsedCriticalMineralsData {
  const metrics: ParsedCriticalMineralsData["metrics"] = {};
  const offtakers: CriticalMineralsOfftaker[] = [];
  const offtakerTableIndices = new Set<number>();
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
    const isOfftakerTbl =
      /\b(?:offtaker|oem|buyer|counterparty|customer)\b/.test(firstColHdr) &&
      hdrLow.slice(1).some((h) => /\b(?:volume|tonnes?|kt|mt|lce|revenue|share|concentration)\b|%/.test(h));
    if (isOfftakerTbl && tbl.rows.length > 0) {
      const curT = pdfTblIdx++;
      if (/\b(?:offtaker|oem)\b/.test(firstColHdr)) offtakerTableIndices.add(curT);
      const colKinds = tbl.headers.slice(1).map((h) => {
        const hl = sanitizeText(h, 80).toLowerCase();
        if (/\b(?:share|mix|concentration|weight)\b|%/.test(hl)) return { kind: "share" as const, bps: /\bbps\b/i.test(hl), scale: 1 };
        if (/\b(?:volume|tonnes?|tons?|kt|mt|lce|lbs?)\b/.test(hl)) return { kind: "vol" as const, bps: false, scale: detectVolumeMultiplier(h) };
        if (/\b(?:rev(?:enue)?|value)\b/.test(hl)) return { kind: "rev" as const, bps: false, scale: Number(detectRowExplicitMonetaryScale(hl) ?? tblScale) };
        if (/\b(?:walt|term|tenor)\b/.test(hl)) return { kind: "term" as const, bps: /\b(?:mos?|months?)\b/i.test(hl), scale: 1 };
        return { kind: "other" as const, bps: false, scale: 1 };
      });
      const pdfParsedRows: Array<{ row: CriticalMineralsOfftaker; shareRaw?: { num: number; rawText: string; isBps: boolean } }> = [];
      for (const row of tbl.rows) {
        const nm = sanitizeText(row.label, 100);
        if (!nm || /^(?:total|subtotal|grand\s+total|combined\s+total|overall\s+total|contracted\s+total|total\s+(?:contracted|allocation|volume|offtake)|aggregate|all\s+(?:offtakers|oems|buyers)|sum)\b/i.test(nm)) continue;
        if (matchMineralsMetricKey(nm) !== null) continue;
        let annualVolumeTonnes: number | undefined;
        let annualRevenue: number | undefined;
        let shareRaw: { num: number; rawText: string; isBps: boolean } | undefined;
        let contractTermYrs: number | undefined;
        row.cells.forEach((c, ci) => {
          const meta = colKinds[ci];
          if (!meta || meta.kind === "other" || c.parsed?.isZeroDash) return;
          const raw = sanitizeText(c.rawText, 64);
          const cleaned = meta.kind === "vol" || meta.kind === "term" || meta.kind === "share" ? stripDimensionlessUnits(raw) : raw;
          const rep = parseFinancialNumber(cleaned || raw, { bannerScale: 1n, allowYearLikeNumber: true });
          const base = rep ? Number(rep.valueMicro) / 1_000_000 : c.parsed ? Number(c.parsed.valueMicro) / 1_000_000 : undefined;
          if (base === undefined || !Number.isFinite(base)) return;
          if (meta.kind === "vol") {
            const cMult = detectCellVolumeMultiplier(raw, meta.scale);
            annualVolumeTonnes = base * cMult;
          } else if (meta.kind === "rev") {
            annualRevenue = c.scaleSource === "suffix" && c.parsed ? Number(c.parsed.valueMicro) / 1_000_000 : base * meta.scale;
          } else if (meta.kind === "share") {
            shareRaw = { num: base, rawText: raw, isBps: meta.bps || /\bbps\b/i.test(raw) };
          } else if (meta.kind === "term") {
            contractTermYrs = meta.bps || /\b(?:mos?|months?)\b/i.test(raw) ? base / 12 : base;
          }
        });
        if (annualVolumeTonnes === undefined && annualRevenue === undefined && shareRaw === undefined) continue;
        pdfParsedRows.push({
          row: {
            offtakerName: nm,
            oemGroup: !isPlaceholderName(nm) ? normalizeOemGroup(nm) : undefined,
            annualVolumeTonnes,
            annualRevenue,
            contractTermYrs,
            tableIdx: curT,
            refs: [{ sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page} ${tbl.title || "Offtakers"}`, label: nm, sourceKind: "pdf", page: tbl.page }],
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
        offtakers.push(item.row);
      }
    }

    for (const row of tbl.rows) {
      const labelStr = sanitizeText(row.label, 180);
      if (!labelStr) continue;
      const key = matchMineralsMetricKey(labelStr);
      if (!key || metrics[key]) continue;
      const isDim = DIMENSIONLESS_KEYS.has(key);
      const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
      const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);
      const volMult = key === "oreThroughputTonnes" || key === "payableMetalTonnes" ? detectVolumeMultiplier(labelStr) : 1;
      const isPpmGrade = key === "headGradePct" && /\b(?:ppm|g\s*\/\s*t)\b/i.test(labelStr);
      const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
      const effScale = isDim ? 1n : explicitScale ?? detectRowScaleOverride(labelStr) ?? tblScale;

      for (let i = row.cells.length - 1; i >= 0; i--) {
        const c = row.cells[i]!;
        const raw = sanitizeText(c.rawText, 64);
        if (!raw) continue;
        if (isDim && (c.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
        const isCellBps = isBps || c.parsed?.isBps || /\bbps\b/i.test(raw);
        const isCellMos = isMos || /\b(?:mos?|months?)\b/i.test(raw);
        const cleanedRaw = isDim ? stripDimensionlessUnits(raw) : raw;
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
            key === "oreThroughputTonnes" || key === "payableMetalTonnes"
              ? detectCellVolumeMultiplier(raw, volMult)
              : 1;
          const cellPriceMult =
            key === "realizedOfftakePricePerTonne" || key === "aiscPerTonne" || key === "unitMarginPerTonne"
              ? detectPriceUnitMultiplier(labelStr, raw)
              : 1;
          metrics[key] = {
            value: val,
            ref: { sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page} ${tbl.title || "Table"}`, label: labelStr, sourceKind: "pdf", page: tbl.page },
            rawText: raw,
            isBpsLabeled: isCellBps,
            isMonthsLabeled: isCellMos,
            volumeMultiplier: cellMult,
            priceUnitMultiplier: cellPriceMult,
            isPpmOrGtGrade: isPpmGrade || (key === "headGradePct" && /\b(?:ppm|g\s*\/\s*t)\b/i.test(raw)),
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
    const key = matchMineralsMetricKey(labelStr);
    if (!key || metrics[key]) continue;
    const isDim = DIMENSIONLESS_KEYS.has(key);
    const raw = sanitizeText(nc.rawText, 64);
    if (isDim && (nc.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
    const isBps = /\bbps\b|basis\s+points?/i.test(labelStr) || /\bbps\b/i.test(raw) || Boolean(nc.parsed?.isBps);
    const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr) || /\b(?:mos?|months?)\b/i.test(raw);
    const volMult = key === "oreThroughputTonnes" || key === "payableMetalTonnes" ? detectCellVolumeMultiplier(raw, detectVolumeMultiplier(labelStr)) : 1;
    const priceMult = key === "realizedOfftakePricePerTonne" || key === "aiscPerTonne" || key === "unitMarginPerTonne" ? detectPriceUnitMultiplier(labelStr, raw) : 1;
    const isPpmGrade = key === "headGradePct" && /\b(?:ppm|g\s*\/\s*t)\b/i.test(`${labelStr} ${raw}`);
    const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
    const effScale = isDim ? 1n : explicitScale ?? detectRowScaleOverride(labelStr) ?? docScale;
    const cleanedNar = isDim ? stripDimensionlessUnits(raw) : raw;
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
        volumeMultiplier: volMult,
        priceUnitMultiplier: priceMult,
        isPpmOrGtGrade: isPpmGrade,
      };
      if (PCT_KEYS.has(key) && !isBps && !/%/.test(raw)) {
        totalPctCandidates++;
        if (Math.abs(val) > 0 && Math.abs(val) <= 1.0) decimalPctCandidates++;
      }
    }
  }

  const hasDedicatedRow = Boolean(
    metrics.headGradePct ||
      metrics.recoveryRatePct ||
      metrics.payableMetalTonnes ||
      metrics.aiscPerTonne ||
      metrics.streamRoyaltyBurdenPct ||
      metrics.reserveLifeYears,
  );
  const hasMineralsAnchor = hasExplicitMineralsSignal(allText, hasDedicatedRow);
  const pureDecimalSheet = totalPctCandidates >= 2 && decimalPctCandidates === totalPctCandidates;

  return {
    sourceName: pdf.fileName,
    periodLabel,
    currency,
    pureDecimalSheet,
    hasMineralsAnchor,
    formulaErrors: [],
    metrics,
    offtakers,
    offtakerTableIndices,
    warnings,
  };
}

function isWorkbook(x: XlsxWorkbookModel | PdfExtractionResult): x is XlsxWorkbookModel {
  return "sheets" in x && Array.isArray(x.sheets);
}

export function runCriticalMineralsAudit(
  input: XlsxWorkbookModel | PdfExtractionResult,
  opts?: CriticalMineralsAuditOptions,
): CriticalMineralsReport {
  const mat = opts?.materialityDollars !== undefined && Number.isFinite(opts.materialityDollars) && opts.materialityDollars >= 0 ? opts.materialityDollars : 1;
  const minRec = opts?.minRecoveryPct !== undefined && Number.isFinite(opts.minRecoveryPct) ? Math.min(100, Math.max(40, opts.minRecoveryPct)) : 80.0;
  const maxAiscRatio = opts?.maxAiscToPricePct !== undefined && Number.isFinite(opts.maxAiscToPricePct) ? Math.min(100, Math.max(25, opts.maxAiscToPricePct)) : 65.0;
  const maxStream = opts?.maxStreamBurdenPct !== undefined && Number.isFinite(opts.maxStreamBurdenPct) ? Math.min(50, Math.max(2, opts.maxStreamBurdenPct)) : 15.0;
  const minOfftake = opts?.minOfftakeSharePct !== undefined && Number.isFinite(opts.minOfftakeSharePct) ? Math.min(100, Math.max(20, opts.minOfftakeSharePct)) : 70.0;
  const minWalt = opts?.minOfftakeWaltYears !== undefined && Number.isFinite(opts.minOfftakeWaltYears) ? Math.min(25, Math.max(1, opts.minOfftakeWaltYears)) : 5.0;
  const minLom = opts?.minReserveLifeYears !== undefined && Number.isFinite(opts.minReserveLifeYears) ? Math.min(50, Math.max(3, opts.minReserveLifeYears)) : 12.0;
  const minDscr = opts?.minProjectDscrX !== undefined && Number.isFinite(opts.minProjectDscrX) ? Math.min(4.0, Math.max(1.05, opts.minProjectDscrX)) : 1.4;
  const maxOfftaker = opts?.maxSingleOfftakerPct !== undefined && Number.isFinite(opts.maxSingleOfftakerPct) ? Math.min(95, Math.max(15, opts.maxSingleOfftakerPct)) : 45.0;

  const parsed = isWorkbook(input) ? parseWorkbookMinerals(input, opts?.currency) : parsePdfMinerals(input, opts?.currency);
  const ccy = parsed.currency;
  const m = parsed.metrics;
  const checks: CriticalMineralsCheck[] = [];
  const warnings = [...parsed.warnings];

  const oreThroughputTonnes = m.oreThroughputTonnes !== undefined ? m.oreThroughputTonnes.value * (m.oreThroughputTonnes.volumeMultiplier ?? 1) : undefined;
  const headGradePct = normalizePct(m.headGradePct, { isHeadGrade: true, pureDecimalSheet: parsed.pureDecimalSheet });
  const recoveryRatePct = normalizePct(m.recoveryRatePct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const payableMetalTonnes = m.payableMetalTonnes !== undefined ? m.payableMetalTonnes.value * (m.payableMetalTonnes.volumeMultiplier ?? 1) : undefined;
  const mineConcentratorCapex = m.mineConcentratorCapex?.value;
  const refineryHydrometCapex = m.refineryHydrometCapex?.value;
  const infraContingencyCapex = m.infraContingencyCapex?.value;
  const totalProjectCapex = m.totalProjectCapex?.value;
  const projectDebtDrawn = m.projectDebtDrawn?.value;
  const sovereignDoeGrant = m.sovereignDoeGrant?.value;
  const oemPrepayStreamDeposit = m.oemPrepayStreamDeposit?.value;
  const sponsorEquity = m.sponsorEquity?.value;
  const totalFundingSources = m.totalFundingSources?.value;
  const realizedOfftakePricePerTonne = m.realizedOfftakePricePerTonne !== undefined ? m.realizedOfftakePricePerTonne.value * (m.realizedOfftakePricePerTonne.priceUnitMultiplier ?? 1) : undefined;
  const aiscPerTonne = m.aiscPerTonne !== undefined ? m.aiscPerTonne.value * (m.aiscPerTonne.priceUnitMultiplier ?? 1) : undefined;
  const reportedUnitMargin = m.unitMarginPerTonne !== undefined ? m.unitMarginPerTonne.value * (m.unitMarginPerTonne.priceUnitMultiplier ?? 1) : undefined;
  const streamSharePct = normalizePct(m.streamSharePct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const streamRoyaltyBurdenPct = normalizePct(m.streamRoyaltyBurdenPct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const contractedOfftakePct = normalizePct(m.contractedOfftakePct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const offtakeWaltYears = normalizeYears(m.offtakeWaltYears);
  const reserveLifeYears = normalizeYears(m.reserveLifeYears);
  const projectCfads = m.projectCfads?.value;
  const annualDebtService = m.annualDebtService?.value;
  const reportedDscr = m.projectDscrX?.value;
  const projectLlcrX = m.projectLlcrX?.value;

  const hasAnyMetric =
    payableMetalTonnes !== undefined ||
    recoveryRatePct !== undefined ||
    totalProjectCapex !== undefined ||
    aiscPerTonne !== undefined ||
    realizedOfftakePricePerTonne !== undefined ||
    streamRoyaltyBurdenPct !== undefined ||
    contractedOfftakePct !== undefined ||
    reserveLifeYears !== undefined ||
    reportedDscr !== undefined ||
    projectLlcrX !== undefined ||
    parsed.offtakers.length > 0;

  if (!parsed.hasMineralsAnchor || !hasAnyMetric) {
    warnings.push(
      "No Critical-Minerals, Lithium-Brine / Copper-Smelter, or Strategic-Metal Offtake / Streaming project anchors detected (expected Head Grade, Metallurgical Recovery %, Payable Metal Output, AISC $/t, Stream/Royalty Burden, Reserve Life LOM, Project DSCR/LLCR, or OEM Offtaker Schedule).",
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
        offtakerCount: 0,
        mineralsScore: 0,
        mineralsGrade: "N/A",
      },
      offtakers: [],
      checks: [],
      warnings,
    };
  }

  // ── 0. Formula Error Gate & Non-Negative Bounds Guard ──
  if (parsed.formulaErrors.length > 0) {
    checks.push({
      id: "MIN-ERR",
      kind: "MIN_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Zero Spreadsheet Formula Errors Across Critical-Minerals Project Model",
      status: "FAIL",
      expectedValue: 0,
      actualValue: parsed.formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${parsed.formulaErrors.length} formula error cell(s) (${parsed.formulaErrors.slice(0, 5).map((r) => r.label).join(", ")}). Fail-closed audit gate triggered.`,
      refs: parsed.formulaErrors.slice(0, 8),
    });
  }

  const negRefs: CriticalMineralsCellRef[] = [];
  const negPairs: Array<MetricPoint | undefined> = [
    m.oreThroughputTonnes,
    m.payableMetalTonnes,
    m.mineConcentratorCapex,
    m.refineryHydrometCapex,
    m.infraContingencyCapex,
    m.totalProjectCapex,
    m.projectDebtDrawn,
    m.sovereignDoeGrant,
    m.oemPrepayStreamDeposit,
    m.sponsorEquity,
    m.totalFundingSources,
    m.realizedOfftakePricePerTonne,
    m.aiscPerTonne,
    m.annualDebtService,
    m.offtakeWaltYears,
    m.reserveLifeYears,
    m.projectLlcrX,
  ];
  for (const pt of negPairs) {
    if (pt && pt.value < 0) negRefs.push(pt.ref);
  }
  if (reportedDscr !== undefined && reportedDscr < 0 && (projectCfads === undefined || projectCfads >= 0) && m.projectDscrX) {
    negRefs.push(m.projectDscrX.ref);
  }
  if (headGradePct !== undefined && (headGradePct < 0 || headGradePct > 100.5) && m.headGradePct) negRefs.push(m.headGradePct.ref);
  if (recoveryRatePct !== undefined && (recoveryRatePct < 0 || recoveryRatePct > 100.5) && m.recoveryRatePct) negRefs.push(m.recoveryRatePct.ref);
  if (streamSharePct !== undefined && (streamSharePct < 0 || streamSharePct > 100.5) && m.streamSharePct) negRefs.push(m.streamSharePct.ref);
  if (streamRoyaltyBurdenPct !== undefined && (streamRoyaltyBurdenPct < 0 || streamRoyaltyBurdenPct > 100.5) && m.streamRoyaltyBurdenPct) negRefs.push(m.streamRoyaltyBurdenPct.ref);
  if (contractedOfftakePct !== undefined && (contractedOfftakePct < 0 || contractedOfftakePct > 100.5) && m.contractedOfftakePct) negRefs.push(m.contractedOfftakePct.ref);
  for (const o of parsed.offtakers) {
    if (
      (o.annualVolumeTonnes !== undefined && o.annualVolumeTonnes < 0) ||
      (o.annualRevenue !== undefined && o.annualRevenue < 0) ||
      (o.portfolioSharePct !== undefined && o.portfolioSharePct < 0) ||
      (o.contractTermYrs !== undefined && o.contractTermYrs < 0)
    ) {
      if (o.refs[0]) negRefs.push(o.refs[0]);
    }
  }
  if (negRefs.length > 0) {
    checks.push({
      id: "MIN-NEG",
      kind: "MIN_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Non-Negative & Physical Bounds Guard on Critical-Minerals Metrics",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negRefs.length,
      unit: "COUNT",
      detail: `Detected ${negRefs.length} out-of-bounds or negative critical-minerals input(s) (e.g., negative throughput/CapEx/AISC/grade/recovery or percentage > 100%).`,
      refs: negRefs.slice(0, 8),
    });
  }

  // ── 1. Mass-Balance / Metallurgical Recovery Physics ──
  if (oreThroughputTonnes !== undefined && headGradePct !== undefined && recoveryRatePct !== undefined && payableMetalTonnes !== undefined && oreThroughputTonnes > 0 && headGradePct > 0 && recoveryRatePct > 0) {
    const impliedPayable = oreThroughputTonnes * (headGradePct / 100) * (recoveryRatePct / 100);
    const tol = Math.max(10, impliedPayable * 0.03);
    const diff = Math.abs(payableMetalTonnes - impliedPayable);
    const pass = diff <= tol;
    checks.push({
      id: "MIN-01A",
      kind: "MIN_METALLURGY_PHYSICS",
      category: "Metallurgical Mass-Balance & Recovery",
      title: "Payable Metal Output = Ore/Feed Throughput × Head Grade (%) × Metallurgical Recovery (%)",
      status: pass ? "PASS" : "FAIL",
      expectedValue: impliedPayable,
      actualValue: payableMetalTonnes,
      unit: "TONNES",
      detail: pass
        ? `Reported payable output (${formatTonnes(payableMetalTonnes)}/yr) reconciles to mass-balance physics (${formatTonnes(impliedPayable)}/yr from ${formatTonnes(oreThroughputTonnes)} × ${headGradePct.toFixed(2)}% × ${recoveryRatePct.toFixed(1)}%).`
        : `Mass-balance break: reported ${formatTonnes(payableMetalTonnes)}/yr vs physics-implied ${formatTonnes(impliedPayable)}/yr (Δ=${formatTonnes(diff)}).`,
      refs: [m.payableMetalTonnes!.ref, m.oreThroughputTonnes!.ref, m.headGradePct!.ref, m.recoveryRatePct!.ref],
    });
  }

  if (recoveryRatePct !== undefined) {
    const hardFloor = Math.min(65.0, minRec);
    const status: "PASS" | "WARN" | "FAIL" =
      recoveryRatePct < hardFloor || recoveryRatePct > 100.5 ? "FAIL" : recoveryRatePct < minRec ? "WARN" : "PASS";
    checks.push({
      id: "MIN-01B",
      kind: "MIN_METALLURGY_PHYSICS",
      category: "Metallurgical Mass-Balance & Recovery",
      title: `Metallurgical Recovery Efficiency (>= ${minRec.toFixed(1)}% / Process Risk Breach < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minRec,
      actualValue: recoveryRatePct,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Metallurgical recovery (${recoveryRatePct.toFixed(1)}%) clears bankable feasibility benchmark (>= ${minRec.toFixed(1)}%).`
          : status === "WARN"
            ? `Metallurgical recovery (${recoveryRatePct.toFixed(1)}%) trails ${minRec.toFixed(1)}% bankable threshold (elevated tailings loss).`
            : `CRITICAL: Low metallurgical recovery (${recoveryRatePct.toFixed(1)}% < ${hardFloor.toFixed(1)}%) flags unbankable hydromet/flotation flowsheet risk.`,
      refs: [m.recoveryRatePct!.ref],
    });
  }

  // ── 2. Project CapEx & Funding Stack Bridges ──
  const capexParts = [mineConcentratorCapex, refineryHydrometCapex, infraContingencyCapex].filter((v): v is number => v !== undefined);
  let effCapex = totalProjectCapex;
  if (totalProjectCapex !== undefined && capexParts.length >= 2) {
    const calcCapex = capexParts.reduce((a, b) => a + b, 0);
    const tol = Math.max(mat, Math.abs(totalProjectCapex) * 0.005);
    const diff = Math.abs(totalProjectCapex - calcCapex);
    const pass = diff <= tol;
    checks.push({
      id: "MIN-02A",
      kind: "MIN_CAPEX_FUNDING",
      category: "Project CapEx & Funding Stack",
      title: "Total Project CapEx = Mine/Concentrator + Refinery/Hydromet + Infrastructure/Contingency",
      status: pass ? "PASS" : "FAIL",
      expectedValue: calcCapex,
      actualValue: totalProjectCapex,
      unit: "MONEY",
      detail: pass
        ? `Total Project CapEx (${formatMoney(totalProjectCapex, ccy)}) ties cleanly to component sum (${formatMoney(calcCapex, ccy)}).`
        : `CapEx stack break: reported ${formatMoney(totalProjectCapex, ccy)} vs sum of components ${formatMoney(calcCapex, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs: [
        m.totalProjectCapex!.ref,
        ...(m.mineConcentratorCapex ? [m.mineConcentratorCapex.ref] : []),
        ...(m.refineryHydrometCapex ? [m.refineryHydrometCapex.ref] : []),
        ...(m.infraContingencyCapex ? [m.infraContingencyCapex.ref] : []),
      ],
    });
  } else if (effCapex === undefined && capexParts.length >= 2) {
    effCapex = capexParts.reduce((a, b) => a + b, 0);
  }

  const fundingParts = [projectDebtDrawn, sovereignDoeGrant, oemPrepayStreamDeposit, sponsorEquity].filter((v): v is number => v !== undefined);
  if (totalFundingSources !== undefined && fundingParts.length >= 2) {
    const calcFund = fundingParts.reduce((a, b) => a + b, 0);
    const tol = Math.max(mat, Math.abs(totalFundingSources) * 0.005);
    const diff = Math.abs(totalFundingSources - calcFund);
    const pass = diff <= tol;
    checks.push({
      id: "MIN-02D",
      kind: "MIN_CAPEX_FUNDING",
      category: "Project CapEx & Funding Stack",
      title: "Total Funding Sources = Project Debt + DOE/Sovereign Grant + OEM Prepay/Stream + Sponsor Equity",
      status: pass ? "PASS" : "FAIL",
      expectedValue: calcFund,
      actualValue: totalFundingSources,
      unit: "MONEY",
      detail: pass
        ? `Total Funding Sources (${formatMoney(totalFundingSources, ccy)}) ties cleanly to capital-stack components (${formatMoney(calcFund, ccy)}).`
        : `Funding stack break: reported ${formatMoney(totalFundingSources, ccy)} vs component sum ${formatMoney(calcFund, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs: [
        m.totalFundingSources!.ref,
        ...(m.projectDebtDrawn ? [m.projectDebtDrawn.ref] : []),
        ...(m.sovereignDoeGrant ? [m.sovereignDoeGrant.ref] : []),
        ...(m.oemPrepayStreamDeposit ? [m.oemPrepayStreamDeposit.ref] : []),
        ...(m.sponsorEquity ? [m.sponsorEquity.ref] : []),
      ],
    });
  }

  const effFunding = totalFundingSources ?? (fundingParts.length >= 2 ? fundingParts.reduce((a, b) => a + b, 0) : undefined);
  if (effCapex !== undefined && effFunding !== undefined) {
    const tol = Math.max(mat, Math.abs(effCapex) * 0.005);
    const diff = Math.abs(effFunding - effCapex);
    const pass = effFunding >= effCapex - tol && diff <= tol;
    checks.push({
      id: "MIN-02B",
      kind: "MIN_CAPEX_FUNDING",
      category: "Project CapEx & Funding Stack",
      title: "Sources & Uses Tie: Total Funding Sources Reconciles to Total Project CapEx",
      status: effFunding < effCapex - tol ? "FAIL" : pass ? "PASS" : "WARN",
      expectedValue: effCapex,
      actualValue: effFunding,
      unit: "MONEY",
      detail:
        effFunding < effCapex - tol
          ? `CRITICAL: Unfunded CapEx deficit of ${formatMoney(effCapex - effFunding, ccy)} (Funding ${formatMoney(effFunding, ccy)} vs CapEx ${formatMoney(effCapex, ccy)}).`
          : pass
            ? `Project funding stack (${formatMoney(effFunding, ccy)}) matches Total Project CapEx (${formatMoney(effCapex, ccy)}).`
            : `Funding surplus of ${formatMoney(effFunding - effCapex, ccy)} above Total CapEx (verify working capital / DSRA allocation).`,
      refs: [
        ...(m.totalFundingSources ? [m.totalFundingSources.ref] : []),
        ...(m.totalProjectCapex ? [m.totalProjectCapex.ref] : []),
      ],
    });
  }

  // ── 3. AISC Unit Economics & Cost-Curve Competitiveness ──
  let effUnitMargin = reportedUnitMargin;
  let aiscToPricePct: number | undefined;
  if (realizedOfftakePricePerTonne !== undefined && aiscPerTonne !== undefined) {
    const calcMargin = realizedOfftakePricePerTonne - aiscPerTonne;
    effUnitMargin = calcMargin;
    if (reportedUnitMargin !== undefined) {
      const tol = Math.max(1, Math.abs(realizedOfftakePricePerTonne) * 0.005);
      const diff = Math.abs(reportedUnitMargin - calcMargin);
      const pass = diff <= tol;
      checks.push({
        id: "MIN-02E",
        kind: "MIN_AISC_MARGIN",
        category: "AISC Unit Economics & Cost Curve",
        title: "Net Unit Margin ($/t) = Realized Offtake Price ($/t) − AISC ($/t)",
        status: pass ? "PASS" : "FAIL",
        expectedValue: calcMargin,
        actualValue: reportedUnitMargin,
        unit: "PER_TONNE",
        detail: pass
          ? `Reported unit margin (${formatVal(reportedUnitMargin, "PER_TONNE", ccy)}) reconciles to Realized Price − AISC (${formatVal(calcMargin, "PER_TONNE", ccy)}).`
          : `Unit margin break: reported ${formatVal(reportedUnitMargin, "PER_TONNE", ccy)} vs calculated ${formatVal(calcMargin, "PER_TONNE", ccy)}.`,
        refs: [m.unitMarginPerTonne!.ref, m.realizedOfftakePricePerTonne!.ref, m.aiscPerTonne!.ref],
      });
    }
    if (realizedOfftakePricePerTonne > 0) {
      aiscToPricePct = (aiscPerTonne / realizedOfftakePricePerTonne) * 100;
      const hardCap = Math.max(85.0, maxAiscRatio);
      const status: "PASS" | "WARN" | "FAIL" =
        aiscToPricePct > hardCap || calcMargin <= 0 ? "FAIL" : aiscToPricePct > maxAiscRatio ? "WARN" : "PASS";
      checks.push({
        id: "MIN-02C",
        kind: "MIN_AISC_MARGIN",
        category: "AISC Unit Economics & Cost Curve",
        title: `AISC / Realized Price Cost-Curve Competitiveness (<= ${maxAiscRatio.toFixed(1)}% / Margin Squeeze > ${hardCap.toFixed(1)}%)`,
        status,
        expectedValue: maxAiscRatio,
        actualValue: aiscToPricePct,
        unit: "PCT",
        detail:
          status === "PASS"
            ? `AISC/Price ratio (${aiscToPricePct.toFixed(1)}%, net margin ${formatVal(calcMargin, "PER_TONNE", ccy)}) sits in competitive 1st/2nd cost-curve quartile.`
            : status === "WARN"
              ? `AISC/Price ratio (${aiscToPricePct.toFixed(1)}%) exceeds ${maxAiscRatio.toFixed(1)}% target (narrow commodity price cushion).`
              : `CRITICAL: AISC/Price ratio (${aiscToPricePct.toFixed(1)}%, net margin ${formatVal(calcMargin, "PER_TONNE", ccy)}) signals severe cost-curve distress (> ${hardCap.toFixed(1)}%).`,
        refs: [m.aiscPerTonne!.ref, m.realizedOfftakePricePerTonne!.ref],
      });
    }
  }

  // ── 4. Streaming & Royalty Burden Ceiling ──
  // RT183-07: Do NOT conflate byproduct stream delivery share (streamSharePct) with total-revenue streamRoyaltyBurdenPct!
  const effStreamBurden = streamRoyaltyBurdenPct;
  if (effStreamBurden !== undefined) {
    const hardCap = Math.max(25.0, maxStream);
    const status: "PASS" | "WARN" | "FAIL" =
      effStreamBurden > hardCap || effStreamBurden < 0 ? "FAIL" : effStreamBurden > maxStream ? "WARN" : "PASS";
    checks.push({
      id: "MIN-03",
      kind: "MIN_STREAM_ROYALTY",
      category: "Metal Streaming & Royalty Encumbrance",
      title: `Streaming & NSR Royalty Burden Ceiling (<= ${maxStream.toFixed(1)}% of Rev / Excessive > ${hardCap.toFixed(1)}%)`,
      status,
      expectedValue: maxStream,
      actualValue: effStreamBurden,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Streaming & royalty encumbrance (${effStreamBurden.toFixed(2)}%) preserves project lender cash-flow cushion (<= ${maxStream.toFixed(1)}%).`
          : status === "WARN"
            ? `Streaming & royalty burden (${effStreamBurden.toFixed(2)}%) exceeds ${maxStream.toFixed(1)}% institutional guideline.`
            : `CRITICAL: Excessive streaming/royalty encumbrance (${effStreamBurden.toFixed(2)}% > ${hardCap.toFixed(1)}%) impairs senior project debt coverage.`,
      refs: [m.streamRoyaltyBurdenPct!.ref],
    });
  } else if (streamSharePct !== undefined) {
    warnings.push(
      `Stream delivery share (${streamSharePct.toFixed(1)}%) reported without total-revenue Stream & Royalty Burden (%); revenue encumbrance ceiling (MIN-03) skipped to avoid conflating byproduct stream delivery % with total revenue burden.`,
    );
  }

  // ── 5. Take-or-Pay Offtake Floor, WALT & Reserve Life (LOM) ──
  if (contractedOfftakePct !== undefined) {
    const hardFloor = Math.min(45.0, minOfftake);
    const status: "PASS" | "WARN" | "FAIL" =
      contractedOfftakePct < hardFloor || contractedOfftakePct > 100.5 ? "FAIL" : contractedOfftakePct < minOfftake ? "WARN" : "PASS";
    checks.push({
      id: "MIN-04",
      kind: "MIN_OFFTAKE_RESERVES",
      category: "OEM Offtake Coverage & Reserve Life",
      title: `Contracted Take-or-Pay OEM Offtake Coverage (>= ${minOfftake.toFixed(1)}% / Unhedged Breach < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minOfftake,
      actualValue: contractedOfftakePct,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Contracted OEM offtake (${contractedOfftakePct.toFixed(1)}%) meets project-finance bankability floor (>= ${minOfftake.toFixed(1)}%).`
          : status === "WARN"
            ? `Contracted offtake (${contractedOfftakePct.toFixed(1)}%) trails ${minOfftake.toFixed(1)}% target (elevated spot lithium/metal exposure).`
            : `CRITICAL: Unhedged spot exposure — contracted offtake (${contractedOfftakePct.toFixed(1)}%) breaches ${hardFloor.toFixed(1)}% hard floor.`,
      refs: [m.contractedOfftakePct!.ref],
    });
  }

  if (offtakeWaltYears !== undefined) {
    const hardFloor = Math.min(2.5, minWalt);
    const status: "PASS" | "WARN" | "FAIL" =
      offtakeWaltYears < hardFloor ? "FAIL" : offtakeWaltYears < minWalt ? "WARN" : "PASS";
    checks.push({
      id: "MIN-04B",
      kind: "MIN_OFFTAKE_RESERVES",
      category: "OEM Offtake Coverage & Reserve Life",
      title: `Offtake Contract WALT (>= ${minWalt.toFixed(1)} yrs / Re-Contracting Cliff < ${hardFloor.toFixed(1)} yrs)`,
      status,
      expectedValue: minWalt,
      actualValue: offtakeWaltYears,
      unit: "YEARS",
      detail:
        status === "PASS"
          ? `Offtake contract WALT (${offtakeWaltYears.toFixed(1)} yrs) covers senior debt amortization tenor (>= ${minWalt.toFixed(1)} yrs).`
          : status === "WARN"
            ? `Offtake contract WALT (${offtakeWaltYears.toFixed(1)} yrs) sits below ${minWalt.toFixed(1)} yr target.`
            : `CRITICAL: Short offtake WALT (${offtakeWaltYears.toFixed(1)} yrs < ${hardFloor.toFixed(1)} yrs) creates severe re-contracting cliff.`,
      refs: [m.offtakeWaltYears!.ref],
    });
  }

  if (reserveLifeYears !== undefined) {
    const hardFloor = Math.min(7.0, minLom);
    const status: "PASS" | "WARN" | "FAIL" =
      reserveLifeYears < hardFloor ? "FAIL" : reserveLifeYears < minLom ? "WARN" : "PASS";
    checks.push({
      id: "MIN-04C",
      kind: "MIN_OFFTAKE_RESERVES",
      category: "OEM Offtake Coverage & Reserve Life",
      title: `Proven & Probable Reserve Life / LOM (>= ${minLom.toFixed(1)} yrs / Depletion Cliff < ${hardFloor.toFixed(1)} yrs)`,
      status,
      expectedValue: minLom,
      actualValue: reserveLifeYears,
      unit: "YEARS",
      detail:
        status === "PASS"
          ? `Proven & probable reserve life (${reserveLifeYears.toFixed(1)} yrs) provides robust reserve tail beyond debt maturity (>= ${minLom.toFixed(1)} yrs).`
          : status === "WARN"
            ? `Reserve life (${reserveLifeYears.toFixed(1)} yrs) trails ${minLom.toFixed(1)} yr institutional tail target.`
            : `CRITICAL: Short reserve life (${reserveLifeYears.toFixed(1)} yrs < ${hardFloor.toFixed(1)} yrs) triggers reserve-tail depletion cliff.`,
      refs: [m.reserveLifeYears!.ref],
    });
  }

  // ── 6. Project Debt DSCR & LLCR ──
  let effDscr = reportedDscr;
  let invalidDebtService = false;
  if (projectCfads !== undefined && annualDebtService !== undefined) {
    if (annualDebtService <= 0) {
      invalidDebtService = true;
      effDscr = undefined;
      checks.push({
        id: "MIN-05A",
        kind: "MIN_DSCR_LLCR",
        category: "Project Debt Coverage (DSCR & LLCR)",
        title: "Project DSCR = Project CFADS / Annual Debt Service",
        status: "FAIL",
        expectedValue: minDscr,
        actualValue: undefined,
        unit: "MULTIPLE",
        detail: `Annual Debt Service is non-positive (${formatMoney(annualDebtService, ccy)}); cannot validate Project DSCR (fail-closed).`,
        refs: [m.annualDebtService!.ref],
      });
    } else {
      const calcDscr = projectCfads / annualDebtService;
      effDscr = calcDscr;
      if (reportedDscr !== undefined) {
        const diff = Math.abs(reportedDscr - calcDscr);
        const pass = diff <= 0.03 + 1e-9;
        checks.push({
          id: "MIN-05A",
          kind: "MIN_DSCR_LLCR",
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
      id: "MIN-05",
      kind: "MIN_DSCR_LLCR",
      category: "Project Debt Coverage (DSCR & LLCR)",
      title: `Project Debt DSCR Covenant (>= ${minDscr.toFixed(2)}x / Default Breach < ${hardFloor.toFixed(2)}x)`,
      status,
      expectedValue: minDscr,
      actualValue: effDscr,
      unit: "MULTIPLE",
      detail:
        status === "PASS"
          ? `Project DSCR (${effDscr.toFixed(2)}x) clears lock-up covenant (>= ${minDscr.toFixed(2)}x).`
          : status === "WARN"
            ? `Project DSCR (${effDscr.toFixed(2)}x) triggers cash-sweep lock-up below ${minDscr.toFixed(2)}x.`
            : `CRITICAL: Project DSCR (${effDscr.toFixed(2)}x) breaches event-of-default floor (< ${hardFloor.toFixed(2)}x).`,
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
      id: "MIN-05B",
      kind: "MIN_DSCR_LLCR",
      category: "Project Debt Coverage (DSCR & LLCR)",
      title: "Loan Life Coverage Ratio (LLCR >= 1.50x / Hard Breach < 1.20x)",
      status,
      expectedValue: 1.5,
      actualValue: projectLlcrX,
      unit: "MULTIPLE",
      detail:
        status === "PASS"
          ? `Project LLCR (${projectLlcrX.toFixed(2)}x) confirms NPV of mine cash flows comfortably covers project debt (>= 1.50x).`
          : status === "WARN"
            ? `Project LLCR (${projectLlcrX.toFixed(2)}x) trails 1.50x project-finance bankability guideline.`
            : `CRITICAL: Project LLCR (${projectLlcrX.toFixed(2)}x < 1.20x) signals insufficient mine-life cash-flow coverage.`,
      refs: [m.projectLlcrX!.ref],
    });
  }

  // ── 7. OEM Offtaker Schedule Tie & Concentration ──
  // RT183-09: Rank candidate tables (explicit OEM/Offtaker header > known OEM matches > volume/share columns > row count) instead of blindly picking index 0!
  const tablesByIdx = new Map<number, CriticalMineralsOfftaker[]>();
  for (const o of parsed.offtakers) {
    const k = o.tableIdx ?? 0;
    const arr = tablesByIdx.get(k) ?? [];
    arr.push(o);
    tablesByIdx.set(k, arr);
  }
  let preferredTblIdx = 0;
  let bestTblScore = -1;
  for (const [idx, rows] of tablesByIdx.entries()) {
    const hasExplicitOemHdr = parsed.offtakerTableIndices?.has(idx) ? 10 : 0;
    const knownOemHits = rows.filter((o) => matchKnownOemGroup(o.oemGroup ?? "") || matchKnownOemGroup(o.offtakerName)).length;
    const hasVolOrShare = rows.some((o) => o.annualVolumeTonnes !== undefined || o.portfolioSharePct !== undefined) ? 3 : 0;
    const scoreTbl = hasExplicitOemHdr + knownOemHits * 2 + hasVolOrShare + Math.min(rows.length, 5);
    if (scoreTbl > bestTblScore) {
      bestTblScore = scoreTbl;
      preferredTblIdx = idx;
    }
  }
  const primaryOfftakers = tablesByIdx.get(preferredTblIdx) ?? [];

  let scheduleSumTonnes: number | undefined;
  let scheduleSumRevenue: number | undefined;
  let maxOfftakerSharePct: number | undefined;
  const impliedTotalMetalRevenue =
    payableMetalTonnes !== undefined && payableMetalTonnes > 0 && realizedOfftakePricePerTonne !== undefined && realizedOfftakePricePerTonne > 0
      ? payableMetalTonnes * realizedOfftakePricePerTonne
      : undefined;

  for (const o of primaryOfftakers) {
    if (o._singleBareOneShare) {
      if (
        (o.annualVolumeTonnes !== undefined && payableMetalTonnes !== undefined && payableMetalTonnes > 0 && o.annualVolumeTonnes / payableMetalTonnes < 0.2) ||
        (o.annualVolumeTonnes === undefined && o.annualRevenue !== undefined && impliedTotalMetalRevenue !== undefined && impliedTotalMetalRevenue > 0 && o.annualRevenue / impliedTotalMetalRevenue < 0.2)
      ) {
        o.portfolioSharePct = 1.0;
      }
      delete o._singleBareOneShare;
    }
  }

  if (primaryOfftakers.length > 0) {
    const volVals = primaryOfftakers.map((o) => o.annualVolumeTonnes).filter((v): v is number => v !== undefined);
    const revVals = primaryOfftakers.map((o) => o.annualRevenue).filter((v): v is number => v !== undefined);
    if (revVals.length > 0) scheduleSumRevenue = revVals.reduce((a, b) => a + b, 0);
    if (volVals.length > 0) {
      scheduleSumTonnes = volVals.reduce((a, b) => a + b, 0);
      if (payableMetalTonnes !== undefined && payableMetalTonnes > 0) {
        const expectedContracted = contractedOfftakePct !== undefined ? payableMetalTonnes * (contractedOfftakePct / 100) : payableMetalTonnes;
        const tol = Math.max(10, payableMetalTonnes * 0.02);
        const exceedsCapacity = scheduleSumTonnes > payableMetalTonnes + tol;
        const diffContracted = Math.abs(scheduleSumTonnes - expectedContracted);
        const tiesContracted = diffContracted <= Math.max(10, expectedContracted * 0.03);
        const tiesFull = Math.abs(scheduleSumTonnes - payableMetalTonnes) <= tol;
        const pass = !exceedsCapacity && (tiesContracted || tiesFull);
        if (primaryOfftakers.length >= 2 || exceedsCapacity || (primaryOfftakers[0]!.portfolioSharePct ?? 0) >= 95) {
          checks.push({
            id: "MIN-06A",
            kind: "MIN_OFFTAKER_SCHEDULE",
            category: "OEM Offtaker Schedule & Concentration",
            title: "OEM Offtaker Schedule Volume Reconciles to Payable Metal Output (No Over-Allocation)",
            status: exceedsCapacity ? "FAIL" : pass ? "PASS" : "FAIL",
            expectedValue: expectedContracted,
            actualValue: scheduleSumTonnes,
            unit: "TONNES",
            detail: exceedsCapacity
              ? `CRITICAL: Offtaker schedule over-commits ${formatTonnes(scheduleSumTonnes)}/yr vs total payable output ${formatTonnes(payableMetalTonnes)}/yr.`
              : pass
                ? `OEM offtaker schedule (${formatTonnes(scheduleSumTonnes)}/yr) reconciles cleanly to payable output (${formatTonnes(payableMetalTonnes)}/yr).`
                : `Offtaker volume mismatch: schedule sums to ${formatTonnes(scheduleSumTonnes)}/yr vs expected contracted ${formatTonnes(expectedContracted)}/yr.`,
            refs: [...(m.payableMetalTonnes ? [m.payableMetalTonnes.ref] : []), ...primaryOfftakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 6)],
          });
        }
      }
    } else if (scheduleSumRevenue !== undefined && impliedTotalMetalRevenue !== undefined) {
      // RT183-11: Revenue-only OEM offtaker schedule reconciliation against implied contracted/total metal revenue!
      const expectedContractedRev = contractedOfftakePct !== undefined ? impliedTotalMetalRevenue * (contractedOfftakePct / 100) : impliedTotalMetalRevenue;
      const tol = Math.max(mat, impliedTotalMetalRevenue * 0.03);
      const exceedsRev = scheduleSumRevenue > impliedTotalMetalRevenue + tol;
      const tiesContracted = Math.abs(scheduleSumRevenue - expectedContractedRev) <= Math.max(mat, expectedContractedRev * 0.03);
      const tiesFull = Math.abs(scheduleSumRevenue - impliedTotalMetalRevenue) <= tol;
      const pass = !exceedsRev && (tiesContracted || tiesFull);
      if (primaryOfftakers.length >= 2 || exceedsRev || (primaryOfftakers[0]!.portfolioSharePct ?? 0) >= 95) {
        checks.push({
          id: "MIN-06A",
          kind: "MIN_OFFTAKER_SCHEDULE",
          category: "OEM Offtaker Schedule & Concentration",
          title: "OEM Offtaker Schedule Revenue Reconciles to Implied Metal Revenue",
          status: exceedsRev ? "FAIL" : pass ? "PASS" : "FAIL",
          expectedValue: expectedContractedRev,
          actualValue: scheduleSumRevenue,
          unit: "MONEY",
          detail: exceedsRev
            ? `CRITICAL: Offtaker revenue schedule (${formatMoney(scheduleSumRevenue, ccy)}) exceeds total implied metal revenue (${formatMoney(impliedTotalMetalRevenue, ccy)}).`
            : pass
              ? `OEM offtaker revenue schedule (${formatMoney(scheduleSumRevenue, ccy)}) reconciles cleanly to implied metal revenue.`
              : `Offtaker revenue mismatch: schedule sums to ${formatMoney(scheduleSumRevenue, ccy)} vs expected contracted ${formatMoney(expectedContractedRev, ccy)}.`,
          refs: [...(m.payableMetalTonnes ? [m.payableMetalTonnes.ref] : []), ...(m.realizedOfftakePricePerTonne ? [m.realizedOfftakePricePerTonne.ref] : []), ...primaryOfftakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 6)],
        });
      }
    }

    const volDenom = payableMetalTonnes !== undefined && payableMetalTonnes > 0 ? payableMetalTonnes : scheduleSumTonnes && scheduleSumTonnes > 0 ? scheduleSumTonnes : undefined;
    const revDenom = scheduleSumRevenue && scheduleSumRevenue > 0 ? scheduleSumRevenue : undefined;
    const groupShares = new Map<string, { share: number; refs: CriticalMineralsCellRef[] }>();
    let totalExplicitShare = 0;
    let hasExplicitShare = false;
    for (const o of primaryOfftakers) {
      let sh = o.portfolioSharePct;
      if (sh !== undefined) {
        totalExplicitShare += sh;
        hasExplicitShare = true;
      } else if (o.annualVolumeTonnes !== undefined && volDenom !== undefined) {
        sh = (o.annualVolumeTonnes / volDenom) * 100;
      } else if (o.annualRevenue !== undefined && revDenom !== undefined) {
        sh = (o.annualRevenue / revDenom) * 100;
      }
      if (sh === undefined || !Number.isFinite(sh)) continue;
      if (isAggregateBucket(o.offtakerName)) continue;
      const grpKey = (o.oemGroup || o.offtakerName).trim();
      const prev = groupShares.get(grpKey) ?? { share: 0, refs: [] };
      prev.share += sh;
      if (o.refs[0]) prev.refs.push(o.refs[0]);
      groupShares.set(grpKey, prev);
    }

    if (hasExplicitShare && totalExplicitShare > 100.5) {
      checks.push({
        id: "MIN-06C",
        kind: "MIN_OFFTAKER_SCHEDULE",
        category: "OEM Offtaker Schedule & Concentration",
        title: "Offtaker Allocation Shares Do Not Exceed 100%",
        status: "FAIL",
        expectedValue: 100,
        actualValue: totalExplicitShare,
        unit: "PCT",
        detail: `Offtaker schedule shares sum to ${totalExplicitShare.toFixed(2)}% (> 100%), indicating double-counted offtake allocations.`,
        refs: primaryOfftakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 6),
      });
    }

    let topName = "";
    let topShare = -1;
    let topRefs: CriticalMineralsCellRef[] = [];
    for (const [grp, info] of groupShares.entries()) {
      if (info.share > topShare) {
        topShare = info.share;
        topName = grp;
        topRefs = info.refs;
      }
    }
    if (topShare >= 0) {
      maxOfftakerSharePct = topShare;
      const hardCap = Math.max(65.0, maxOfftaker);
      const status: "PASS" | "WARN" | "FAIL" =
        topShare > hardCap ? "FAIL" : topShare > maxOfftaker ? "WARN" : "PASS";
      checks.push({
        id: "MIN-06B",
        kind: "MIN_OFFTAKER_SCHEDULE",
        category: "OEM Offtaker Schedule & Concentration",
        title: `Single-OEM Offtaker Concentration (<= ${maxOfftaker.toFixed(1)}% / Hard Cap > ${hardCap.toFixed(1)}%)`,
        status,
        expectedValue: maxOfftaker,
        actualValue: topShare,
        unit: "PCT",
        detail:
          status === "PASS"
            ? `Largest OEM counterparty (${topName}: ${topShare.toFixed(1)}%) complies with single-offtaker cap (<= ${maxOfftaker.toFixed(1)}%).`
            : status === "WARN"
              ? `Single-OEM concentration (${topName}: ${topShare.toFixed(1)}%) exceeds ${maxOfftaker.toFixed(1)}% diversification target.`
              : `CRITICAL: Single-OEM concentration (${topName}: ${topShare.toFixed(1)}% > ${hardCap.toFixed(1)}%) creates severe counterparty dependency.`,
        refs: topRefs.slice(0, 4),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CriticalMineralsReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let score = 100 - failCount * 16 - warningCount * 6;
  if (failCount > 0) score = Math.min(score, 65);
  if (parsed.formulaErrors.length > 0 || negRefs.length > 0) score = Math.min(score, 40);
  score = Math.max(0, Math.min(100, Math.round(score)));
  const grade: CriticalMineralsMetrics["mineralsGrade"] =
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
      oreThroughputTonnes,
      headGradePct,
      recoveryRatePct,
      payableMetalTonnes,
      mineConcentratorCapex,
      refineryHydrometCapex,
      infraContingencyCapex,
      totalProjectCapex: effCapex,
      projectDebtDrawn,
      sovereignDoeGrant,
      oemPrepayStreamDeposit,
      sponsorEquity,
      totalFundingSources: effFunding,
      realizedOfftakePricePerTonne,
      aiscPerTonne,
      unitMarginPerTonne: effUnitMargin,
      aiscToPricePct,
      streamSharePct,
      streamRoyaltyBurdenPct: effStreamBurden,
      contractedOfftakePct,
      offtakeWaltYears,
      reserveLifeYears,
      projectCfads,
      annualDebtService,
      projectDscrX: effDscr,
      projectLlcrX,
      offtakerCount: primaryOfftakers.length,
      scheduleSumTonnes,
      scheduleSumRevenue,
      maxOfftakerSharePct,
      mineralsScore: score,
      mineralsGrade: grade,
    },
    offtakers: primaryOfftakers,
    checks,
    warnings,
  };
}

export function renderCriticalMineralsMarkdown(
  report: CriticalMineralsReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Critical-Minerals, Lithium/Copper & Strategic-Metal Offtake / Streaming Audit Memo`,
    ``,
    `- **Engine Version:** v${report.version}`,
    `- **Project / Sponsor:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period / Currency:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} (${ccy})`,
    `- **Overall Verdict:** **${report.overallStatus}** — Critical-Minerals Integrity Score **${m.mineralsScore}/100 (${m.mineralsGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    ``,
    `## Key Metallurgy, CapEx, AISC & Project-Finance Metrics (${ccy})`,
    ``,
    `| Metric | Value |`,
    `| --- | --- |`,
    `| Ore Throughput / Head Grade / Recovery / Payable Metal | ${m.oreThroughputTonnes !== undefined ? formatTonnes(m.oreThroughputTonnes) : "—"} / ${m.headGradePct !== undefined ? `${m.headGradePct.toFixed(2)}%` : "—"} / ${m.recoveryRatePct !== undefined ? `${m.recoveryRatePct.toFixed(1)}%` : "—"} / ${m.payableMetalTonnes !== undefined ? formatTonnes(m.payableMetalTonnes) : "—"} |`,
    `| Total Project CapEx / Funding Sources / OEM Prepay-Stream | ${m.totalProjectCapex !== undefined ? formatMoney(m.totalProjectCapex, ccy) : "—"} / ${m.totalFundingSources !== undefined ? formatMoney(m.totalFundingSources, ccy) : "—"} / ${m.oemPrepayStreamDeposit !== undefined ? formatMoney(m.oemPrepayStreamDeposit, ccy) : "—"} |`,
    `| Realized Price / AISC / Net Margin / Stream Burden | ${formatVal(m.realizedOfftakePricePerTonne, "PER_TONNE", ccy)} / ${formatVal(m.aiscPerTonne, "PER_TONNE", ccy)} / ${formatVal(m.unitMarginPerTonne, "PER_TONNE", ccy)} / ${m.streamRoyaltyBurdenPct !== undefined ? `${m.streamRoyaltyBurdenPct.toFixed(2)}%` : "—"} |`,
    `| Contracted Offtake / Offtake WALT / Reserve Life (LOM) | ${m.contractedOfftakePct !== undefined ? `${m.contractedOfftakePct.toFixed(1)}%` : "—"} / ${m.offtakeWaltYears !== undefined ? `${m.offtakeWaltYears.toFixed(1)} yrs` : "—"} / ${m.reserveLifeYears !== undefined ? `${m.reserveLifeYears.toFixed(1)} yrs` : "—"} |`,
    `| Project DSCR / LLCR / Max Single-OEM Concentration | ${m.projectDscrX !== undefined ? `${m.projectDscrX.toFixed(2)}x` : "—"} / ${m.projectLlcrX !== undefined ? `${m.projectLlcrX.toFixed(2)}x` : "—"} / ${m.maxOfftakerSharePct !== undefined ? `${m.maxOfftakerSharePct.toFixed(1)}%` : "—"} |`,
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

  if (report.offtakers.length > 0) {
    lines.push(``, `## OEM & Strategic Offtaker Schedule (${report.offtakers.length} Counterparties)`, ``);
    lines.push(`| Offtaker | OEM Group | Rating | Annual Volume | Annual Revenue (${ccy}) | Share (%) | Term (Yrs) |`);
    lines.push(`| --- | --- | --- | --- | --- | --- | --- |`);
    for (const o of report.offtakers) {
      lines.push(
        `| ${escapeMd(o.offtakerName)} | ${escapeMd(o.oemGroup ?? "—")} | ${escapeMd(o.creditRating ?? "—")} | ${o.annualVolumeTonnes !== undefined ? formatTonnes(o.annualVolumeTonnes) : "—"} | ${o.annualRevenue !== undefined ? formatMoney(o.annualRevenue, ccy) : "—"} | ${o.portfolioSharePct !== undefined ? `${o.portfolioSharePct.toFixed(2)}%` : "—"} | ${o.contractTermYrs !== undefined ? o.contractTermYrs.toFixed(1) : "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Audit Warnings & Scope Notes`, ``);
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
  }

  return lines.join("\n");
}

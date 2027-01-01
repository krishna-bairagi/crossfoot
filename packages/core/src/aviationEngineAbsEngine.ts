/**
 * Crossfoot v19.5.0 — LANDMARK 70th Enterprise Super-Engine (2,050 Canonical Functions!!):
 * Institutional Aircraft-Engine, Cargo-Conversion (P2F) & Aviation-MRO Lease-Pool ABS Financing Engine.
 *
 * Audits commercial jet-engine lease pools (CFM56, LEAP, GTF, GE90 — Willis Lease Finance WEST, FTAI Aviation,
 * AerCap/SES Engine ABS) & P2F Freighter Trusts (ATSG, Atlas Air) across:
 *   - ISTAT / Ascend Maintenance-Adjusted Valuation Bridge: Half-Life Base Value + Maintenance Adjustment = Maintenance-Adjusted CMV (ENG-01A)
 *   - Fleet / Engine Weighted-Average Age Ceiling (<= 12.0 yrs / Sunsetting Pool Breach > 16.0 yrs · ENG-01B)
 *   - Lease Pool Revenue Stack: Total Pool Revenue = Basic Monthly/Annual Lease Rent + Maintenance Reserve (MR) Collections + End-of-Lease (EOL) Compensation (ENG-02A)
 *   - Net Pool Cash Flow (NPCF) Bridge: Revenue − Servicer/Technical Fees − Shop-Visit/Overhaul CapEx (ENG-02B)
 *   - Monthly Lease Rate Factor (LRF = Monthly Rent / CMV >= 0.75%/mo / Yield Distress < 0.55%/mo · ENG-02)
 *   - Physical Pool Utilization (>= 88.0% / Distress < 75.0% · ENG-03) & Green-Time / LLP Life Remaining (>= 45.0% / Cliff < 25.0% · ENG-03B)
 *   - Weighted-Average Remaining Lease Term (WALT >= 4.0 yrs / Re-Marketing Cliff < 2.0 yrs · ENG-04)
 *   - ABS DSCR = Net Pool Cash Flow / Annual ABS Debt Service (>= 1.40x / Rapid Amortization < 1.15x · ENG-05A / ENG-05)
 *   - ABS LTV = Total ABS Notes Balance / Maintenance-Adjusted CMV (<= 68.0% / Hard Breach > 78.0% · ENG-06A / ENG-06)
 *   - Airline Lessee Schedule CMV/Rent Tie (ENG-07A), Single-Lessee Concentration (<= 25.0% / Hard Rating Cap > 35.0% · ENG-07B) & Share Sum <= 100% (ENG-07C)
 *   - Fail-Closed Formula Error Gate (ENG-ERR) & Non-Negative Bounds Guard (ENG-NEG)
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

export interface AviationEngineAbsCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
  page?: number;
}

export type AviationEngineAbsCheckKind =
  | "ENG_APPRAISAL_AGE"
  | "ENG_REVENUE_LRF"
  | "ENG_UTIL_GREENTIME"
  | "ENG_WALT"
  | "ENG_ABS_DSCR_LTV"
  | "ENG_LESSEE_SCHEDULE"
  | "ENG_FORMULA_INTEGRITY";

export interface AviationEngineAbsAuditOptions {
  /** Dollar materiality tolerance for monetary tie-outs (default $1). */
  materialityDollars?: number;
  /** Maximum weighted-average engine/fleet age in years (default 12.0; hard breach > 16.0). */
  maxFleetAgeYears?: number;
  /** Minimum monthly Lease Rate Factor (LRF % of CMV, default 0.75%/mo; hard breach < 0.55%/mo). */
  minLrfPct?: number;
  /** Minimum physical pool utilization % (default 88.0%; hard breach < 75.0%). */
  minUtilizationPct?: number;
  /** Minimum green-time / LLP remaining life % (default 45.0%; hard cliff < 25.0%). */
  minGreenTimePct?: number;
  /** Minimum weighted-average remaining lease term in years (default 4.0 yrs; hard breach < 2.0 yrs). */
  minWaltYears?: number;
  /** Minimum ABS DSCR covenant (default 1.40x; rapid-amortization trigger < 1.15x). */
  minAbsDscrX?: number;
  /** Maximum ABS LTV % (default 68.0%; hard breach > 78.0%). */
  maxAbsLtvPct?: number;
  /** Maximum Single-Airline Lessee concentration % (default 25.0%; hard rating-agency cap > 35.0%). */
  maxSingleLesseePct?: number;
  /** Explicit ISO-4217 currency override. */
  currency?: string;
}

export interface AviationEngineAbsCheck {
  id: string;
  kind: AviationEngineAbsCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "COUNT";
  detail: string;
  refs: AviationEngineAbsCellRef[];
}

export interface AviationEngineLessee {
  lesseeName: string;
  airlineGroup?: string;
  creditRating?: string;
  assetCount?: number;
  appraisedCmv?: number;
  annualRent?: number;
  portfolioSharePct?: number;
  _singleBareOneShare?: boolean;
  remainingTermYrs?: number;
  tableIdx?: number;
  refs: AviationEngineAbsCellRef[];
}

export interface AviationEngineAbsMetrics {
  engineAssetCount?: number;
  halfLifeBaseValue?: number;
  maintenanceAdjustment?: number;
  maintenanceAdjustedCmv?: number;
  weightedAvgAgeYears?: number;
  basicLeaseRent?: number;
  maintenanceReserveCollections?: number;
  eolCompensation?: number;
  totalPoolRevenue?: number;
  servicerTechFees?: number;
  shopVisitCapex?: number;
  netPoolCashFlow?: number;
  monthlyLrfPct?: number;
  poolUtilizationPct?: number;
  greenTimeRemainingPct?: number;
  leaseWaltYears?: number;
  absNotesBalance?: number;
  absLtvPct?: number;
  annualAbsDebtService?: number;
  absDscrX?: number;
  lesseeCount: number;
  scheduleSumCmv?: number;
  scheduleSumRent?: number;
  maxLesseeSharePct?: number;
  engineAbsScore: number;
  engineAbsGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface AviationEngineAbsReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: AviationEngineAbsMetrics;
  lessees: AviationEngineLessee[];
  checks: AviationEngineAbsCheck[];
  warnings: string[];
}

interface MetricPoint {
  value: number;
  ref: AviationEngineAbsCellRef;
  rawText?: string;
  numFmt?: string;
  isPctFormatted?: boolean;
  isBpsLabeled?: boolean;
  isMonthsLabeled?: boolean;
  isMonthlyRent?: boolean;
  isAnnualLrf?: boolean;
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
  CAD: "CA$",
  AUD: "A$",
  NZD: "NZ$",
  TWD: "NT$",
  SGD: "S$",
  HKD: "HK$",
  INR: "₹",
  CNY: "CN¥",
  BRL: "R$",
  MXN: "MX$",
  SEK: "SEK ",
  NOK: "NOK ",
  DKK: "DKK ",
  ZAR: "R ",
  PLN: "PLN ",
  AED: "AED ",
  SAR: "SAR ",
};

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

function formatVal(v: number | undefined, unit: AviationEngineAbsCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  if (unit === "MONEY") return formatMoney(v, ccy);
  if (unit === "PCT") return `${v.toFixed(2)}%`;
  if (unit === "MULTIPLE") return `${v.toFixed(2)}x`;
  if (unit === "YEARS") return `${v.toFixed(2)} yrs`;
  return Math.round(v).toLocaleString("en-US");
}

function detectCurrency(text: string): string | undefined {
  const patterns: Array<[string, RegExp]> = [
    ["USD", /\bUSD\b|(?<![A-Z])US\$/i],
    ["EUR", /\bEUR\b|€/i],
    ["GBP", /\bGBP\b|£/i],
    ["JPY", /\bJPY\b|(?<![A-Z])JP¥/i],
    ["KRW", /\bKRW\b|₩/i],
    ["CHF", /\bCHF\b/i],
    ["CAD", /\bCAD\b|(?<![A-Z])C(?:A)?\$/i],
    ["AUD", /\bAUD\b|(?<![A-Z])A(?:U)?\$/i],
    ["NZD", /\bNZD\b|(?<![A-Z])NZ\$/i],
    ["TWD", /\bTWD\b|(?<![A-Z])NT\$/i],
    ["SGD", /\bSGD\b|(?<![A-Z])S(?:G)?\$/i],
    ["HKD", /\bHKD\b|(?<![A-Z])HK\$/i],
    ["INR", /\bINR\b|₹/i],
    ["CNY", /\b(?:CNY|RMB)\b|(?<![A-Z])CN¥/i],
    ["BRL", /\bBRL\b|(?<![A-Z])R\$/i],
    ["MXN", /\bMXN\b|(?<![A-Z])MX\$/i],
    ["SEK", /\bSEK\b/i],
    ["NOK", /\bNOK\b/i],
    ["DKK", /\bDKK\b/i],
    ["ZAR", /\bZAR\b/i],
    ["PLN", /\bPLN\b/i],
    ["AED", /\bAED\b/i],
    ["SAR", /\bSAR\b/i],
  ];
  let bestCode: string | undefined;
  let bestIdx = Infinity;
  for (const [code, re] of patterns) {
    const m = re.exec(text);
    if (m && m.index < bestIdx) {
      bestIdx = m.index;
      bestCode = code;
    }
  }
  if (bestCode) return bestCode;
  if (/\$/.test(text)) return "USD";
  return undefined;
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

function isPlaceholderName(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return !s || /^(?:-|–|—|n\/a|na|tbd|tba|none|unknown|other\s*\/\s*tbd|null|blank|\.+)$/.test(s);
}

function isAggregateBucket(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return /^(?:all\s+other|others?|other\s+(?:airlines?|lessees?|carriers?)|various|misc(?:ellaneous)?|off[\s-]*lease|aog\s*\/\s*storage)$/.test(s);
}

function matchKnownAirlineGroup(raw: string): string | undefined {
  const cleaned = sanitizeText(raw, 80);
  const low = cleaned.toLowerCase();
  if (!low) return undefined;
  if (/\bdelta\b|^dl$/.test(low)) return "Delta Air Lines";
  if (/\bunited\b|^ua$/.test(low)) return "United Airlines";
  if (/\bamerican\s+airlines?\b|^aa$/.test(low)) return "American Airlines";
  if (/\bsouthwest\b|^wn$/.test(low)) return "Southwest Airlines";
  if (/\bfedex\b|^fx$/.test(low)) return "FedEx";
  if (/\bups\b|\bunited\s+parcel\b|^5x$/.test(low)) return "UPS";
  if (/\bdhl\b/.test(low)) return "DHL";
  if (/\blufthansa\b|\bswiss\b|\baustrian\b|\bbrussels\s+airlines\b|\beurowings\b|^(?:lh|lx|os|sn|ew)$/.test(low)) return "Lufthansa Group";
  if (/\bair\s+france\b|\bklm\b|\btransavia\b|^(?:af|kl)$/.test(low)) return "Air France-KLM";
  if (/\bbritish\s+airways\b|\biberia\b|\biag\b|\baer\s+lingus\b|\bvueling\b|^(?:ba|ib|ei|vy)$/.test(low)) return "IAG";
  if (/\bryanair\b|^fr$/.test(low)) return "Ryanair";
  if (/\bemirates\b|^ek$/.test(low)) return "Emirates";
  if (/\bqatar\b|^qr$/.test(low)) return "Qatar Airways";
  if (/\bsingapore\s+airlines?\b|^sq$/.test(low)) return "Singapore Airlines";
  if (/\bindigo\b|\binterglobe\b|^6e$/.test(low)) return "IndiGo";
  if (/\blatam\b|^la$/.test(low)) return "LATAM";
  if (/\batlas\s+air\b|^5y$/.test(low)) return "Atlas Air";
  if (/\bamazon\s+air\b|\bprime\s+air\b/.test(low)) return "Amazon Air";
  return undefined;
}

function normalizeAirlineGroup(raw: string, fallbackName?: string): string {
  const knownPrimary = matchKnownAirlineGroup(raw);
  if (knownPrimary) return knownPrimary;
  if (fallbackName) {
    const knownFallback = matchKnownAirlineGroup(fallbackName);
    if (knownFallback) return knownFallback;
  }
  return sanitizeText(raw || fallbackName || "", 80);
}

function normalizePct(
  pt: MetricPoint | undefined,
  opts?: { smallRate?: boolean; pureDecimalSheet?: boolean },
): number | undefined {
  if (!pt || !Number.isFinite(pt.value)) return undefined;
  const v = pt.value;
  const raw = pt.rawText ?? "";
  if (/%/.test(raw)) return v;
  if (pt.isPctFormatted) return v * 100;
  if (pt.isBpsLabeled) return v / 100;
  if (opts?.smallRate) {
    // RT182-04: Do NOT upscale distressed bare LRF (e.g. 0.045%/mo) on whole-% sheets! Only scale decimal LRF when pureDecimalSheet is true OR label lacks % and v < 0.025.
    const labelHasPct = /%|\bpct\b|\bpercent\b/i.test(pt.ref.label ?? "");
    if (opts.pureDecimalSheet && Math.abs(v) > 0 && Math.abs(v) < 0.05) return v * 100;
    if (!labelHasPct && Math.abs(v) > 0 && Math.abs(v) < 0.025) return v * 100;
    return v;
  }
  if (opts?.pureDecimalSheet && Math.abs(v) > 0 && Math.abs(v) <= 1.0) return v * 100;
  return v;
}

function normalizeYears(pt: MetricPoint | undefined): number | undefined {
  if (!pt || !Number.isFinite(pt.value)) return undefined;
  return pt.isMonthsLabeled ? pt.value / 12 : pt.value;
}

interface ParsedEngineAbsData {
  sourceName: string;
  periodLabel: string;
  currency: string;
  pureDecimalSheet: boolean;
  hasEngineAbsAnchor: boolean;
  formulaErrors: AviationEngineAbsCellRef[];
  metrics: {
    engineAssetCount?: MetricPoint;
    halfLifeBaseValue?: MetricPoint;
    maintenanceAdjustment?: MetricPoint;
    maintenanceAdjustedCmv?: MetricPoint;
    weightedAvgAgeYears?: MetricPoint;
    basicLeaseRent?: MetricPoint;
    maintenanceReserveCollections?: MetricPoint;
    eolCompensation?: MetricPoint;
    totalPoolRevenue?: MetricPoint;
    servicerTechFees?: MetricPoint;
    shopVisitCapex?: MetricPoint;
    netPoolCashFlow?: MetricPoint;
    monthlyLrfPct?: MetricPoint;
    poolUtilizationPct?: MetricPoint;
    greenTimeRemainingPct?: MetricPoint;
    leaseWaltYears?: MetricPoint;
    absNotesBalance?: MetricPoint;
    absLtvPct?: MetricPoint;
    annualAbsDebtService?: MetricPoint;
    absDscrX?: MetricPoint;
  };
  lessees: AviationEngineLessee[];
  lesseeTableIndices?: Set<number>;
  warnings: string[];
}

function matchEngineAbsMetricKey(rawLabel: string): keyof ParsedEngineAbsData["metrics"] | null {
  const s = sanitizeText(rawLabel, 180).toLowerCase();
  if (!s || s.length < 3) return null;

  if (
    /\b(?:note|footnote|assumption\s+header|covenant\s+(?:floor|min|max|trigger|threshold)|minimum\s+covenant|maximum\s+covenant|breach\s+threshold|guideline|target|bonus|guidance|acquired|sold|growth|change|delta|variance|improvement|haircut|cushion|lock[\s-]*up|sweep|shortfall|savings|yield|maturity|interest\s+expense|per\s+(?:engine|aircraft|freighter))\b|\/\s*(?:engine|aircraft|freighter)\b/.test(
      s,
    )
  ) {
    return null;
  }

  // 1. Fleet Count, Appraisal Bridge & Age
  if (/\b(?:total\s+)?(?:(?:jet\s+)?engines?|engine\s+assets?|engine\s+count|pool\s+(?:engines?|assets?)|p2f\s+freighters?|converted\s+freighters?|fleet\s+count)\b/.test(s) && !/\b(?:value|cmv|age|rent|revenue|capex|cost|fee|ltv|dscr|share|%|pct|percent|ratio)\b/.test(s)) {
    return "engineAssetCount";
  }
  if (/\b(?:half[\s-]*life\s+(?:base\s+|current\s+market\s+)?value|hl\s+(?:base\s+value|bv|cmv)|base\s+half[\s-]*life\s+value)\b/.test(s)) {
    return "halfLifeBaseValue";
  }
  if (/\b(?:maintenance\s+(?:status\s+)?adjustment|llp\s*(?:&|and|\+|\/)\s*shop[\s-]*visit\s+adjustment|full[\s-]*life\s+adjustment)\b/.test(s)) {
    return "maintenanceAdjustment";
  }
  if (/\b(?:maintenance[\s-]*adjusted\s+(?:cmv|current\s+market\s+value|base\s+value|appraisal)|appraised\s+(?:engine\s+|fleet\s+|pool\s+)?(?:cmv|current\s+market\s+value|value)|total\s+pool\s+(?:cmv|appraised\s+value)|adjusted\s+current\s+market\s+value)\b/.test(s)) {
    return "maintenanceAdjustedCmv";
  }
  if (/\b(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|average)\s+)?(?:engine|fleet|pool|freighter)\s+age\b/.test(s)) {
    return "weightedAvgAgeYears";
  }

  // 2. Lease Pool Revenue Stack, Net Pool Cash Flow & LRF
  if (/\b(?:(?:monthly\s+|annual\s+)?basic\s+(?:(?:monthly|annual)\s+)?lease\s+rent(?:al)?|(?:monthly\s+|annual\s+)?base\s+(?:(?:monthly|annual)\s+)?lease\s+rent(?:al)?(?:\s+revenue)?|contracted\s+(?:(?:monthly|annual)\s+)?lease\s+rent(?:al)?)\b/.test(s) && !/%|\b(?:lrf|factor|share|pct|percent)\b/.test(s)) {
    return "basicLeaseRent";
  }
  if (/\b(?:maintenance\s+reserve(?:s)?\s+(?:collections?|receipts?|revenue|income)|mr\s+(?:collections?|receipts?|revenue))\b/.test(s)) {
    return "maintenanceReserveCollections";
  }
  if (/\b(?:end[\s-]*of[\s-]*lease|eol)\s+(?:compensation|payments?|receipts?|revenue)\b/.test(s)) {
    return "eolCompensation";
  }
  if (/\b(?:total\s+)?(?:(?:engine\s+|lease\s+)?pool\s+(?:gross\s+)?rev(?:enue)?s?|total\s+aviation\s+lease\s+rev(?:enue)?s?|gross\s+lease\s+collections?)\b/.test(s) && !/%|\b(?:share|pct|percent|margin)\b/.test(s)) {
    return "totalPoolRevenue";
  }
  if (/\b(?:servicer(?:\s*(?:&|and|\/)\s*technical)?\s+(?:management\s+)?fees?|technical\s+(?:manager|servicing)\s+fees?|pool\s+servicing\s+fees?)\b/.test(s)) {
    return "servicerTechFees";
  }
  if (/\b(?:shop[\s-]*visit(?:\s*(?:&|and|\/)\s*(?:llp|overhaul))?|engine\s+overhaul|mro\s+overhaul|llp\s+replacement)\s+(?:capex|cost|expense|outflow)\b/.test(s)) {
    return "shopVisitCapex";
  }
  if (/\b(?:net\s+pool\s+cash\s+flow|\bnpcf\b|aviation\s+abs\s+cfads|engine\s+pool\s+cfads|net\s+lease\s+cash\s+flow)\b/.test(s)) {
    return "netPoolCashFlow";
  }
  if (/\b(?:(?:monthly\s+|annual(?:ized)?\s+|weighted[\s-]+(?:average|avg\.?)\s+)?lease\s+rate\s+factor|\blrf\b)\b/.test(s)) {
    return "monthlyLrfPct";
  }

  // 3. Utilization, Green-Time & WALT
  if (/\b(?:(?:physical\s+|engine\s+|fleet\s+|pool\s+)?utilization(?:\s+rate)?|on[\s-]*lease\s+(?:rate|utilization|share))\b/.test(s) && !/\b(?:capex|cost|dollars?)\b/.test(s)) {
    return "poolUtilizationPct";
  }
  if (/\b(?:green[\s-]*time(?:\s+remaining)?|llp\s+(?:life\s+)?remaining|remaining\s+(?:green[\s-]*time|llp\s+life|shop[\s-]*visit\s+life))\b/.test(s)) {
    return "greenTimeRemainingPct";
  }
  if (/\b(?:(?:weighted[\s-]+(?:average|avg\.?)|wa)\s+(?:remaining\s+)?lease\s+(?:term|tenor)|(?:engine\s+|pool\s+|lease\s+)?walt|remaining\s+lease\s+(?:term|tenor))\b/.test(s)) {
    return "leaseWaltYears";
  }

  // 4. ABS Notes, LTV, Debt Service & DSCR
  if (/\b(?:(?:engine\s+|aviation\s+)?abs\s+dscr|pool\s+dscr|debt\s+service\s+coverage(?:\s+ratio)?(?:\s*\(\s*dscr\s*\))?)\b/.test(s)) {
    return "absDscrX";
  }
  if (/\b(?:annual\s+)?(?:(?:engine\s+|aviation\s+)?abs\s+|securitized\s+|trust\s+)?debt\s+service\b/.test(s) && !/\b(?:coverage|dscr|reserve|dsra|ratio)\b/.test(s)) {
    return "annualAbsDebtService";
  }
  if (/\b(?:(?:engine\s+|aviation\s+|pool\s+)?abs\s+ltv|loan[\s-]*to[\s-]*value(?:\s*\(\s*ltv\s*\))?)\b/.test(s)) {
    return "absLtvPct";
  }
  if (/\b(?:total\s+)?(?:(?:engine\s+|aviation\s+)?abs\s+(?:notes?|bonds?|debt)(?:\s+balance)?|securitized\s+(?:notes?|debt)(?:\s+balance)?|trust\s+notes?\s+balance)\b/.test(s) && !/\b(?:ltv|dscr|coupon|rate|spread|service)\b/.test(s)) {
    return "absNotesBalance";
  }

  return null;
}

function hasExplicitEngineAbsSignal(allText: string, hasDedicatedMetricRow: boolean): boolean {
  const low = allText.toLowerCase();
  const hasDedicatedAviationTerm =
    /\b(?:jet\s+engine|aircraft\s+engine|engine\s+lease|engine\s+abs|aviation[\s-]*mro|aviation\s+abs|p2f\s+freighter|cargo[\s-]*conversion|cfm56|leap[\s-]*1|pw1100g|ge90|half[\s-]*life\s+(?:base\s+)?value|maintenance[\s-]*adjusted\s+cmv|green[\s-]*time|llp\s+(?:life\s+)?remaining|shop[\s-]*visit|airline\s+lessee|istat|ascend\s+appraisal)\b/.test(
      low,
    );
  const hasNonAviationExclusion =
    /\b(?:saas\b|arr\b|data\s+center|telecom[\s-]*tower|tenancy\s+ratio|battery\s+energy\s+storage|\bbess\b|green\s+hydrogen|electrolyzer|§?\s*45v\b|semiconductor\s+fab|railcar|intermodal\s+container|shipping\s+container|truck(?:ing)?\s+fleet|equipment\s+lease)\b/.test(
      low,
    );
  if (hasNonAviationExclusion && !hasDedicatedAviationTerm) return false;
  if (!hasDedicatedAviationTerm && !hasDedicatedMetricRow) return false;

  let hits = 0;
  if (/\b(?:jet\s+engine|aircraft\s+engine|engine\s+lease|engine\s+abs|aviation[\s-]*mro|aviation\s+abs|p2f\s+freighter|cargo[\s-]*conversion|cfm56|leap[\s-]*1|pw1100g|ge90)\b/.test(low)) hits += 2;
  if (/\b(?:half[\s-]*life\s+(?:base\s+)?value|maintenance[\s-]*adjusted\s+cmv|green[\s-]*time|llp\s+(?:life\s+)?remaining|shop[\s-]*visit|lease\s+rate\s+factor|\blrf\b)\b/.test(low)) hits += 2;
  if (/\b(?:maintenance\s+reserve|end[\s-]*of[\s-]*lease|eol\s+compensation|airline\s+lessee|istat|ascend\s+appraisal)\b/.test(low)) hits += 1;
  return hasNonAviationExclusion ? hits >= 3 : hasDedicatedAviationTerm ? hits >= 2 : hits >= 3;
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
    const cleanedStr = isDimensionless
      ? rawStr.replace(/\s*(?:years?|yrs?|months?|mos?|engines?|units?|assets?)\s*$/i, "").trim()
      : rawStr;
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

function extractLesseesFromSheet(
  sheet: XlsxSheetModel,
  sheetScale: bigint,
  startTableIdx: number,
  warnings: string[],
): { lessees: AviationEngineLessee[]; nextTableIdx: number; lesseeTableIndices: Set<number> } {
  const lessees: AviationEngineLessee[] = [];
  const lesseeTableIndices = new Set<number>();
  let tableIdx = startTableIdx;
  const maxR = Math.min(sheet.rowCount, 500);
  const maxC = Math.min(sheet.colCount, 24);
  const getCell = (r: number, c: number) => sheet.cells.get(`${colToLetter(c)}${r}`);

  let r = 1;
  while (r <= maxR) {
    let colName = -1;
    let colGroup = -1;
    let colRating = -1;
    let colCount = -1;
    let colCmv = -1;
    let colRent = -1;
    let colShare = -1;
    let colWalt = -1;
    let cmvScale = sheetScale;
    let rentScale = sheetScale;
    let rentColMonthly = false;
    let shareColBps = false;
    let waltColMos = false;
    let hasExplicitAirlineHeader = false;

    for (let c = 1; c <= maxC; c++) {
      const val = getCellEffectiveValue(getCell(r, c));
      if (typeof val !== "string") continue;
      const h = sanitizeText(val, 80).toLowerCase();
      if (!h) continue;
      if (colName < 0 && /\b(?:airline|lessee(?:\s+name)?|operator|carrier(?:\s+name)?)\b/.test(h) && !/\b(?:group|rating|share|cmv|value|rent|walt|term)\b/.test(h)) {
        colName = c;
        hasExplicitAirlineHeader = true;
      } else if (colGroup < 0 && /\b(?:airline\s+group|parent|group)\b/.test(h)) {
        colGroup = c;
      } else if (colRating < 0 && /\b(?:credit\s+rating|rating|s&p|moody|fitch)\b/.test(h)) {
        colRating = c;
      } else if (colCount < 0 && /\b(?:engines?|aircraft|freighters?|units?|assets?)\b/.test(h) && !/\b(?:value|cmv|rent|revenue|share|%)\b/.test(h)) {
        colCount = c;
      } else if (colCmv < 0 && /\b(?:cmv|appraised\s+value|market\s+value|asset\s+value|pool\s+value)\b/.test(h) && !/%|\b(?:share|pct|percent)\b/.test(h)) {
        colCmv = c;
        const exp = detectRowExplicitMonetaryScale(h);
        if (exp !== undefined) cmvScale = exp;
      } else if (colRent < 0 && /\b(?:annual\s+rent|monthly\s+rent|lease\s+rent|annualized\s+rent|rent)\b/.test(h) && !/%|\b(?:share|pct|percent|lrf)\b/.test(h)) {
        colRent = c;
        const exp = detectRowExplicitMonetaryScale(h);
        if (exp !== undefined) rentScale = exp;
        if (/\bmonthly\b|\/\s*mo\b/i.test(h)) rentColMonthly = true;
      } else if (colShare < 0 && /\b(?:share|mix|concentration|weight|%\s*of\s*(?:cmv|pool|value|rent))\b|%/.test(h)) {
        colShare = c;
        if (/\bbps\b|basis\s+points?/i.test(h)) shareColBps = true;
      } else if (colWalt < 0 && /\b(?:walt|remaining\s+term|lease\s+term|term|tenor)\b/.test(h)) {
        colWalt = c;
        if (/\b(?:mos?|months?)\b/i.test(h)) waltColMos = true;
      }
    }

    if (colName > 0 && (colCmv > 0 || colRent > 0 || colShare > 0)) {
      const curT = tableIdx++;
      if (hasExplicitAirlineHeader) lesseeTableIndices.add(curT);
      const parsedRows: Array<{ row: AviationEngineLessee; shareRaw?: { num: number; rawText: string; isPctFmt: boolean; isBpsFmt: boolean } }> = [];
      let rr = r + 1;
      for (; rr <= maxR; rr++) {
        const nmVal = getCellEffectiveValue(getCell(rr, colName));
        const nm = nmVal != null ? sanitizeText(nmVal, 100) : "";
        if (!nm) break;
        if (/^(?:total|subtotal|grand\s+total|portfolio\s+total|pool\s+total|all\s+(?:airlines|lessees)|sum)\b/i.test(nm)) break;

        const refs: AviationEngineAbsCellRef[] = [{ sheet: sheet.name, address: `${colToLetter(colName)}${rr}`, label: nm, sourceKind: "xlsx" }];
        const grpRaw = colGroup > 0 && getCellEffectiveValue(getCell(rr, colGroup)) != null ? sanitizeText(getCellEffectiveValue(getCell(rr, colGroup)), 80) : "";
        const ratVal = colRating > 0 && getCellEffectiveValue(getCell(rr, colRating)) != null ? sanitizeText(getCellEffectiveValue(getCell(rr, colRating)), 24) : undefined;

        let assetCount: number | undefined;
        if (colCount > 0) {
          const cc = getCell(rr, colCount);
          if (cc) {
            const p = parseCellNumeric(cc, "Engines", 1n, true);
            if (p) assetCount = p.num;
          }
        }
        let appraisedCmv: number | undefined;
        if (colCmv > 0) {
          const vc = getCell(rr, colCmv);
          if (vc) {
            const p = parseCellNumeric(vc, "Appraised CMV", cmvScale, false);
            if (p) {
              appraisedCmv = p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colCmv)}${rr}`, label: `${nm} CMV`, sourceKind: "xlsx" });
            }
          }
        }
        let annualRent: number | undefined;
        if (colRent > 0) {
          const rc = getCell(rr, colRent);
          if (rc) {
            const p = parseCellNumeric(rc, "Annual Rent", rentScale, false);
            if (p) {
              annualRent = rentColMonthly ? p.num * 12 : p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colRent)}${rr}`, label: `${nm} Rent`, sourceKind: "xlsx" });
            }
          }
        }
        let shareRaw: { num: number; rawText: string; isPctFmt: boolean; isBpsFmt: boolean } | undefined;
        if (colShare > 0) {
          const sc = getCell(rr, colShare);
          if (sc) {
            const p = parseCellNumeric(sc, "Pool Share (%)", 1n, true);
            if (p) {
              shareRaw = { num: p.num, rawText: p.rawText, isPctFmt: p.isPctFormatted, isBpsFmt: p.isBpsFormatted || shareColBps };
              refs.push({ sheet: sheet.name, address: `${colToLetter(colShare)}${rr}`, label: `${nm} Share`, sourceKind: "xlsx" });
            }
          }
        }
        let remainingTermYrs: number | undefined;
        if (colWalt > 0) {
          const wc = getCell(rr, colWalt);
          if (wc) {
            const p = parseCellNumeric(wc, "WALT (Years)", 1n, true);
            if (p) {
              const isMos = waltColMos || /\b(?:mos?|months?)\b/i.test(p.rawText);
              remainingTermYrs = isMos ? p.num / 12 : p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colWalt)}${rr}`, label: `${nm} WALT`, sourceKind: "xlsx" });
            }
          }
        }

        if (appraisedCmv === undefined && annualRent === undefined && shareRaw === undefined) continue;
        const effGrpRaw = !isPlaceholderName(grpRaw) ? grpRaw : "";
        const effNameFallback = !isPlaceholderName(nm) ? nm : "";
        parsedRows.push({
          row: {
            lesseeName: nm,
            airlineGroup: effGrpRaw || effNameFallback ? normalizeAirlineGroup(effGrpRaw, effNameFallback) : undefined,
            creditRating: ratVal || undefined,
            assetCount,
            appraisedCmv,
            annualRent,
            remainingTermYrs,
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
      const sumBare = rawShares.reduce((sm, x) => (!/%/.test(x.rawText) && !x.isPctFmt && !x.isBpsFmt ? sm + x.num : sm), 0);
      const isDecimalSchedule =
        !anyPctStr &&
        !anyPctFmt &&
        !anyBps &&
        rawShares.length > 0 &&
        maxBare <= 1.005 &&
        (rawShares.length > 1 ? sumBare <= 1.05 : maxBare < 1.0);

      for (const item of parsedRows) {
        if (item.shareRaw) {
          if (/%/.test(item.shareRaw.rawText)) {
            item.row.portfolioSharePct = item.shareRaw.num;
          } else if (item.shareRaw.isPctFmt) {
            item.row.portfolioSharePct = item.shareRaw.num * 100;
          } else if (item.shareRaw.isBpsFmt) {
            item.row.portfolioSharePct = item.shareRaw.num / 100;
          } else if (rawShares.length === 1 && item.shareRaw.num === 1) {
            item.row.portfolioSharePct = 100;
            item.row._singleBareOneShare = true;
          } else if (isDecimalSchedule) {
            item.row.portfolioSharePct = item.shareRaw.num * 100;
          } else {
            item.row.portfolioSharePct = item.shareRaw.num;
          }
        }
        lessees.push(item.row);
      }
      if (parsedRows.length === 0) {
        warnings.push(`Airline lessee schedule header on '${sheet.name}' row ${r} contained no parseable rows.`);
      }
      r = rr + 1;
      continue;
    }
    r++;
  }

  return { lessees, nextTableIdx: tableIdx, lesseeTableIndices };
}

function parseWorkbookEngineAbs(wb: XlsxWorkbookModel, explicitCurrency?: string): ParsedEngineAbsData {
  const warnings: string[] = [];
  const formulaErrors: AviationEngineAbsCellRef[] = [];
  const metrics: ParsedEngineAbsData["metrics"] = {};
  const lessees: AviationEngineLessee[] = [];
  const lesseeTableIndices = new Set<number>();
  let tableIdx = 0;

  let detectedCurrency = explicitCurrency;
  let periodLabel = "Current Period";
  let allHeaderText = "";
  let totalPctCandidates = 0;
  let decimalPctCandidates = 0;

  const DIMENSIONLESS_KEYS = new Set<keyof ParsedEngineAbsData["metrics"]>([
    "engineAssetCount",
    "weightedAvgAgeYears",
    "monthlyLrfPct",
    "poolUtilizationPct",
    "greenTimeRemainingPct",
    "leaseWaltYears",
    "absLtvPct",
    "absDscrX",
  ]);
  const PCT_KEYS = new Set<keyof ParsedEngineAbsData["metrics"]>([
    "poolUtilizationPct",
    "greenTimeRemainingPct",
    "absLtvPct",
  ]);

  for (const sheet of wb.sheets) {
    for (const [addr, cell] of sheet.cells.entries()) {
      const eff = getCellEffectiveValue(cell);
      if (
        cell.rawType === "error" ||
        cell.staleCheckStatus === "EVAL_ERROR" ||
        (typeof eff === "string" && EXCEL_ERROR_RE.test(eff.trim()))
      ) {
        formulaErrors.push({
          sheet: sheet.name,
          address: addr,
          label: `${sheet.name}!${addr} (${typeof eff === "string" ? eff.trim() : cell.staleCheckStatus})`,
          sourceKind: "xlsx",
        });
      }
    }

    let bannerText = sheet.name;
    const maxR = Math.min(sheet.rowCount, 500);
    const maxC = Math.min(sheet.colCount, 24);
    for (let r = 1; r <= Math.min(6, maxR); r++) {
      let rowHasNumericData = false;
      const rowTexts: string[] = [];
      for (let c = 1; c <= Math.min(10, maxC); c++) {
        const cellVal = getCellEffectiveValue(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (typeof cellVal === "number" && Number.isFinite(cellVal)) {
          if (cellVal < 1900 || cellVal > 2100 || !Number.isInteger(cellVal)) rowHasNumericData = true;
        } else if (typeof cellVal === "string") {
          const t = sanitizeText(cellVal, 160);
          if (t) {
            rowTexts.push(t);
            if (periodLabel === "Current Period") {
              const pm = /\b((?:FY|CY|LTM|NTM|Q[1-4]\s*)\s*(?:20\d{2}|'\d{2})|(?:20\d{2})E?)\b/i.exec(t);
              if (pm) periodLabel = pm[1]!.trim();
            }
          }
        }
      }
      if (!rowHasNumericData) bannerText += " " + rowTexts.join(" ");
    }
    allHeaderText += " " + bannerText;
    const sheetScale = detectSheetScale(bannerText);
    if (!detectedCurrency) detectedCurrency = detectCurrency(bannerText);

    const sched = extractLesseesFromSheet(sheet, sheetScale, tableIdx, warnings);
    lessees.push(...sched.lessees);
    for (const idx of sched.lesseeTableIndices) lesseeTableIndices.add(idx);
    tableIdx = sched.nextTableIdx;

    for (let r = 1; r <= maxR; r++) {
      for (let labelCol = 1; labelCol <= maxC; labelCol++) {
        const lVal = getCellEffectiveValue(sheet.cells.get(`${colToLetter(labelCol)}${r}`));
        if (typeof lVal !== "string") continue;
        const labelStr = sanitizeText(lVal, 180);
        if (!labelStr) continue;
        allHeaderText += " " + labelStr;

        const key = matchEngineAbsMetricKey(labelStr);
        if (!key) continue;

        const isDim = DIMENSIONLESS_KEYS.has(key);
        const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
        const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);
        const isMonthlyRent = key === "basicLeaseRent" && /\bmonthly\b|\/\s*mo\b/i.test(labelStr);
        const isAnnualLrf = key === "monthlyLrfPct" && /\bannual(?:ized)?\b|\/\s*yr\b/i.test(labelStr);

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
                !/^(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|jpy|chf|us|ca|au|nz|sg|hk|bps|yrs?|years?|yr|mos?|months?|mo|mm|bn|n\/a|na|tbd)$/i.test(vTrim)
              ) {
                break;
              }
              continue;
            }
            chosen = {
              value: pTest.num,
              ref: { sheet: sheet.name, address: `${colToLetter(vc)}${r}`, label: labelStr, sourceKind: "xlsx" },
              rawText: pTest.rawText,
              numFmt: vCell.numFmt,
              isPctFormatted: pTest.isPctFormatted,
              isBpsLabeled: isBps || pTest.isBpsFormatted,
              isMonthsLabeled: isMos || /\b(?:mos?|months?)\b/i.test(pTest.rawText),
              isMonthlyRent: isMonthlyRent || (key === "basicLeaseRent" && /\bmonthly\b|\/\s*mo\b/i.test(pTest.rawText)),
              isAnnualLrf: isAnnualLrf || (key === "monthlyLrfPct" && /\bannual(?:ized)?\b|\/\s*yr\b/i.test(pTest.rawText)),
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
            isMonthlyRent,
            isAnnualLrf,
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
    metrics.halfLifeBaseValue ||
      metrics.maintenanceAdjustedCmv ||
      metrics.monthlyLrfPct ||
      metrics.greenTimeRemainingPct ||
      metrics.maintenanceReserveCollections ||
      metrics.eolCompensation ||
      metrics.shopVisitCapex ||
      metrics.engineAssetCount,
  );

  return {
    sourceName: wb.fileName || "engine_abs_model.xlsx",
    periodLabel,
    currency: detectedCurrency || "USD",
    pureDecimalSheet: totalPctCandidates > 0 && decimalPctCandidates === totalPctCandidates,
    hasEngineAbsAnchor: hasExplicitEngineAbsSignal(allHeaderText, hasDedicatedRow),
    formulaErrors,
    metrics,
    lessees,
    lesseeTableIndices,
    warnings,
  };
}

function parsePdfEngineAbs(pdf: PdfExtractionResult, explicitCurrency?: string): ParsedEngineAbsData {
  const warnings: string[] = [];
  const metrics: ParsedEngineAbsData["metrics"] = {};
  const lessees: AviationEngineLessee[] = [];
  const lesseeTableIndices = new Set<number>();
  let pdfTblIdx = 0;
  let totalPctCandidates = 0;
  let decimalPctCandidates = 0;

  let allText = pdf.fileName ?? "";
  let bannerOnlyText = pdf.fileName ?? "";
  for (const tbl of pdf.tables) {
    allText += ` ${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    bannerOnlyText += ` ${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    for (const row of tbl.rows) allText += ` ${row.label}`;
  }
  for (const nc of pdf.narrativeClaims) {
    allText += ` ${nc.label} ${nc.contextSnippet}`;
  }

  const currency = explicitCurrency || detectCurrency(bannerOnlyText) || detectCurrency(allText) || "USD";
  const docScale = detectSheetScale(bannerOnlyText);
  let periodLabel = "Current Period";
  const pm = /\b((?:FY|CY|LTM|NTM|Q[1-4]\s*)\s*(?:20\d{2}|'\d{2}))\b/i.exec(allText);
  if (pm) periodLabel = pm[1]!.trim();

  const DIMENSIONLESS_KEYS = new Set<keyof ParsedEngineAbsData["metrics"]>([
    "engineAssetCount",
    "weightedAvgAgeYears",
    "monthlyLrfPct",
    "poolUtilizationPct",
    "greenTimeRemainingPct",
    "leaseWaltYears",
    "absLtvPct",
    "absDscrX",
  ]);
  const PCT_KEYS = new Set<keyof ParsedEngineAbsData["metrics"]>([
    "poolUtilizationPct",
    "greenTimeRemainingPct",
    "absLtvPct",
  ]);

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
    const isLesseeTbl =
      /\b(?:airline|lessee|operator|carrier)\b/.test(firstColHdr) &&
      hdrLow.slice(1).some((h) => /\b(?:cmv|value|rent|share|concentration)\b|%/.test(h));
    if (isLesseeTbl && tbl.rows.length > 0) {
      const curT = pdfTblIdx++;
      lesseeTableIndices.add(curT);
      const colKinds = tbl.headers.slice(1).map((h) => {
        const hl = sanitizeText(h, 80).toLowerCase();
        if (/\b(?:share|mix|concentration|weight)\b|%/.test(hl)) return { kind: "share" as const, bps: /\bbps\b/i.test(hl), monthly: false, scale: 1 };
        if (/\b(?:cmv|value)\b/.test(hl)) return { kind: "cmv" as const, bps: false, monthly: false, scale: Number(detectRowExplicitMonetaryScale(hl) ?? tblScale) };
        if (/\b(?:rent)\b/.test(hl)) return { kind: "rent" as const, bps: false, monthly: /\bmonthly\b|\/\s*mo\b/i.test(hl), scale: Number(detectRowExplicitMonetaryScale(hl) ?? tblScale) };
        if (/\b(?:walt|term|tenor)\b/.test(hl)) return { kind: "term" as const, bps: /\b(?:mos?|months?)\b/i.test(hl), monthly: false, scale: 1 };
        return { kind: "other" as const, bps: false, monthly: false, scale: 1 };
      });
      const pdfParsedRows: Array<{ row: AviationEngineLessee; shareRaw?: { num: number; rawText: string; isBps: boolean } }> = [];
      for (const row of tbl.rows) {
        const nm = sanitizeText(row.label, 100);
        if (!nm || /^(?:total|subtotal|grand\s+total|pool\s+total|all\s+(?:airlines|lessees)|sum)\b/i.test(nm)) continue;
        if (matchEngineAbsMetricKey(nm) !== null) continue;
        let appraisedCmv: number | undefined;
        let annualRent: number | undefined;
        let shareRaw: { num: number; rawText: string; isBps: boolean } | undefined;
        let remainingTermYrs: number | undefined;
        row.cells.forEach((c, ci) => {
          const meta = colKinds[ci];
          if (!meta || meta.kind === "other" || c.parsed?.isZeroDash) return;
          const raw = sanitizeText(c.rawText, 64);
          const rep = parseFinancialNumber(raw, { bannerScale: 1n, allowYearLikeNumber: true });
          const base = rep ? Number(rep.valueMicro) / 1_000_000 : c.parsed ? Number(c.parsed.valueMicro) / 1_000_000 : undefined;
          if (base === undefined || !Number.isFinite(base)) return;
          if (meta.kind === "cmv") {
            appraisedCmv = c.scaleSource === "suffix" && c.parsed ? Number(c.parsed.valueMicro) / 1_000_000 : base * meta.scale;
          } else if (meta.kind === "rent") {
            const rawRent = c.scaleSource === "suffix" && c.parsed ? Number(c.parsed.valueMicro) / 1_000_000 : base * meta.scale;
            annualRent = meta.monthly ? rawRent * 12 : rawRent;
          } else if (meta.kind === "share") {
            shareRaw = { num: base, rawText: raw, isBps: meta.bps || /\bbps\b/i.test(raw) };
          } else if (meta.kind === "term") {
            remainingTermYrs = meta.bps || /\b(?:mos?|months?)\b/i.test(raw) ? base / 12 : base;
          }
        });
        if (appraisedCmv === undefined && annualRent === undefined && shareRaw === undefined) continue;
        pdfParsedRows.push({
          row: {
            lesseeName: nm,
            airlineGroup: !isPlaceholderName(nm) ? normalizeAirlineGroup(nm) : undefined,
            appraisedCmv,
            annualRent,
            remainingTermYrs,
            tableIdx: curT,
            refs: [{ sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page} ${tbl.title || "Lessees"}`, label: nm, sourceKind: "pdf", page: tbl.page }],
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
        lessees.push(item.row);
      }
    }

    for (const row of tbl.rows) {
      const labelStr = sanitizeText(row.label, 180);
      if (!labelStr) continue;
      const key = matchEngineAbsMetricKey(labelStr);
      if (!key || metrics[key]) continue;
      const isDim = DIMENSIONLESS_KEYS.has(key);
      const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
      const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);
      const isMonthlyRent = key === "basicLeaseRent" && /\bmonthly\b|\/\s*mo\b/i.test(labelStr);
      const isAnnualLrf = key === "monthlyLrfPct" && /\bannual(?:ized)?\b|\/\s*yr\b/i.test(labelStr);
      const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
      const effScale = isDim ? 1n : explicitScale ?? detectRowScaleOverride(labelStr) ?? tblScale;

      for (let i = row.cells.length - 1; i >= 0; i--) {
        const c = row.cells[i]!;
        const raw = sanitizeText(c.rawText, 64);
        if (!raw) continue;
        if (isDim && (c.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
        const isCellBps = isBps || c.parsed?.isBps || /\bbps\b/i.test(raw);
        const isCellMos = isMos || /\b(?:mos?|months?)\b/i.test(raw);
        let val: number | undefined;
        if (c.parsed != null) {
          const parsedVal = Number(c.parsed.valueMicro) / 1_000_000;
          if (isDim || /%|\bbps\b/i.test(raw)) {
            const reparsed = parseFinancialNumber(raw, { bannerScale: 1n, allowYearLikeNumber: true });
            if (reparsed && isDim && reparsed.isZeroDash) continue;
            val = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : parsedVal;
          } else if (c.scaleSource === "suffix") {
            val = parsedVal;
          } else {
            const reparsed = parseFinancialNumber(raw, { bannerScale: effScale, allowYearLikeNumber: true });
            val = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : parsedVal;
          }
        } else {
          const reparsed = parseFinancialNumber(raw, { bannerScale: /%|\bbps\b/i.test(raw) ? 1n : effScale, allowYearLikeNumber: true });
          if (reparsed && isDim && reparsed.isZeroDash) continue;
          if (reparsed) val = Number(reparsed.valueMicro) / 1_000_000;
        }
        if (val !== undefined && Number.isFinite(val)) {
          metrics[key] = {
            value: val,
            ref: { sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page} ${tbl.title || "Table"}`, label: labelStr, sourceKind: "pdf", page: tbl.page },
            rawText: raw,
            isBpsLabeled: isCellBps,
            isMonthsLabeled: isCellMos,
            isMonthlyRent: isMonthlyRent || (key === "basicLeaseRent" && /\bmonthly\b|\/\s*mo\b/i.test(raw)),
            isAnnualLrf: isAnnualLrf || (key === "monthlyLrfPct" && /\bannual(?:ized)?\b|\/\s*yr\b/i.test(raw)),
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
    const key = matchEngineAbsMetricKey(labelStr);
    if (!key || metrics[key]) continue;
    const isDim = DIMENSIONLESS_KEYS.has(key);
    const raw = sanitizeText(nc.rawText, 64);
    if (isDim && (nc.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
    const isBps = /\bbps\b|basis\s+points?/i.test(labelStr) || /\bbps\b/i.test(raw) || Boolean(nc.parsed?.isBps);
    const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr) || /\b(?:mos?|months?)\b/i.test(raw);
    const isMonthlyRent = key === "basicLeaseRent" && (/\bmonthly\b|\/\s*mo\b/i.test(labelStr) || /\bmonthly\b|\/\s*mo\b/i.test(raw));
    const isAnnualLrf = key === "monthlyLrfPct" && (/\bannual(?:ized)?\b|\/\s*yr\b/i.test(labelStr) || /\bannual(?:ized)?\b|\/\s*yr\b/i.test(raw));
    const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
    const effScale = isDim ? 1n : explicitScale ?? detectRowScaleOverride(labelStr) ?? docScale;
    const reparsed = parseFinancialNumber(raw, { bannerScale: /%|\bbps\b/i.test(raw) ? 1n : effScale, allowYearLikeNumber: true });
    if (reparsed && isDim && reparsed.isZeroDash) continue;
    const val = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : nc.parsed ? Number(nc.parsed.valueMicro) / 1_000_000 : undefined;
    if (val !== undefined && Number.isFinite(val)) {
      metrics[key] = {
        value: val,
        ref: { sheet: `PDF p.${nc.page}`, address: `p.${nc.page}`, label: labelStr, sourceKind: "pdf", page: nc.page },
        rawText: raw,
        isBpsLabeled: isBps,
        isMonthsLabeled: isMos,
        isMonthlyRent,
        isAnnualLrf,
      };
      if (PCT_KEYS.has(key) && !isBps && !/%/.test(raw)) {
        totalPctCandidates++;
        if (Math.abs(val) > 0 && Math.abs(val) <= 1.0) decimalPctCandidates++;
      }
    }
  }

  const hasDedicatedRow = Boolean(
    metrics.halfLifeBaseValue ||
      metrics.maintenanceAdjustedCmv ||
      metrics.monthlyLrfPct ||
      metrics.greenTimeRemainingPct ||
      metrics.maintenanceReserveCollections ||
      metrics.eolCompensation ||
      metrics.shopVisitCapex ||
      metrics.engineAssetCount,
  );

  return {
    sourceName: pdf.fileName || "engine_abs_deck.pdf",
    periodLabel,
    currency,
    pureDecimalSheet: totalPctCandidates > 0 && decimalPctCandidates === totalPctCandidates,
    hasEngineAbsAnchor: hasExplicitEngineAbsSignal(allText, hasDedicatedRow),
    formulaErrors: [],
    metrics,
    lessees,
    lesseeTableIndices,
    warnings,
  };
}

function isWorkbook(x: XlsxWorkbookModel | PdfExtractionResult): x is XlsxWorkbookModel {
  return "sheets" in x && Array.isArray(x.sheets);
}

export function runAviationEngineAbsAudit(
  input: XlsxWorkbookModel | PdfExtractionResult,
  opts?: AviationEngineAbsAuditOptions,
): AviationEngineAbsReport {
  const mat = opts?.materialityDollars !== undefined && Number.isFinite(opts.materialityDollars) && opts.materialityDollars >= 0 ? opts.materialityDollars : 1;
  const maxAge = opts?.maxFleetAgeYears !== undefined && Number.isFinite(opts.maxFleetAgeYears) ? Math.min(30, Math.max(3, opts.maxFleetAgeYears)) : 12.0;
  const minLrf = opts?.minLrfPct !== undefined && Number.isFinite(opts.minLrfPct) ? Math.min(3.0, Math.max(0.25, opts.minLrfPct)) : 0.75;
  const minUtil = opts?.minUtilizationPct !== undefined && Number.isFinite(opts.minUtilizationPct) ? Math.min(100, Math.max(50, opts.minUtilizationPct)) : 88.0;
  const minGreen = opts?.minGreenTimePct !== undefined && Number.isFinite(opts.minGreenTimePct) ? Math.min(90, Math.max(15, opts.minGreenTimePct)) : 45.0;
  const minWalt = opts?.minWaltYears !== undefined && Number.isFinite(opts.minWaltYears) ? Math.min(15, Math.max(1, opts.minWaltYears)) : 4.0;
  const minDscr = opts?.minAbsDscrX !== undefined && Number.isFinite(opts.minAbsDscrX) ? Math.min(4.0, Math.max(1.05, opts.minAbsDscrX)) : 1.4;
  const maxLtv = opts?.maxAbsLtvPct !== undefined && Number.isFinite(opts.maxAbsLtvPct) ? Math.min(90, Math.max(25, opts.maxAbsLtvPct)) : 68.0;
  const maxLessee = opts?.maxSingleLesseePct !== undefined && Number.isFinite(opts.maxSingleLesseePct) ? Math.min(80, Math.max(10, opts.maxSingleLesseePct)) : 25.0;

  const parsed = isWorkbook(input) ? parseWorkbookEngineAbs(input, opts?.currency) : parsePdfEngineAbs(input, opts?.currency);
  const ccy = parsed.currency;
  const m = parsed.metrics;
  const checks: AviationEngineAbsCheck[] = [];
  const warnings = [...parsed.warnings];

  const engineAssetCount = m.engineAssetCount?.value;
  const halfLifeBaseValue = m.halfLifeBaseValue?.value;
  const maintenanceAdjustment = m.maintenanceAdjustment?.value; // Note: can legitimately be negative (run-out engine below half-life)!
  const maintenanceAdjustedCmv = m.maintenanceAdjustedCmv?.value;
  const weightedAvgAgeYears = normalizeYears(m.weightedAvgAgeYears);
  const basicLeaseRent = m.basicLeaseRent !== undefined ? (m.basicLeaseRent.isMonthlyRent ? m.basicLeaseRent.value * 12 : m.basicLeaseRent.value) : undefined;
  const maintenanceReserveCollections = m.maintenanceReserveCollections?.value;
  const eolCompensation = m.eolCompensation?.value;
  const totalPoolRevenue = m.totalPoolRevenue?.value;
  const servicerTechFees = m.servicerTechFees !== undefined ? Math.abs(m.servicerTechFees.value) : undefined;
  const shopVisitCapex = m.shopVisitCapex !== undefined ? Math.abs(m.shopVisitCapex.value) : undefined;
  const netPoolCashFlow = m.netPoolCashFlow?.value;
  const reportedLrfRaw = normalizePct(m.monthlyLrfPct, { smallRate: true, pureDecimalSheet: parsed.pureDecimalSheet });
  const reportedLrf = reportedLrfRaw !== undefined ? (m.monthlyLrfPct?.isAnnualLrf ? reportedLrfRaw / 12 : reportedLrfRaw) : undefined;
  const poolUtilizationPct = normalizePct(m.poolUtilizationPct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const greenTimeRemainingPct = normalizePct(m.greenTimeRemainingPct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const leaseWaltYears = normalizeYears(m.leaseWaltYears);
  const absNotesBalance = m.absNotesBalance?.value;
  const reportedLtv = normalizePct(m.absLtvPct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const annualAbsDebtService = m.annualAbsDebtService?.value;
  const reportedDscr = m.absDscrX?.value;

  const hasAnyMetric =
    maintenanceAdjustedCmv !== undefined ||
    halfLifeBaseValue !== undefined ||
    weightedAvgAgeYears !== undefined ||
    totalPoolRevenue !== undefined ||
    netPoolCashFlow !== undefined ||
    reportedLrf !== undefined ||
    poolUtilizationPct !== undefined ||
    greenTimeRemainingPct !== undefined ||
    leaseWaltYears !== undefined ||
    absNotesBalance !== undefined ||
    reportedLtv !== undefined ||
    reportedDscr !== undefined ||
    parsed.lessees.length > 0;

  if (!parsed.hasEngineAbsAnchor || !hasAnyMetric) {
    warnings.push(
      "No Aircraft-Engine, Cargo-Conversion (P2F), or Aviation-MRO Lease-Pool ABS anchors detected (expected Half-Life Base Value, Maintenance-Adjusted CMV, LRF, Green-Time %, Utilization %, WALT, ABS DSCR/LTV, or Airline Lessee Schedule).",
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
      metrics: { lesseeCount: 0, engineAbsScore: 0, engineAbsGrade: "N/A" },
      lessees: [],
      checks: [],
      warnings,
    };
  }

  // ── 0. Formula Error Gate & Non-Negative Guard ──
  if (parsed.formulaErrors.length > 0) {
    checks.push({
      id: "ENG-ERR",
      kind: "ENG_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Zero Spreadsheet Formula Errors Across Aviation Engine ABS Model",
      status: "FAIL",
      expectedValue: 0,
      actualValue: parsed.formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${parsed.formulaErrors.length} formula error cell(s) (${parsed.formulaErrors.slice(0, 5).map((r) => r.label).join(", ")}). Fail-closed audit gate triggered.`,
      refs: parsed.formulaErrors.slice(0, 8),
    });
  }

  const negRefs: AviationEngineAbsCellRef[] = [];
  const negPairs: Array<MetricPoint | undefined> = [
    m.engineAssetCount,
    m.halfLifeBaseValue,
    m.maintenanceAdjustedCmv,
    m.weightedAvgAgeYears,
    m.basicLeaseRent,
    m.maintenanceReserveCollections,
    m.eolCompensation,
    m.totalPoolRevenue,
    m.absNotesBalance,
    m.annualAbsDebtService,
    m.leaseWaltYears,
  ];
  for (const pt of negPairs) {
    if (pt && pt.value < 0) negRefs.push(pt.ref);
  }
  if (reportedLrf !== undefined && reportedLrf < 0 && m.monthlyLrfPct) negRefs.push(m.monthlyLrfPct.ref);
  if (poolUtilizationPct !== undefined && (poolUtilizationPct < 0 || poolUtilizationPct > 100.5) && m.poolUtilizationPct) negRefs.push(m.poolUtilizationPct.ref);
  if (greenTimeRemainingPct !== undefined && (greenTimeRemainingPct < 0 || greenTimeRemainingPct > 100.5) && m.greenTimeRemainingPct) negRefs.push(m.greenTimeRemainingPct.ref);
  for (const l of parsed.lessees) {
    if (
      (l.assetCount !== undefined && l.assetCount < 0) ||
      (l.appraisedCmv !== undefined && l.appraisedCmv < 0) ||
      (l.annualRent !== undefined && l.annualRent < 0) ||
      (l.portfolioSharePct !== undefined && l.portfolioSharePct < 0) ||
      (l.remainingTermYrs !== undefined && l.remainingTermYrs < 0)
    ) {
      if (l.refs[0]) negRefs.push(l.refs[0]);
    }
  }
  if (negRefs.length > 0) {
    checks.push({
      id: "ENG-NEG",
      kind: "ENG_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Non-Negative Aviation Pool Valuations, Revenue, Age, Utilization & Lessee Balances",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negRefs.length,
      unit: "COUNT",
      detail: `Detected ${negRefs.length} impossible negative/out-of-bounds parameter(s): ${negRefs.slice(0, 6).map((r) => r.label).join(", ")}.`,
      refs: negRefs.slice(0, 8),
    });
  }

  // ── 1. ISTAT Maintenance-Adjusted CMV Bridge & Weighted-Average Age ──
  let effCmv = maintenanceAdjustedCmv;
  if (halfLifeBaseValue !== undefined && maintenanceAdjustment !== undefined) {
    const calcCmv = halfLifeBaseValue + maintenanceAdjustment;
    if (maintenanceAdjustedCmv !== undefined) {
      const diff = Math.abs(maintenanceAdjustedCmv - calcCmv);
      const tol = Math.max(mat, Math.abs(maintenanceAdjustedCmv) * 0.0005);
      const pass = diff <= tol;
      checks.push({
        id: "ENG-01A",
        kind: "ENG_APPRAISAL_AGE",
        category: "ISTAT Appraisal Bridge & Fleet Age",
        title: "Maintenance-Adjusted CMV = Half-Life Base Value + Maintenance Adjustment",
        status: pass ? "PASS" : "FAIL",
        expectedValue: calcCmv,
        actualValue: maintenanceAdjustedCmv,
        unit: "MONEY",
        detail: pass
          ? `Maintenance-Adjusted CMV (${formatMoney(maintenanceAdjustedCmv, ccy)}) ties cleanly to Half-Life BV (${formatMoney(halfLifeBaseValue, ccy)}) + Maintenance Adj (${formatMoney(maintenanceAdjustment, ccy)}).`
          : `ISTAT valuation bridge break: reported CMV ${formatMoney(maintenanceAdjustedCmv, ccy)} vs calculated ${formatMoney(calcCmv, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
        refs: [m.maintenanceAdjustedCmv!.ref, m.halfLifeBaseValue!.ref, m.maintenanceAdjustment!.ref],
      });
    } else {
      effCmv = calcCmv;
    }
  }

  if (weightedAvgAgeYears !== undefined && weightedAvgAgeYears >= 0) {
    const hardCap = Math.max(16.0, maxAge);
    const status: "PASS" | "WARN" | "FAIL" =
      weightedAvgAgeYears > hardCap ? "FAIL" : weightedAvgAgeYears > maxAge ? "WARN" : "PASS";
    checks.push({
      id: "ENG-01B",
      kind: "ENG_APPRAISAL_AGE",
      category: "ISTAT Appraisal Bridge & Fleet Age",
      title: `Weighted-Average Engine / Fleet Age (<= ${maxAge.toFixed(1)} yrs / Sunsetting Pool Breach > ${hardCap.toFixed(1)} yrs)`,
      status,
      expectedValue: maxAge,
      actualValue: weightedAvgAgeYears,
      unit: "YEARS",
      detail:
        status === "PASS"
          ? `Weighted-average pool age (${weightedAvgAgeYears.toFixed(2)} yrs) supports strong residual value retention (<= ${maxAge.toFixed(1)} yrs).`
          : status === "WARN"
            ? `Weighted-average pool age (${weightedAvgAgeYears.toFixed(2)} yrs) exceeds ${maxAge.toFixed(1)}-yr mid-life target; monitor part-out residual floor.`
            : `CRITICAL: Aged pool (${weightedAvgAgeYears.toFixed(2)} yrs > ${hardCap.toFixed(1)} yrs) faces acute engine obsolescence & shop-visit un-economic risk.`,
      refs: [m.weightedAvgAgeYears!.ref],
    });
  }

  // ── 2. Lease Pool Revenue Stack, Net Pool Cash Flow & Monthly LRF ──
  const revParts = [basicLeaseRent, maintenanceReserveCollections, eolCompensation].filter((x): x is number => x !== undefined);
  if (totalPoolRevenue !== undefined && revParts.length >= 2) {
    const sumRev = revParts.reduce((a, b) => a + b, 0);
    const diff = Math.abs(totalPoolRevenue - sumRev);
    const tol = Math.max(mat, Math.abs(totalPoolRevenue) * 0.0005);
    const pass = diff <= tol;
    const refs: AviationEngineAbsCellRef[] = [m.totalPoolRevenue!.ref];
    if (m.basicLeaseRent) refs.push(m.basicLeaseRent.ref);
    if (m.maintenanceReserveCollections) refs.push(m.maintenanceReserveCollections.ref);
    if (m.eolCompensation) refs.push(m.eolCompensation.ref);
    checks.push({
      id: "ENG-02A",
      kind: "ENG_REVENUE_LRF",
      category: "Lease Pool Revenue, NPCF & Lease Rate Factor",
      title: "Total Pool Revenue = Basic Lease Rent + Maintenance Reserve Collections + EOL Compensation",
      status: pass ? "PASS" : "FAIL",
      expectedValue: sumRev,
      actualValue: totalPoolRevenue,
      unit: "MONEY",
      detail: pass
        ? `Total Pool Revenue (${formatMoney(totalPoolRevenue, ccy)}) reconciles cleanly to Rent + MR + EOL components (${formatMoney(sumRev, ccy)}).`
        : `Pool revenue stack break: reported ${formatMoney(totalPoolRevenue, ccy)} vs sum of components ${formatMoney(sumRev, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs,
    });
  }

  let effNpcf = netPoolCashFlow;
  if (totalPoolRevenue !== undefined && (servicerTechFees !== undefined || shopVisitCapex !== undefined)) {
    const calcNpcf = totalPoolRevenue - (servicerTechFees ?? 0) - (shopVisitCapex ?? 0);
    const hasBoth = servicerTechFees !== undefined && shopVisitCapex !== undefined;
    if (netPoolCashFlow !== undefined) {
      const diff = Math.abs(netPoolCashFlow - calcNpcf);
      const tol = Math.max(mat, Math.abs(totalPoolRevenue) * 0.0005);
      if (hasBoth || netPoolCashFlow > calcNpcf + tol || diff <= tol) {
        const pass = diff <= tol;
        const refs: AviationEngineAbsCellRef[] = [m.netPoolCashFlow!.ref, m.totalPoolRevenue!.ref];
        if (m.servicerTechFees) refs.push(m.servicerTechFees.ref);
        if (m.shopVisitCapex) refs.push(m.shopVisitCapex.ref);
        checks.push({
          id: "ENG-02B",
          kind: "ENG_REVENUE_LRF",
          category: "Lease Pool Revenue, NPCF & Lease Rate Factor",
          title: "Net Pool Cash Flow (NPCF) = Total Pool Revenue − Servicer Fees − Shop-Visit CapEx",
          status: pass ? "PASS" : "FAIL",
          expectedValue: calcNpcf,
          actualValue: netPoolCashFlow,
          unit: "MONEY",
          detail: pass
            ? `Net Pool Cash Flow (${formatMoney(netPoolCashFlow, ccy)}) ties cleanly to Revenue minus Servicer Fees and Shop-Visit CapEx (${formatMoney(calcNpcf, ccy)}).`
            : `NPCF bridge break: reported ${formatMoney(netPoolCashFlow, ccy)} vs calculated ${formatMoney(calcNpcf, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
          refs,
        });
      }
    } else {
      effNpcf = calcNpcf;
    }
  }

  let effLrf = reportedLrf;
  if (basicLeaseRent !== undefined && effCmv !== undefined && effCmv > 0) {
    const calcLrf = (basicLeaseRent / 12 / effCmv) * 100;
    effLrf = calcLrf;
    if (reportedLrf !== undefined) {
      const diff = Math.abs(reportedLrf - calcLrf);
      const pass = diff <= 0.05 + 1e-9;
      checks.push({
        id: "ENG-02C",
        kind: "ENG_REVENUE_LRF",
        category: "Lease Pool Revenue, NPCF & Lease Rate Factor",
        title: "Monthly Lease Rate Factor (LRF %) = (Annual Basic Rent / 12) / Maintenance-Adjusted CMV",
        status: pass ? "PASS" : "FAIL",
        expectedValue: calcLrf,
        actualValue: reportedLrf,
        unit: "PCT",
        detail: pass
          ? `Reported monthly LRF (${reportedLrf.toFixed(2)}%) reconciles cleanly to Monthly Rent / CMV (${calcLrf.toFixed(2)}%).`
          : `LRF calculation break: reported ${reportedLrf.toFixed(2)}% vs calculated ${calcLrf.toFixed(2)}% (Δ=${diff.toFixed(2)} pp).`,
        refs: [m.monthlyLrfPct!.ref, m.basicLeaseRent!.ref, ...(m.maintenanceAdjustedCmv ? [m.maintenanceAdjustedCmv.ref] : [])],
      });
    }
  }

  if (effLrf !== undefined) {
    const hardFloor = Math.min(0.55, minLrf);
    const status: "PASS" | "WARN" | "FAIL" =
      effLrf < hardFloor ? "FAIL" : effLrf < minLrf ? "WARN" : "PASS";
    const refs: AviationEngineAbsCellRef[] = [];
    if (m.monthlyLrfPct) refs.push(m.monthlyLrfPct.ref);
    if (m.basicLeaseRent) refs.push(m.basicLeaseRent.ref);
    if (m.maintenanceAdjustedCmv) refs.push(m.maintenanceAdjustedCmv.ref);
    checks.push({
      id: "ENG-02",
      kind: "ENG_REVENUE_LRF",
      category: "Lease Pool Revenue, NPCF & Lease Rate Factor",
      title: `Monthly Lease Rate Factor Benchmark (>= ${minLrf.toFixed(2)}%/mo / Yield Distress < ${hardFloor.toFixed(2)}%/mo)`,
      status,
      expectedValue: minLrf,
      actualValue: effLrf,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Monthly LRF (${effLrf.toFixed(2)}%/mo) meets institutional jet-engine ABS lease-yield floor (>= ${minLrf.toFixed(2)}%/mo).`
          : status === "WARN"
            ? `Monthly LRF (${effLrf.toFixed(2)}%/mo) trails ${minLrf.toFixed(2)}%/mo engine-pool target (lease-rate compression).`
            : `CRITICAL: Depressed monthly LRF (${effLrf.toFixed(2)}%/mo < ${hardFloor.toFixed(2)}%/mo) signals distressed re-leasing or power-by-the-hour concessions.`,
      refs,
    });
  }

  // ── 3. Pool Utilization, Green-Time & WALT ──
  if (poolUtilizationPct !== undefined) {
    const hardFloor = Math.min(75.0, minUtil);
    const status: "PASS" | "WARN" | "FAIL" =
      poolUtilizationPct < hardFloor || poolUtilizationPct > 100.5 ? "FAIL" : poolUtilizationPct < minUtil ? "WARN" : "PASS";
    checks.push({
      id: "ENG-03",
      kind: "ENG_UTIL_GREENTIME",
      category: "Pool Utilization & Engine Green-Time",
      title: `Physical Pool Utilization (>= ${minUtil.toFixed(1)}% / Off-Lease Distress < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minUtil,
      actualValue: poolUtilizationPct,
      unit: "PCT",
      detail:
        poolUtilizationPct > 100.5
          ? `CRITICAL: Pool utilization (${poolUtilizationPct.toFixed(2)}%) exceeds 100% physical bound.`
          : status === "PASS"
            ? `Physical utilization (${poolUtilizationPct.toFixed(2)}%) confirms tight airline demand for on-wing/spare engines (>= ${minUtil.toFixed(1)}%).`
            : status === "WARN"
              ? `Physical utilization (${poolUtilizationPct.toFixed(2)}%) is below ${minUtil.toFixed(1)}% target (elevated AOG/shop-visit downtime).`
              : `CRITICAL: Pool utilization (${poolUtilizationPct.toFixed(2)}%) breaches hard ${hardFloor.toFixed(1)}% off-lease distress floor.`,
      refs: [m.poolUtilizationPct!.ref],
    });
  }

  if (greenTimeRemainingPct !== undefined) {
    const hardFloor = Math.min(25.0, minGreen);
    const status: "PASS" | "WARN" | "FAIL" =
      greenTimeRemainingPct < hardFloor || greenTimeRemainingPct > 100.5 ? "FAIL" : greenTimeRemainingPct < minGreen ? "WARN" : "PASS";
    checks.push({
      id: "ENG-03B",
      kind: "ENG_UTIL_GREENTIME",
      category: "Pool Utilization & Engine Green-Time",
      title: `Engine Green-Time / LLP Life Remaining (>= ${minGreen.toFixed(1)}% / Shop-Visit Cliff < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minGreen,
      actualValue: greenTimeRemainingPct,
      unit: "PCT",
      detail:
        greenTimeRemainingPct > 100.5
          ? `CRITICAL: Green-time remaining (${greenTimeRemainingPct.toFixed(2)}%) exceeds 100% new-engine life.`
          : status === "PASS"
            ? `Green-time / LLP life remaining (${greenTimeRemainingPct.toFixed(2)}%) avoids near-term shop-visit CapEx wall (>= ${minGreen.toFixed(1)}%).`
            : status === "WARN"
              ? `Green-time remaining (${greenTimeRemainingPct.toFixed(2)}%) is below ${minGreen.toFixed(1)}% mid-life threshold; verify Maintenance Reserve adequacy.`
              : `CRITICAL: Run-out engine pool (${greenTimeRemainingPct.toFixed(2)}% < ${hardFloor.toFixed(1)}%) faces imminent heavy LLP/hot-section overhaul wall!`,
      refs: [m.greenTimeRemainingPct!.ref],
    });
  }

  if (leaseWaltYears !== undefined && leaseWaltYears >= 0) {
    const hardFloor = Math.min(2.0, minWalt);
    const status: "PASS" | "WARN" | "FAIL" =
      leaseWaltYears < hardFloor ? "FAIL" : leaseWaltYears < minWalt ? "WARN" : "PASS";
    checks.push({
      id: "ENG-04",
      kind: "ENG_WALT",
      category: "Remaining Lease Term (WALT)",
      title: `Weighted-Average Remaining Lease Term (>= ${minWalt.toFixed(1)} yrs / Re-Marketing Cliff < ${hardFloor.toFixed(1)} yrs)`,
      status,
      expectedValue: minWalt,
      actualValue: leaseWaltYears,
      unit: "YEARS",
      detail:
        status === "PASS"
          ? `Pool WALT (${leaseWaltYears.toFixed(2)} yrs) anchors contracted lease cash flows (>= ${minWalt.toFixed(1)} yrs).`
          : status === "WARN"
            ? `Pool WALT (${leaseWaltYears.toFixed(2)} yrs) is below ${minWalt.toFixed(1)}-yr aviation ABS benchmark.`
            : `CRITICAL: Short WALT (${leaseWaltYears.toFixed(2)} yrs < ${hardFloor.toFixed(1)} yrs) creates immediate airline re-marketing cliff.`,
      refs: [m.leaseWaltYears!.ref],
    });
  }

  // ── 4. ABS DSCR & ABS LTV Covenants ──
  let effDscr = reportedDscr;
  let invalidDebtService = false;
  if (effNpcf !== undefined && annualAbsDebtService !== undefined) {
    if (annualAbsDebtService <= 0) {
      invalidDebtService = true;
      effDscr = undefined;
      checks.push({
        id: "ENG-05A",
        kind: "ENG_ABS_DSCR_LTV",
        category: "ABS Debt Service Coverage & LTV",
        title: "ABS DSCR = Net Pool Cash Flow / Annual ABS Debt Service",
        status: "FAIL",
        expectedValue: minDscr,
        actualValue: undefined,
        unit: "MULTIPLE",
        detail: `Annual ABS Debt Service is non-positive (${formatMoney(annualAbsDebtService, ccy)}); cannot validate ABS DSCR (fail-closed).`,
        refs: [m.annualAbsDebtService!.ref],
      });
    } else {
      const calcDscr = effNpcf / annualAbsDebtService;
      effDscr = calcDscr;
      if (reportedDscr !== undefined) {
        const diff = Math.abs(reportedDscr - calcDscr);
        const pass = diff <= 0.03 + 1e-9;
        checks.push({
          id: "ENG-05A",
          kind: "ENG_ABS_DSCR_LTV",
          category: "ABS Debt Service Coverage & LTV",
          title: "ABS DSCR = Net Pool Cash Flow / Annual ABS Debt Service",
          status: pass ? "PASS" : "FAIL",
          expectedValue: calcDscr,
          actualValue: reportedDscr,
          unit: "MULTIPLE",
          detail: pass
            ? `Reported ABS DSCR (${reportedDscr.toFixed(2)}x) reconciles cleanly to NPCF / Debt Service (${calcDscr.toFixed(2)}x).`
            : `ABS DSCR break: reported ${reportedDscr.toFixed(2)}x vs calculated ${calcDscr.toFixed(2)}x (Δ=${diff.toFixed(2)}x).`,
          refs: [m.absDscrX!.ref, ...(m.netPoolCashFlow ? [m.netPoolCashFlow.ref] : []), m.annualAbsDebtService!.ref],
        });
      }
    }
  }

  if (effDscr !== undefined && !invalidDebtService) {
    const hardFloor = Math.min(1.15, minDscr);
    const status: "PASS" | "WARN" | "FAIL" =
      effDscr < hardFloor ? "FAIL" : effDscr < minDscr ? "WARN" : "PASS";
    const refs: AviationEngineAbsCellRef[] = [];
    if (m.absDscrX) refs.push(m.absDscrX.ref);
    if (m.netPoolCashFlow) refs.push(m.netPoolCashFlow.ref);
    if (m.annualAbsDebtService) refs.push(m.annualAbsDebtService.ref);
    checks.push({
      id: "ENG-05",
      kind: "ENG_ABS_DSCR_LTV",
      category: "ABS Debt Service Coverage & LTV",
      title: `Aviation ABS DSCR Covenant (>= ${minDscr.toFixed(2)}x / Rapid Amortization < ${hardFloor.toFixed(2)}x)`,
      status,
      expectedValue: minDscr,
      actualValue: effDscr,
      unit: "MULTIPLE",
      detail:
        status === "PASS"
          ? `Aviation ABS DSCR (${effDscr.toFixed(2)}x) clears cash-trap covenant (>= ${minDscr.toFixed(2)}x).`
          : status === "WARN"
            ? `Aviation ABS DSCR (${effDscr.toFixed(2)}x) triggers cash-trap below ${minDscr.toFixed(2)}x.`
            : `CRITICAL: Aviation ABS DSCR (${effDscr.toFixed(2)}x) triggers rapid amortization (< ${hardFloor.toFixed(2)}x).`,
      refs,
    });
  }

  let effLtv = reportedLtv;
  let invalidCmv = false;
  if (absNotesBalance !== undefined && effCmv !== undefined) {
    if (effCmv <= 0) {
      invalidCmv = true;
      effLtv = undefined;
      checks.push({
        id: "ENG-06A",
        kind: "ENG_ABS_DSCR_LTV",
        category: "ABS Debt Service Coverage & LTV",
        title: "ABS LTV (%) = Total ABS Notes Balance / Maintenance-Adjusted CMV",
        status: "FAIL",
        expectedValue: maxLtv,
        actualValue: undefined,
        unit: "PCT",
        detail: `Maintenance-Adjusted CMV is non-positive (${formatMoney(effCmv, ccy)}); LTV fail-closed breach.`,
        refs: [m.maintenanceAdjustedCmv?.ref ?? m.halfLifeBaseValue!.ref],
      });
    } else {
      const calcLtv = (absNotesBalance / effCmv) * 100;
      effLtv = calcLtv;
      if (reportedLtv !== undefined) {
        const diff = Math.abs(reportedLtv - calcLtv);
        const pass = diff <= 0.35 + 1e-9;
        checks.push({
          id: "ENG-06A",
          kind: "ENG_ABS_DSCR_LTV",
          category: "ABS Debt Service Coverage & LTV",
          title: "ABS LTV (%) = Total ABS Notes Balance / Maintenance-Adjusted CMV",
          status: pass ? "PASS" : "FAIL",
          expectedValue: calcLtv,
          actualValue: reportedLtv,
          unit: "PCT",
          detail: pass
            ? `Reported ABS LTV (${reportedLtv.toFixed(2)}%) reconciles cleanly to ABS Notes / CMV (${calcLtv.toFixed(2)}%).`
            : `ABS LTV mismatch: reported ${reportedLtv.toFixed(2)}% vs calculated ${calcLtv.toFixed(2)}% (Δ=${diff.toFixed(2)} pp).`,
          refs: [m.absLtvPct!.ref, m.absNotesBalance!.ref, ...(m.maintenanceAdjustedCmv ? [m.maintenanceAdjustedCmv.ref] : [])],
        });
      }
    }
  }

  if (effLtv !== undefined && !invalidCmv) {
    const hardCap = Math.max(78.0, maxLtv);
    const status: "PASS" | "WARN" | "FAIL" =
      effLtv > hardCap || effLtv < 0 ? "FAIL" : effLtv > maxLtv ? "WARN" : "PASS";
    const refs: AviationEngineAbsCellRef[] = [];
    if (m.absLtvPct) refs.push(m.absLtvPct.ref);
    if (m.absNotesBalance) refs.push(m.absNotesBalance.ref);
    if (m.maintenanceAdjustedCmv) refs.push(m.maintenanceAdjustedCmv.ref);
    checks.push({
      id: "ENG-06",
      kind: "ENG_ABS_DSCR_LTV",
      category: "ABS Debt Service Coverage & LTV",
      title: `Aviation ABS LTV Ceiling (<= ${maxLtv.toFixed(1)}% / Hard Breach > ${hardCap.toFixed(1)}%)`,
      status,
      expectedValue: maxLtv,
      actualValue: effLtv,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Aviation ABS LTV (${effLtv.toFixed(2)}%) maintains rating-agency collateral cushion (<= ${maxLtv.toFixed(1)}%).`
          : status === "WARN"
            ? `Aviation ABS LTV (${effLtv.toFixed(2)}%) exceeds ${maxLtv.toFixed(1)}% target advance rate.`
            : `CRITICAL: Aviation ABS LTV (${effLtv.toFixed(2)}%) breaches hard ${hardCap.toFixed(1)}% securitization ceiling.`,
      refs,
    });
  }

  // ── 5. Airline Lessee Schedule Tie & Single-Lessee Concentration ──
  const preferredTblIdx =
    parsed.lesseeTableIndices && parsed.lesseeTableIndices.size > 0
      ? [...parsed.lesseeTableIndices][0]!
      : parsed.lessees.length > 0
        ? (parsed.lessees[0]!.tableIdx ?? 0)
        : 0;
  const primaryLessees = parsed.lessees.filter((l) => (l.tableIdx ?? 0) === preferredTblIdx);

  let scheduleSumCmv: number | undefined;
  let scheduleSumRent: number | undefined;
  let maxLesseeSharePct: number | undefined;

  for (const l of primaryLessees) {
    if (l._singleBareOneShare) {
      if (
        (l.appraisedCmv !== undefined && effCmv !== undefined && effCmv > 0 && l.appraisedCmv / effCmv < 0.2) ||
        (l.appraisedCmv === undefined && l.annualRent !== undefined && basicLeaseRent !== undefined && basicLeaseRent > 0 && l.annualRent / basicLeaseRent < 0.2)
      ) {
        l.portfolioSharePct = 1.0;
      }
      delete l._singleBareOneShare;
    }
  }

  if (primaryLessees.length > 0) {
    const cmvVals = primaryLessees.map((l) => l.appraisedCmv).filter((v): v is number => v !== undefined);
    const rentVals = primaryLessees.map((l) => l.annualRent).filter((v): v is number => v !== undefined);
    if (cmvVals.length > 0) {
      scheduleSumCmv = cmvVals.reduce((a, b) => a + b, 0);
      if (effCmv !== undefined && effCmv > 0) {
        const tol = Math.max(mat, effCmv * 0.005);
        const singleFull = primaryLessees.length === 1 && (scheduleSumCmv > effCmv + tol || (primaryLessees[0]!.portfolioSharePct ?? 0) >= 95);
        if (primaryLessees.length >= 2 || singleFull) {
          const diff = Math.abs(effCmv - scheduleSumCmv);
          const pass = diff <= tol;
          checks.push({
            id: "ENG-07A",
            kind: "ENG_LESSEE_SCHEDULE",
            category: "Airline Lessee Schedule & Concentration",
            title: "Lessee Schedule Appraised CMV Sum Reconciles to Pool Maintenance-Adjusted CMV",
            status: pass ? "PASS" : "FAIL",
            expectedValue: effCmv,
            actualValue: scheduleSumCmv,
            unit: "MONEY",
            detail: pass
              ? `Sum of ${primaryLessees.length} lessee CMV exposure(s) (${formatMoney(scheduleSumCmv, ccy)}) ties cleanly to Pool CMV (${formatMoney(effCmv, ccy)}).`
              : `Lessee CMV schedule break: sum ${formatMoney(scheduleSumCmv, ccy)} vs Pool CMV ${formatMoney(effCmv, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
            refs: [...(m.maintenanceAdjustedCmv ? [m.maintenanceAdjustedCmv.ref] : []), ...primaryLessees.slice(0, 6).flatMap((l) => l.refs.slice(0, 1))],
          });
        }
      }
    }
    if (rentVals.length > 0) scheduleSumRent = rentVals.reduce((a, b) => a + b, 0);

    const explicitShares = primaryLessees.map((l) => l.portfolioSharePct).filter((v): v is number => v !== undefined);
    if (explicitShares.length > 0) {
      const shareSum = explicitShares.reduce((a, b) => a + b, 0);
      const posShareSum = explicitShares.reduce((a, b) => a + Math.max(0, b), 0);
      if (shareSum > 100.5 || posShareSum > 100.5) {
        checks.push({
          id: "ENG-07C",
          kind: "ENG_LESSEE_SCHEDULE",
          category: "Airline Lessee Schedule & Concentration",
          title: "Airline Lessee Pool Share Sum <= 100.0%",
          status: "FAIL",
          expectedValue: 100,
          actualValue: Math.max(shareSum, posShareSum),
          unit: "PCT",
          detail: `Airline lessee shares sum to ${Math.max(shareSum, posShareSum).toFixed(2)}% (> 100.5%).`,
          refs: primaryLessees.slice(0, 6).flatMap((l) => l.refs.slice(0, 1)),
        });
      }
    }

    const cmvDenom = effCmv !== undefined && effCmv > 0 ? Math.max(effCmv, scheduleSumCmv ?? 0) : scheduleSumCmv ?? 0;
    const rentDenom = basicLeaseRent !== undefined && basicLeaseRent > 0 ? Math.max(basicLeaseRent, scheduleSumRent ?? 0) : scheduleSumRent ?? 0;

    const byGrp = new Map<string, { displayName: string; effShare: number; hasShare: boolean; refs: AviationEngineAbsCellRef[] }>();
    let missingCnt = 0;
    for (const l of primaryLessees) {
      if (!l.airlineGroup || isPlaceholderName(l.airlineGroup)) {
        missingCnt++;
        continue;
      }
      if (isAggregateBucket(l.airlineGroup)) continue;
      const key = l.airlineGroup.toLowerCase();
      const entry = byGrp.get(key) ?? { displayName: l.airlineGroup, effShare: 0, hasShare: false, refs: [] };
      const rowShare =
        l.portfolioSharePct !== undefined
          ? l.portfolioSharePct
          : cmvDenom > 0 && l.appraisedCmv !== undefined && l.appraisedCmv > 0
            ? (l.appraisedCmv / cmvDenom) * 100
            : rentDenom > 0 && l.annualRent !== undefined && l.annualRent > 0
              ? (l.annualRent / rentDenom) * 100
              : undefined;
      if (rowShare !== undefined) {
        entry.effShare += rowShare;
        entry.hasShare = true;
      }
      entry.refs.push(...l.refs.slice(0, 1));
      byGrp.set(key, entry);
    }
    if (missingCnt > 0) {
      warnings.push(`${missingCnt} airline lessee row(s) had blank/placeholder names and were excluded from concentration grouping.`);
    }

    let topName = "";
    let topShare = -1;
    let topRefs: AviationEngineAbsCellRef[] = [];
    for (const [, agg] of byGrp.entries()) {
      if (agg.hasShare && agg.effShare > topShare) {
        topShare = agg.effShare;
        topName = agg.displayName;
        topRefs = agg.refs;
      }
    }

    if (topShare >= 0) {
      maxLesseeSharePct = topShare;
      const hardCap = Math.max(35.0, maxLessee);
      const status: "PASS" | "WARN" | "FAIL" =
        topShare > hardCap ? "FAIL" : topShare > maxLessee ? "WARN" : "PASS";
      checks.push({
        id: "ENG-07B",
        kind: "ENG_LESSEE_SCHEDULE",
        category: "Airline Lessee Schedule & Concentration",
        title: `Single-Airline Lessee Concentration (<= ${maxLessee.toFixed(1)}% / Hard Rating Cap > ${hardCap.toFixed(1)}%)`,
        status,
        expectedValue: maxLessee,
        actualValue: topShare,
        unit: "PCT",
        detail:
          status === "PASS"
            ? `Top airline lessee (${topName}) represents ${topShare.toFixed(2)}% of pool CMV (<= ${maxLessee.toFixed(1)}% cap).`
            : status === "WARN"
              ? `Top airline lessee (${topName}) concentration (${topShare.toFixed(2)}%) exceeds ${maxLessee.toFixed(1)}% diversification target.`
              : `CRITICAL: Single-airline concentration in ${topName} (${topShare.toFixed(2)}%) breaches hard ${hardCap.toFixed(1)}% rating-agency cap.`,
        refs: topRefs.slice(0, 6),
      });
    }
  }

  // ── 6. Score & Verdict ──
  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: AviationEngineAbsReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let engineAbsScore = 0;
  let engineAbsGrade: AviationEngineAbsMetrics["engineAbsGrade"] = "N/A";
  if (checks.length > 0) {
    let rawScore = Math.max(0, 100 - failCount * 22 - warningCount * 7);
    if (failCount > 0) rawScore = Math.min(rawScore, 69);
    if (parsed.formulaErrors.length > 0) rawScore = Math.min(rawScore, 40);
    engineAbsScore = Math.round(rawScore);
    engineAbsGrade =
      engineAbsScore >= 95
        ? "A+"
        : engineAbsScore >= 85
          ? "A"
          : engineAbsScore >= 75
            ? "B"
            : engineAbsScore >= 60
              ? "C"
              : engineAbsScore >= 45
                ? "D"
                : "F";
  }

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
      engineAssetCount,
      halfLifeBaseValue,
      maintenanceAdjustment,
      maintenanceAdjustedCmv: effCmv,
      weightedAvgAgeYears,
      basicLeaseRent,
      maintenanceReserveCollections,
      eolCompensation,
      totalPoolRevenue,
      servicerTechFees,
      shopVisitCapex,
      netPoolCashFlow: effNpcf,
      monthlyLrfPct: effLrf,
      poolUtilizationPct,
      greenTimeRemainingPct,
      leaseWaltYears,
      absNotesBalance,
      absLtvPct: effLtv,
      annualAbsDebtService,
      absDscrX: effDscr,
      lesseeCount: primaryLessees.length,
      scheduleSumCmv,
      scheduleSumRent,
      maxLesseeSharePct,
      engineAbsScore,
      engineAbsGrade,
    },
    lessees: parsed.lessees,
    checks,
    warnings,
  };
}

export function renderAviationEngineAbsMarkdown(
  report: AviationEngineAbsReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    "# Crossfoot Institutional Aircraft-Engine, Cargo-Conversion (P2F) & Aviation-MRO Lease-Pool ABS Audit Memo",
    "",
    `- **Engine Version:** v${escapeMd(report.version)}`,
    `- **Trust / Servicer:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period / Currency:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} (${escapeMd(ccy)})`,
    `- **Overall Verdict:** **${report.overallStatus}** — Aviation Engine ABS Score **${m.engineAbsScore}/100 (${m.engineAbsGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Engine Pool, ISTAT Appraisal & ABS Metrics (${escapeMd(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Pool Assets / Maintenance-Adjusted CMV / WA Fleet Age | ${m.engineAssetCount !== undefined ? Math.round(m.engineAssetCount).toLocaleString("en-US") : "—"} / ${m.maintenanceAdjustedCmv !== undefined ? formatMoney(m.maintenanceAdjustedCmv, ccy) : "—"} / ${m.weightedAvgAgeYears !== undefined ? `${m.weightedAvgAgeYears.toFixed(2)} yrs` : "—"} |`,
    `| Total Pool Revenue / Net Pool Cash Flow / Monthly LRF | ${m.totalPoolRevenue !== undefined ? formatMoney(m.totalPoolRevenue, ccy) : "—"} / ${m.netPoolCashFlow !== undefined ? formatMoney(m.netPoolCashFlow, ccy) : "—"} / ${m.monthlyLrfPct !== undefined ? `${m.monthlyLrfPct.toFixed(2)}%/mo` : "—"} |`,
    `| Physical Utilization / Green-Time Remaining / Pool WALT | ${m.poolUtilizationPct !== undefined ? `${m.poolUtilizationPct.toFixed(1)}%` : "—"} / ${m.greenTimeRemainingPct !== undefined ? `${m.greenTimeRemainingPct.toFixed(1)}%` : "—"} / ${m.leaseWaltYears !== undefined ? `${m.leaseWaltYears.toFixed(2)} yrs` : "—"} |`,
    `| ABS Notes Balance / ABS LTV / ABS DSCR / Max Lessee | ${m.absNotesBalance !== undefined ? formatMoney(m.absNotesBalance, ccy) : "—"} / ${m.absLtvPct !== undefined ? `${m.absLtvPct.toFixed(2)}%` : "—"} / ${m.absDscrX !== undefined ? `${m.absDscrX.toFixed(2)}x` : "—"} / ${m.maxLesseeSharePct !== undefined ? `${m.maxLesseeSharePct.toFixed(2)}%` : "—"} |`,
    "",
  ];

  if (report.checks.length > 0) {
    lines.push(`## Deterministic Audit Proofs (${report.checks.length} Checks)`, "");
    lines.push("| ID | Category | Proof | Expected | Actual | Status | Cells |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- |");
    for (const c of report.checks) {
      const refs = [...new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))].slice(0, 5);
      lines.push(
        `| ${escapeMd(c.id)} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | ${escapeMd(formatVal(c.expectedValue, c.unit, ccy))} | ${escapeMd(formatVal(c.actualValue, c.unit, ccy))} | **${c.status}** | ${escapeMd(refs.join(", ") || "—")} |`,
      );
    }
    lines.push("");
  }

  if (report.lessees.length > 0) {
    lines.push(`## Airline Lessee Schedule (${report.lessees.length} Rows)`, "");
    lines.push("| Lessee | Airline Group | Rating | Assets | Appraised CMV | Annual Rent | Share (%) | WALT (Yrs) |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- | --- |");
    for (const l of report.lessees.slice(0, 30)) {
      lines.push(
        `| ${escapeMd(l.lesseeName)} | ${escapeMd(l.airlineGroup ?? "—")} | ${escapeMd(l.creditRating ?? "—")} | ${l.assetCount !== undefined ? Math.round(l.assetCount) : "—"} | ${l.appraisedCmv !== undefined ? escapeMd(formatMoney(l.appraisedCmv, ccy)) : "—"} | ${l.annualRent !== undefined ? escapeMd(formatMoney(l.annualRent, ccy)) : "—"} | ${l.portfolioSharePct !== undefined ? `${l.portfolioSharePct.toFixed(2)}%` : "—"} | ${l.remainingTermYrs !== undefined ? `${l.remainingTermYrs.toFixed(1)}` : "—"} |`,
      );
    }
    lines.push("");
  }

  if (report.warnings.length > 0) {
    lines.push("## Audit Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
    lines.push("");
  }

  return lines.join("\n");
}

/**
 * Crossfoot v19.4.0 — 69th Enterprise Super-Engine (2,040 Canonical Functions!!):
 * Institutional Green-Hydrogen, Clean-Ammonia & Carbon-Capture (§45V / §45Q) Project-Finance Engine.
 *
 * Audits green/blue hydrogen, clean ammonia, and CCS/DAC project financings (NEOM Green Hydrogen,
 * Air Products, Linde, CF Industries, DOE LPO Title 17, IRA §45V / §45Q tax-equity transfers) across:
 *   - Electrolyzer Mass-Balance Physics: Annual H2 Production (MT/yr) = MW × CF% × 8,760 / SEC (kWh/kg) (H2-01A)
 *   - Electrolyzer Specific Energy Consumption (SEC <= 55.0 kWh/kg / Breach > 65.0 kWh/kg · H2-01B)
 *   - Project CapEx Stack & Funding Sources = Total CapEx Bridge (H2-02A / H2-02B)
 *   - Lifecycle Carbon Intensity (CI kg CO2e/kg H2) & Statutory IRA §45V 4-Tier PTC Verification (H2-03A / H2-03)
 *   - Annual §45V / §45Q Tax-Credit Proceeds Reconciliation (H2-03B)
 *   - Unit Economics: Realized Offtake + §45V Credit − LCOH >= $0.50/kg / Underwater < $0.00/kg (H2-04)
 *   - Contracted Take-or-Pay Offtake Floor (>= 70.0% / < 50.0% FAIL · H2-05) & Offtake WALT (>= 10 yrs / < 5 yrs FAIL · H2-05B)
 *   - Project-Debt DSCR = CFADS / Annual Debt Service (>= 1.40x / < 1.15x FAIL · H2-06A / H2-06)
 *   - Offtaker Schedule Reconciliation, Single-Offtaker Concentration Cap (<= 45% / > 65% FAIL) & Share Sum <= 100% (H2-07A/B/C)
 *   - Fail-Closed Formula Error Gate (H2-ERR) & Non-Negative Physical/Financial Guard (H2-NEG)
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

export interface CleanHydrogenCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
  page?: number;
}

export type CleanHydrogenCheckKind =
  | "H2_PHYSICS_ELECTROLYZER"
  | "H2_CAPEX_FUNDING"
  | "H2_CARBON_45V_45Q"
  | "H2_UNIT_ECONOMICS"
  | "H2_OFFTAKE_DSCR"
  | "H2_OFFTAKER_SCHEDULE"
  | "H2_FORMULA_INTEGRITY";

export interface CleanHydrogenAuditOptions {
  /** Dollar materiality tolerance for monetary tie-outs (default $1). */
  materialityDollars?: number;
  /** Maximum electrolyzer specific energy consumption (kWh/kg H2, default 55.0; hard breach > 65.0). */
  maxSecKwhPerKg?: number;
  /** Maximum lifecycle carbon intensity for clean H2 eligibility (kg CO2e/kg H2, default 0.45 Tier-1; hard > 4.00). */
  maxCarbonIntensity?: number;
  /** Minimum contracted take-or-pay offtake share % (default 70.0%; hard breach < 50.0%). */
  minOfftakeSharePct?: number;
  /** Minimum contracted offtake WALT in years (default 10.0 yrs; hard breach < 5.0 yrs). */
  minOfftakeWaltYears?: number;
  /** Minimum Project-Debt DSCR covenant (default 1.40x; hard breach < 1.15x). */
  minProjectDscrX?: number;
  /** Maximum Single-Offtaker concentration % (default 45.0%; hard breach > 65.0%). */
  maxSingleOfftakerPct?: number;
  /** Explicit ISO-4217 currency override. */
  currency?: string;
}

export interface CleanHydrogenCheck {
  id: string;
  kind: CleanHydrogenCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "MT" | "PER_KG" | "KWH_KG" | "CI" | "COUNT";
  detail: string;
  refs: CleanHydrogenCellRef[];
}

export interface CleanHydrogenOfftaker {
  offtakerName: string;
  counterpartyGroup?: string;
  creditRating?: string;
  annualVolumeMt?: number;
  annualRevenue?: number;
  portfolioSharePct?: number;
  _singleBareOneShare?: boolean;
  contractTermYrs?: number;
  tableIdx?: number;
  refs: CleanHydrogenCellRef[];
}

export interface CleanHydrogenMetrics {
  electrolyzerCapacityMw?: number;
  capacityFactorPct?: number;
  specificEnergyKwhPerKg?: number;
  annualH2ProductionMt?: number;
  annualCo2CapturedMt?: number;
  electrolyzerCapex?: number;
  powerInterconnectCapex?: number;
  bopSynthesisCapex?: number;
  totalProjectCapex?: number;
  projectDebtDrawn?: number;
  taxEquityGrants?: number;
  sponsorEquity?: number;
  totalFundingSources?: number;
  carbonIntensityKgCo2PerKg?: number;
  sec45vRatePerKg?: number;
  sec45qRatePerMt?: number;
  annualTaxCreditRevenue?: number;
  lcohPerKg?: number;
  offtakePricePerKg?: number;
  unitMarginPerKg?: number;
  contractedOfftakePct?: number;
  offtakeWaltYears?: number;
  projectCfads?: number;
  annualDebtService?: number;
  projectDscrX?: number;
  offtakerCount: number;
  scheduleSumVolumeMt?: number;
  scheduleSumRevenue?: number;
  maxOfftakerSharePct?: number;
  hydrogenScore: number;
  hydrogenGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface CleanHydrogenReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CleanHydrogenMetrics;
  offtakers: CleanHydrogenOfftaker[];
  checks: CleanHydrogenCheck[];
  allText?: string;
  warnings: string[];
}

interface MetricPoint {
  value: number;
  ref: CleanHydrogenCellRef;
  rawText?: string;
  numFmt?: string;
  isPctFormatted?: boolean;
  isBpsLabeled?: boolean;
  isMonthsLabeled?: boolean;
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
const ROW_BILLIONS_RE = new RegExp(`\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:billions?|bn?)\\s*\\)`, "i");
const ROW_MILLIONS_RE = new RegExp(`\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:millions?|mm|m)\\s*\\)`, "i");
const ROW_THOUSANDS_RE = new RegExp(`\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:thousands?|'?000'?s?|k)\\s*\\)`, "i");
const ROW_BARE_CCY_RE = new RegExp(`\\(\\s*${SCALE_CCY_PREFIX}\\s*\\)`, "i");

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

function formatVal(v: number | undefined, unit: CleanHydrogenCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = CURRENCY_SYMBOLS[ccy] ?? `${ccy} `;
  if (unit === "MONEY") return formatMoney(v, ccy);
  if (unit === "PCT") return `${v.toFixed(2)}%`;
  if (unit === "MULTIPLE") return `${v.toFixed(2)}x`;
  if (unit === "YEARS") return `${v.toFixed(2)} yrs`;
  if (unit === "MT") return `${Math.round(v).toLocaleString("en-US")} MT`;
  if (unit === "PER_KG") return `${sym}${v.toFixed(2)}/kg`;
  if (unit === "KWH_KG") return `${v.toFixed(1)} kWh/kg`;
  if (unit === "CI") return `${v.toFixed(2)} kg CO2e/kg`;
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

function detectMassScale(label: string): number {
  const s = label.toLowerCase();
  if (/\b(?:mtpa|million\s+(?:metric\s+)?tons?|mmt)\b|\(\s*mtpa\s*\)/i.test(s)) return 1_000_000;
  if (/\b(?:ktpa|kt\b|kmt|thousands?\s+(?:of\s+)?(?:metric\s+)?tons?)\b|\(\s*(?:kt|ktpa|000s?\s*mt)\s*\)/i.test(s)) return 1_000;
  if (/\(\s*(?:kg|kilograms?)(?:\s*\/\s*yr)?\s*\)|\bkg\s*\/\s*yr\b/i.test(s)) return 0.001;
  return 1;
}

function detectPowerScaleMw(label: string): number {
  const s = label.toLowerCase();
  if (/\(\s*gw\s*\)|\bgw\b/i.test(s)) return 1_000;
  // RT181-08: \bkw\b never matches kwh; don't disable kW->MW when label also mentions kWh/kg!
  if (/\(\s*kw\s*\)|\bkw\b(?!\s*\/\s*kg)/i.test(s)) return 0.001;
  return 1;
}

function isPlaceholderName(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return !s || /^(?:-|–|—|n\/a|na|tbd|tba|none|unknown|other\s*\/\s*tbd|null|blank|\.+)$/.test(s);
}

function isAggregateBucket(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return /^(?:all\s+other|others?|other\s+(?:offtakers?|buyers?|customers?)|various|misc(?:ellaneous)?|spot\s*\/\s*merchant|uncontracted)$/.test(s);
}

function normalizeOfftakerGroup(raw: string): string {
  const cleaned = sanitizeText(raw, 80);
  const low = cleaned.toLowerCase();
  if (/\bair\s+products\b/.test(low)) return "Air Products";
  if (/\blinde\b/.test(low)) return "Linde";
  if (/\bair\s+liquide\b/.test(low)) return "Air Liquide";
  if (/\byara\b/.test(low)) return "Yara";
  if (/\bcf\s+industries\b/.test(low)) return "CF Industries";
  if (/\barcelormittal\b/.test(low)) return "ArcelorMittal";
  if (/\bjera\b/.test(low)) return "JERA";
  if (/\bmaersk\b/.test(low)) return "Maersk";
  if (/\bexxon\b/.test(low)) return "ExxonMobil";
  if (/\bchevron\b/.test(low)) return "Chevron";
  if (/\bshell\b/.test(low)) return "Shell";
  if (/\btotalenergies\b|\btotal\s+energies\b/.test(low)) return "TotalEnergies";
  if (/\bmicrosoft\b|\bazure\b/.test(low)) return "Microsoft";
  if (/\bgoogle\b|\balphabet\b/.test(low)) return "Google";
  if (/\bamazon\b|\baws\b/.test(low)) return "Amazon";
  if (/\bmeta\b|\bfacebook\b/.test(low)) return "Meta";
  return cleaned;
}

/** Statutory IRA §45V Clean Hydrogen Production Tax Credit max rate ($/kg H2) by lifecycle GHG intensity (kg CO2e/kg H2). */
export function computeStatutory45vMaxRate(ciKgCo2PerKg: number): number {
  if (!Number.isFinite(ciKgCo2PerKg) || ciKgCo2PerKg < 0) return 0;
  if (ciKgCo2PerKg < 0.45) return 3.0;
  if (ciKgCo2PerKg < 1.5) return 1.0;
  if (ciKgCo2PerKg < 2.5) return 0.75;
  if (ciKgCo2PerKg <= 4.0) return 0.6;
  return 0.0;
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

interface ParsedHydrogenData {
  sourceName: string;
  periodLabel: string;
  currency: string;
  pureDecimalSheet: boolean;
  hasHydrogenDomainAnchor: boolean;
  formulaErrors: CleanHydrogenCellRef[];
  metrics: {
    electrolyzerCapacityMw?: MetricPoint;
    capacityFactorPct?: MetricPoint;
    specificEnergyKwhPerKg?: MetricPoint;
    annualH2ProductionMt?: MetricPoint;
    annualCo2CapturedMt?: MetricPoint;
    electrolyzerCapex?: MetricPoint;
    powerInterconnectCapex?: MetricPoint;
    bopSynthesisCapex?: MetricPoint;
    totalProjectCapex?: MetricPoint;
    projectDebtDrawn?: MetricPoint;
    taxEquityGrants?: MetricPoint;
    sponsorEquity?: MetricPoint;
    totalFundingSources?: MetricPoint;
    carbonIntensityKgCo2PerKg?: MetricPoint;
    sec45vRatePerKg?: MetricPoint;
    sec45qRatePerMt?: MetricPoint;
    annualTaxCreditRevenue?: MetricPoint;
    lcohPerKg?: MetricPoint;
    offtakePricePerKg?: MetricPoint;
    contractedOfftakePct?: MetricPoint;
    offtakeWaltYears?: MetricPoint;
    projectCfads?: MetricPoint;
    annualDebtService?: MetricPoint;
    projectDscrX?: MetricPoint;
  };
  offtakers: CleanHydrogenOfftaker[];
  offtakerTableIndices?: Set<number>;
  allText?: string;
  warnings: string[];
}

function matchHydrogenMetricKey(rawLabel: string): keyof ParsedHydrogenData["metrics"] | null {
  const s = sanitizeText(rawLabel, 180).toLowerCase();
  if (!s || s.length < 3) return null;

  // Strict negative guard against targets, bonuses, covenants, deltas, per-MW unit ratios, yields & maturity lines!
  if (
    /\b(?:note|footnote|assumption\s+header|covenant\s+(?:floor|min|max|trigger|threshold)|minimum\s+covenant|maximum\s+covenant|breach\s+threshold|guideline|target|bonus|guidance|acquired|sold|growth|change|delta|variance|improvement|haircut|cushion|lock[\s-]*up|sweep|shortfall|savings|yield|maturity|interest\s+expense|per\s+mw|\/\s*mw)\b/.test(
      s,
    )
  ) {
    return null;
  }

  // 1. Electrolyzer Physics & Annual Production
  if (/\b(?:electrolyzer\s+|plant\s+|utilization\s*\/\s*)?capacity\s+factor\b|\belectrolyzer\s+utilization\b/.test(s)) {
    return "capacityFactorPct";
  }
  if (/\b(?:electrolyzer\s+(?:nameplate\s+|installed\s+)?capacity(?!\s+factor)|electrolysis\s+capacity|pem\s+electrolyzer\s+mw|alkaline\s+electrolyzer\s+mw|h2\s+electrolyzer\s+mw)\b/.test(s) && !/\b(?:capex|cost|expense|spend|dollars?)\b/.test(s)) {
    return "electrolyzerCapacityMw";
  }
  if (/\b(?:specific\s+energy(?:\s+consumption)?|electrolyzer\s+(?:sec|efficiency|energy\s+consumption)|kwh\s*\/\s*kg(?:\s+h2)?)\b/.test(s)) {
    return "specificEnergyKwhPerKg";
  }
  if (/\b(?:annual\s+)?(?:green\s+|blue\s+|clean\s+)?(?:hydrogen|h2)\s+(?:production|output|volume)\b/.test(s) && !/\b(?:cost|lcoh|price|revenue|credit|tax|capex|intensity|share|%)\b/.test(s)) {
    return "annualH2ProductionMt";
  }
  if (/\b(?:annual\s+)?(?:co2|carbon)\s+(?:captured|sequestered|sequestration|capture\s+volume|storage\s+volume)\b/.test(s) && !/\b(?:cost|price|revenue|credit|tax|rate|intensity|capex|%)\b/.test(s)) {
    return "annualCo2CapturedMt";
  }

  // 2. CapEx & Funding Stack
  if (/\b(?:electrolyzer(?:\s*(?:&|and|\/)\s*stack)?|carbon\s+capture\s+unit|ccs\s+equipment|dac\s+equipment)\s+capex\b/.test(s)) {
    return "electrolyzerCapex";
  }
  if (/\b(?:renewable\s+power(?:\s*(?:&|and|\/)\s*(?:grid\s+)?interconnect(?:ion)?)?|dedicated\s+renewables?(?:\s*(?:&|and|\/)\s*(?:grid\s+)?interconnect(?:ion)?)?|grid\s+interconnect(?:ion)?|power\s+supply)\s+capex\b/.test(s)) {
    return "powerInterconnectCapex";
  }
  if (/\b(?:balance\s+of\s+plant|bop(?:\s*(?:&|and|\/)\s*(?:ammonia\s+)?synthesis)?|ammonia\s+synthesis|compression\s*(?:&|and)\s*storage)\s+capex\b/.test(s)) {
    return "bopSynthesisCapex";
  }
  if (/\b(?:total\s+)?(?:project|h2|hydrogen|ammonia|ccs|plant)\s+capex\b|^total\s+installed\s+(?:project\s+)?cost$/.test(s)) {
    return "totalProjectCapex";
  }
  if (/\b(?:project\s+debt(?:\s+drawn)?|doe\s+lpo(?:\s+loan)?|senior\s+project\s+debt|term\s+loan\s+drawn)\b/.test(s) && !/\b(?:service|dscr|rate|coupon|spread)\b/.test(s)) {
    return "projectDebtDrawn";
  }
  if (/\b(?:tax\s+equity(?:\s+funding)?|§?\s*45[vq]\s+transfer\s+proceeds|doe\s+grant\s+funding|public\s+grant\s+funding)\b/.test(s)) {
    return "taxEquityGrants";
  }
  if (/\b(?:sponsor\s+equity|developer\s+equity|common\s+equity\s+contribution)\b/.test(s)) {
    return "sponsorEquity";
  }
  if (/\b(?:total\s+(?:project\s+|h2\s+)?funding(?:\s+sources)?|total\s+sources\s+of\s+funds)\b/.test(s)) {
    return "totalFundingSources";
  }

  // 3. Carbon Intensity & §45V / §45Q Tax Credits (RT181-05: support ISO currency codes USD/EUR/CAD/etc. & tonne!)
  if (/\b(?:lifecycle\s+)?(?:carbon\s+intensity|ghg\s+intensity|greet\s+(?:ci|carbon\s+intensity)|kg\s+co2e?\s*\/\s*kg(?:\s+h2)?)\b/.test(s)) {
    return "carbonIntensityKgCo2PerKg";
  }
  if (/\b(?:§?\s*45v\s+(?:ptc\s+)?(?:credit\s+)?rate|clean\s+hydrogen\s+ptc\s+rate|§?\s*45v\s+(?:ptc|credit)\s*\(\s*(?:[$€£]|usd|eur|gbp|cad|aud|chf|jpy)?\s*\/\s*kg\s*\)|ptc\s+rate\s*\(\s*(?:[$€£]|usd|eur|gbp|cad|aud|chf|jpy)?\s*\/\s*kg\s*\))\b/.test(s)) {
    return "sec45vRatePerKg";
  }
  if (/\b(?:§?\s*45q\s+(?:credit\s+)?rate|carbon\s+capture\s+credit\s+rate|§?\s*45q\s+credit\s*\(\s*(?:[$€£]|usd|eur|gbp|cad|aud|chf|jpy)?\s*\/\s*(?:mt|t|tonne?s?)\s*\))\b/.test(s)) {
    return "sec45qRatePerMt";
  }
  if (/\b(?:annual\s+)?(?:§?\s*45[vq](?:\s*\/\s*§?\s*45[vq])?|clean\s+hydrogen|carbon\s+capture)\s+(?:ptc|tax\s+credit)\s+(?:revenue|proceeds|value)\b|^annual\s+§?\s*45[vq]\s+(?:ptc|credit)s?$/.test(s)) {
    return "annualTaxCreditRevenue";
  }

  // 4. Unit Economics (LCOH & Offtake Price)
  if (/\b(?:levelized\s+cost\s+of\s+hydrogen|\blcoh\b|all[\s-]*in\s+h2\s+production\s+cost)\b/.test(s)) {
    return "lcohPerKg";
  }
  if (/\b(?:realized\s+|contracted\s+|blended\s+)?(?:h2|hydrogen|clean\s+h2)\s+offtake\s+price\b|^offtake\s+price\s*\(\s*(?:[$€£]|usd|eur|gbp|cad|aud|chf|jpy)?\s*\/\s*kg\s*\)$/.test(s)) {
    return "offtakePricePerKg";
  }

  // 5. Offtake Floor, WALT & Project DSCR
  if (/\b(?:contracted\s+(?:take[\s-]*or[\s-]*pay\s+)?offtake\s+(?:share|coverage|%|pct|percent)|take[\s-]*or[\s-]*pay\s+offtake\s*(?:share|%|pct|percent)|offtake\s+coverage\s*(?:\(\s*%\s*\)|%))\b/.test(s) && !/\b(?:price|revenue|dollars?|amount)\b/.test(s)) {
    return "contractedOfftakePct";
  }
  if (/\b(?:offtake\s+(?:contract\s+)?(?:walt|remaining\s+term|tenor)|weighted[\s-]+(?:average|avg\.?)\s+offtake\s+(?:term|tenor))\b/.test(s)) {
    return "offtakeWaltYears";
  }
  if (/\b(?:(?:h2|hydrogen|ammonia|ccs|project)\s+cfads|cash\s+flow\s+available\s+for\s+debt\s+service)\b/.test(s)) {
    return "projectCfads";
  }
  if (/\b(?:annual\s+)?(?:project\s+|h2\s+|doe\s+lpo\s+)?debt\s+service\b/.test(s) && !/\b(?:coverage|dscr|reserve|dsra|ratio)\b/.test(s)) {
    return "annualDebtService";
  }
  if (/\b(?:(?:h2|hydrogen|ammonia|ccs|project)\s+dscr|debt\s+service\s+coverage(?:\s+ratio)?(?:\s*\(\s*dscr\s*\))?)\b/.test(s)) {
    return "projectDscrX";
  }

  return null;
}

function hasExplicitHydrogenDomainSignal(allText: string, hasDedicatedMetricRow: boolean = true): boolean {
  const low = allText.toLowerCase();
  const hasNonH2Exclusion =
    /\b(?:saas\b|arr\b|data\s+center|telecom[\s-]*tower|tenancy\s+ratio|battery\s+energy\s+storage|\bbess\b|round[\s-]*trip\s+efficiency|semiconductor\s+fab|wafer\s+starts?)\b/.test(
      low,
    );
  // RT181-10: When a BESS/SaaS/DataCenter/Tower exclusion signal appears, require a dedicated H2/CCS metric row (not just a banner note mentioning "green hydrogen"!)
  if (hasNonH2Exclusion && !hasDedicatedMetricRow) return false;

  let hits = 0;
  if (/\b(?:green\s+hydrogen|blue\s+hydrogen|clean\s+hydrogen|electrolyzer|electrolysis|\blcoh\b)\b/.test(low)) hits += 2;
  if (/\b(?:§?\s*45v\b|§?\s*45q\b|clean\s+ammonia|green\s+ammonia|carbon\s+capture|direct\s+air\s+capture)\b/.test(low)) hits += 2;
  if (/\b(?:specific\s+energy|kwh\s*\/\s*kg|kg\s+co2e?\s*\/\s*kg|greet\s+ci|h2\s+offtake|doe\s+lpo)\b/.test(low)) hits += 1;
  return hasNonH2Exclusion ? hits >= 3 : hits >= 2;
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
  unitMultiplier: number = 1,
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
    const scaled = isPctFmt || isBpsFmt ? effVal : isDimensionless ? effVal * unitMultiplier : effVal * Number(effScale);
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
    const parsed = parseFinancialNumber(rawStr, {
      bannerScale: /%|\bbps\b/i.test(rawStr) ? 1n : isDimensionless ? 1n : effScale,
      allowYearLikeNumber: true,
    });
    if (!parsed) return null;
    if (isDimensionless && parsed.isZeroDash) return null;
    const baseVal = Number(parsed.valueMicro) / 1_000_000;
    // RT181-08: Always apply unitMultiplier (kt/Mtpa/kW/kg) on dimensionless physical text unless rawStr itself already states an explicit physical unit (MW/GW/MT)!
    const hasExplicitPhysicalUnit = /\b(?:mw|gw|mt|mtpa|ktpa)\b/i.test(rawStr);
    const val = isDimensionless && !/%|\bbps\b/i.test(rawStr) && !hasExplicitPhysicalUnit ? baseVal * unitMultiplier : baseVal;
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
  warnings: string[],
): { offtakers: CleanHydrogenOfftaker[]; nextTableIdx: number; offtakerTableIndices: Set<number> } {
  const offtakers: CleanHydrogenOfftaker[] = [];
  const offtakerTableIndices = new Set<number>();
  let tableIdx = startTableIdx;
  const maxR = Math.min(sheet.rowCount, 500);
  const maxC = Math.min(sheet.colCount, 24);
  const getCell = (r: number, c: number) => sheet.cells.get(`${colToLetter(c)}${r}`);

  let r = 1;
  while (r <= maxR) {
    let colName = -1;
    let colGroup = -1;
    let colRating = -1;
    let colVol = -1;
    let colRev = -1;
    let colShare = -1;
    let colTerm = -1;
    let volScale = 1;
    let revScale = sheetScale;
    let shareColBps = false;
    let termColMos = false;
    let hasExplicitOfftakerHeader = false;

    for (let c = 1; c <= maxC; c++) {
      const val = getCellEffectiveValue(getCell(r, c));
      if (typeof val !== "string") continue;
      const h = sanitizeText(val, 80).toLowerCase();
      if (!h) continue;
      if (colName < 0 && /\b(?:offtaker(?:\s+name)?|buyer(?:\s+name)?|counterparty|customer)\b/.test(h) && !/\b(?:group|rating|share|volume|revenue|term)\b/.test(h)) {
        colName = c;
        if (/\b(?:offtaker|buyer)\b/.test(h)) hasExplicitOfftakerHeader = true;
      } else if (colGroup < 0 && /\b(?:counterparty\s+group|parent|group|sponsor)\b/.test(h)) {
        colGroup = c;
      } else if (colRating < 0 && /\b(?:credit\s+rating|rating|s&p|moody|fitch)\b/.test(h)) {
        colRating = c;
      } else if (colVol < 0 && /\b(?:volume|tonnage|h2\s+mt|ammonia\s+mt|co2\s+mt|mt\s*\/\s*yr|ktpa|mtpa|annual\s+mt)\b/.test(h) && !/%|\b(?:share|pct|percent)\b/.test(h)) {
        colVol = c;
        volScale = detectMassScale(h);
        hasExplicitOfftakerHeader = true;
      } else if (colRev < 0 && /\b(?:annual\s+rev(?:enue)?|contract\s+rev(?:enue)?|offtake\s+rev(?:enue)?|revenue)\b/.test(h) && !/%|\b(?:share|pct|percent)\b/.test(h)) {
        colRev = c;
        const explicit = detectRowExplicitMonetaryScale(h);
        if (explicit !== undefined) revScale = explicit;
      } else if (colShare < 0 && /\b(?:share|mix|allocation|weight|%\s*of\s*(?:vol|rev|total))\b|%/.test(h)) {
        colShare = c;
        if (/\bbps\b|basis\s+points?/i.test(h)) shareColBps = true;
      } else if (colTerm < 0 && /\b(?:term|tenor|walt|years?|yrs?|months?|mos?)\b/.test(h)) {
        colTerm = c;
        if (/\b(?:mos?|months?)\b/i.test(h)) termColMos = true;
      }
    }

    if (colName > 0 && (colVol > 0 || colRev > 0 || colShare > 0)) {
      const curTable = tableIdx++;
      if (hasExplicitOfftakerHeader) offtakerTableIndices.add(curTable);
      const parsedRows: Array<{ row: CleanHydrogenOfftaker; shareRaw?: { num: number; rawText: string; isPctFmt: boolean; isBpsFmt: boolean } }> = [];
      let rr = r + 1;
      for (; rr <= maxR; rr++) {
        const nmVal = getCellEffectiveValue(getCell(rr, colName));
        const nm = nmVal != null ? sanitizeText(nmVal, 100) : "";
        if (!nm) break;
        if (/^(?:total|subtotal|grand\s+total|portfolio\s+total|all\s+offtakers?|sum)\b/i.test(nm)) break;

        const refs: CleanHydrogenCellRef[] = [{ sheet: sheet.name, address: `${colToLetter(colName)}${rr}`, label: nm, sourceKind: "xlsx" }];
        const grpRaw = colGroup > 0 && getCellEffectiveValue(getCell(rr, colGroup)) != null ? sanitizeText(getCellEffectiveValue(getCell(rr, colGroup)), 80) : "";
        const ratVal = colRating > 0 && getCellEffectiveValue(getCell(rr, colRating)) != null ? sanitizeText(getCellEffectiveValue(getCell(rr, colRating)), 24) : undefined;

        let annualVolumeMt: number | undefined;
        if (colVol > 0) {
          const vc = getCell(rr, colVol);
          if (vc) {
            const p = parseCellNumeric(vc, "Annual Volume (MT)", 1n, true, volScale);
            if (p) {
              annualVolumeMt = p.num;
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

        if (annualVolumeMt === undefined && annualRevenue === undefined && shareRaw === undefined) continue;
        const effGrp = !isPlaceholderName(grpRaw) ? grpRaw : !isPlaceholderName(nm) ? nm : "";
        parsedRows.push({
          row: {
            offtakerName: nm,
            counterpartyGroup: effGrp ? normalizeOfftakerGroup(effGrp) : undefined,
            creditRating: ratVal || undefined,
            annualVolumeMt,
            annualRevenue,
            contractTermYrs,
            tableIdx: curTable,
            refs,
          },
          shareRaw,
        });
      }

      const rawShares = parsedRows.map((x) => x.shareRaw).filter((x): x is NonNullable<typeof x> => x !== undefined);
      const anyExplicitPctStr = rawShares.some((x) => /%/.test(x.rawText));
      const anyPctFmt = rawShares.some((x) => x.isPctFmt);
      const anyBps = rawShares.some((x) => x.isBpsFmt);
      const maxBare = rawShares.reduce((mx, x) => (!/%/.test(x.rawText) && !x.isPctFmt && !x.isBpsFmt ? Math.max(mx, Math.abs(x.num)) : mx), 0);
      const sumBare = rawShares.reduce((sm, x) => (!/%/.test(x.rawText) && !x.isPctFmt && !x.isBpsFmt ? sm + x.num : sm), 0);
      const isDecimalSchedule =
        !anyExplicitPctStr &&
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
        offtakers.push(item.row);
      }
      if (parsedRows.length === 0) {
        warnings.push(`Offtaker schedule header on '${sheet.name}' row ${r} contained no parseable rows.`);
      }
      r = rr + 1;
      continue;
    }
    r++;
  }

  return { offtakers, nextTableIdx: tableIdx, offtakerTableIndices };
}

function parseWorkbookHydrogen(wb: XlsxWorkbookModel, explicitCurrency?: string): ParsedHydrogenData {
  const warnings: string[] = [];
  const formulaErrors: CleanHydrogenCellRef[] = [];
  const metrics: ParsedHydrogenData["metrics"] = {};
  const offtakers: CleanHydrogenOfftaker[] = [];
  const offtakerTableIndices = new Set<number>();
  let tableIdx = 0;

  let detectedCurrency = explicitCurrency;
  let periodLabel = "Current Period";
  let allHeaderText = "";
  let totalPctCandidates = 0;
  let decimalPctCandidates = 0;

  const DIMENSIONLESS_KEYS = new Set<keyof ParsedHydrogenData["metrics"]>([
    "electrolyzerCapacityMw",
    "capacityFactorPct",
    "specificEnergyKwhPerKg",
    "annualH2ProductionMt",
    "annualCo2CapturedMt",
    "carbonIntensityKgCo2PerKg",
    "sec45vRatePerKg",
    "sec45qRatePerMt",
    "lcohPerKg",
    "offtakePricePerKg",
    "contractedOfftakePct",
    "offtakeWaltYears",
    "projectDscrX",
  ]);
  const PCT_KEYS = new Set<keyof ParsedHydrogenData["metrics"]>(["capacityFactorPct", "contractedOfftakePct"]);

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

    const sched = extractOfftakersFromSheet(sheet, sheetScale, tableIdx, warnings);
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

        const key = matchHydrogenMetricKey(labelStr);
        if (!key) continue;

        const isDim = DIMENSIONLESS_KEYS.has(key);
        const unitMult =
          key === "annualH2ProductionMt" || key === "annualCo2CapturedMt"
            ? detectMassScale(labelStr)
            : key === "electrolyzerCapacityMw"
              ? detectPowerScaleMw(labelStr)
              : 1;
        const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
        const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);

        let chosen: MetricPoint | undefined;
        for (let vc = labelCol + 1; vc <= Math.min(labelCol + 8, maxC); vc++) {
          const vCell = sheet.cells.get(`${colToLetter(vc)}${r}`);
          if (!vCell) continue;
          const vEff = getCellEffectiveValue(vCell);
          if (vEff === null || vEff === undefined) continue;
          if (typeof vEff === "string") {
            const vTrim = sanitizeText(vEff, 120);
            if (!vTrim) continue;
            const pTest = parseCellNumeric(vCell, labelStr, sheetScale, isDim, unitMult);
            if (!pTest) {
              // RT181-09: Break on >=2-letter non-unit KPI labels ("CI", "CF", "FX", "OK") so side-by-side KPI cards never bleed across!
              if (
                /[A-Za-z]{2,}/.test(vTrim) &&
                !/^(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|jpy|chf|us|ca|au|nz|sg|hk|bps|yrs?|years?|yr|mos?|months?|mo|mm|bn|n\/a|na|tbd|mt|kt|mw|gw)$/i.test(vTrim)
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
              isMonthsLabeled: isMos,
              hasExplicitScale: pTest.hasExplicitScale,
            };
            continue;
          }
          const p = parseCellNumeric(vCell, labelStr, sheetScale, isDim, unitMult);
          if (!p) continue;
          chosen = {
            value: p.num,
            ref: { sheet: sheet.name, address: `${colToLetter(vc)}${r}`, label: labelStr, sourceKind: "xlsx" },
            rawText: p.rawText,
            numFmt: vCell.numFmt,
            isPctFormatted: p.isPctFormatted,
            isBpsLabeled: isBps || p.isBpsFormatted,
            isMonthsLabeled: isMos,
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

  const hasDedicatedMetricRow = Boolean(
    metrics.electrolyzerCapacityMw ||
      metrics.specificEnergyKwhPerKg ||
      metrics.annualH2ProductionMt ||
      metrics.annualCo2CapturedMt ||
      metrics.carbonIntensityKgCo2PerKg ||
      metrics.sec45vRatePerKg ||
      metrics.sec45qRatePerMt ||
      metrics.annualTaxCreditRevenue ||
      metrics.lcohPerKg ||
      metrics.offtakePricePerKg,
  );

  return {
    sourceName: wb.fileName || "hydrogen_model.xlsx",
    periodLabel,
    currency: detectedCurrency || "USD",
    pureDecimalSheet: totalPctCandidates > 0 && decimalPctCandidates === totalPctCandidates,
    hasHydrogenDomainAnchor: hasExplicitHydrogenDomainSignal(allHeaderText, hasDedicatedMetricRow),
    formulaErrors,
    metrics,
    offtakers,
    offtakerTableIndices,
    allText: allHeaderText,
    warnings,
  };
}

function parsePdfHydrogen(pdf: PdfExtractionResult, explicitCurrency?: string): ParsedHydrogenData {
  const warnings: string[] = [];
  const metrics: ParsedHydrogenData["metrics"] = {};
  const offtakers: CleanHydrogenOfftaker[] = [];
  const offtakerTableIndices = new Set<number>();
  let pdfTableIdx = 0;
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

  const DIMENSIONLESS_KEYS = new Set<keyof ParsedHydrogenData["metrics"]>([
    "electrolyzerCapacityMw",
    "capacityFactorPct",
    "specificEnergyKwhPerKg",
    "annualH2ProductionMt",
    "annualCo2CapturedMt",
    "carbonIntensityKgCo2PerKg",
    "sec45vRatePerKg",
    "sec45qRatePerMt",
    "lcohPerKg",
    "offtakePricePerKg",
    "contractedOfftakePct",
    "offtakeWaltYears",
    "projectDscrX",
  ]);
  const PCT_KEYS = new Set<keyof ParsedHydrogenData["metrics"]>(["capacityFactorPct", "contractedOfftakePct"]);

  for (const tbl of pdf.tables) {
    const tblHeaderText = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    const tblScale =
      tbl.bannerScale > 1n
        ? tbl.bannerScale
        : detectSheetScale(tblHeaderText) !== 1n
          ? detectSheetScale(tblHeaderText)
          : docScale;

    // RT181-11: Extract PDF Offtaker schedules when table headers describe Offtakers/Buyers + Volume/Revenue/Share!
    const hdrLow = tbl.headers.map((h) => sanitizeText(h, 80).toLowerCase());
    const isOfftakerTbl =
      (/\b(?:offtaker|buyer)\b/.test(tblHeaderText.toLowerCase()) || hdrLow.some((h) => /\b(?:offtaker|buyer)\b/.test(h))) &&
      hdrLow.some((h) => /\b(?:volume|tonnage|mt|ktpa|mtpa|revenue|share|allocation)\b|%/.test(h));
    if (isOfftakerTbl && tbl.rows.length > 0) {
      const curT = pdfTableIdx++;
      offtakerTableIndices.add(curT);
      // Map cell colIndex (relative to headers[1..] or headers[0..])
      const colKinds = tbl.headers.slice(1).map((h) => {
        const hl = sanitizeText(h, 80).toLowerCase();
        if (/\b(?:share|mix|allocation|weight)\b|%/.test(hl)) return { kind: "share" as const, bps: /\bbps\b/i.test(hl), scale: 1 };
        if (/\b(?:volume|tonnage|mt|ktpa|mtpa)\b/.test(hl)) return { kind: "vol" as const, bps: false, scale: detectMassScale(hl) };
        if (/\b(?:rev(?:enue)?)\b/.test(hl)) return { kind: "rev" as const, bps: false, scale: Number(detectRowExplicitMonetaryScale(hl) ?? tblScale) };
        if (/\b(?:term|tenor|walt|yrs?|years?|mos?|months?)\b/.test(hl)) return { kind: "term" as const, bps: /\b(?:mos?|months?)\b/i.test(hl), scale: 1 };
        return { kind: "other" as const, bps: false, scale: 1 };
      });
      for (const row of tbl.rows) {
        const nm = sanitizeText(row.label, 100);
        if (!nm || /^(?:total|subtotal|grand\s+total|all\s+offtakers?|sum)\b/i.test(nm)) continue;
        let annualVolumeMt: number | undefined;
        let annualRevenue: number | undefined;
        let portfolioSharePct: number | undefined;
        let contractTermYrs: number | undefined;
        row.cells.forEach((c, ci) => {
          const meta = colKinds[ci];
          if (!meta || meta.kind === "other" || c.parsed?.isZeroDash) return;
          const raw = sanitizeText(c.rawText, 64);
          const rep = parseFinancialNumber(raw, { bannerScale: 1n, allowYearLikeNumber: true });
          const base = rep ? Number(rep.valueMicro) / 1_000_000 : c.parsed ? Number(c.parsed.valueMicro) / 1_000_000 : undefined;
          if (base === undefined || !Number.isFinite(base)) return;
          if (meta.kind === "vol") annualVolumeMt = base * meta.scale;
          else if (meta.kind === "rev") annualRevenue = c.scaleSource === "suffix" ? Number(c.parsed.valueMicro) / 1_000_000 : base * meta.scale;
          else if (meta.kind === "share") portfolioSharePct = /%/.test(raw) ? base : meta.bps ? base / 100 : base <= 1 && base > 0 ? base * 100 : base;
          else if (meta.kind === "term") contractTermYrs = meta.bps ? base / 12 : base;
        });
        if (annualVolumeMt === undefined && annualRevenue === undefined && portfolioSharePct === undefined) continue;
        offtakers.push({
          offtakerName: nm,
          counterpartyGroup: !isPlaceholderName(nm) ? normalizeOfftakerGroup(nm) : undefined,
          annualVolumeMt,
          annualRevenue,
          portfolioSharePct,
          contractTermYrs,
          tableIdx: curT,
          refs: [{ sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page} ${tbl.title || "Offtakers"}`, label: nm, sourceKind: "pdf", page: tbl.page }],
        });
      }
    }

    for (const row of tbl.rows) {
      const labelStr = sanitizeText(row.label, 180);
      if (!labelStr) continue;
      const key = matchHydrogenMetricKey(labelStr);
      if (!key || metrics[key]) continue;
      const isDim = DIMENSIONLESS_KEYS.has(key);
      const unitMult =
        key === "annualH2ProductionMt" || key === "annualCo2CapturedMt"
          ? detectMassScale(labelStr)
          : key === "electrolyzerCapacityMw"
            ? detectPowerScaleMw(labelStr)
            : 1;
      const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
      const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);
      const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
      const effScale = isDim ? 1n : explicitScale ?? detectRowScaleOverride(labelStr) ?? tblScale;

      for (let i = row.cells.length - 1; i >= 0; i--) {
        const c = row.cells[i]!;
        const raw = sanitizeText(c.rawText, 64);
        if (!raw) continue;
        if (isDim && (c.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
        const isCellBps = isBps || c.parsed?.isBps || /\bbps\b/i.test(raw);
        const isCellMos = isMos || /\b(?:mos?|months?)\b/i.test(raw);
        const hasExplicitPhysUnit = /\b(?:mw|gw|mt|mtpa|ktpa)\b/i.test(raw);
        let val: number | undefined;
        if (c.parsed != null) {
          const parsedVal = Number(c.parsed.valueMicro) / 1_000_000;
          if (isDim || /%|\bbps\b/i.test(raw)) {
            const reparsed = parseFinancialNumber(raw, { bannerScale: 1n, allowYearLikeNumber: true });
            if (reparsed && isDim && reparsed.isZeroDash) continue;
            const b = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : parsedVal;
            val = isDim && !/%|\bbps\b/i.test(raw) && !hasExplicitPhysUnit ? b * unitMult : b;
          } else if (c.scaleSource === "suffix") {
            val = parsedVal;
          } else {
            const reparsed = parseFinancialNumber(raw, { bannerScale: effScale, allowYearLikeNumber: true });
            val = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : parsedVal;
          }
        } else {
          const reparsed = parseFinancialNumber(raw, { bannerScale: /%|\bbps\b/i.test(raw) ? 1n : effScale, allowYearLikeNumber: true });
          if (reparsed && isDim && reparsed.isZeroDash) continue;
          if (reparsed) {
            const b = Number(reparsed.valueMicro) / 1_000_000;
            val = isDim && !/%|\bbps\b/i.test(raw) && !hasExplicitPhysUnit ? b * unitMult : b;
          }
        }
        if (val !== undefined && Number.isFinite(val)) {
          metrics[key] = {
            value: val,
            ref: { sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page} ${tbl.title || "Table"}`, label: labelStr, sourceKind: "pdf", page: tbl.page },
            rawText: raw,
            isBpsLabeled: isCellBps,
            isMonthsLabeled: isCellMos,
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
    const key = matchHydrogenMetricKey(labelStr);
    if (!key || metrics[key]) continue;
    const isDim = DIMENSIONLESS_KEYS.has(key);
    const raw = sanitizeText(nc.rawText, 64);
    if (isDim && (nc.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
    const unitMult =
      key === "annualH2ProductionMt" || key === "annualCo2CapturedMt"
        ? detectMassScale(labelStr)
        : key === "electrolyzerCapacityMw"
          ? detectPowerScaleMw(labelStr)
          : 1;
    const isBps = /\bbps\b|basis\s+points?/i.test(labelStr) || /\bbps\b/i.test(raw) || Boolean(nc.parsed?.isBps);
    const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr) || /\b(?:mos?|months?)\b/i.test(raw);
    const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
    const effScale = isDim ? 1n : explicitScale ?? detectRowScaleOverride(labelStr) ?? docScale;
    const reparsed = parseFinancialNumber(raw, { bannerScale: /%|\bbps\b/i.test(raw) ? 1n : effScale, allowYearLikeNumber: true });
    if (reparsed && isDim && reparsed.isZeroDash) continue;
    const baseVal = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : nc.parsed ? Number(nc.parsed.valueMicro) / 1_000_000 : undefined;
    const hasExplicitPhysUnit = /\b(?:mw|gw|mt|mtpa|ktpa)\b/i.test(raw);
    const val = baseVal !== undefined && isDim && !/%|\bbps\b/i.test(raw) && !hasExplicitPhysUnit ? baseVal * unitMult : baseVal;
    if (val !== undefined && Number.isFinite(val)) {
      metrics[key] = {
        value: val,
        ref: { sheet: `PDF p.${nc.page}`, address: `p.${nc.page}`, label: labelStr, sourceKind: "pdf", page: nc.page },
        rawText: raw,
        isBpsLabeled: isBps,
        isMonthsLabeled: isMos,
      };
      if (PCT_KEYS.has(key) && !isBps && !/%/.test(raw)) {
        totalPctCandidates++;
        if (Math.abs(val) > 0 && Math.abs(val) <= 1.0) decimalPctCandidates++;
      }
    }
  }

  const hasDedicatedMetricRow = Boolean(
    metrics.electrolyzerCapacityMw ||
      metrics.specificEnergyKwhPerKg ||
      metrics.annualH2ProductionMt ||
      metrics.annualCo2CapturedMt ||
      metrics.carbonIntensityKgCo2PerKg ||
      metrics.sec45vRatePerKg ||
      metrics.sec45qRatePerMt ||
      metrics.annualTaxCreditRevenue ||
      metrics.lcohPerKg ||
      metrics.offtakePricePerKg,
  );

  return {
    sourceName: pdf.fileName || "hydrogen_deck.pdf",
    periodLabel,
    currency,
    pureDecimalSheet: totalPctCandidates > 0 && decimalPctCandidates === totalPctCandidates,
    hasHydrogenDomainAnchor: hasExplicitHydrogenDomainSignal(allText, hasDedicatedMetricRow),
    formulaErrors: [],
    metrics,
    offtakers,
    offtakerTableIndices,
    allText,
    warnings,
  };
}

function isWorkbook(x: XlsxWorkbookModel | PdfExtractionResult): x is XlsxWorkbookModel {
  return "sheets" in x && Array.isArray(x.sheets);
}

export function runCleanHydrogenAudit(
  input: XlsxWorkbookModel | PdfExtractionResult,
  opts?: CleanHydrogenAuditOptions,
): CleanHydrogenReport {
  const mat = opts?.materialityDollars !== undefined && Number.isFinite(opts.materialityDollars) && opts.materialityDollars >= 0 ? opts.materialityDollars : 1;
  const maxSec = opts?.maxSecKwhPerKg !== undefined && Number.isFinite(opts.maxSecKwhPerKg) ? Math.min(80, Math.max(40, opts.maxSecKwhPerKg)) : 55.0;
  const maxCi = opts?.maxCarbonIntensity !== undefined && Number.isFinite(opts.maxCarbonIntensity) ? Math.min(4.0, Math.max(0.1, opts.maxCarbonIntensity)) : 0.45;
  const minOfftakePct = opts?.minOfftakeSharePct !== undefined && Number.isFinite(opts.minOfftakeSharePct) ? Math.min(100, Math.max(20, opts.minOfftakeSharePct)) : 70.0;
  const minWalt = opts?.minOfftakeWaltYears !== undefined && Number.isFinite(opts.minOfftakeWaltYears) ? Math.min(25, Math.max(2, opts.minOfftakeWaltYears)) : 10.0;
  const minDscr = opts?.minProjectDscrX !== undefined && Number.isFinite(opts.minProjectDscrX) ? Math.min(4.0, Math.max(1.05, opts.minProjectDscrX)) : 1.4;
  const maxOfftaker = opts?.maxSingleOfftakerPct !== undefined && Number.isFinite(opts.maxSingleOfftakerPct) ? Math.min(95, Math.max(15, opts.maxSingleOfftakerPct)) : 45.0;

  const parsed = isWorkbook(input) ? parseWorkbookHydrogen(input, opts?.currency) : parsePdfHydrogen(input, opts?.currency);
  const ccy = parsed.currency;
  const m = parsed.metrics;
  const checks: CleanHydrogenCheck[] = [];
  const warnings = [...parsed.warnings];

  const electrolyzerCapacityMw = m.electrolyzerCapacityMw?.value;
  const capacityFactorPct = normalizePct(m.capacityFactorPct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const specificEnergyKwhPerKg = m.specificEnergyKwhPerKg?.value;
  const annualH2ProductionMt = m.annualH2ProductionMt?.value;
  const annualCo2CapturedMt = m.annualCo2CapturedMt?.value;
  const electrolyzerCapex = m.electrolyzerCapex?.value;
  const powerInterconnectCapex = m.powerInterconnectCapex?.value;
  const bopSynthesisCapex = m.bopSynthesisCapex?.value;
  const totalProjectCapex = m.totalProjectCapex?.value;
  const projectDebtDrawn = m.projectDebtDrawn?.value;
  const taxEquityGrants = m.taxEquityGrants?.value;
  const sponsorEquity = m.sponsorEquity?.value;
  const totalFundingSources = m.totalFundingSources?.value;
  const carbonIntensityKgCo2PerKg = m.carbonIntensityKgCo2PerKg?.value;
  const sec45vRatePerKg = m.sec45vRatePerKg?.value;
  const sec45qRatePerMt = m.sec45qRatePerMt?.value;
  const annualTaxCreditRevenue = m.annualTaxCreditRevenue?.value;
  const lcohPerKg = m.lcohPerKg?.value;
  const offtakePricePerKg = m.offtakePricePerKg?.value;
  const contractedOfftakePct = normalizePct(m.contractedOfftakePct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const offtakeWaltYears = normalizeYears(m.offtakeWaltYears);
  const projectCfads = m.projectCfads?.value;
  const annualDebtService = m.annualDebtService?.value;
  const reportedDscr = m.projectDscrX?.value;

  const hasAnyMetric =
    electrolyzerCapacityMw !== undefined ||
    annualH2ProductionMt !== undefined ||
    annualCo2CapturedMt !== undefined ||
    totalProjectCapex !== undefined ||
    carbonIntensityKgCo2PerKg !== undefined ||
    sec45vRatePerKg !== undefined ||
    sec45qRatePerMt !== undefined ||
    lcohPerKg !== undefined ||
    contractedOfftakePct !== undefined ||
    reportedDscr !== undefined ||
    parsed.offtakers.length > 0;

  if (!parsed.hasHydrogenDomainAnchor || !hasAnyMetric) {
    warnings.push(
      "No Green-Hydrogen, Clean-Ammonia, or Carbon-Capture (§45V / §45Q) anchors detected (expected Electrolyzer MW, Specific Energy kWh/kg, H2 Production MT, Lifecycle Carbon Intensity, §45V/§45Q Credit, LCOH, Offtake WALT, or Project DSCR).",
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
      metrics: { offtakerCount: 0, hydrogenScore: 0, hydrogenGrade: "N/A" },
      offtakers: [],
      checks: [],
      warnings,
    };
  }

  // ── 0. Formula Error Gate & Non-Negative Guard ──
  if (parsed.formulaErrors.length > 0) {
    checks.push({
      id: "H2-ERR",
      kind: "H2_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Zero Spreadsheet Formula Errors Across Clean-Molecule Project Model",
      status: "FAIL",
      expectedValue: 0,
      actualValue: parsed.formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${parsed.formulaErrors.length} formula error cell(s) (${parsed.formulaErrors.slice(0, 5).map((r) => r.label).join(", ")}). Fail-closed audit gate triggered.`,
      refs: parsed.formulaErrors.slice(0, 8),
    });
  }

  const negRefs: CleanHydrogenCellRef[] = [];
  const negPairs: Array<MetricPoint | undefined> = [
    m.electrolyzerCapacityMw,
    m.specificEnergyKwhPerKg,
    m.annualH2ProductionMt,
    m.annualCo2CapturedMt,
    m.electrolyzerCapex,
    m.powerInterconnectCapex,
    m.bopSynthesisCapex,
    m.totalProjectCapex,
    m.projectDebtDrawn,
    m.taxEquityGrants,
    m.sponsorEquity,
    m.totalFundingSources,
    m.carbonIntensityKgCo2PerKg,
    m.sec45vRatePerKg,
    m.sec45qRatePerMt,
    m.annualTaxCreditRevenue,
    m.lcohPerKg,
    m.offtakePricePerKg,
    m.annualDebtService,
  ];
  for (const pt of negPairs) {
    if (pt && pt.value < 0) negRefs.push(pt.ref);
  }
  if (capacityFactorPct !== undefined && (capacityFactorPct < 0 || capacityFactorPct > 100.5) && m.capacityFactorPct) {
    negRefs.push(m.capacityFactorPct.ref);
  }
  // RT181-13: Catch negative contractedOfftakePct, offtakeWaltYears, and offtaker contractTermYrs in H2-NEG!
  if (contractedOfftakePct !== undefined && contractedOfftakePct < 0 && m.contractedOfftakePct) {
    negRefs.push(m.contractedOfftakePct.ref);
  }
  if (offtakeWaltYears !== undefined && offtakeWaltYears < 0 && m.offtakeWaltYears) {
    negRefs.push(m.offtakeWaltYears.ref);
  }
  for (const o of parsed.offtakers) {
    if (
      (o.annualVolumeMt !== undefined && o.annualVolumeMt < 0) ||
      (o.annualRevenue !== undefined && o.annualRevenue < 0) ||
      (o.portfolioSharePct !== undefined && o.portfolioSharePct < 0) ||
      (o.contractTermYrs !== undefined && o.contractTermYrs < 0)
    ) {
      if (o.refs[0]) negRefs.push(o.refs[0]);
    }
  }
  if (negRefs.length > 0) {
    checks.push({
      id: "H2-NEG",
      kind: "H2_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Non-Negative Physical Electrolyzer, Tax-Credit, CapEx & Offtaker Parameters",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negRefs.length,
      unit: "COUNT",
      detail: `Detected ${negRefs.length} impossible negative or out-of-bounds physical/financial parameter(s): ${negRefs.slice(0, 6).map((r) => r.label).join(", ")}.`,
      refs: negRefs.slice(0, 8),
    });
  }

  // ── 1. Electrolyzer Mass-Balance Physics & Specific Energy Consumption ──
  if (
    electrolyzerCapacityMw !== undefined &&
    capacityFactorPct !== undefined &&
    specificEnergyKwhPerKg !== undefined &&
    annualH2ProductionMt !== undefined
  ) {
    if (electrolyzerCapacityMw <= 0 || capacityFactorPct <= 0 || specificEnergyKwhPerKg <= 0) {
      checks.push({
        id: "H2-01A",
        kind: "H2_PHYSICS_ELECTROLYZER",
        category: "Electrolyzer Physics & Mass Balance",
        title: "Annual H2 Production (MT) = MW × CF% × 8,760 / SEC (kWh/kg)",
        status: "FAIL",
        expectedValue: undefined,
        actualValue: annualH2ProductionMt,
        unit: "MT",
        detail: `Invalid non-positive electrolyzer parameter (MW=${electrolyzerCapacityMw}, CF=${capacityFactorPct}%, SEC=${specificEnergyKwhPerKg} kWh/kg).`,
        refs: [m.annualH2ProductionMt!.ref, m.electrolyzerCapacityMw!.ref, m.capacityFactorPct!.ref, m.specificEnergyKwhPerKg!.ref],
      });
    } else {
      const calcMt = (electrolyzerCapacityMw * (capacityFactorPct / 100) * 8760) / specificEnergyKwhPerKg;
      const diff = Math.abs(annualH2ProductionMt - calcMt);
      const tol = Math.max(5, calcMt * 0.015); // 1.5% tolerance for leap-year (8,784h) / degradation rounding
      const pass = diff <= tol;
      checks.push({
        id: "H2-01A",
        kind: "H2_PHYSICS_ELECTROLYZER",
        category: "Electrolyzer Physics & Mass Balance",
        title: "Annual H2 Production (MT/yr) = Electrolyzer MW × CF% × 8,760 / SEC (kWh/kg)",
        status: pass ? "PASS" : "FAIL",
        expectedValue: calcMt,
        actualValue: annualH2ProductionMt,
        unit: "MT",
        detail: pass
          ? `Reported H2 output (${Math.round(annualH2ProductionMt).toLocaleString("en-US")} MT/yr) reconciles cleanly to ${electrolyzerCapacityMw} MW × ${capacityFactorPct.toFixed(1)}% × 8,760 / ${specificEnergyKwhPerKg} kWh/kg = ${Math.round(calcMt).toLocaleString("en-US")} MT/yr.`
          : `Electrolyzer mass-balance break: reported ${Math.round(annualH2ProductionMt).toLocaleString("en-US")} MT/yr vs physical output ${Math.round(calcMt).toLocaleString("en-US")} MT/yr (Δ=${Math.round(diff).toLocaleString("en-US")} MT).`,
        refs: [m.annualH2ProductionMt!.ref, m.electrolyzerCapacityMw!.ref, m.capacityFactorPct!.ref, m.specificEnergyKwhPerKg!.ref],
      });
    }
  }

  if (specificEnergyKwhPerKg !== undefined && specificEnergyKwhPerKg > 0) {
    const hardCap = Math.max(65.0, maxSec);
    // Physical lower bound: HHV of H2 is 39.4 kWh/kg (thermodynamic impossibility below 39.4!)
    const isImpossible = specificEnergyKwhPerKg < 39.4;
    const status: "PASS" | "WARN" | "FAIL" =
      isImpossible || specificEnergyKwhPerKg > hardCap ? "FAIL" : specificEnergyKwhPerKg > maxSec ? "WARN" : "PASS";
    checks.push({
      id: "H2-01B",
      kind: "H2_PHYSICS_ELECTROLYZER",
      category: "Electrolyzer Physics & Mass Balance",
      title: `Electrolyzer Specific Energy Consumption (39.4–${maxSec.toFixed(1)} kWh/kg / Breach > ${hardCap.toFixed(1)} kWh/kg)`,
      status,
      expectedValue: maxSec,
      actualValue: specificEnergyKwhPerKg,
      unit: "KWH_KG",
      detail: isImpossible
        ? `CRITICAL: Claimed SEC (${specificEnergyKwhPerKg.toFixed(1)} kWh/kg) violates First-Law HHV thermodynamic floor (39.4 kWh/kg H2)!`
        : status === "PASS"
          ? `Electrolyzer SEC (${specificEnergyKwhPerKg.toFixed(1)} kWh/kg) meets bankable PEM/Alkaline OEM efficiency (<= ${maxSec.toFixed(1)} kWh/kg).`
          : status === "WARN"
            ? `Electrolyzer SEC (${specificEnergyKwhPerKg.toFixed(1)} kWh/kg) exceeds ${maxSec.toFixed(1)} kWh/kg benchmark (elevated power OpEx).`
            : `CRITICAL: Electrolyzer SEC (${specificEnergyKwhPerKg.toFixed(1)} kWh/kg) breaches ${hardCap.toFixed(1)} kWh/kg efficiency floor.`,
      refs: [m.specificEnergyKwhPerKg!.ref],
    });
  }

  // ── 2. CapEx Stack & Funding Sources Bridge ──
  const capexParts = [electrolyzerCapex, powerInterconnectCapex, bopSynthesisCapex].filter((x): x is number => x !== undefined);
  if (totalProjectCapex !== undefined && capexParts.length >= 2) {
    const sumCapex = capexParts.reduce((a, b) => a + b, 0);
    const diff = Math.abs(totalProjectCapex - sumCapex);
    const tol = Math.max(mat, Math.abs(totalProjectCapex) * 0.0005);
    const pass = diff <= tol;
    const refs: CleanHydrogenCellRef[] = [m.totalProjectCapex!.ref];
    if (m.electrolyzerCapex) refs.push(m.electrolyzerCapex.ref);
    if (m.powerInterconnectCapex) refs.push(m.powerInterconnectCapex.ref);
    if (m.bopSynthesisCapex) refs.push(m.bopSynthesisCapex.ref);
    checks.push({
      id: "H2-02A",
      kind: "H2_CAPEX_FUNDING",
      category: "CapEx Stack & Project Funding Bridge",
      title: "Total Project CapEx = Electrolyzer/Capture + Power Interconnect + BoP/Synthesis",
      status: pass ? "PASS" : "FAIL",
      expectedValue: sumCapex,
      actualValue: totalProjectCapex,
      unit: "MONEY",
      detail: pass
        ? `Total Project CapEx (${formatMoney(totalProjectCapex, ccy)}) ties cleanly to component stack (${formatMoney(sumCapex, ccy)}).`
        : `CapEx stack break: reported ${formatMoney(totalProjectCapex, ccy)} vs sum of components ${formatMoney(sumCapex, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs,
    });
  }

  // RT181-01: Internal Funding Sources stack tie (Debt + Tax Equity/Grants + Sponsor Equity = Total Funding Sources) even when CapEx is absent or ties!
  const fundParts = [projectDebtDrawn, taxEquityGrants, sponsorEquity].filter((x): x is number => x !== undefined);
  const sumFundParts = fundParts.reduce((a, b) => a + b, 0);
  if (totalFundingSources !== undefined && fundParts.length >= 2) {
    const diffF = Math.abs(totalFundingSources - sumFundParts);
    const tolF = Math.max(mat, Math.abs(totalFundingSources) * 0.0005);
    const passF = diffF <= tolF;
    const refsF: CleanHydrogenCellRef[] = [m.totalFundingSources!.ref];
    if (m.projectDebtDrawn) refsF.push(m.projectDebtDrawn.ref);
    if (m.taxEquityGrants) refsF.push(m.taxEquityGrants.ref);
    if (m.sponsorEquity) refsF.push(m.sponsorEquity.ref);
    checks.push({
      id: "H2-02C",
      kind: "H2_CAPEX_FUNDING",
      category: "CapEx Stack & Project Funding Bridge",
      title: "Total Funding Sources = Project Debt + Tax Equity/Grants + Sponsor Equity",
      status: passF ? "PASS" : "FAIL",
      expectedValue: sumFundParts,
      actualValue: totalFundingSources,
      unit: "MONEY",
      detail: passF
        ? `Reported Total Funding (${formatMoney(totalFundingSources, ccy)}) ties cleanly to Debt + Tax Equity/Grants + Sponsor Equity (${formatMoney(sumFundParts, ccy)}).`
        : `Hidden funding-stack break: Total Funding ${formatMoney(totalFundingSources, ccy)} vs sum of Debt/TaxEquity/Sponsor components ${formatMoney(sumFundParts, ccy)} (Δ=${formatMoney(diffF, ccy)}).`,
      refs: refsF,
    });
  }
  if (totalProjectCapex !== undefined && (totalFundingSources !== undefined || fundParts.length >= 2)) {
    const effFunding = totalFundingSources ?? sumFundParts;
    const diff = Math.abs(effFunding - totalProjectCapex);
    const tol = Math.max(mat, Math.abs(totalProjectCapex) * 0.0005);
    const pass = diff <= tol;
    const refs: CleanHydrogenCellRef[] = [m.totalProjectCapex!.ref];
    if (m.totalFundingSources) refs.push(m.totalFundingSources.ref);
    if (m.projectDebtDrawn) refs.push(m.projectDebtDrawn.ref);
    if (m.taxEquityGrants) refs.push(m.taxEquityGrants.ref);
    if (m.sponsorEquity) refs.push(m.sponsorEquity.ref);
    checks.push({
      id: "H2-02B",
      kind: "H2_CAPEX_FUNDING",
      category: "CapEx Stack & Project Funding Bridge",
      title: "Project Funding Sources (Debt + Tax Equity/Grants + Sponsor Equity) = Total CapEx",
      status: pass ? "PASS" : "FAIL",
      expectedValue: totalProjectCapex,
      actualValue: effFunding,
      unit: "MONEY",
      detail: pass
        ? `Total project funding (${formatMoney(effFunding, ccy)}) fully covers Total Project CapEx (${formatMoney(totalProjectCapex, ccy)}).`
        : `Sources & Uses funding gap: Funding ${formatMoney(effFunding, ccy)} vs CapEx ${formatMoney(totalProjectCapex, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs,
    });
  }

  // ── 3. Carbon Intensity & Statutory IRA §45V / §45Q Tax-Credit Proofs ──
  const sym = CURRENCY_SYMBOLS[ccy] ?? `${ccy} `;
  const isUsdModel = ccy === "USD";
  const is45vExplicitUsd = Boolean(m.sec45vRatePerKg?.ref.label && /\$|\bUSD\b/i.test(m.sec45vRatePerKg.ref.label));
  const is45qExplicitUsd = Boolean(m.sec45qRatePerMt?.ref.label && /\$|\bUSD\b/i.test(m.sec45qRatePerMt.ref.label));
  const isDacProject = /\b(?:direct\s+air\s+capture|\bdac\b)\b/i.test(`${parsed.sourceName} ${parsed.allText ?? ""}`);
  const isEorUtilization = /\b(?:eor|enhanced\s+oil\s+recovery|co2\s+utilization)\b/i.test(`${parsed.sourceName} ${parsed.allText ?? ""}`);

  // RT181-02: IRA §45V(d)(2) anti-stacking check — cannot claim both §45V and §45Q on the same facility!
  if (sec45vRatePerKg !== undefined && sec45vRatePerKg > 0 && sec45qRatePerMt !== undefined && sec45qRatePerMt > 0) {
    checks.push({
      id: "H2-03D",
      kind: "H2_CARBON_45V_45Q",
      category: "Carbon Intensity & IRA §45V / §45Q Qualification",
      title: "IRA §45V(d)(2) Anti-Stacking Rule (Cannot Claim §45V and §45Q on Same Facility)",
      status: "FAIL",
      expectedValue: 1,
      actualValue: 2,
      unit: "COUNT",
      detail: `CRITICAL: Model claims BOTH §45V (${sym}${sec45vRatePerKg.toFixed(2)}/kg) AND §45Q (${sym}${sec45qRatePerMt.toFixed(2)}/MT); 26 U.S.C. §45V(d)(2) prohibits stacking §45V and §45Q on the same facility.`,
      refs: [m.sec45vRatePerKg!.ref, m.sec45qRatePerMt!.ref],
    });
  }

  if (carbonIntensityKgCo2PerKg !== undefined) {
    const statutoryMax = computeStatutory45vMaxRate(carbonIntensityKgCo2PerKg);
    const tierName =
      carbonIntensityKgCo2PerKg < 0
        ? "Invalid (< 0)"
        : carbonIntensityKgCo2PerKg < 0.45
          ? "Tier-1 ($3.00/kg max with PWA)"
          : carbonIntensityKgCo2PerKg < 1.5
            ? "Tier-2 ($1.00/kg max with PWA)"
            : carbonIntensityKgCo2PerKg < 2.5
              ? "Tier-3 ($0.75/kg max with PWA)"
              : carbonIntensityKgCo2PerKg <= 4.0
                ? "Tier-4 ($0.60/kg max with PWA)"
                : "Disqualified ($0.00/kg)";
    // RT181-03: Strict `< 0.45` statutory boundary for Tier-1 AND negative CI must FAIL (never PASS as Tier-1)!
    const exceedsMaxCi = maxCi === 0.45 ? carbonIntensityKgCo2PerKg >= 0.45 : carbonIntensityKgCo2PerKg > maxCi;
    const status: "PASS" | "WARN" | "FAIL" =
      carbonIntensityKgCo2PerKg < 0 || carbonIntensityKgCo2PerKg > 4.0 ? "FAIL" : exceedsMaxCi ? "WARN" : "PASS";
    checks.push({
      id: "H2-03",
      kind: "H2_CARBON_45V_45Q",
      category: "Carbon Intensity & IRA §45V / §45Q Qualification",
      title: `Lifecycle Carbon Intensity (< ${maxCi.toFixed(2)} kg CO2e/kg Target / Disqualified > 4.00 kg)`,
      status,
      expectedValue: maxCi,
      actualValue: carbonIntensityKgCo2PerKg,
      unit: "CI",
      detail:
        carbonIntensityKgCo2PerKg < 0
          ? `CRITICAL: Negative lifecycle carbon intensity (${carbonIntensityKgCo2PerKg.toFixed(2)} kg CO2e/kg) is invalid for IRA §45V GREET scoring.`
          : status === "PASS"
            ? `Lifecycle CI (${carbonIntensityKgCo2PerKg.toFixed(2)} kg CO2e/kg H2) qualifies under IRA §45V ${tierName}.`
            : status === "WARN"
              ? `Lifecycle CI (${carbonIntensityKgCo2PerKg.toFixed(2)} kg CO2e/kg H2) falls in ${tierName} (statutory cap $${statutoryMax.toFixed(2)}/kg).`
              : `CRITICAL: Lifecycle CI (${carbonIntensityKgCo2PerKg.toFixed(2)} kg CO2e/kg H2) exceeds 4.00 kg statutory IRA §45V ceiling ($0.00/kg).`,
      refs: [m.carbonIntensityKgCo2PerKg!.ref],
    });

    if (sec45vRatePerKg !== undefined) {
      // RT181-05: Only compare directly against USD statutory §45V cap when model is USD or row explicitly specifies USD/$; otherwise emit warning!
      if (isUsdModel || is45vExplicitUsd) {
        const pass = sec45vRatePerKg <= statutoryMax + 0.01;
        checks.push({
          id: "H2-03A",
          kind: "H2_CARBON_45V_45Q",
          category: "Carbon Intensity & IRA §45V / §45Q Qualification",
          title: "Claimed IRA §45V PTC Rate ($/kg) Does Not Exceed Statutory CI Tier Cap (Assumes PWA 5×)",
          status: pass ? "PASS" : "FAIL",
          expectedValue: statutoryMax,
          actualValue: sec45vRatePerKg,
          unit: "PER_KG",
          detail: pass
            ? `Modeled §45V PTC rate ($${sec45vRatePerKg.toFixed(2)}/kg) complies with statutory ${tierName} cap ($${statutoryMax.toFixed(2)}/kg at CI=${carbonIntensityKgCo2PerKg.toFixed(2)}; base rate without PWA is 20%).`
            : `CRITICAL: Overstated §45V PTC — model claims $${sec45vRatePerKg.toFixed(2)}/kg but statutory cap at CI=${carbonIntensityKgCo2PerKg.toFixed(2)} kg CO2e/kg is $${statutoryMax.toFixed(2)}/kg!`,
          refs: [m.sec45vRatePerKg!.ref, m.carbonIntensityKgCo2PerKg!.ref],
        });
      } else {
        warnings.push(
          `Skipped USD statutory IRA §45V rate cap comparison on ${ccy} workbook (modeled rate ${sym}${sec45vRatePerKg.toFixed(2)}/kg; convert to USD or label row '$/kg' to enforce 26 U.S.C. §45V caps).`,
        );
      }
    }
  }

  // RT181-02: Statutory IRA §45Q Carbon-Capture Credit Rate Cap ($180/MT DAC sequestration, $130/MT DAC utilization, $85/MT point-source sequestration, $60/MT EOR/utilization)!
  if (sec45qRatePerMt !== undefined) {
    if (isUsdModel || is45qExplicitUsd) {
      const statutory45qCap = isDacProject ? (isEorUtilization ? 130 : 180) : isEorUtilization ? 60 : 85;
      const pass45q = sec45qRatePerMt <= statutory45qCap + 0.01;
      checks.push({
        id: "H2-03C",
        kind: "H2_CARBON_45V_45Q",
        category: "Carbon Intensity & IRA §45V / §45Q Qualification",
        title: `Claimed IRA §45Q Credit Rate (<= $${statutory45qCap}/MT ${isDacProject ? "DAC" : "Point-Source"} Statutory Cap)`,
        status: pass45q ? "PASS" : "FAIL",
        expectedValue: statutory45qCap,
        actualValue: sec45qRatePerMt,
        unit: "COUNT",
        detail: pass45q
          ? `Modeled §45Q credit ($${sec45qRatePerMt.toFixed(2)}/MT) complies with statutory IRA §45Q ${isDacProject ? "DAC" : "point-source"} ceiling ($${statutory45qCap}/MT).`
          : `CRITICAL: Overstated §45Q credit — model claims $${sec45qRatePerMt.toFixed(2)}/MT vs statutory ${isDacProject ? "DAC" : "point-source"} ceiling $${statutory45qCap}/MT!`,
        refs: [m.sec45qRatePerMt!.ref],
      });
    } else {
      warnings.push(`Skipped USD statutory IRA §45Q rate cap on ${ccy} workbook (modeled ${sym}${sec45qRatePerMt.toFixed(2)}/MT).`);
    }
  }

  if (annualTaxCreditRevenue !== undefined) {
    if (annualH2ProductionMt !== undefined && sec45vRatePerKg !== undefined && !(annualCo2CapturedMt !== undefined && sec45qRatePerMt !== undefined)) {
      const calc45v = annualH2ProductionMt * 1000 * sec45vRatePerKg;
      const diff = Math.abs(annualTaxCreditRevenue - calc45v);
      const tol = Math.max(mat, Math.abs(calc45v) * 0.005);
      const pass = diff <= tol;
      const rateSym = is45vExplicitUsd ? "$" : sym;
      checks.push({
        id: "H2-03B",
        kind: "H2_CARBON_45V_45Q",
        category: "Carbon Intensity & IRA §45V / §45Q Qualification",
        title: `Annual §45V Tax-Credit Proceeds = Annual H2 Output (kg) × §45V Rate (${rateSym}/kg)`,
        status: pass ? "PASS" : "FAIL",
        expectedValue: calc45v,
        actualValue: annualTaxCreditRevenue,
        unit: "MONEY",
        detail: pass
          ? `Annual §45V proceeds (${formatMoney(annualTaxCreditRevenue, ccy)}) tie cleanly to ${Math.round(annualH2ProductionMt).toLocaleString("en-US")} MT × 1,000 × ${rateSym}${sec45vRatePerKg.toFixed(2)}/kg = ${formatMoney(calc45v, ccy)}.`
          : `§45V proceeds break: reported ${formatMoney(annualTaxCreditRevenue, ccy)} vs calculated ${formatMoney(calc45v, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
        refs: [m.annualTaxCreditRevenue!.ref, m.annualH2ProductionMt!.ref, m.sec45vRatePerKg!.ref],
      });
    } else if (annualCo2CapturedMt !== undefined && sec45qRatePerMt !== undefined) {
      const calc45q = annualCo2CapturedMt * sec45qRatePerMt;
      const diff = Math.abs(annualTaxCreditRevenue - calc45q);
      const tol = Math.max(mat, Math.abs(calc45q) * 0.005);
      const pass = diff <= tol;
      const rateSym = is45qExplicitUsd ? "$" : sym;
      checks.push({
        id: "H2-03B",
        kind: "H2_CARBON_45V_45Q",
        category: "Carbon Intensity & IRA §45V / §45Q Qualification",
        title: `Annual §45Q Carbon-Capture Proceeds = Annual CO2 Sequestered (MT) × §45Q Rate (${rateSym}/MT)`,
        status: pass ? "PASS" : "FAIL",
        expectedValue: calc45q,
        actualValue: annualTaxCreditRevenue,
        unit: "MONEY",
        detail: pass
          ? `Annual §45Q proceeds (${formatMoney(annualTaxCreditRevenue, ccy)}) tie cleanly to ${Math.round(annualCo2CapturedMt).toLocaleString("en-US")} MT × ${rateSym}${sec45qRatePerMt.toFixed(2)}/MT = ${formatMoney(calc45q, ccy)}.`
          : `§45Q proceeds break: reported ${formatMoney(annualTaxCreditRevenue, ccy)} vs calculated ${formatMoney(calc45q, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
        refs: [m.annualTaxCreditRevenue!.ref, m.annualCo2CapturedMt!.ref, m.sec45qRatePerMt!.ref],
      });
    }
  }

  // ── 4. Unit Economics (LCOH vs Offtake Price + Statutory §45V Credit) ──
  let unitMarginPerKg: number | undefined;
  if (lcohPerKg !== undefined && offtakePricePerKg !== undefined) {
    const eff45v =
      sec45vRatePerKg !== undefined
        ? carbonIntensityKgCo2PerKg !== undefined && (isUsdModel || is45vExplicitUsd)
          ? Math.min(sec45vRatePerKg, computeStatutory45vMaxRate(carbonIntensityKgCo2PerKg))
          : sec45vRatePerKg
        : 0;
    unitMarginPerKg = offtakePricePerKg + eff45v - lcohPerKg;
    // RT181-05: Use currency-agnostic 10% of LCOH (or $0.50/kg for USD) for thin-margin watch threshold and project currency symbol `sym`!
    const marginWatchFloor = isUsdModel ? 0.5 : Math.max(0.01, lcohPerKg * 0.1);
    const status: "PASS" | "WARN" | "FAIL" =
      unitMarginPerKg < 0 ? "FAIL" : unitMarginPerKg < marginWatchFloor ? "WARN" : "PASS";
    const refs: CleanHydrogenCellRef[] = [m.lcohPerKg!.ref, m.offtakePricePerKg!.ref];
    if (m.sec45vRatePerKg) refs.push(m.sec45vRatePerKg.ref);
    checks.push({
      id: "H2-04",
      kind: "H2_UNIT_ECONOMICS",
      category: "Clean-Molecule Unit Economics (LCOH vs Offtake)",
      title: `All-In Unit Margin (Offtake Price + Eligible Credit − LCOH >= ${sym}${marginWatchFloor.toFixed(2)}/kg / Underwater < ${sym}0.00/kg)`,
      status,
      expectedValue: marginWatchFloor,
      actualValue: unitMarginPerKg,
      unit: "PER_KG",
      detail:
        status === "PASS"
          ? `Net unit margin (${sym}${unitMarginPerKg.toFixed(2)}/kg = Offtake ${sym}${offtakePricePerKg.toFixed(2)} + Credit ${sym}${eff45v.toFixed(2)} − LCOH ${sym}${lcohPerKg.toFixed(2)}) supports bankable cash flow.`
          : status === "WARN"
            ? `Thin unit margin (${sym}${unitMarginPerKg.toFixed(2)}/kg < ${sym}${marginWatchFloor.toFixed(2)}/kg target) leaves limited buffer for power-price volatility.`
            : `CRITICAL: Negative unit margin (${sym}${unitMarginPerKg.toFixed(2)}/kg) — LCOH (${sym}${lcohPerKg.toFixed(2)}/kg) exceeds Offtake + Eligible Credit (${sym}${(offtakePricePerKg + eff45v).toFixed(2)}/kg).`,
      refs,
    });
  }

  // ── 5. Offtake Floor, WALT & Project-Debt DSCR ──
  if (contractedOfftakePct !== undefined) {
    const hardFloor = Math.min(50.0, minOfftakePct);
    const status: "PASS" | "WARN" | "FAIL" =
      contractedOfftakePct < hardFloor || contractedOfftakePct > 100.5 ? "FAIL" : contractedOfftakePct < minOfftakePct ? "WARN" : "PASS";
    checks.push({
      id: "H2-05",
      kind: "H2_OFFTAKE_DSCR",
      category: "Take-or-Pay Offtake & Project DSCR",
      title: `Contracted Take-or-Pay Offtake Share (>= ${minOfftakePct.toFixed(1)}% / Merchant Breach < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minOfftakePct,
      actualValue: contractedOfftakePct,
      unit: "PCT",
      detail:
        contractedOfftakePct > 100.5
          ? `CRITICAL: Contracted offtake share (${contractedOfftakePct.toFixed(2)}%) exceeds 100% of nameplate output.`
          : status === "PASS"
            ? `Contracted take-or-pay offtake (${contractedOfftakePct.toFixed(2)}%) satisfies non-recourse lender floor (>= ${minOfftakePct.toFixed(1)}%).`
            : status === "WARN"
              ? `Contracted offtake (${contractedOfftakePct.toFixed(2)}%) is below ${minOfftakePct.toFixed(1)}% institutional project-finance standard.`
              : `CRITICAL: Uncontracted merchant exposure breaches hard ${hardFloor.toFixed(1)}% floor (contracted=${contractedOfftakePct.toFixed(2)}%).`,
      refs: [m.contractedOfftakePct!.ref],
    });
  }

  if (offtakeWaltYears !== undefined) {
    const hardFloor = Math.min(5.0, minWalt);
    const status: "PASS" | "WARN" | "FAIL" =
      offtakeWaltYears < hardFloor ? "FAIL" : offtakeWaltYears < minWalt ? "WARN" : "PASS";
    checks.push({
      id: "H2-05B",
      kind: "H2_OFFTAKE_DSCR",
      category: "Take-or-Pay Offtake & Project DSCR",
      title: `Contracted Offtake WALT (>= ${minWalt.toFixed(1)} yrs / Debt Tail Cliff < ${hardFloor.toFixed(1)} yrs)`,
      status,
      expectedValue: minWalt,
      actualValue: offtakeWaltYears,
      unit: "YEARS",
      detail:
        status === "PASS"
          ? `Offtake WALT (${offtakeWaltYears.toFixed(2)} yrs) matches long-dated project debt / DOE LPO tenor (>= ${minWalt.toFixed(1)} yrs).`
          : status === "WARN"
            ? `Offtake WALT (${offtakeWaltYears.toFixed(2)} yrs) creates merchant tail risk below ${minWalt.toFixed(1)} yrs.`
            : `CRITICAL: Offtake WALT (${offtakeWaltYears.toFixed(2)} yrs) breaches hard ${hardFloor.toFixed(1)}-yr minimum tenor.`,
      refs: [m.offtakeWaltYears!.ref],
    });
  }

  let effDscr = reportedDscr;
  let invalidDebtService = false;
  if (projectCfads !== undefined && annualDebtService !== undefined) {
    if (annualDebtService <= 0) {
      invalidDebtService = true;
      effDscr = undefined;
      checks.push({
        id: "H2-06A",
        kind: "H2_OFFTAKE_DSCR",
        category: "Take-or-Pay Offtake & Project DSCR",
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
        const pass = diff <= 0.03;
        checks.push({
          id: "H2-06A",
          kind: "H2_OFFTAKE_DSCR",
          category: "Take-or-Pay Offtake & Project DSCR",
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
    const refs: CleanHydrogenCellRef[] = [];
    if (m.projectDscrX) refs.push(m.projectDscrX.ref);
    if (m.projectCfads) refs.push(m.projectCfads.ref);
    if (m.annualDebtService) refs.push(m.annualDebtService.ref);
    checks.push({
      id: "H2-06",
      kind: "H2_OFFTAKE_DSCR",
      category: "Take-or-Pay Offtake & Project DSCR",
      title: `Project-Debt DSCR Covenant (>= ${minDscr.toFixed(2)}x / Hard Default Breach < ${hardFloor.toFixed(2)}x)`,
      status,
      expectedValue: minDscr,
      actualValue: effDscr,
      unit: "MULTIPLE",
      detail:
        status === "PASS"
          ? `Project DSCR (${effDscr.toFixed(2)}x) clears non-recourse project-finance covenant (>= ${minDscr.toFixed(2)}x).`
          : status === "WARN"
            ? `Project DSCR (${effDscr.toFixed(2)}x) is below ${minDscr.toFixed(2)}x distribution lock-up target.`
            : `CRITICAL: Project DSCR (${effDscr.toFixed(2)}x) breaches hard ${hardFloor.toFixed(2)}x default floor.`,
      refs,
    });
  }

  // ── 6. Offtaker Schedule Tie & Single-Offtaker Concentration ──
  const preferredTblIdx =
    parsed.offtakerTableIndices && parsed.offtakerTableIndices.size > 0
      ? [...parsed.offtakerTableIndices][0]!
      : parsed.offtakers.length > 0
        ? (parsed.offtakers[0]!.tableIdx ?? 0)
        : 0;
  const primaryOfftakers = parsed.offtakers.filter((o) => (o.tableIdx ?? 0) === preferredTblIdx);

  let scheduleSumVolumeMt: number | undefined;
  let scheduleSumRevenue: number | undefined;
  let maxOfftakerSharePct: number | undefined;

  // RT181-04: Support BOTH H2 output AND CCS annualCo2CapturedMt for offtaker reconciliation, share denominator & single-row bare-1 disambiguation!
  const primaryOutputMt = annualH2ProductionMt ?? annualCo2CapturedMt;
  const primaryOutputRef = m.annualH2ProductionMt?.ref ?? m.annualCo2CapturedMt?.ref;
  const primaryOutputLabel = annualH2ProductionMt !== undefined ? "H2" : "CO2";

  for (const o of primaryOfftakers) {
    if (o._singleBareOneShare) {
      if (o.annualVolumeMt !== undefined && primaryOutputMt !== undefined && primaryOutputMt > 0) {
        if (o.annualVolumeMt / primaryOutputMt < 0.2) o.portfolioSharePct = 1.0;
      }
      delete o._singleBareOneShare;
    }
  }

  if (primaryOfftakers.length > 0) {
    const volVals = primaryOfftakers.map((o) => o.annualVolumeMt).filter((v): v is number => v !== undefined);
    const revVals = primaryOfftakers.map((o) => o.annualRevenue).filter((v): v is number => v !== undefined);
    if (volVals.length > 0) {
      scheduleSumVolumeMt = volVals.reduce((a, b) => a + b, 0);
      if (primaryOutputMt !== undefined && primaryOutputMt > 0 && primaryOutputRef) {
        const expectedContractedMt =
          contractedOfftakePct !== undefined ? primaryOutputMt * (contractedOfftakePct / 100) : primaryOutputMt;
        if (scheduleSumVolumeMt > primaryOutputMt * 1.01) {
          checks.push({
            id: "H2-07A",
            kind: "H2_OFFTAKER_SCHEDULE",
            category: "Offtaker Schedule & Counterparty Concentration",
            title: `Offtaker Contracted Volume Does Not Exceed Annual Nameplate ${primaryOutputLabel} Output`,
            status: "FAIL",
            expectedValue: primaryOutputMt,
            actualValue: scheduleSumVolumeMt,
            unit: "MT",
            detail: `Over-committed offtake: schedule sum ${Math.round(scheduleSumVolumeMt).toLocaleString("en-US")} MT/yr exceeds annual ${primaryOutputLabel} output ${Math.round(primaryOutputMt).toLocaleString("en-US")} MT/yr!`,
            refs: [primaryOutputRef, ...primaryOfftakers.slice(0, 6).flatMap((o) => o.refs.slice(0, 1))],
          });
        } else if (primaryOfftakers.length >= 2) {
          const diff = Math.abs(scheduleSumVolumeMt - expectedContractedMt);
          const tol = Math.max(10, expectedContractedMt * 0.02);
          const pass = diff <= tol;
          checks.push({
            id: "H2-07A",
            kind: "H2_OFFTAKER_SCHEDULE",
            category: "Offtaker Schedule & Counterparty Concentration",
            title: `Offtaker Schedule Volume Reconciles to Contracted Annual ${primaryOutputLabel} Output`,
            status: pass ? "PASS" : "FAIL",
            expectedValue: expectedContractedMt,
            actualValue: scheduleSumVolumeMt,
            unit: "MT",
            detail: pass
              ? `Sum of ${primaryOfftakers.length} offtaker volumes (${Math.round(scheduleSumVolumeMt).toLocaleString("en-US")} MT/yr) ties cleanly to contracted ${primaryOutputLabel} output (${Math.round(expectedContractedMt).toLocaleString("en-US")} MT/yr).`
              : `Offtaker volume break: schedule sum ${Math.round(scheduleSumVolumeMt).toLocaleString("en-US")} MT/yr vs contracted ${primaryOutputLabel} target ${Math.round(expectedContractedMt).toLocaleString("en-US")} MT/yr (Δ=${Math.round(diff).toLocaleString("en-US")} MT).`,
            refs: [primaryOutputRef, ...primaryOfftakers.slice(0, 6).flatMap((o) => o.refs.slice(0, 1))],
          });
        }
      }
    }
    if (revVals.length > 0) scheduleSumRevenue = revVals.reduce((a, b) => a + b, 0);

    const explicitShares = primaryOfftakers.map((o) => o.portfolioSharePct).filter((v): v is number => v !== undefined);
    if (explicitShares.length > 0) {
      const shareSum = explicitShares.reduce((a, b) => a + b, 0);
      const posShareSum = explicitShares.reduce((a, b) => a + Math.max(0, b), 0);
      if (shareSum > 100.5 || posShareSum > 100.5) {
        checks.push({
          id: "H2-07C",
          kind: "H2_OFFTAKER_SCHEDULE",
          category: "Offtaker Schedule & Counterparty Concentration",
          title: "Offtaker Allocation Share Sum <= 100.0%",
          status: "FAIL",
          expectedValue: 100,
          actualValue: Math.max(shareSum, posShareSum),
          unit: "PCT",
          detail: `Offtaker allocation shares sum to ${Math.max(shareSum, posShareSum).toFixed(2)}% (> 100.5%).`,
          refs: primaryOfftakers.slice(0, 6).flatMap((o) => o.refs.slice(0, 1)),
        });
      }
    }

    const volDenom =
      primaryOutputMt !== undefined && primaryOutputMt > 0
        ? Math.max(primaryOutputMt, scheduleSumVolumeMt ?? 0)
        : scheduleSumVolumeMt ?? 0;
    const revDenom = scheduleSumRevenue ?? 0;

    const byGrp = new Map<string, { displayName: string; effShare: number; hasShare: boolean; refs: CleanHydrogenCellRef[] }>();
    let missingCnt = 0;
    for (const o of primaryOfftakers) {
      if (!o.counterpartyGroup || isPlaceholderName(o.counterpartyGroup)) {
        missingCnt++;
        continue;
      }
      if (isAggregateBucket(o.counterpartyGroup)) continue;
      const key = o.counterpartyGroup.toLowerCase();
      const entry = byGrp.get(key) ?? { displayName: o.counterpartyGroup, effShare: 0, hasShare: false, refs: [] };
      const rowShare =
        o.portfolioSharePct !== undefined
          ? o.portfolioSharePct
          : volDenom > 0 && o.annualVolumeMt !== undefined && o.annualVolumeMt > 0
            ? (o.annualVolumeMt / volDenom) * 100
            : revDenom > 0 && o.annualRevenue !== undefined && o.annualRevenue > 0
              ? (o.annualRevenue / revDenom) * 100
              : undefined;
      if (rowShare !== undefined) {
        entry.effShare += rowShare;
        entry.hasShare = true;
      }
      entry.refs.push(...o.refs.slice(0, 1));
      byGrp.set(key, entry);
    }
    if (missingCnt > 0) {
      warnings.push(`${missingCnt} offtaker row(s) had blank/placeholder counterparty names and were excluded from concentration grouping.`);
    }

    let topName = "";
    let topShare = -1;
    let topRefs: CleanHydrogenCellRef[] = [];
    for (const [, agg] of byGrp.entries()) {
      if (agg.hasShare && agg.effShare > topShare) {
        topShare = agg.effShare;
        topName = agg.displayName;
        topRefs = agg.refs;
      }
    }

    if (topShare >= 0) {
      maxOfftakerSharePct = topShare;
      const hardCap = Math.max(65.0, maxOfftaker);
      const status: "PASS" | "WARN" | "FAIL" =
        topShare > hardCap ? "FAIL" : topShare > maxOfftaker ? "WARN" : "PASS";
      checks.push({
        id: "H2-07B",
        kind: "H2_OFFTAKER_SCHEDULE",
        category: "Offtaker Schedule & Counterparty Concentration",
        title: `Single-Offtaker Concentration (<= ${maxOfftaker.toFixed(1)}% / Hard Breach > ${hardCap.toFixed(1)}%)`,
        status,
        expectedValue: maxOfftaker,
        actualValue: topShare,
        unit: "PCT",
        detail:
          status === "PASS"
            ? `Top offtaker (${topName}) represents ${topShare.toFixed(2)}% of volume (<= ${maxOfftaker.toFixed(1)}% cap).`
            : status === "WARN"
              ? `Top offtaker (${topName}) concentration (${topShare.toFixed(2)}%) exceeds ${maxOfftaker.toFixed(1)}% diversification target.`
              : `CRITICAL: Single-offtaker concentration in ${topName} (${topShare.toFixed(2)}%) breaches hard ${hardCap.toFixed(1)}% counterparty ceiling.`,
        refs: topRefs.slice(0, 6),
      });
    }
  }

  // ── 7. Compute Integrity Score & Grade ──
  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CleanHydrogenReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let hydrogenScore = 0;
  let hydrogenGrade: CleanHydrogenMetrics["hydrogenGrade"] = "N/A";
  if (checks.length > 0) {
    let rawScore = Math.max(0, 100 - failCount * 22 - warningCount * 7);
    if (failCount > 0) rawScore = Math.min(rawScore, 69);
    if (parsed.formulaErrors.length > 0) rawScore = Math.min(rawScore, 40);
    hydrogenScore = Math.round(rawScore);
    hydrogenGrade =
      hydrogenScore >= 95
        ? "A+"
        : hydrogenScore >= 85
          ? "A"
          : hydrogenScore >= 75
            ? "B"
            : hydrogenScore >= 60
              ? "C"
              : hydrogenScore >= 45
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
      electrolyzerCapacityMw,
      capacityFactorPct,
      specificEnergyKwhPerKg,
      annualH2ProductionMt,
      annualCo2CapturedMt,
      electrolyzerCapex,
      powerInterconnectCapex,
      bopSynthesisCapex,
      totalProjectCapex,
      projectDebtDrawn,
      taxEquityGrants,
      sponsorEquity,
      totalFundingSources,
      carbonIntensityKgCo2PerKg,
      sec45vRatePerKg,
      sec45qRatePerMt,
      annualTaxCreditRevenue,
      lcohPerKg,
      offtakePricePerKg,
      unitMarginPerKg,
      contractedOfftakePct,
      offtakeWaltYears,
      projectCfads,
      annualDebtService,
      projectDscrX: effDscr,
      offtakerCount: primaryOfftakers.length,
      scheduleSumVolumeMt,
      scheduleSumRevenue,
      maxOfftakerSharePct,
      hydrogenScore,
      hydrogenGrade,
    },
    offtakers: parsed.offtakers,
    checks,
    warnings,
  };
}

export function renderCleanHydrogenMarkdown(
  report: CleanHydrogenReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const sym = CURRENCY_SYMBOLS[ccy] ?? `${ccy} `;
  const lines: string[] = [
    "# Crossfoot Institutional Green-Hydrogen, Clean-Ammonia & Carbon-Capture (§45V / §45Q) Audit Memo",
    "",
    `- **Engine Version:** v${escapeMd(report.version)}`,
    `- **Project / Sponsor:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period / Currency:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} (${escapeMd(ccy)})`,
    `- **Overall Verdict:** **${report.overallStatus}** — Clean-Molecule Integrity Score **${m.hydrogenScore}/100 (${m.hydrogenGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Electrolyzer, §45V/§45Q & Project-Finance Metrics (${escapeMd(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Electrolyzer MW / Capacity Factor / SEC | ${m.electrolyzerCapacityMw !== undefined ? `${m.electrolyzerCapacityMw.toLocaleString("en-US")} MW` : "—"} / ${m.capacityFactorPct !== undefined ? `${m.capacityFactorPct.toFixed(1)}%` : "—"} / ${m.specificEnergyKwhPerKg !== undefined ? `${m.specificEnergyKwhPerKg.toFixed(1)} kWh/kg` : "—"} |`,
    `| Annual H2 Output / Total Project CapEx / Funding | ${m.annualH2ProductionMt !== undefined ? `${Math.round(m.annualH2ProductionMt).toLocaleString("en-US")} MT/yr` : "—"} / ${m.totalProjectCapex !== undefined ? formatMoney(m.totalProjectCapex, ccy) : "—"} / ${m.totalFundingSources !== undefined ? formatMoney(m.totalFundingSources, ccy) : "—"} |`,
    `| Lifecycle Carbon Intensity / §45V Rate / Annual Credit Proceeds | ${m.carbonIntensityKgCo2PerKg !== undefined ? `${m.carbonIntensityKgCo2PerKg.toFixed(2)} kg CO2e/kg` : "—"} / ${m.sec45vRatePerKg !== undefined ? `${sym}${m.sec45vRatePerKg.toFixed(2)}/kg` : "—"} / ${m.annualTaxCreditRevenue !== undefined ? formatMoney(m.annualTaxCreditRevenue, ccy) : "—"} |`,
    `| LCOH / Offtake Price / Net Unit Margin | ${m.lcohPerKg !== undefined ? `${sym}${m.lcohPerKg.toFixed(2)}/kg` : "—"} / ${m.offtakePricePerKg !== undefined ? `${sym}${m.offtakePricePerKg.toFixed(2)}/kg` : "—"} / ${m.unitMarginPerKg !== undefined ? `${sym}${m.unitMarginPerKg.toFixed(2)}/kg` : "—"} |`,
    `| Contracted Offtake / Offtake WALT / Project DSCR | ${m.contractedOfftakePct !== undefined ? `${m.contractedOfftakePct.toFixed(1)}%` : "—"} / ${m.offtakeWaltYears !== undefined ? `${m.offtakeWaltYears.toFixed(1)} yrs` : "—"} / ${m.projectDscrX !== undefined ? `${m.projectDscrX.toFixed(2)}x` : "—"} |`,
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

  if (report.offtakers.length > 0) {
    lines.push(`## Take-or-Pay Offtaker Schedule (${report.offtakers.length} Rows)`, "");
    lines.push("| Offtaker | Group | Rating | Annual Volume (MT) | Annual Revenue | Share (%) | Term (Yrs) |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- |");
    for (const o of report.offtakers.slice(0, 30)) {
      lines.push(
        `| ${escapeMd(o.offtakerName)} | ${escapeMd(o.counterpartyGroup ?? "—")} | ${escapeMd(o.creditRating ?? "—")} | ${o.annualVolumeMt !== undefined ? Math.round(o.annualVolumeMt).toLocaleString("en-US") : "—"} | ${o.annualRevenue !== undefined ? escapeMd(formatMoney(o.annualRevenue, ccy)) : "—"} | ${o.portfolioSharePct !== undefined ? `${o.portfolioSharePct.toFixed(2)}%` : "—"} | ${o.contractTermYrs !== undefined ? `${o.contractTermYrs.toFixed(1)}` : "—"} |`,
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

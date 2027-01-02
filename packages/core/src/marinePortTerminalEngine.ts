/**
 * Crossfoot Institutional Intermodal Container-Port, Automated Marine-Terminal &
 * Maritime Concession Project-Finance Engine
 * (v21.6.0 — Enterprise Super-Engine #91 · 2,260 Canonical Functions!!)
 *
 * Audits institutional container-port, automated marine-terminal & deep-water maritime
 * concession project-finance models (DP World, PSA International, APM Terminals, Hutchison
 * Ports, Terminal Investment Limited [TiL], ICTSI, Port of Long Beach / Rotterdam / Antwerp /
 * Singapore / Los Angeles):
 *  - Terminal Capacity & Quay Productivity Physics: Design Annual Capacity (TEU / M TEU / k TEU),
 *    Annual Container Throughput (TEU), Berth/Terminal Utilization (65–92%; fail < 45% or > 100%,
 *    cross-checked vs Throughput / Capacity!), STS Quay Crane Count, Gross Crane Productivity
 *    (>= 28 moves/hr; fail < 18 moves/hr), Channel/Berth Draft Depth (m / ft->m), & Quay Wall Length (m)
 *  - Stevedoring, Storage/Demurrage, Reefer & Marine Services Revenue Stack Tie:
 *    Container Handling + Storage/Demurrage + Reefer/Value-Added + Marine/Berth = Total Terminal
 *    Revenue (single-stream > Total guard), Throughput × Realized Revenue/TEU ($/TEU) tie, &
 *    Minimum Annual Guarantee (MAG) / Contracted Shipping-Line Volume Share (>= 65.0%; fail < 40.0%)
 *  - Port Authority Concession Fee, Stevedoring Labor, Energy/Crane O&M, EBITDA Margin
 *    (>= 45.0%; fail < 25.0%, non-positive Revenue guard) & Crane-Overhaul CFADS Bridge
 *  - Quay Wall/Dredging + STS/ASC Automation Cranes + Yard/Intermodal Rail CapEx Tie &
 *    Loan-to-Cost (LTC <= 65.0%; fail > 75.0%, zero/non-positive CapEx guard)
 *  - Project-Finance DSCR (>= 1.40x; fail < 1.15x), LLCR (>= 1.50x; fail < 1.25x) &
 *    DSRA Runway (>= 6.0 mos; fail < 3.0 mos) with reported-vs-derived & zero-DS guards
 *  - Port Authority Concession Remaining Life vs Senior Debt Tenor (>= Debt + 7.0y;
 *    fail < Debt or <= 0 or Debt Tenor <= 0) & Shipping-Line TSA WALT (>= 7.0y; fail < 3.0y)
 *  - Shipping-Alliance / Ocean-Carrier Credit Quality (IG >= 70.0%, exact BBB- IG, full negative-IG
 *    bypass guard) & Liner Concentration (<= 45.0%; fail > 65.0%) with reported-vs-schedule
 *    cross-checks, schedule share-sum [95%, 105%] & zero-share unweighted IG fallback
 *  - Fail-closed Formula Error, Stale Cache & Non-Negativity Integrity Gates
 *    (skipped when INCOMPLETE so paired-mode PDF fallback triggers cleanly!)
 *
 * Zero network calls. Strictly deterministic. Supports XLSX/XLSM/CSV/TSV & PDF.
 */

import { parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type MarinePortCheckStatus = "PASS" | "WATCH" | "FAIL";
export type MarinePortOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface MarinePortCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface PortLinerRow {
  liner: string;
  linerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  contractedTeu?: number;
  annualRevenue?: number;
  sharePct?: number;
  refs: MarinePortCellRef[];
  teuRef?: MarinePortCellRef;
  revenueRef?: MarinePortCellRef;
  shareRef?: MarinePortCellRef;
}

export interface MarinePortCheck {
  id: string;
  category: string;
  title: string;
  status: MarinePortCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: MarinePortCellRef[];
}

export interface MarinePortMetrics {
  terminalType?: "GATEWAY_CONTAINER" | "TRANSSHIPMENT_HUB" | "AUTOMATED_INTERMODAL" | "MULTIPURPOSE_PORT" | "UNKNOWN";
  designCapacityTeu?: number;
  annualThroughputTeu?: number;
  terminalUtilizationPct?: number;
  quayCraneCount?: number;
  craneProductivityMph?: number;
  berthDraftMeters?: number;
  quayLengthMeters?: number;
  realizedRevPerTeu?: number;
  magContractedSharePct?: number;
  containerHandlingRevenue?: number;
  storageDemurrageRevenue?: number;
  reeferValueAddedRevenue?: number;
  marineBerthRevenue?: number;
  totalRevenue?: number;
  concessionRoyaltyFee?: number;
  stevedoringLaborExpense?: number;
  energyCraneMaintenanceExpense?: number;
  gaExpense?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  craneOverhaulCapex?: number;
  cashTaxes?: number;
  cfads?: number;
  quayDredgingCapex?: number;
  stsCraneAutomationCapex?: number;
  yardIntermodalRailCapex?: number;
  totalProjectCapex?: number;
  seniorDebt?: number;
  ltcPct?: number;
  annualDebtService?: number;
  dscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  concessionLifeYrs?: number;
  debtTenorYrs?: number;
  tsaWaltYrs?: number;
  igLinerSharePct?: number;
  maxLinerSharePct?: number;
  maxLinerName?: string;
  portScore: number;
  portGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface MarinePortAuditOptions {
  /** Minimum terminal utilization % (default 65.0%; fail < 45.0%) */
  minUtilizationPct?: number;
  failUtilizationPct?: number;
  /** Minimum gross quay crane productivity moves/hr (default 28.0; fail < 18.0) */
  minCraneMph?: number;
  failCraneMph?: number;
  /** Minimum MAG / contracted shipping-line volume share % (default 65.0%; fail < 40.0%) */
  minMagSharePct?: number;
  failMagSharePct?: number;
  /** Minimum EBITDA margin % (default 45.0%; fail < 25.0%) */
  minEbitdaMarginPct?: number;
  failEbitdaMarginPct?: number;
  /** Maximum Loan-to-Cost % (default 65.0%; fail > 75.0%) */
  maxLtcPct?: number;
  failLtcPct?: number;
  /** Minimum Project DSCR (default 1.40x; fail < 1.15x) */
  minDscr?: number;
  failDscr?: number;
  /** Minimum Project LLCR (default 1.50x; fail < 1.25x) */
  minLlcr?: number;
  failLlcr?: number;
  /** Minimum DSRA runway months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  failDsraMonths?: number;
  /** Minimum Port Concession buffer above Senior Debt Tenor in years (default 7.0y) */
  minConcessionBufferYrs?: number;
  /** Minimum Shipping-Line TSA WALT in years (default 7.0y; fail < 3.0y) */
  minTsaWaltYrs?: number;
  failTsaWaltYrs?: number;
  /** Minimum Investment-Grade shipping-line / alliance share % (default 70.0%; fail < 40.0%) */
  minIgLinerSharePct?: number;
  failIgLinerSharePct?: number;
  /** Maximum single shipping-line / alliance concentration % (default 45.0%; fail > 65.0%) */
  maxLinerSharePct?: number;
  failLinerSharePct?: number;
  /** Materiality threshold for reconciliation ties (default $50,000) */
  materiality?: number;
  /** Explicit ISO-4217 currency override */
  currency?: string;
}

export interface MarinePortAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceType: "xlsx" | "pdf";
  periodLabel: string;
  currency: string;
  overallStatus: MarinePortOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: MarinePortMetrics;
  liners: PortLinerRow[];
  checks: MarinePortCheck[];
  warnings: string[];
  formulaErrorCount: number;
  staleCacheCount: number;
}

interface ExtractedNumber {
  value: number;
  ref: MarinePortCellRef;
  isSummarySheet: boolean;
  priority: number;
}

interface PortExtractedState {
  terminalType?: MarinePortMetrics["terminalType"];
  designCapacityTeu?: ExtractedNumber;
  annualThroughputTeu?: ExtractedNumber;
  terminalUtilizationPct?: ExtractedNumber;
  quayCraneCount?: ExtractedNumber;
  craneProductivityMph?: ExtractedNumber;
  berthDraftMeters?: ExtractedNumber;
  quayLengthMeters?: ExtractedNumber;
  realizedRevPerTeu?: ExtractedNumber;
  realizedRevPerTeuScope?: "handling" | "total" | "ambiguous";
  magContractedSharePct?: ExtractedNumber;
  containerHandlingRevenue?: ExtractedNumber;
  storageDemurrageRevenue?: ExtractedNumber;
  reeferValueAddedRevenue?: ExtractedNumber;
  marineBerthRevenue?: ExtractedNumber;
  totalRevenue?: ExtractedNumber;
  concessionRoyaltyFee?: ExtractedNumber;
  stevedoringLaborExpense?: ExtractedNumber;
  energyCraneMaintenanceExpense?: ExtractedNumber;
  gaExpense?: ExtractedNumber;
  totalOpex?: ExtractedNumber;
  ebitda?: ExtractedNumber;
  ebitdaMarginPct?: ExtractedNumber;
  craneOverhaulCapex?: ExtractedNumber;
  cashTaxes?: ExtractedNumber;
  cfads?: ExtractedNumber;
  quayDredgingCapex?: ExtractedNumber;
  stsCraneAutomationCapex?: ExtractedNumber;
  yardIntermodalRailCapex?: ExtractedNumber;
  totalProjectCapex?: ExtractedNumber;
  seniorDebt?: ExtractedNumber;
  ltcPct?: ExtractedNumber;
  annualDebtService?: ExtractedNumber;
  dscr?: ExtractedNumber;
  llcr?: ExtractedNumber;
  dsraBalance?: ExtractedNumber;
  dsraMonths?: ExtractedNumber;
  concessionLifeYrs?: ExtractedNumber;
  debtTenorYrs?: ExtractedNumber;
  tsaWaltYrs?: ExtractedNumber;
  igLinerSharePct?: ExtractedNumber;
  maxLinerSharePct?: ExtractedNumber;
  liners: PortLinerRow[];
  negativeFindings: Array<{ label: string; value: number; ref: MarinePortCellRef }>;
  warnings: string[];
  currency: string;
  currencyExplicit: boolean;
  periodLabel: string;
  formulaErrorCount: number;
  staleCacheCount: number;
  formulaErrorRefs: MarinePortCellRef[];
  staleCacheRefs: MarinePortCellRef[];
  portEvidenceScore: number;
}

const VALID_CCYS = new Set([
  "USD", "EUR", "GBP", "CAD", "AUD", "CHF", "JPY", "CNY", "HKD", "SGD",
  "INR", "SEK", "NOK", "DKK", "NZD", "MXN", "BRL", "KRW", "ZAR", "AED", "PLN", "TWD",
]);

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$", EUR: "€", GBP: "£", CAD: "C$", AUD: "A$", CHF: "CHF ",
  JPY: "¥", CNY: "CN¥", HKD: "HK$", SGD: "S$", INR: "₹", SEK: "kr ",
  NOK: "kr ", DKK: "kr ", NZD: "NZ$", MXN: "MX$", BRL: "R$", KRW: "₩",
  ZAR: "R", AED: "AED ", PLN: "zł", TWD: "NT$",
};

const PORT_ANCHOR_RE =
  /\b(container\s*(?:port|terminal)|marine\s*terminal|maritime\s*(?:concession|terminal|port)|port\s*(?:concession|authority|terminal)|stevedor(?:ing|e)|quay\s*(?:crane|wall|length)|ship[-\s]?to[-\s]?shore|\bsts\s*cranes?|\basc\s*cranes?|transshipment\s*(?:hub|terminal)|intermodal\s*(?:container\s*port|marine\s*terminal|container\s*terminal)|berth\s*(?:draft|utilization|length)|channel\s*dredging|\bteus?\b|dp\s*world|apm\s*terminals|psa\s*international|hutchison\s*ports|ictsi)\b/i;

const NEGATED_PORT_RE =
  /\b(?:no\s+|non-|not\s+|without\s+|excluding\s+|ex[-\s]+|zero\s+)(?:container\s*port|marine\s*terminal|maritime|stevedoring|quay|berth|\bteu\b)\b/i;

const UNRELATED_SHEET_RE =
  /^(?:_crossfoot_|instructions?|notes?|assumptions?_only|glossary|changelog|readme|toc|cover|disclaimer|index|contents)/i;

const SUMMARY_SHEET_RE =
  /(?:port|terminal|maritime|quay|container|concession|summary|overview|dashboard|model|exec|financials?|cf|cash\s*flow|project|credit)/i;

const NON_METRIC_HEADER_RE =
  /^(?:metric|item|description|category|line\s*item|parameter|kpi|assumptions?|notes?|source|comments?|units?|status|check|verdict|rating|liner|carrier|shipping\s*line|alliance|customer|partner|region|fy\s*\d{2,4}|q[1-4]\s*\d{2,4}|20\d{2}e?|total)$/i;

const DATE_HEADER_RE =
  /\b((?:FY|CY|LTM|NTM|Q[1-4]|H[12])\s*['’]?(?:19|20)?\d{2}(?:\s*[–-]\s*(?:FY|CY|Q[1-4])?\s*['’]?(?:19|20)?\d{2})?|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{4})\b/i;

const IG_RATING_RE = /^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|Aaa|Aa[1-3]|A[1-3]|Baa[1-3])$/;
const HY_RATING_RE = /^(?:BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|RD|Ba[1-3]|B[1-3]|Caa[1-3]|Ca)$/;

function cleanText(s: string): string {
  return s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const bracketIso = text.match(/\[\$(USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|SEK|NOK|DKK|NZD|MXN|BRL|KRW|ZAR|AED|PLN|TWD)(?:-[0-9A-F]+)?\]/i);
  if (bracketIso) return bracketIso[1]!.toUpperCase();
  if (/\[\$€(?:-[0-9A-F]+)?\]/i.test(text)) return "EUR";
  if (/\[\$£(?:-[0-9A-F]+)?\]/i.test(text)) return "GBP";
  if (/\[\$¥-804\]|\[\$CN¥/i.test(text)) return "CNY";
  if (/\[\$¥(?:-[0-9A-F]+)?\]/i.test(text)) return "JPY";
  if (/\[\$₹(?:-[0-9A-F]+)?\]/i.test(text)) return "INR";
  if (/\[\$₩(?:-[0-9A-F]+)?\]/i.test(text)) return "KRW";
  if (/\[\$zł(?:-[0-9A-F]+)?\]/i.test(text)) return "PLN";
  if (/\[\$kr-41D\]/i.test(text)) return "SEK";
  if (/\[\$kr-414\]/i.test(text)) return "NOK";
  if (/\[\$kr-406\]/i.test(text)) return "DKK";
  if (/\[\$R-1C09\]/i.test(text)) return "ZAR";
  if (/\[\$NT\$|\[\$-404\]/i.test(text)) return "TWD";
  if (/\[\$C\$|\[\$\$-1009\]/i.test(text)) return "CAD";
  if (/\[\$A\$|\[\$\$-C09\]/i.test(text)) return "AUD";
  if (/\[\$NZ\$|\[\$\$-1409\]/i.test(text)) return "NZD";
  if (/\[\$HK\$|\[\$\$-C04\]/i.test(text)) return "HKD";
  if (/\[\$S\$|\[\$\$-1004\]/i.test(text)) return "SGD";
  if (/\[\$R\$|\[\$-416\]/i.test(text)) return "BRL";
  if (/\[\$MX\$|\[\$-80A\]/i.test(text)) return "MXN";
  if (/\[\$\$?(?:-409)?\]/i.test(text)) return "USD";

  const iso = text.match(/\b(USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|SEK|NOK|DKK|NZD|MXN|BRL|KRW|ZAR|AED|PLN|TWD)\b/);
  if (iso) return iso[1]!.toUpperCase();
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/₹/.test(text)) return "INR";
  if (/₩/.test(text)) return "KRW";
  if (/zł/.test(text)) return "PLN";
  if (/(?<![A-Z])NT\$/.test(text)) return "TWD";
  if (/(?<![A-Z])US\$/.test(text)) return "USD";
  if (/(?<![A-Z])C\$/.test(text)) return "CAD";
  if (/(?<![A-Z])A\$/.test(text)) return "AUD";
  if (/(?<![A-Z])NZ\$/.test(text)) return "NZD";
  if (/(?<![A-Z])HK\$/.test(text)) return "HKD";
  if (/(?<![A-Z])S\$/.test(text)) return "SGD";
  if (/(?<![A-Z])MX\$/.test(text)) return "MXN";
  if (/(?<![A-Z])R\$/.test(text)) return "BRL";
  if (/CN¥|RMB/i.test(text)) return "CNY";
  if (/¥/.test(text)) return "JPY";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectUnitScaleFromBanner(text: string): number {
  if (!text) return 1;
  const cleaned = text.replace(
    /\b(?:teus?|containers?|cranes?|berths?|vessels?|moves?|meters?|metres?|feet|ft|capacity|volume|throughput|length|draft|depth|area|customers?|liners?|carriers?|contracts?|terminals?|ports?|projects?|units?)\s*\(\s*[km]\s*\)/gi,
    " ",
  );
  const ccyReq = "(?:(?:usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd|us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*)";
  const ccyOpt = `${ccyReq}?`;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?(?:${ccyOpt}(?:billions?|bn)|(?:\\bin\\s+${ccyOpt}|${ccyReq})b)(?:\\s*,[^()]*)?\\s*\\)`, "i").test(cleaned)) return 1e9;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?(?:${ccyOpt}(?:millions?|mm|mn)|(?:\\bin\\s+${ccyOpt}|${ccyReq})m)(?:\\s*,[^()]*)?\\s*\\)`, "i").test(cleaned)) return 1e6;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?(?:${ccyOpt}(?:thousands?|'?000s?)|(?:\\bin\\s+${ccyOpt}|${ccyReq})k)(?:\\s*,[^()]*)?\\s*\\)`, "i").test(cleaned)) return 1e3;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:billions?|bn|b)\\b`, "i").test(cleaned)) return 1e9;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:millions?|mm|mn|m)\\b`, "i").test(cleaned)) return 1e6;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:thousands?|'?000s?|k)\\b`, "i").test(cleaned)) return 1e3;
  if (/\$\s*(?!'?(?:000|000s)\b)\d/i.test(cleaned)) return 1;
  return 1;
}

function isLiteralPercentFmt(numFmt?: string): boolean {
  if (!numFmt) return false;
  const hasQuotedOrEscaped = /"[^"]*%[^"]*"|\\%/.test(numFmt);
  const hasTrueUnescaped = /(?<!\\)%(?=(?:[^"]*"[^"]*")*[^"]*$)/.test(numFmt);
  return hasQuotedOrEscaped && !hasTrueUnescaped;
}

function isTrueExcelPercentFmt(numFmt?: string): boolean {
  if (!numFmt) return false;
  if (isLiteralPercentFmt(numFmt)) return false;
  return /(?<!\\)%(?=(?:[^"]*"[^"]*")*[^"]*$)/.test(numFmt);
}

function normalizePctValue(raw: number, numFmt?: string, rawText?: string): number {
  if (!Number.isFinite(raw)) return raw;
  if (isLiteralPercentFmt(numFmt)) return raw;
  if (isTrueExcelPercentFmt(numFmt)) return raw * 100;
  if (rawText && /%/.test(rawText)) return raw;
  if (Math.abs(raw) > 0 && Math.abs(raw) <= 1.0) return raw * 100;
  return raw;
}

function classifyCreditRating(raw?: string, fromNameOnly = false): { rating?: string; isIg?: boolean } {
  if (!raw) return {};
  if (fromNameOnly) {
    // RT203-05: When inferring rating from a carrier name, only parse parenthetical tokens (e.g. "(BBB+)", "(non investment-grade)") — never bare single-letter words like "Carrier A"!
    const parenMatches = [...raw.matchAll(/\(([^)]+)\)/g)].map((m) => m[1]!).filter(Boolean);
    for (const seg of parenMatches) {
      const parsed = classifyCreditRating(seg, false);
      if (parsed.rating) return parsed;
    }
    return {};
  }
  if (/\b(?:(?:non|sub|ex|no|below|not|without|excluding|less)[-\s]+(?:investment[-\s]*grade|ig)|(?:non|sub|ex)[-\s]?ig|high\s*yield|sub[-\s]?investment|junk|speculative)\b/i.test(raw)) {
    return { rating: "Sub-IG", isIg: false };
  }
  const cleaned = cleanText(raw)
    .replace(/\b(S&P|Moody'?s|Fitch|DBRS|Kroll|KBRA|Outlook|Stable|Positive|Negative|Watch)\b/gi, "")
    .replace(/[()[\],;:]/g, " ")
    .trim();
  const tokens = cleaned.split(/\s+|\/+/).filter(Boolean);
  for (const tok of tokens) {
    if (IG_RATING_RE.test(tok)) return { rating: tok, isIg: true };
    if (HY_RATING_RE.test(tok)) return { rating: tok, isIg: false };
    const up = tok.toUpperCase();
    if (/^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?)$/.test(up)) return { rating: up, isIg: true };
    if (/^(?:BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|RD)$/.test(up)) return { rating: up, isIg: false };
    const moody = tok.charAt(0).toUpperCase() + tok.slice(1).toLowerCase();
    if (/^(?:Aaa|Aa[1-3]|A[1-3]|Baa[1-3])$/.test(moody)) return { rating: moody, isIg: true };
    if (/^(?:Ba[1-3]|B[1-3]|Caa[1-3]|Ca)$/.test(moody)) return { rating: moody, isIg: false };
  }
  if (/\b(unrated|not\s*rated|nr\b)\b/i.test(raw)) return { rating: "NR", isIg: undefined };
  if (/(?<![a-z-])(?:investment[-\s]*grade|ig)\b/i.test(raw)) return { rating: "IG", isIg: true };
  return {};
}

const AMBIGUOUS_PREFIX_TOKENS = new Set([
  "pacific", "ocean", "atlantic", "global", "mediterranean", "orient", "evergreen",
  "american", "european", "asian", "chinese", "japanese", "korean", "united",
  "china", "container", "shipping", "marine", "maritime", "international", "trans",
]);

const LINER_PARENT_ALIASES: Array<[RegExp, string]> = [
  [/\b(?:maersk|apm\s*terminals?|sealand)\b/i, "maersk"],
  [/\b(?:msc|mediterranean\s*shipping|terminal\s*investment\s*limited|\btil\b)\b/i, "msc"],
  [/\b(?:cma\s*cgm|apl\b)\b/i, "cma cgm"],
  [/\b(?:cosco|oocl|orient\s*overseas)\b/i, "cosco"],
  [/\b(?:hapag[-\s]?lloyd)\b/i, "hapag lloyd"],
  [/\b(?:ocean\s*network\s*express|\bone\s+ocean\b|\bone\s+line\b)\b/i, "ocean network express"],
  [/\b(?:evergreen)\b/i, "evergreen"],
  [/\b(?:yang\s*ming)\b/i, "yang ming"],
  [/\b(?:\bhmm\b|hyundai\s*merchant)\b/i, "hmm"],
  [/\b(?:\bzim\b)\b/i, "zim"],
  [/\b(?:wan\s*hai)\b/i, "wan hai"],
];

function normalizeLinerGroup(name: string): string {
  const nfd = cleanText(name)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  for (const [re, canonical] of LINER_PARENT_ALIASES) {
    if (re.test(nfd)) return canonical;
  }
  const stripped = nfd
    .replace(/\b(inc\.?|corp\.?|corporation|llc|ltd\.?|limited|plc|sa|ag|nv|holdings?|group|lines?|line|shipping|container|containers?|maritime|marine|logistics|service|services|tsa|mag|contract|alliance|network|tranche\s*[a-z0-9]+)\b/g, " ")
    .replace(/[^a-z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!stripped) return cleanText(name).toLowerCase();
  const tokens = stripped.split(" ").filter(Boolean);
  if (tokens.length >= 2 && AMBIGUOUS_PREFIX_TOKENS.has(tokens[0]!)) {
    return tokens.slice(0, 3).join(" ");
  }
  return tokens.slice(0, 2).join(" ");
}

type MetricKey =
  | "designCapacityTeu"
  | "annualThroughputTeu"
  | "terminalUtilizationPct"
  | "quayCraneCount"
  | "craneProductivityMph"
  | "berthDraftMeters"
  | "quayLengthMeters"
  | "realizedRevPerTeu"
  | "magContractedSharePct"
  | "containerHandlingRevenue"
  | "storageDemurrageRevenue"
  | "reeferValueAddedRevenue"
  | "marineBerthRevenue"
  | "totalRevenue"
  | "concessionRoyaltyFee"
  | "stevedoringLaborExpense"
  | "energyCraneMaintenanceExpense"
  | "gaExpense"
  | "totalOpex"
  | "ebitda"
  | "ebitdaMarginPct"
  | "craneOverhaulCapex"
  | "cashTaxes"
  | "cfads"
  | "quayDredgingCapex"
  | "stsCraneAutomationCapex"
  | "yardIntermodalRailCapex"
  | "totalProjectCapex"
  | "seniorDebt"
  | "ltcPct"
  | "annualDebtService"
  | "dscr"
  | "llcr"
  | "dsraBalance"
  | "dsraMonths"
  | "concessionLifeYrs"
  | "debtTenorYrs"
  | "tsaWaltYrs"
  | "igLinerSharePct"
  | "maxLinerSharePct";

const MONETARY_KEYS = new Set<MetricKey>([
  "containerHandlingRevenue",
  "storageDemurrageRevenue",
  "reeferValueAddedRevenue",
  "marineBerthRevenue",
  "totalRevenue",
  "concessionRoyaltyFee",
  "stevedoringLaborExpense",
  "energyCraneMaintenanceExpense",
  "gaExpense",
  "totalOpex",
  "ebitda",
  "craneOverhaulCapex",
  "cashTaxes",
  "cfads",
  "quayDredgingCapex",
  "stsCraneAutomationCapex",
  "yardIntermodalRailCapex",
  "totalProjectCapex",
  "seniorDebt",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<MetricKey>([
  "terminalUtilizationPct",
  "magContractedSharePct",
  "ebitdaMarginPct",
  "ltcPct",
  "igLinerSharePct",
  "maxLinerSharePct",
]);

const SIGNED_ALLOWED_KEYS = new Set<MetricKey>(["ebitda", "ebitdaMarginPct", "cfads", "dscr", "llcr"]);

function classifyMetricLabel(rawLabel: string, unitHint = ""): { key: MetricKey; priority: number } | null {
  const l = cleanText(rawLabel).toLowerCase();
  const u = cleanText(unitHint).toLowerCase();
  if (!l || l.length < 3 || NON_METRIC_HEADER_RE.test(l)) return null;
  if (/\b(target|covenant|minimum(?!\s+annual\s+guarantee)|maximum|threshold|limit|floor|cap|benchmark|guideline|budget\s*variance|delta|diff)\b/.test(l)) {
    return null;
  }

  const PCT_SFX = "(?:\\(?%(?=$|[\\s)/,])|\\b(?:pct|percent|share|mix)\\b)";
  const SLASH_RATIO_RE = /(?:\$|€|£|¥|₹|usd|eur|gbp)?\s*\/\s*(?:teu|feu|box|lift|move|hr|hour|mo|yr|month|year|day|ebitda|rev(?:enue)?s?|debt(?:\s*service)?|sales|capex|opex)\b|\b(?:net\s*debt|total\s*debt|debt|ev|cfads|capex|opex|ebitda|price)\s*\//i;
  const RATIO_GUARD_RE = new RegExp(`(?:${SLASH_RATIO_RE.source}|\\b(multiple|ratio|growth|ev|per\\s*teu|per\\s*box|per\\s*lift|per\\s*move|pct|percent|margin)\\b|%)`, "i");

  // Ratios, percentages & per-TEU metrics FIRST!
  if (/\bebitda\s*margin\b/.test(l)) return { key: "ebitdaMarginPct", priority: 10 };
  if (/\b(realized|average|blended|net)\s*(?:handling\s*|terminal\s*)?(?:rev(?:enue)?|tariff|rate)\s*(?:per\s*teu|\/teu)\b|\b(?:rev(?:enue)?|tariff)\s*(?:per\s*teu|\(?\s*(?:[$€£]|usd|eur|gbp)?\s*\/teu)/i.test(l)) {
    return { key: "realizedRevPerTeu", priority: 10 };
  }
  if (!/\b(revolver|rcf|credit|liquidity|borrowing|line\s*of\s*credit|letter\s*of\s*credit|\bloc\b|facility\s*limit|debt|loan|bank|commitment|grant|funding|undrawn|capital|bond|note|tranche|equity|ebitda|dsra|cash)\b/.test(l)) {
    if (/\b(berth|terminal|port|yard|capacity|quay)\s*(?:utilization|utilisation|occupancy)\b/.test(l)) {
      return { key: "terminalUtilizationPct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(mag|minimum\\s*annual\\s*guarantee|contracted|committed|tsa|shipping\\s*line)\\s*(?:(?:contracted|committed|liner|shipping\\s*line|carrier|volume|teu|throughput|mag|tsa|rev(?:enue)?)\\s*)*${PCT_SFX}`, "i").test(l)) {
    return { key: "magContractedSharePct", priority: 10 };
  }
  if (/\b(ltc|loan[-\s]?to[-\s]?cost|debt[-\s]?to[-\s]?capex)\b/.test(l)) return { key: "ltcPct", priority: 10 };
  if (!/\b(?:non|sub|ex|no|below|not|without|excluding|less|unrated|nr)[-\s]*(?:ig|investment[-\s]*grade)\b/.test(l)) {
    if (new RegExp(`(?<![a-z-])(?:ig|investment[-\\s]?grade)\\s*(?:(?:liner|shipping\\s*line|carrier|alliance|customer|offtaker|counterpart(?:y|ies)|anchor)s?\\s*)*${PCT_SFX}`, "i").test(l)) {
      return { key: "igLinerSharePct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(max|top(?:[-\\s]?1)?|largest|single)\\s*(?:(?:liner|shipping\\s*line|carrier|alliance|customer|offtaker|counterpart(?:y|ies)|anchor)s?\\s*)+(?:concentration|exposure|${PCT_SFX})`, "i").test(l)) {
    return { key: "maxLinerSharePct", priority: 10 };
  }

  // Coverage & Tenor
  if (/\b(dscr|debt\s*service\s*coverage)\b/.test(l)) return { key: "dscr", priority: 10 };
  if (/\b(llcr|loan\s*life\s*coverage)\b/.test(l)) return { key: "llcr", priority: 10 };
  if (
    /\b(?:dsra|debt\s*service\s*reserve)(?:\s+(?:account|coverage|balance))?[\s(-]*(?:runway|months?|mos\.?|years?|yrs?|coverage\s*months?)\b/.test(l) ||
    (/\b(?:dsra|debt\s*service\s*reserve)\b/.test(l) && /\b(?:months?|mos\.?|years?|yrs?)\b/.test(u) && !/[$€£¥₹₩]/.test(u))
  ) {
    return { key: "dsraMonths", priority: 10 };
  }
  if (/\b(dsra|debt\s*service\s*reserve\s*(?:account|balance|funded)?)\b/.test(l)) return { key: "dsraBalance", priority: 9 };
  if (!/\b(maturity\s*year|expiry\s*year|date|fee|royalty|cost|expense)\b/.test(l) && /\b(port\s*(?:authority\s*)?concession|maritime\s*concession|terminal\s*concession|concession)\s*(?:(?:remaining\s*)?(?:life|tenor|term|maturity|\(?\s*(?:years?|yrs?|months?|mos\.?)\s*\)?))\b/.test(l)) {
    return { key: "concessionLifeYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(debt|senior\s*debt|loan|facility|bond|tranche)\s*(?:remaining\s*)?(?:tenor|term|maturity)\b/.test(l)) {
    return { key: "debtTenorYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(tsa|terminal\s*service(?:s)?|shipping[-\s]?line|liner|carrier|mag|anchor)\s*(?:(?:agreement|contract)\s*)?(?:walt|weighted\s*avg\s*(?:life|term)|tenor|term)\b|\bwalt\b/.test(l)) {
    return { key: "tsaWaltYrs", priority: 10 };
  }

  // Port & Terminal Physical Specs
  if (!/\b(rev(?:enue)?|capex|cost|expense|fee|tariff|rate)\b/.test(l)) {
    if (/\b(gross\s*)?(?:quay\s*|sts\s*)?crane\s*(?:productivity|moves\s*per\s*hour|mph|handling\s*rate)\b/.test(l)) {
      return { key: "craneProductivityMph", priority: 10 };
    }
    if (/\b(sts|ship[-\s]?to[-\s]?shore|quay|gantry)\s*cranes?\s*(?:count|installed|units|number)?\b|\bnumber\s*of\s*(?:sts|quay)\s*cranes?\b/.test(l)) {
      return { key: "quayCraneCount", priority: 10 };
    }
    if (/\b(channel|berth|water|quay|design)\s*(?:draft|draught)(?:\s*depth)?\b|\bdraft\s*depth\b/.test(l)) {
      return { key: "berthDraftMeters", priority: 10 };
    }
    if (/\b(quay\s*(?:wall\s*)?length|berth\s*length|total\s*quay)\b/.test(l)) {
      return { key: "quayLengthMeters", priority: 10 };
    }
    if (/\b(design|nameplate|rated|annual|terminal|port|container)\s*(?:annual\s*)?(?:container\s*|teu\s*)?capacity\b/.test(l)) {
      return { key: "designCapacityTeu", priority: 10 };
    }
    if (/\b(annual\s*)?(?:container\s*|teu\s*|terminal\s*|port\s*)?(?:throughput|volume\s*handled|boxes?\s*handled|teu\s*volume)\b/.test(l)) {
      return { key: "annualThroughputTeu", priority: 10 };
    }
  }

  // Revenue Stack
  if (!SLASH_RATIO_RE.test(l) && !/\b(per\s*teu|per\s*box|per\s*lift|share|pct|percent|growth|deferred|multiple|ratio)\b|%|\bev\b/i.test(l)) {
    if (/\btotal\s+(?:port\s*|terminal\s*|maritime\s*|container\s*|project\s*|gross\s*|net\s*|operating\s*)?rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 10 };
    if (/\b(container\s*handling|stevedoring|quay\s*handling|teu\s*handling|vessel\s*handling)\s*(?:(?:\/|&|and)\s*(?:stevedoring|handling|lifts?)\s*)?rev(?:enue)?\b/.test(l)) return { key: "containerHandlingRevenue", priority: 10 };
    if (/\b(storage|demurrage|detention|dwell|yard\s*storage)\s*(?:(?:\/|&|and)\s*(?:demurrage|detention|storage)\s*)?rev(?:enue)?\b/.test(l)) return { key: "storageDemurrageRevenue", priority: 10 };
    if (/\b(reefer|refrigerated|cold\s*plug|value[-\s]?added|vas|intermodal\s*rail|gate)\s*(?:(?:\/|&|and)\s*(?:value[-\s]?added|vas|rail|plug|reefer)\s*)?(?:services?\s*)?rev(?:enue)?\b/.test(l)) return { key: "reeferValueAddedRevenue", priority: 10 };
    if (/\b(marine|berth|pilotage|towage|wharfage|vessel\s*services?)\s*(?:(?:\/|&|and)\s*(?:berth|pilotage|marine|wharfage)\s*)?(?:services?\s*)?rev(?:enue)?\b/.test(l)) return { key: "marineBerthRevenue", priority: 10 };
    if (/\b(?:port|terminal|maritime|project|operating|gross|net)\s*rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 9 };
  }

  // OpEx, EBITDA & CFADS
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\btotal\s+(?:port\s*|terminal\s*|project\s*)?(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(concession|port\s*authority|land\s*lease|wharf)\s*(?:(?:\/|&|and)\s*(?:royalty|authority|lease)\s*)?(?:royalty|royalties|fees?|lease|rent|cost|expense|opex)\b/.test(l)) return { key: "concessionRoyaltyFee", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(stevedoring|dock|longshore|port\s*terminal|marine\s*terminal)\s*(?:(?:\/|&|and)\s*(?:terminal|dock|stevedoring)\s*)?(?:labor|labour|payroll|wages?|workforce|staff)\s*(?:cost|costs|expense|opex)?\b/.test(l)) return { key: "stevedoringLaborExpense", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(?:(?:energy|fuel|power)\s*(?:\/|&|and)\s*crane|crane|quay|sts|rtg|asc|terminal\s*equipment|port\s*equipment)\s*(?:(?:\/|&|and)\s*(?:fuel|crane|equipment|power)\s*)?(?:maintenance|o&m|o\s*&\s*m|repairs?|expense|cost|opex)\b/.test(l)) return { key: "energyCraneMaintenanceExpense", priority: 10 };
    if (!/\b(capex|headcount|fte)\b/.test(l) && /\b(g&a|g\s*&\s*a|general\s*(?:&|and)\s*admin|insurance|admin(?:istrative)?)\s*(?:expense|cost|opex)\b/.test(l)) return { key: "gaExpense", priority: 9 };
    if (/\b(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 9 };
    if (!/\b(debt|availability|coverage|headroom)\b/.test(l) && /\b(adjusted\s*|project\s*|terminal\s*|operating\s*)?ebitda\b/.test(l)) return { key: "ebitda", priority: 10 };
    if (/\b(crane\s*overhaul|major\s*overhaul|maintenance\s*(?:capex|reserve)|sustaining\s*capex|lifecycle\s*capex|dredging\s*reserve)\b/.test(l)) return { key: "craneOverhaulCapex", priority: 10 };
    if (/\b(cash\s*tax(?:es)?|income\s*tax(?:es)?|tax\s*paid)\b/.test(l)) return { key: "cashTaxes", priority: 9 };
    if (!/\bdebt\s*service\b/.test(l) && /\b(cfads|cash\s*flow\s*available\s*for\s*debt\s*service)\b/.test(l)) return { key: "cfads", priority: 10 };
  }

  // CapEx & Debt
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(quay\s*(?:wall)?|dredging|breakwater|marine\s*civil|reclamation|berth)\s*(?:(?:\/|&|and)\s*(?:dredging|quay|breakwater|reclamation|civil)\s*)?capex\b/.test(l)) return { key: "quayDredgingCapex", priority: 10 };
    if (/\b(sts|rtg|asc|crane|automation|tos|equipment)\s*(?:(?:\/|&|and)\s*(?:crane|automation|rtg|asc|equipment)\s*)?capex\b/.test(l)) return { key: "stsCraneAutomationCapex", priority: 10 };
    if (/\b(yard|paving|intermodal|rail|gate|reefer\s*rack)\s*(?:(?:\/|&|and)\s*(?:intermodal|rail|gate|yard)\s*)?capex\b/.test(l)) return { key: "yardIntermodalRailCapex", priority: 10 };
    if (/\btotal\s+(?:project\s*|development\s*|initial\s*|construction\s*|terminal\s*)?capex\b|\btotal\s*project\s*cost\b/.test(l)) return { key: "totalProjectCapex", priority: 10 };
    if (/\b(?:project\s*|development\s*|initial\s*|construction\s*|terminal\s*)?capex\b/.test(l)) return { key: "totalProjectCapex", priority: 8 };
  }
  if (!RATIO_GUARD_RE.test(l) && /\b(?:annual\s*|total\s*|senior\s*|project\s*)?debt\s*service\b|\bp&i\s*debt\s*service\b/.test(l)) return { key: "annualDebtService", priority: 10 };
  if (!/%|\b(rate|spread|coupon|yield|interest|amort\w*|fee|ebitda|pct|percent|multiple|ratio)\b/.test(l) && !SLASH_RATIO_RE.test(l) && /\b(senior\s*(?:secured\s*)?debt|project\s*debt|term\s*loan|total\s*debt|senior\s*notes|green\s*bonds?|bonds?\s*outstanding)\b(?!\s*service)/.test(l)) {
    return { key: "seniorDebt", priority: 9 };
  }

  return null;
}

function applyPortUnitConversion(key: MetricKey, rawVal: number, label: string, unitHint: string, sheetScale: number, alreadyScaled = false): number {
  const lbl = label.toLowerCase();
  const u = unitHint.toLowerCase();
  const ctx = `${lbl} ${u}`;
  const ISO_LIST = "usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd";
  if (MONETARY_KEYS.has(key)) {
    if (alreadyScaled) return rawVal;
    const explicitScale = detectUnitScaleFromBanner(ctx);
    if (explicitScale !== 1) return rawVal * explicitScale;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*(?:bn|b|billions?)|(?:${ISO_LIST})\\s+(?:bn|b|billions?)|\\b(?:bn|billions?)\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e9;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*(?:mm|mn|m|millions?)|(?:${ISO_LIST})\\s+(?:mm|mn|m|millions?)|\\b(?:mm|mn|millions?)\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e6;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*(?:k|'?000s?|thousands?)|(?:${ISO_LIST})\\s+(?:k|'?000s?|thousands?)|(?<![\\d.,])(?:'000s?|000s)\\b|\\bthousands?\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e3;
    return rawVal * sheetScale;
  }
  if (key === "designCapacityTeu" || key === "annualThroughputTeu") {
    if (/\b(?:m\s*teus?|million\s*teus?|mteus?)\b|\(\s*m\s*teus?\s*\)/i.test(ctx)) return rawVal * 1e6;
    if (/\b(?:k\s*teus?|thousand\s*teus?|kteus?|000\s*teus?)\b|\(\s*k\s*teus?\s*\)/i.test(ctx)) return rawVal * 1e3;
    return rawVal;
  }
  if (key === "berthDraftMeters" || key === "quayLengthMeters") {
    if (/\b(?:ft|feet)\b|\(\s*(?:ft|feet)\s*\)/i.test(ctx) && !/\b(?:meters?|metres?)\b|\(\s*m\s*\)/i.test(ctx)) return rawVal * 0.3048;
    return rawVal;
  }
  if (key === "dsraMonths") {
    if (/\b(?:years?|yrs?)\b/i.test(ctx) && !/\b(?:months?|mos\.?)\b/i.test(ctx)) return rawVal * 12;
    return rawVal;
  }
  if (key === "concessionLifeYrs" || key === "debtTenorYrs" || key === "tsaWaltYrs") {
    if (/\b(?:months?|mos\.?)\b/i.test(ctx) && !/\b(?:years?|yrs?)\b/i.test(ctx)) return rawVal / 12;
    return rawVal;
  }
  return rawVal;
}

function fmtMoney(val: number, ccy: string): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const neg = val < 0;
  const abs = Math.abs(val);
  const sign = neg ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

function fmtTeu(val: number): string {
  if (Math.abs(val) >= 1e6) return `${(val / 1e6).toFixed(2)}M TEU`;
  if (Math.abs(val) >= 1e3) return `${(val / 1e3).toFixed(0)}k TEU`;
  return `${Math.round(val).toLocaleString("en-US")} TEU`;
}

function recordMetric(
  state: PortExtractedState,
  key: MetricKey,
  value: number,
  ref: MarinePortCellRef,
  isSummarySheet: boolean,
  priority: number,
): void {
  if (!Number.isFinite(value)) return;
  const existing = state[key];
  if (!existing) {
    state[key] = { value, ref, isSummarySheet, priority };
    return;
  }
  if ((isSummarySheet && !existing.isSummarySheet) || (isSummarySheet === existing.isSummarySheet && priority > existing.priority)) {
    state[key] = { value, ref, isSummarySheet, priority };
  }
}

function detectTerminalType(text: string): MarinePortMetrics["terminalType"] {
  if (/\b(automated|autonomous|asc\s*crane|agv|robotic\s*(?:yard|terminal)|intermodal\s*(?:rail|container))\b/i.test(text)) return "AUTOMATED_INTERMODAL";
  if (/\b(transshipment|hub\s*port|psa\s*singapore|tanjung\s*pelepas|tanger\s*med|jebel\s*ali)\b/i.test(text)) return "TRANSSHIPMENT_HUB";
  if (/\b(gateway\s*container|container\s*(?:port|terminal)|deep[-\s]?water\s*container)\b/i.test(text)) return "GATEWAY_CONTAINER";
  if (/\b(multipurpose|multi[-\s]?purpose|breakbulk|ro[-\s]?ro|maritime\s*concession)\b/i.test(text)) return "MULTIPURPOSE_PORT";
  return "UNKNOWN";
}

function normalizeMultiCcyNumericText(trimmed: string): string {
  let s = trimmed.replace(/(?<![A-Za-z])(?:US|NZ|HK|MX|NT|[ACSR])\$/gi, "$");
  s = s.replace(
    /^([+-]?\s*\(?)\s*(?:NOK|SEK|DKK|AED|PLN|TWD|KRW|INR|ZAR|BRL|MXN|SGD|HKD|NZD|CNY|JPY|CHF|CAD|AUD|USD|EUR|GBP)\s+(?=[+-]?\(?\d)/i,
    "$1",
  );
  s = s.replace(/^([+-]?\s*\(?)\s*(?:zł|kr|CN¥|RMB|₹|₩)\s*(?=[+-]?\(?\d)/i, "$1");
  // RT203-09: Normalize combined sign+parens like "- (500)" -> "-500"
  s = s.replace(/^-\s*\(\s*([^()]+)\s*\)$/, "-$1");
  return s.trim();
}

function getNumericCellValue(cell: XlsxCellModel): { value: number; alreadyScaled: boolean; rawStr?: string } | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return { value: v, alreadyScaled: false };
  if (typeof v === "string") {
    const trimmed = cleanText(v);
    if (!trimmed || /^#/.test(trimmed)) return null;
    const p = parseFinancialNumber(trimmed) ?? parseFinancialNumber(normalizeMultiCcyNumericText(trimmed));
    if (p !== null) {
      const n = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(n)) return { value: n, alreadyScaled: p.scaleMultiplier > 1n, rawStr: trimmed };
    }
  }
  return null;
}

function extractFromXlsx(wb: XlsxWorkbookModel, opts: MarinePortAuditOptions): PortExtractedState {
  const state: PortExtractedState = {
    liners: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    portEvidenceScore: 0,
  };

  let fullBannerText = "";
  const linerSummaryMap = new Map<string, boolean>();

  for (const sheet of wb.sheets) {
    if (UNRELATED_SHEET_RE.test(sheet.name) && !SUMMARY_SHEET_RE.test(sheet.name)) continue;
    const isSummarySheet = SUMMARY_SHEET_RE.test(sheet.name);

    const rowsMap = new Map<number, XlsxCellModel[]>();
    let maxRow = 0;
    for (const cell of sheet.cells.values()) {
      if (cell.row > maxRow) maxRow = cell.row;
      const arr = rowsMap.get(cell.row);
      if (arr) arr.push(cell);
      else rowsMap.set(cell.row, [cell]);

      const effVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      if (
        (typeof effVal === "string" && /^#(REF|DIV\/0|VALUE|NAME\?|N\/A|NUM|NULL|SPILL|CALC|FIELD|BLOCKED|CONNECT|BUSY|UNKNOWN)!?$/i.test(effVal.trim())) ||
        cell.staleCheckStatus === "EVAL_ERROR" ||
        cell.rawType === "error"
      ) {
        state.formulaErrorCount++;
        if (state.formulaErrorRefs.length < 10) {
          state.formulaErrorRefs.push({ sheet: sheet.name, address: cell.address, label: String(effVal ?? "Formula Error") });
        }
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        state.staleCacheCount++;
        if (state.staleCacheRefs.length < 10) {
          state.staleCacheRefs.push({ sheet: sheet.name, address: cell.address, label: "Stale Cache" });
        }
      }
    }

    const getCellStr = (cell?: XlsxCellModel): string => {
      if (!cell) return "";
      const eff = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      return typeof eff === "string" ? cleanText(eff) : "";
    };
    const pushNegUnique = (label: string, value: number, ref: MarinePortCellRef) => {
      if (!state.negativeFindings.some((f) => f.ref.sheet === ref.sheet && f.ref.address === ref.address)) {
        state.negativeFindings.push({ label, value, ref });
      }
    };

    let sheetScale = 1;
    for (let r = 1; r <= Math.min(8, maxRow); r++) {
      const cells = rowsMap.get(r);
      if (!cells) continue;
      for (const c of cells) {
        const txt = getCellStr(c);
        if (!txt) {
          if (!state.currencyExplicit && c.numFmt) {
            const det = detectCurrencyFromText(c.numFmt);
            if (det) { state.currency = det; state.currencyExplicit = true; }
          }
          continue;
        }
        fullBannerText += " " + txt;
        if (NEGATED_PORT_RE.test(txt)) continue;
        const rowRightNum = cells.find((rc) => rc.col > c.col && getNumericCellValue(rc) !== null);
        const isZeroCraneBannerCell =
          /\b(?:quay|sts|ship[-\s]?to[-\s]?shore|gantry)\s*cranes?\b/i.test(txt) &&
          rowRightNum !== undefined &&
          getNumericCellValue(rowRightNum)?.value === 0;
        if (PORT_ANCHOR_RE.test(txt) && !isZeroCraneBannerCell) state.portEvidenceScore += 3;
        const sc = detectUnitScaleFromBanner(txt);
        if (sc !== 1 && sheetScale === 1) sheetScale = sc;
        if (!state.currencyExplicit) {
          const det = detectCurrencyFromText(txt) ?? (c.numFmt ? detectCurrencyFromText(c.numFmt) : undefined);
          if (det) { state.currency = det; state.currencyExplicit = true; }
        }
        if (state.periodLabel === "Current Period") {
          const pm = txt.match(DATE_HEADER_RE);
          if (pm) state.periodLabel = pm[1]!.trim();
        }
      }
    }
    if (PORT_ANCHOR_RE.test(sheet.name) && !NEGATED_PORT_RE.test(sheet.name)) state.portEvidenceScore += 2;
    fullBannerText += " " + sheet.name;

    // Shipping-Line / Ocean-Carrier Schedule Detection
    let linerHeaderRow = -1;
    let linerCol = -1;
    let ratingCol = -1;
    let teuCol = -1;
    let revCol = -1;
    let shareCol = -1;

    for (let r = 1; r <= maxRow; r++) {
      const cells = rowsMap.get(r);
      if (!cells || cells.length < 2) continue;
      let tmpLiner = -1, tmpRat = -1, tmpTeu = -1, tmpRev = -1, tmpSh = -1;
      for (const c of cells) {
        const s = getCellStr(c).toLowerCase();
        if (!s) continue;
        if (/\b(shipping\s*line|ocean\s*carrier|liner|alliance|carrier|anchor\s*(?:liner|carrier|customer)|offtaker|counterparty|customer)\b/.test(s) && !/\b(share|pct|%|rating|rev|teu|volume)\b/.test(s)) tmpLiner = c.col;
        else if (/\b(credit\s*rating|rating|s&p|moody|fitch|ig\s*status)\b/.test(s)) tmpRat = c.col;
        else if (/\b(contracted\s*teu|mag\s*teu|teu|volume|throughput)\b/.test(s) && !/\b(rev|tariff|share|pct|%)\b/.test(s)) tmpTeu = c.col;
        else if (/\b(annual\s*rev|revenue|tsa\s*rev|handling\s*rev|mag\s*rev)\b/.test(s) && !/\b(share|pct|%)\b/.test(s)) tmpRev = c.col;
        else if (/\b(share|%|pct|weight|mix|allocation)\b/.test(s) || /\(\s*%\s*\)/.test(s)) tmpSh = c.col;
      }
      if (tmpLiner > 0 && (tmpRat > 0 || tmpTeu > 0 || tmpRev > 0 || tmpSh > 0)) {
        linerHeaderRow = r;
        linerCol = tmpLiner;
        ratingCol = tmpRat;
        teuCol = tmpTeu;
        revCol = tmpRev;
        shareCol = tmpSh;
        break;
      }
    }

    let linerEndRow = linerHeaderRow;
    if (linerHeaderRow > 0) {
      const hdrCells = rowsMap.get(linerHeaderRow) ?? [];
      const teuHdrStr = getCellStr(hdrCells.find((c) => c.col === teuCol));
      const revHdrStr = getCellStr(hdrCells.find((c) => c.col === revCol));
      const revColScale = detectUnitScaleFromBanner(revHdrStr) !== 1 ? detectUnitScaleFromBanner(revHdrStr) : sheetScale;
      const teuMul = /\b(?:m\s*teus?|million|mteu)\b/i.test(teuHdrStr) ? 1e6 : /\b(?:k\s*teus?|thousand|kteu)\b/i.test(teuHdrStr) ? 1e3 : 1;
      for (let r = linerHeaderRow + 1; r <= maxRow; r++) {
        const cells = rowsMap.get(r);
        if (!cells || cells.length === 0) {
          if (r > linerHeaderRow + 1) break;
          continue;
        }
        const nameCell = cells.find((c) => c.col === linerCol);
        const nameStr = getCellStr(nameCell);
        if (!nameStr || /^(?:total|subtotal|sum|portfolio\s*total|weighted\s*average|average|notes?)\b/i.test(nameStr)) {
          if (nameStr && /^(?:total|subtotal|sum|portfolio\s*total)\b/i.test(nameStr)) {
            linerEndRow = r;
            break;
          }
          continue;
        }
        const ratCell = ratingCol > 0 ? cells.find((c) => c.col === ratingCol) : undefined;
        const teuCell = teuCol > 0 ? cells.find((c) => c.col === teuCol) : undefined;
        const revCell = revCol > 0 ? cells.find((c) => c.col === revCol) : undefined;
        const shCell = shareCol > 0 ? cells.find((c) => c.col === shareCol) : undefined;

        const ratStr = getCellStr(ratCell);
        const ratInfo = ratStr ? classifyCreditRating(ratStr, false) : classifyCreditRating(nameStr, true);
        const teuNum = teuCell ? getNumericCellValue(teuCell) : null;
        const revNum = revCell ? getNumericCellValue(revCell) : null;
        const shNum = shCell ? getNumericCellValue(shCell) : null;

        if (!ratInfo.rating && teuNum === null && revNum === null && shNum === null) break;
        linerEndRow = r;

        const refs: MarinePortCellRef[] = [];
        if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameStr });
        const teuVal = teuNum !== null ? teuNum.value * teuMul : undefined;
        const revVal = revNum !== null ? (revNum.alreadyScaled ? revNum.value : revNum.value * revColScale) : undefined;
        // RT203-14: Detect column-wide decimal vs percentage mode across the liner schedule
        const shValRaw = shNum !== null ? shNum.value : undefined;
        const shVal = shNum !== null
          ? (isLiteralPercentFmt(shCell?.numFmt) || isTrueExcelPercentFmt(shCell?.numFmt) || (shNum.rawStr && /%/.test(shNum.rawStr))
              ? normalizePctValue(shNum.value, shCell?.numFmt, shNum.rawStr)
              : shValRaw)
          : undefined;

        const teuRef = teuCell ? { sheet: sheet.name, address: teuCell.address, label: `${nameStr} TEU` } : undefined;
        const revenueRef = revCell ? { sheet: sheet.name, address: revCell.address, label: `${nameStr} Rev` } : undefined;
        const shareRef = shCell ? { sheet: sheet.name, address: shCell.address, label: `${nameStr} Share` } : undefined;
        if (teuRef) refs.push(teuRef);
        if (revenueRef) refs.push(revenueRef);
        if (shareRef) refs.push(shareRef);

        if (teuVal !== undefined && teuVal < 0 && teuRef) pushNegUnique(`${nameStr} Contracted TEU`, teuVal, teuRef);
        if (revVal !== undefined && revVal < 0 && revenueRef) pushNegUnique(`${nameStr} Annual Revenue`, revVal, revenueRef);
        if (shVal !== undefined && shVal < 0 && shareRef) pushNegUnique(`${nameStr} Share`, shVal, shareRef);

        const cleanName = nameStr.replace(/\s*\([^)]*\)\s*$/, "").trim() || nameStr;
        const dedupKey = cleanName.toLowerCase();
        const prevWasSum = linerSummaryMap.get(dedupKey);
        if (prevWasSum === undefined) {
          linerSummaryMap.set(dedupKey, isSummarySheet);
          state.liners.push({
            liner: cleanName,
            linerGroup: normalizeLinerGroup(cleanName),
            creditRating: ratInfo.rating,
            isInvestmentGrade: ratInfo.isIg,
            contractedTeu: teuVal,
            annualRevenue: revVal,
            sharePct: shVal,
            refs,
            teuRef,
            revenueRef,
            shareRef,
          });
        } else if (isSummarySheet && !prevWasSum) {
          linerSummaryMap.set(dedupKey, true);
          const idx = state.liners.findIndex((x) => x.liner.toLowerCase() === dedupKey);
          if (idx >= 0) {
            state.liners[idx] = {
              liner: cleanName,
              linerGroup: normalizeLinerGroup(cleanName),
              creditRating: ratInfo.rating,
              isInvestmentGrade: ratInfo.isIg,
              contractedTeu: teuVal,
              annualRevenue: revVal,
              sharePct: shVal,
              refs,
              teuRef,
              revenueRef,
              shareRef,
            };
          }
        }
      }
      if (linerHeaderRow > 0 && state.liners.length > 0) {
        // RT203-14: Normalize unformatted liner shares uniformly column-wide (if all shares are small decimals summing near 1.0, scale ALL by 100!)
        const shVals = state.liners.map((x) => x.sharePct).filter((x): x is number => x !== undefined && Number.isFinite(x));
        if (shVals.length > 0) {
          const sumRaw = shVals.reduce((a, b) => a + b, 0);
          const maxAbs = Math.max(...shVals.map(Math.abs));
          const isDecimalCol = maxAbs <= 1.5 && Math.abs(sumRaw) > 0 && Math.abs(sumRaw) <= 2.5;
          if (isDecimalCol) {
            for (const x of state.liners) {
              if (x.sharePct !== undefined) x.sharePct *= 100;
            }
          }
        }
      }
    }

    // KPI Row Extraction
    for (let r = 1; r <= maxRow; r++) {
      if (linerHeaderRow > 0 && r >= linerHeaderRow && r <= linerEndRow) continue;
      const cells = rowsMap.get(r);
      if (!cells || cells.length < 2) continue;
      const sorted = [...cells].sort((a, b) => a.col - b.col);

      let labelCell: XlsxCellModel | undefined;
      for (const c of sorted) {
        const s = getCellStr(c);
        if (s && s.length >= 3 && !/^[+-]?[$€£¥₹₩]?\s*[\d,.\s]+%?$/.test(s)) {
          labelCell = c;
          break;
        }
      }
      if (!labelCell) continue;
      const labelText = getCellStr(labelCell);

      const rightCells = sorted.filter((c) => c.col > labelCell!.col);
      let unitHint = "";
      for (const rc of rightCells) {
        const s = getCellStr(rc);
        if (s && /^(?:teu|teus|m\s*teu|k\s*teu|moves\/hr|mph|cranes|m|ft|feet|yrs?|years?|mos\.?|months?|%|\$|usd|eur|gbp|sgd|aed|hkd|aud|cad|\$\/teu|usd\/teu|eur\/teu)$/i.test(s)) {
          unitHint += " " + s;
        }
      }

      const classified = classifyMetricLabel(labelText, unitHint);

      let chosenCell: XlsxCellModel | undefined;
      let chosenNum: { value: number; alreadyScaled: boolean; rawStr?: string } | null = null;
      for (const rc of rightCells) {
        const num = getNumericCellValue(rc);
        if (num !== null) {
          chosenCell = rc;
          chosenNum = num;
          break;
        }
      }

      // RT203-06: Do not award portEvidenceScore for a zero-valued quayCraneCount row on an inland depot!
      if (!NEGATED_PORT_RE.test(labelText) && PORT_ANCHOR_RE.test(labelText)) {
        const isZeroCraneRow = classified?.key === "quayCraneCount" && chosenNum !== null && chosenNum.value === 0;
        if (!isZeroCraneRow) state.portEvidenceScore += 2;
      }

      if (!classified) continue;
      if (!chosenCell || chosenNum === null) continue;

      if (!state.currencyExplicit) {
        const det =
          (chosenNum.rawStr ? detectCurrencyFromText(chosenNum.rawStr) : undefined) ??
          (chosenCell.numFmt ? detectCurrencyFromText(chosenCell.numFmt) : undefined) ??
          detectCurrencyFromText(labelText);
        if (det) { state.currency = det; state.currencyExplicit = true; }
      }

      let finalVal = chosenNum.value;
      if (PCT_KEYS.has(classified.key)) {
        finalVal = normalizePctValue(finalVal, chosenCell.numFmt, chosenNum.rawStr);
      } else {
        finalVal = applyPortUnitConversion(
          classified.key,
          finalVal,
          labelText,
          `${unitHint} ${chosenCell.numFmt ?? ""}`,
          sheetScale,
          chosenNum.alreadyScaled,
        );
      }

      const ref: MarinePortCellRef = { sheet: sheet.name, address: chosenCell.address, label: labelText };
      if (!SIGNED_ALLOWED_KEYS.has(classified.key) && finalVal < 0) {
        pushNegUnique(labelText, finalVal, ref);
      }
      if (classified.key === "realizedRevPerTeu") {
        const ll = labelText.toLowerCase();
        state.realizedRevPerTeuScope = /\b(handling|stevedoring|lift)\b/.test(ll)
          ? "handling"
          : /\b(total|all[-\s]?in|blended|terminal)\b/.test(ll)
            ? "total"
            : "ambiguous";
      }
      recordMetric(state, classified.key, finalVal, ref, isSummarySheet, classified.priority);
    }
  }

  state.terminalType = detectTerminalType(fullBannerText);
  return state;
}

function extractFromPdf(pdf: PdfExtractionResult, opts: MarinePortAuditOptions): PortExtractedState {
  const state: PortExtractedState = {
    liners: [],
    negativeFindings: [],
    warnings: [...(pdf.warnings ?? [])],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    portEvidenceScore: 0,
  };

  let allBanner = pdf.fileName || "";
  if (PORT_ANCHOR_RE.test(allBanner) && !NEGATED_PORT_RE.test(allBanner)) state.portEvidenceScore += 2;

  const pushPdfNegUnique = (label: string, value: number, ref: MarinePortCellRef) => {
    if (!state.negativeFindings.some((f) => f.ref.sheet === ref.sheet && f.ref.address === ref.address)) {
      state.negativeFindings.push({ label, value, ref });
    }
  };

  for (const tbl of pdf.tables) {
    const tBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    allBanner += " " + tBanner;
    if (!NEGATED_PORT_RE.test(tBanner) && PORT_ANCHOR_RE.test(tBanner)) state.portEvidenceScore += 3;
    if (!state.currencyExplicit) {
      const det = detectCurrencyFromText(tBanner);
      if (det) { state.currency = det; state.currencyExplicit = true; }
    }
    if (state.periodLabel === "Current Period") {
      const pm = tBanner.match(DATE_HEADER_RE);
      if (pm) state.periodLabel = pm[1]!.trim();
    }

    const rawBs = Number(tbl.bannerScale ?? 1n);
    const bannerScale = rawBs > 1 ? rawBs : detectUnitScaleFromBanner(tBanner);
    const hdrs = (tbl.headers ?? []).map((h) => cleanText(h).toLowerCase());

    const isLinerTable =
      hdrs.some((h) => /\b(shipping\s*line|ocean\s*carrier|liner|alliance|carrier|offtaker|counterparty|customer)\b/.test(h)) &&
      hdrs.some((h) => /\b(teu|volume|rev|revenue|share|%|rating)\b/.test(h));

    if (isLinerTable) {
      const teuIdx = hdrs.findIndex((h) => /\b(contracted\s*teu|mag\s*teu|teu|volume|throughput)\b/.test(h) && !/\b(rev|tariff|share|%)\b/.test(h));
      const revIdx = hdrs.findIndex((h) => /\b(annual\s*rev|revenue|tsa\s*rev|handling\s*rev)\b/.test(h) && !/\b(share|%|pct)\b/.test(h));
      const shIdx = hdrs.findIndex((h) => /\b(share|%|pct|mix|weight)\b/.test(h) || /\(\s*%\s*\)/.test(h));
      const teuMul = teuIdx >= 0 && /\b(?:m\s*teus?|million|mteu)\b/i.test(hdrs[teuIdx]!) ? 1e6 : teuIdx >= 0 && /\b(?:k\s*teus?|thousand|kteu)\b/i.test(hdrs[teuIdx]!) ? 1e3 : 1;
      const revHdrScale = revIdx >= 0 ? detectUnitScaleFromBanner(tbl.headers?.[revIdx] ?? "") : 1;

      for (const row of tbl.rows) {
        const lbl = cleanText(row.label);
        if (!lbl || /^(?:total|subtotal|sum|average)\b/i.test(lbl)) continue;
        const ratInfo = classifyCreditRating(lbl, true);
        const cleanName = lbl.replace(/\s*\([^)]*\)\s*$/, "").trim() || lbl;
        const refs: MarinePortCellRef[] = [{ sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}`, label: cleanName }];
        let teuVal: number | undefined;
        let revVal: number | undefined;
        let shVal: number | undefined;

        for (const c of row.cells) {
          const v = Number(c.parsed.valueMicro) / 1_000_000;
          if (!Number.isFinite(v)) continue;
          const ch = cleanText(c.colHeader).toLowerCase();
          const cRef: MarinePortCellRef = { sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}C${c.colIndex + 1}`, label: `${cleanName} ${c.colHeader}` };
          if (c.colIndex === shIdx || c.parsed.isPercent || /\b(share|%|pct)\b/.test(ch)) {
            shVal = c.parsed.isPercent ? v : normalizePctValue(v, undefined, c.rawText);
            if (shVal < 0) pushPdfNegUnique(`${cleanName} Share`, shVal, cRef);
          } else if (c.colIndex === revIdx || /\b(rev|revenue)\b/.test(ch)) {
            const cScale = detectUnitScaleFromBanner(c.colHeader) !== 1 ? detectUnitScaleFromBanner(c.colHeader) : revHdrScale !== 1 ? revHdrScale : bannerScale;
            revVal = c.parsed.scaleMultiplier > 1n ? v : v * cScale;
            if (revVal < 0) pushPdfNegUnique(`${cleanName} Annual Revenue`, revVal, cRef);
          } else if (c.colIndex === teuIdx || /\b(teu|volume|throughput)\b/.test(ch)) {
            teuVal = v * teuMul;
            if (teuVal < 0) pushPdfNegUnique(`${cleanName} Contracted TEU`, teuVal, cRef);
          }
        }
        state.liners.push({
          liner: cleanName,
          linerGroup: normalizeLinerGroup(cleanName),
          creditRating: ratInfo.rating,
          isInvestmentGrade: ratInfo.isIg,
          contractedTeu: teuVal,
          annualRevenue: revVal,
          sharePct: shVal,
          refs,
        });
      }
      continue;
    }

    for (const row of tbl.rows) {
      const lbl = cleanText(row.label);
      if (!lbl || row.cells.length === 0) continue;
      if (!NEGATED_PORT_RE.test(lbl) && PORT_ANCHOR_RE.test(lbl)) state.portEvidenceScore += 2;
      const classified = classifyMetricLabel(lbl);
      if (!classified) continue;

      const cell = row.cells[0]!;
      const rawV = Number(cell.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(rawV)) continue;

      if (!state.currencyExplicit) {
        const det = detectCurrencyFromText(cell.rawText) ?? detectCurrencyFromText(lbl);
        if (det) { state.currency = det; state.currencyExplicit = true; }
      }
      const alreadyScaled = cell.parsed.scaleMultiplier > 1n || Number(cell.appliedScale ?? 1n) > 1;
      let finalVal = rawV;
      if (PCT_KEYS.has(classified.key)) {
        finalVal = cell.parsed.isPercent ? rawV : normalizePctValue(rawV, undefined, cell.rawText);
      } else {
        finalVal = applyPortUnitConversion(classified.key, rawV, lbl, cell.colHeader, bannerScale, alreadyScaled);
      }
      const ref: MarinePortCellRef = { sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}C${cell.colIndex + 1}`, label: lbl };
      if (!SIGNED_ALLOWED_KEYS.has(classified.key) && finalVal < 0) {
        pushPdfNegUnique(lbl, finalVal, ref);
      }
      if (classified.key === "realizedRevPerTeu") {
        const ll = lbl.toLowerCase();
        state.realizedRevPerTeuScope = /\b(handling|stevedoring|lift)\b/.test(ll)
          ? "handling"
          : /\b(total|all[-\s]?in|blended|terminal)\b/.test(ll)
            ? "total"
            : "ambiguous";
      }
      recordMetric(state, classified.key, finalVal, ref, true, classified.priority);
    }
  }

  for (const nc of pdf.narrativeClaims ?? []) {
    const txt = nc.contextSnippet ?? "";
    if (!NEGATED_PORT_RE.test(txt) && PORT_ANCHOR_RE.test(txt)) state.portEvidenceScore += 2;
  }

  state.terminalType = detectTerminalType(allBanner);
  return state;
}

function evaluateMarinePort(
  state: PortExtractedState,
  sourceName: string,
  sourceType: "xlsx" | "pdf",
  opts: MarinePortAuditOptions,
): MarinePortAuditReport {
  const minUtil = opts.minUtilizationPct ?? 65.0;
  const failUtil = opts.failUtilizationPct ?? 45.0;
  const minCrane = opts.minCraneMph ?? 28.0;
  const failCrane = opts.failCraneMph ?? 18.0;
  const minMag = opts.minMagSharePct ?? 65.0;
  const failMag = opts.failMagSharePct ?? 40.0;
  const minEbitdaMargin = opts.minEbitdaMarginPct ?? 45.0;
  const failEbitdaMargin = opts.failEbitdaMarginPct ?? 25.0;
  const maxLtc = opts.maxLtcPct ?? 65.0;
  const failLtc = opts.failLtcPct ?? 75.0;
  const minDscr = opts.minDscr ?? 1.40;
  const failDscr = opts.failDscr ?? 1.15;
  const minLlcr = opts.minLlcr ?? 1.50;
  const failLlcr = opts.failLlcr ?? 1.25;
  const minDsraMonths = opts.minDsraMonths ?? 6.0;
  const failDsraMonths = opts.failDsraMonths ?? 3.0;
  const minConcBuf = opts.minConcessionBufferYrs ?? 7.0;
  const minWalt = opts.minTsaWaltYrs ?? 7.0;
  const failWalt = opts.failTsaWaltYrs ?? 3.0;
  const minIg = opts.minIgLinerSharePct ?? 70.0;
  const failIg = opts.failIgLinerSharePct ?? 40.0;
  const maxLiner = opts.maxLinerSharePct ?? 45.0;
  const failLiner = opts.failLinerSharePct ?? 65.0;
  const materiality = opts.materiality ?? 50_000;
  const ccy = state.currency;

  const v = (k: MetricKey): number | undefined => state[k]?.value;
  const refOf = (...keys: MetricKey[]): MarinePortCellRef[] =>
    keys.map((k) => state[k]?.ref).filter((r): r is MarinePortCellRef => Boolean(r));

  const checks: MarinePortCheck[] = [];
  const warnings = [...state.warnings];

  const capTeuVal = v("designCapacityTeu");
  const thruTeuVal = v("annualThroughputTeu");
  const utilVal =
    v("terminalUtilizationPct") ??
    (capTeuVal !== undefined && thruTeuVal !== undefined && capTeuVal > 0 ? (thruTeuVal / capTeuVal) * 100 : undefined);

  const totalRevVal = v("totalRevenue");
  const ebitdaVal =
    v("ebitda") ??
    (totalRevVal !== undefined && v("totalOpex") !== undefined ? totalRevVal - v("totalOpex")! : undefined);
  const ebitdaMarginVal =
    v("ebitdaMarginPct") ??
    (ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0 ? (ebitdaVal / totalRevVal) * 100 : undefined);

  const cfadsVal =
    v("cfads") ??
    (ebitdaVal !== undefined && (v("craneOverhaulCapex") !== undefined || v("cashTaxes") !== undefined)
      ? ebitdaVal - (v("craneOverhaulCapex") ?? 0) - (v("cashTaxes") ?? 0)
      : undefined);

  const ltcVal =
    v("ltcPct") ??
    (v("seniorDebt") !== undefined && v("totalProjectCapex") !== undefined && v("totalProjectCapex")! > 0
      ? (v("seniorDebt")! / v("totalProjectCapex")!) * 100
      : undefined);

  const dscrVal =
    v("dscr") ??
    (cfadsVal !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0
      ? cfadsVal / v("annualDebtService")!
      : undefined);

  const dsraMonthsVal =
    v("dsraMonths") ??
    (v("dsraBalance") !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0
      ? (v("dsraBalance")! / v("annualDebtService")!) * 12
      : undefined);

  // Liner / Shipping-Alliance schedule aggregation
  const repIgShareVal = v("igLinerSharePct");
  const repMaxLinerShareVal = v("maxLinerSharePct");
  let igShareVal = repIgShareVal;
  let maxLinerShareVal = repMaxLinerShareVal;
  let maxLinerName: string | undefined;
  let derivedIgShareVal: number | undefined;
  let derivedTopShareVal: number | undefined;
  let linerHasExplicitShares = false;
  let linerTotalShare = 0;

  if (state.liners.length > 0) {
    linerHasExplicitShares = state.liners.some((l) => l.sharePct !== undefined);
    const totRev = state.liners.reduce((a, l) => a + (l.annualRevenue && l.annualRevenue > 0 ? l.annualRevenue : 0), 0);
    const totTeu = state.liners.reduce((a, l) => a + (l.contractedTeu && l.contractedTeu > 0 ? l.contractedTeu : 0), 0);

    for (const l of state.liners) {
      if (l.sharePct === undefined) {
        if (totRev > 0 && l.annualRevenue !== undefined && l.annualRevenue >= 0) l.sharePct = (l.annualRevenue / totRev) * 100;
        else if (totTeu > 0 && l.contractedTeu !== undefined && l.contractedTeu >= 0) l.sharePct = (l.contractedTeu / totTeu) * 100;
      }
    }

    linerTotalShare = state.liners.reduce((a, l) => a + (l.sharePct && l.sharePct > 0 ? l.sharePct : 0), 0);
    if (linerHasExplicitShares && Math.abs(linerTotalShare - 100) > 2.5) {
      warnings.push(`Shipping-line schedule shares sum to ${linerTotalShare.toFixed(1)}% (expected ~100.0%).`);
    }

    const groupTotals = new Map<string, { share: number; display: string }>();
    let igSum = 0;
    let ratedOrNr = 0;
    let igCount = 0;
    let ratedCount = 0;
    for (const l of state.liners) {
      const sh = l.sharePct ?? 0;
      const g = groupTotals.get(l.linerGroup);
      if (g) g.share += sh;
      else groupTotals.set(l.linerGroup, { share: sh, display: l.liner });
      if (l.isInvestmentGrade === true) { igSum += sh; ratedOrNr += sh; igCount++; ratedCount++; }
      else if (l.isInvestmentGrade === false || l.creditRating === "NR") { ratedOrNr += sh; ratedCount++; }
    }
    if (linerTotalShare > 0 && ratedOrNr > 0) {
      derivedIgShareVal = (igSum / linerTotalShare) * 100;
      if (igShareVal === undefined) igShareVal = derivedIgShareVal;
    } else if (linerTotalShare === 0 && ratedCount > 0) {
      derivedIgShareVal = (igCount / ratedCount) * 100;
      if (igShareVal === undefined) igShareVal = derivedIgShareVal;
    }
    let topShare = -1;
    let topDisplay = "";
    for (const g of groupTotals.values()) {
      if (g.share > topShare) { topShare = g.share; topDisplay = g.display; }
    }
    if (topShare >= 0) {
      derivedTopShareVal = topShare;
      if (maxLinerShareVal === undefined) maxLinerShareVal = topShare;
      maxLinerName = topDisplay;
    }
  }

  const coreMetricCount = [
    capTeuVal, thruTeuVal, utilVal, v("quayCraneCount"), v("craneProductivityMph"),
    totalRevVal, v("totalOpex"), ebitdaVal, cfadsVal, v("totalProjectCapex"),
    v("seniorDebt"), dscrVal, v("llcr"), dsraMonthsVal, v("concessionLifeYrs"), v("tsaWaltYrs"),
  ].filter((x) => x !== undefined).length;

  // Strictly marine-port / container-terminal-exclusive metrics (never generic warehouse/logistics!)
  const portSpecificCount = [
    v("quayCraneCount"),
    v("craneProductivityMph"),
    v("berthDraftMeters"),
    v("quayLengthMeters"),
    v("realizedRevPerTeu"),
    v("containerHandlingRevenue"),
    v("stevedoringLaborExpense"),
    v("quayDredgingCapex"),
    v("stsCraneAutomationCapex"),
  ].filter((x) => x !== undefined).length;

  const isInsufficient = coreMetricCount < 3 || (state.portEvidenceScore === 0 && portSpecificCount < 2);

  // 1. PRT-01: Terminal TEU Capacity, Utilization, Quay Crane Productivity & Berth Draft
  const craneMph = v("craneProductivityMph");
  const draftM = v("berthDraftMeters");
  const craneCnt = v("quayCraneCount");
  const quayLenM = v("quayLengthMeters");
  if (capTeuVal !== undefined || thruTeuVal !== undefined || utilVal !== undefined || craneMph !== undefined || draftM !== undefined || craneCnt !== undefined || quayLenM !== undefined) {
    let status: MarinePortCheckStatus = "PASS";
    const notes: string[] = [];

    if (capTeuVal !== undefined && capTeuVal <= 0) {
      status = "FAIL";
      notes.push(`Design Capacity ${capTeuVal} TEU (<= 0)`);
    }
    if (craneCnt !== undefined && craneCnt <= 0) {
      status = "FAIL";
      notes.push(`STS Quay Cranes ${craneCnt} (<= 0)`);
    }
    if (quayLenM !== undefined && quayLenM <= 0) {
      status = "FAIL";
      notes.push(`Quay Wall Length ${quayLenM}m (<= 0)`);
    }
    if (capTeuVal !== undefined && thruTeuVal !== undefined && capTeuVal > 0) {
      const calcUtil = (thruTeuVal / capTeuVal) * 100;
      notes.push(`Throughput ${fmtTeu(thruTeuVal)} / ${fmtTeu(capTeuVal)} (${calcUtil.toFixed(1)}%)`);
      if (v("terminalUtilizationPct") !== undefined && Math.abs(calcUtil - v("terminalUtilizationPct")!) > 1.0) {
        status = "FAIL";
        notes.push(`Reported Util ${v("terminalUtilizationPct")!.toFixed(1)}% vs TEU/Cap ${calcUtil.toFixed(1)}%`);
      }
    } else if (utilVal !== undefined) {
      notes.push(`Terminal Util ${utilVal.toFixed(1)}%`);
    }
    if (utilVal !== undefined) {
      if (utilVal > 100.0 || utilVal < failUtil) status = "FAIL";
      else if ((utilVal > 92.0 || utilVal < minUtil) && status === "PASS") status = "WATCH";
    }
    if (craneMph !== undefined) {
      notes.push(`Quay Cranes ${craneMph.toFixed(1)} moves/hr`);
      if (craneMph < failCrane || craneMph > 65) status = "FAIL";
      else if (craneMph < minCrane && status === "PASS") status = "WATCH";
    }
    if (draftM !== undefined) {
      notes.push(`Draft ${draftM.toFixed(1)}m`);
      if (draftM <= 0 || draftM > 35) status = "FAIL";
    }

    checks.push({
      id: "PRT-01",
      category: "Terminal Throughput & Quay Physics",
      title: "Container Terminal TEU Utilization, Quay Crane Productivity & Berth Draft",
      status,
      expected: `Util ${minUtil.toFixed(0)}–92%, Crane >= ${minCrane.toFixed(0)} moves/hr`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Container terminal throughput, quay-crane productivity, and berth draft satisfy institutional maritime benchmarks (${notes.join("; ")}).`
          : `Terminal utilization imbalance, congestion, or sub-threshold quay-crane productivity (${notes.join("; ")}).`,
      refs: refOf("designCapacityTeu", "annualThroughputTeu", "terminalUtilizationPct", "quayCraneCount", "craneProductivityMph", "berthDraftMeters", "quayLengthMeters"),
    });
  }

  // 2. PRT-02: Stevedoring, Storage/Demurrage, Reefer & Marine Services Revenue Tie
  const revComps = [
    { label: "Container Handling", val: v("containerHandlingRevenue") },
    { label: "Storage & Demurrage", val: v("storageDemurrageRevenue") },
    { label: "Reefer & VAS", val: v("reeferValueAddedRevenue") },
    { label: "Marine & Berth", val: v("marineBerthRevenue") },
  ].filter((x) => x.val !== undefined);

  const canCheckTeuRev = thruTeuVal !== undefined && v("realizedRevPerTeu") !== undefined && (totalRevVal !== undefined || v("containerHandlingRevenue") !== undefined);
  if ((totalRevVal !== undefined && revComps.length > 0) || canCheckTeuRev) {
    const sumRev = revComps.reduce((a, b) => a + b.val!, 0);
    let status: MarinePortCheckStatus = "PASS";
    let detail = "";
    let hasTotalRevPart = false;

    if (totalRevVal !== undefined && revComps.length > 0) {
      hasTotalRevPart = true;
      const diff = sumRev - totalRevVal;
      const singleExceeds = revComps.some((c) => c.val! - totalRevVal > materiality);
      if (singleExceeds) {
        status = "FAIL";
        detail = `Single terminal revenue stream exceeds Total Terminal Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      } else if (revComps.length >= 2) {
        if (Math.abs(diff) > materiality) {
          status = "FAIL";
          detail = `Sum of terminal revenue streams (${fmtMoney(sumRev, ccy)}) differs from Total Revenue (${fmtMoney(totalRevVal, ccy)}) by ${fmtMoney(diff, ccy)}.`;
        } else {
          detail = `Container terminal revenue stack ties cleanly (${revComps.map((c) => `${c.label} ${fmtMoney(c.val!, ccy)}`).join(" + ")} = ${fmtMoney(totalRevVal, ccy)}).`;
        }
      } else {
        detail = `Reported stream ${revComps[0]!.label} (${fmtMoney(revComps[0]!.val!, ccy)}) is bounded within Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      }
    }
    let teuMismatch = false;
    let teuExpectedStr: string | undefined;
    let teuActualStr: string | undefined;
    if (canCheckTeuRev) {
      const calcRev = thruTeuVal! * v("realizedRevPerTeu")!;
      const scope = state.realizedRevPerTeuScope ?? "ambiguous";
      const tolOf = (refV: number) => Math.max(materiality, 0.05 * Math.max(Math.abs(refV), Math.abs(calcRev)));
      const matchesTotal = totalRevVal !== undefined && Math.abs(calcRev - totalRevVal) <= tolOf(totalRevVal);
      const matchesHandling = v("containerHandlingRevenue") !== undefined && Math.abs(calcRev - v("containerHandlingRevenue")!) <= tolOf(v("containerHandlingRevenue")!);
      let okTie: boolean;
      let targetRev: number;
      if (scope === "handling" && v("containerHandlingRevenue") !== undefined) {
        okTie = matchesHandling;
        targetRev = v("containerHandlingRevenue")!;
      } else if (scope === "total" && totalRevVal !== undefined) {
        okTie = matchesTotal;
        targetRev = totalRevVal;
      } else {
        okTie = matchesTotal || matchesHandling;
        targetRev = v("containerHandlingRevenue") ?? totalRevVal!;
      }
      if (!okTie) {
        status = "FAIL";
        teuMismatch = true;
        teuExpectedStr = fmtMoney(calcRev, ccy);
        teuActualStr = fmtMoney(targetRev, ccy);
        const teuMsg = `Implied TEU × Revenue/TEU (${teuExpectedStr}) diverges from reported ${scope === "handling" ? "container handling" : scope === "total" ? "total terminal" : "terminal"} revenue (${teuActualStr}).`;
        detail = hasTotalRevPart ? `${detail} ${teuMsg}` : teuMsg;
      } else if (!hasTotalRevPart) {
        detail = `Throughput × realized Revenue/TEU reconciliation verified (${fmtMoney(calcRev, ccy)}).`;
      }
    }
    checks.push({
      id: "PRT-02",
      category: "Stevedoring & Tariff Revenue",
      title: "Container Handling, Storage/Demurrage, Reefer & Marine Services Revenue Tie",
      status,
      expected: teuMismatch && teuExpectedStr ? teuExpectedStr : totalRevVal !== undefined ? fmtMoney(totalRevVal, ccy) : fmtMoney(thruTeuVal! * v("realizedRevPerTeu")!, ccy),
      actual: teuMismatch && teuActualStr ? teuActualStr : totalRevVal !== undefined && revComps.length > 0 ? fmtMoney(sumRev, ccy) : fmtMoney(v("containerHandlingRevenue") ?? totalRevVal!, ccy),
      detail,
      refs: refOf("containerHandlingRevenue", "storageDemurrageRevenue", "reeferValueAddedRevenue", "marineBerthRevenue", "totalRevenue", "annualThroughputTeu", "realizedRevPerTeu"),
    });
  }

  // 3. PRT-02B: Minimum Annual Guarantee (MAG) / Contracted Liner Volume Share
  if (v("magContractedSharePct") !== undefined) {
    const ms = v("magContractedSharePct")!;
    let status: MarinePortCheckStatus = "PASS";
    if (ms > 100.5 || ms < failMag) status = "FAIL";
    else if (ms < minMag) status = "WATCH";
    checks.push({
      id: "PRT-02B",
      category: "Stevedoring & Tariff Revenue",
      title: "Minimum Annual Guarantee (MAG) & Contracted Shipping-Line Volume Share",
      status,
      expected: `MAG Share >= ${minMag.toFixed(0)}%`,
      actual: `${ms.toFixed(1)}%`,
      detail:
        status === "PASS"
          ? `Strong shipping-line MAG volume coverage (${ms.toFixed(1)}%) insulates port cash flows against trade-cycle dips.`
          : `Elevated spot container volume exposure (${ms.toFixed(1)}% MAG vs ${minMag.toFixed(0)}% target).`,
      refs: refOf("magContractedSharePct"),
    });
  }

  // 4. PRT-03: Concession Royalty, Stevedoring Labor, Crane O&M, EBITDA Margin & Overhaul CFADS
  const opexComps = [
    { label: "Concession Royalty", val: v("concessionRoyaltyFee") },
    { label: "Stevedoring Labor", val: v("stevedoringLaborExpense") },
    { label: "Energy & Crane O&M", val: v("energyCraneMaintenanceExpense") },
    { label: "G&A", val: v("gaExpense") },
  ].filter((x) => x.val !== undefined);

  if (v("totalOpex") !== undefined || ebitdaVal !== undefined || cfadsVal !== undefined) {
    let status: MarinePortCheckStatus = "PASS";
    const notes: string[] = [];
    const totOpex = v("totalOpex");

    if (totOpex !== undefined && opexComps.length > 0) {
      const sumOpex = opexComps.reduce((a, b) => a + b.val!, 0);
      if (opexComps.some((c) => c.val! - totOpex > materiality)) {
        status = "FAIL";
        notes.push(`Single OpEx line exceeds Total OpEx (${fmtMoney(totOpex, ccy)})`);
      } else if (opexComps.length >= 2 && Math.abs(sumOpex - totOpex) > materiality) {
        status = "FAIL";
        notes.push(`OpEx sum ${fmtMoney(sumOpex, ccy)} vs Total OpEx ${fmtMoney(totOpex, ccy)}`);
      }
    }
    if (totalRevVal !== undefined && totOpex !== undefined && v("ebitda") !== undefined) {
      const calcEbitda = totalRevVal - totOpex;
      if (Math.abs(calcEbitda - v("ebitda")!) > materiality) {
        status = "FAIL";
        notes.push(`Rev - OpEx (${fmtMoney(calcEbitda, ccy)}) != EBITDA (${fmtMoney(v("ebitda")!, ccy)})`);
      }
    }
    if (totalRevVal !== undefined && totalRevVal <= 0 && ((ebitdaVal !== undefined && ebitdaVal < 0) || (totOpex !== undefined && totOpex > 0))) {
      status = "FAIL";
      notes.push(`Non-positive Total Revenue (${fmtMoney(totalRevVal, ccy)}) with operating deficit`);
    }
    if (ebitdaMarginVal !== undefined) {
      notes.push(`EBITDA Margin ${ebitdaMarginVal.toFixed(1)}%`);
      if (v("ebitdaMarginPct") !== undefined && ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0) {
        const calcM = (ebitdaVal / totalRevVal) * 100;
        if (Math.abs(calcM - v("ebitdaMarginPct")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported EBITDA Margin ${v("ebitdaMarginPct")!.toFixed(1)}% vs EBITDA/Rev ${calcM.toFixed(1)}%`);
        }
      }
      if (ebitdaMarginVal > 100.5 || ebitdaMarginVal < failEbitdaMargin) status = "FAIL";
      else if (ebitdaMarginVal < minEbitdaMargin && status === "PASS") status = "WATCH";
    }
    if (ebitdaVal !== undefined && v("cfads") !== undefined) {
      if (v("craneOverhaulCapex") !== undefined || v("cashTaxes") !== undefined) {
        const calcCfads = ebitdaVal - (v("craneOverhaulCapex") ?? 0) - (v("cashTaxes") ?? 0);
        if (Math.abs(calcCfads - v("cfads")!) > materiality) {
          status = "FAIL";
          notes.push(`EBITDA - Crane Overhaul - Taxes (${fmtMoney(calcCfads, ccy)}) != CFADS (${fmtMoney(v("cfads")!, ccy)})`);
        } else {
          notes.push(`CFADS ${fmtMoney(v("cfads")!, ccy)} tied`);
        }
      } else if (v("cfads")! > ebitdaVal + materiality) {
        status = "FAIL";
        notes.push(`CFADS (${fmtMoney(v("cfads")!, ccy)}) exceeds EBITDA (${fmtMoney(ebitdaVal, ccy)})`);
      }
    }

    const noteSuffix = notes.length > 0 ? ` (${notes.join("; ")})` : "";
    checks.push({
      id: "PRT-03",
      category: "Port OpEx & CFADS",
      title: "Concession Fee, Stevedoring Labor, EBITDA Margin & Crane-Overhaul CFADS Bridge",
      status,
      expected: `EBITDA Margin >= ${minEbitdaMargin.toFixed(1)}%, Exact CFADS Tie`,
      actual: notes.join(" · ") || (ebitdaVal !== undefined ? fmtMoney(ebitdaVal, ccy) : "—"),
      detail:
        status === "PASS"
          ? `Port concession fees, stevedoring labor, EBITDA margin, and crane-overhaul CFADS bridge reconcile cleanly${noteSuffix}.`
          : `OpEx/CFADS reconciliation mismatch or sub-threshold port terminal EBITDA margin${noteSuffix}.`,
      refs: refOf("totalRevenue", "concessionRoyaltyFee", "stevedoringLaborExpense", "energyCraneMaintenanceExpense", "gaExpense", "totalOpex", "ebitda", "ebitdaMarginPct", "craneOverhaulCapex", "cashTaxes", "cfads"),
    });
  }

  // 5. PRT-04: Quay/Dredging + STS/ASC Automation Cranes + Yard/Intermodal CapEx Tie & LTC
  const capexComps = [
    { label: "Quay Wall & Dredging", val: v("quayDredgingCapex") },
    { label: "STS/ASC Cranes & Automation", val: v("stsCraneAutomationCapex") },
    { label: "Yard & Intermodal Rail", val: v("yardIntermodalRailCapex") },
  ].filter((x) => x.val !== undefined);

  if (v("totalProjectCapex") !== undefined || ltcVal !== undefined) {
    let status: MarinePortCheckStatus = "PASS";
    const notes: string[] = [];
    const totCapex = v("totalProjectCapex");

    if (totCapex !== undefined && totCapex <= 0 && ((v("seniorDebt") ?? 0) > 0 || (ltcVal ?? 0) > 0)) {
      status = "FAIL";
      notes.push(`Total CapEx (${fmtMoney(totCapex, ccy)}) <= 0 with positive Senior Debt / LTC`);
    }
    if (totCapex !== undefined && capexComps.length > 0) {
      const sumC = capexComps.reduce((a, b) => a + b.val!, 0);
      if (capexComps.some((c) => c.val! - totCapex > materiality)) {
        status = "FAIL";
        notes.push(`Single CapEx segment exceeds Total CapEx (${fmtMoney(totCapex, ccy)})`);
      } else if (capexComps.length >= 2 && Math.abs(sumC - totCapex) > materiality) {
        status = "FAIL";
        notes.push(`CapEx sum ${fmtMoney(sumC, ccy)} vs Total CapEx ${fmtMoney(totCapex, ccy)}`);
      } else {
        notes.push(`CapEx ${fmtMoney(totCapex, ccy)} tied`);
      }
    }
    if (ltcVal !== undefined) {
      notes.push(`LTC ${ltcVal.toFixed(1)}%`);
      if (v("seniorDebt") !== undefined && totCapex !== undefined && totCapex > 0 && v("ltcPct") !== undefined) {
        const calcLtc = (v("seniorDebt")! / totCapex) * 100;
        if (Math.abs(calcLtc - v("ltcPct")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported LTC ${v("ltcPct")!.toFixed(1)}% vs Debt/CapEx ${calcLtc.toFixed(1)}%`);
        }
      }
      if (ltcVal > failLtc || ltcVal > 100) status = "FAIL";
      else if (ltcVal > maxLtc && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "PRT-04",
      category: "Quay & Crane CapEx & Leverage",
      title: "Quay/Dredging, STS/ASC Automation & Yard CapEx Tie & Loan-to-Cost (LTC)",
      status,
      expected: `CapEx Tie & LTC <= ${maxLtc.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Quay-wall, dredging, and STS/ASC crane CapEx tie cleanly and senior debt leverage fits port-concession guidelines (${notes.join("; ")}).`
          : `Port CapEx tie break or elevated Loan-to-Cost leverage (${notes.join("; ")}).`,
      refs: refOf("quayDredgingCapex", "stsCraneAutomationCapex", "yardIntermodalRailCapex", "totalProjectCapex", "seniorDebt", "ltcPct"),
    });
  }

  // 6. PRT-05: Project DSCR, LLCR & DSRA Runway
  if (dscrVal !== undefined || v("llcr") !== undefined || dsraMonthsVal !== undefined) {
    let status: MarinePortCheckStatus = "PASS";
    const notes: string[] = [];

    if (v("annualDebtService") !== undefined && v("annualDebtService")! <= 0 && ((dscrVal !== undefined && dscrVal > 0) || (dsraMonthsVal !== undefined && dsraMonthsVal > 0))) {
      status = "FAIL";
      notes.push(`Annual Debt Service (${fmtMoney(v("annualDebtService")!, ccy)}) <= 0 contradicts positive DSCR/DSRA runway`);
    }
    if (dscrVal !== undefined) {
      notes.push(`DSCR ${dscrVal.toFixed(2)}x`);
      if (cfadsVal !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0 && v("dscr") !== undefined) {
        const calcDscr = cfadsVal / v("annualDebtService")!;
        if (Math.abs(calcDscr - v("dscr")!) > 0.03) {
          status = "FAIL";
          notes.push(`Reported DSCR ${v("dscr")!.toFixed(2)}x vs CFADS/DS ${calcDscr.toFixed(2)}x`);
        }
      }
      if (dscrVal < failDscr) status = "FAIL";
      else if (dscrVal < minDscr && status === "PASS") status = "WATCH";
    }
    if (v("llcr") !== undefined) {
      const llcr = v("llcr")!;
      notes.push(`LLCR ${llcr.toFixed(2)}x`);
      if (llcr < failLlcr) status = "FAIL";
      else if (llcr < minLlcr && status === "PASS") status = "WATCH";
    }
    if (dsraMonthsVal !== undefined) {
      notes.push(`DSRA ${dsraMonthsVal.toFixed(1)} mos`);
      if (v("dsraMonths") !== undefined && v("dsraBalance") !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0) {
        const calcMos = (v("dsraBalance")! / v("annualDebtService")!) * 12;
        if (Math.abs(calcMos - v("dsraMonths")!) > 0.1) {
          status = "FAIL";
          notes.push(`Reported DSRA ${v("dsraMonths")!.toFixed(1)} mos vs Balance/DS ${calcMos.toFixed(1)} mos`);
        }
      }
      if (dsraMonthsVal < failDsraMonths) status = "FAIL";
      else if (dsraMonthsVal < minDsraMonths && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "PRT-05",
      category: "Debt Service Coverage",
      title: "Project DSCR, LLCR & Debt Service Reserve Runway",
      status,
      expected: `DSCR >= ${minDscr.toFixed(2)}x, LLCR >= ${minLlcr.toFixed(2)}x, DSRA >= ${minDsraMonths.toFixed(0)} mos`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Port concession coverage ratios and DSRA liquidity satisfy investment-grade infrastructure covenants (${notes.join("; ")}).`
          : `Coverage ratio mismatch or DSRA shortfall breaches maritime project-finance covenants (${notes.join("; ")}).`,
      refs: refOf("cfads", "annualDebtService", "dscr", "llcr", "dsraBalance", "dsraMonths"),
    });
  }

  // 7. PRT-06: Port Authority Concession Tail & Shipping-Line TSA WALT
  if (v("concessionLifeYrs") !== undefined || v("tsaWaltYrs") !== undefined || v("debtTenorYrs") !== undefined) {
    let status: MarinePortCheckStatus = "PASS";
    const notes: string[] = [];
    const concYrs = v("concessionLifeYrs");
    const debtYrs = v("debtTenorYrs");
    const waltYrs = v("tsaWaltYrs");

    if (debtYrs !== undefined && debtYrs <= 0) {
      status = "FAIL";
      notes.push(`Senior Debt Tenor ${debtYrs.toFixed(1)}y (<= 0)`);
    }
    if (concYrs !== undefined && concYrs <= 0) {
      status = "FAIL";
      notes.push(`Port Concession ${concYrs.toFixed(1)}y (expired/non-positive)`);
    } else if (concYrs !== undefined && debtYrs !== undefined) {
      const tail = concYrs - debtYrs;
      notes.push(`Concession ${concYrs.toFixed(1)}y vs Debt ${debtYrs.toFixed(1)}y (Tail ${tail >= 0 ? "+" : ""}${tail.toFixed(1)}y)`);
      if (tail < 0) status = "FAIL";
      else if (tail < minConcBuf && status === "PASS") status = "WATCH";
    } else if (concYrs !== undefined) {
      notes.push(`Concession ${concYrs.toFixed(1)}y`);
    }
    if (waltYrs !== undefined) {
      notes.push(`TSA WALT ${waltYrs.toFixed(1)}y`);
      if (waltYrs < failWalt) status = "FAIL";
      else if (waltYrs < minWalt && status === "PASS") status = "WATCH";
      if (concYrs !== undefined && concYrs > 0 && waltYrs > concYrs + 0.5) {
        status = "FAIL";
        notes.push(`TSA WALT (${waltYrs.toFixed(1)}y) exceeds Port Concession (${concYrs.toFixed(1)}y)`);
      }
    }

    checks.push({
      id: "PRT-06",
      category: "Port Concession & TSA Tenor",
      title: "Port Authority Concession Tail & Shipping-Line TSA WALT",
      status,
      expected: `Concession >= Debt + ${minConcBuf.toFixed(0)}y, WALT >= ${minWalt.toFixed(1)}y`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Port authority concession tail cushion and shipping-line TSA WALT eliminate refinancing tail risk (${notes.join("; ")}).`
          : `Port concession tail buffer or shipping-line TSA WALT falls below institutional standards (${notes.join("; ")}).`,
      refs: refOf("concessionLifeYrs", "debtTenorYrs", "tsaWaltYrs"),
    });
  }

  // 8. PRT-07: Shipping-Alliance / Ocean-Carrier Credit Quality & Concentration
  if (igShareVal !== undefined || maxLinerShareVal !== undefined || (linerHasExplicitShares && Math.abs(linerTotalShare - 100) > 2.5)) {
    let status: MarinePortCheckStatus = "PASS";
    const notes: string[] = [];
    if (linerHasExplicitShares && Math.abs(linerTotalShare - 100) > 2.5) {
      notes.push(`Schedule Shares Sum ${linerTotalShare.toFixed(1)}%`);
      if (linerTotalShare > 105 || linerTotalShare < 95) status = "FAIL";
      else if (status === "PASS") status = "WATCH";
    }
    if (igShareVal !== undefined) {
      notes.push(`IG Mix ${igShareVal.toFixed(1)}%`);
      if (repIgShareVal !== undefined && derivedIgShareVal !== undefined && Math.abs(derivedIgShareVal - repIgShareVal) > 1.0) {
        status = "FAIL";
        notes.push(`Reported IG ${repIgShareVal.toFixed(1)}% vs Schedule IG ${derivedIgShareVal.toFixed(1)}%`);
      }
      const effIg = derivedIgShareVal !== undefined ? Math.min(igShareVal, derivedIgShareVal) : igShareVal;
      if (igShareVal > 100.5 || effIg < failIg) status = "FAIL";
      else if (effIg < minIg && status === "PASS") status = "WATCH";
    }
    if (maxLinerShareVal !== undefined) {
      notes.push(`Top Liner ${maxLinerName ? `${maxLinerName} ` : ""}${maxLinerShareVal.toFixed(1)}%`);
      if (repMaxLinerShareVal !== undefined && derivedTopShareVal !== undefined && Math.abs(derivedTopShareVal - repMaxLinerShareVal) > 1.0) {
        status = "FAIL";
        notes.push(`Reported Top ${repMaxLinerShareVal.toFixed(1)}% vs Schedule Top ${derivedTopShareVal.toFixed(1)}%`);
      }
      const effMax = derivedTopShareVal !== undefined ? Math.max(maxLinerShareVal, derivedTopShareVal) : maxLinerShareVal;
      if (effMax > failLiner) status = "FAIL";
      else if (effMax > maxLiner && status === "PASS") status = "WATCH";
    }
    const lRefs = [
      ...refOf("igLinerSharePct", "maxLinerSharePct"),
      ...state.liners.slice(0, 6).flatMap((l) => l.refs.slice(0, 1)),
    ];
    checks.push({
      id: "PRT-07",
      category: "Shipping-Line Credit Mix",
      title: "Shipping-Alliance & Ocean-Carrier IG Credit Mix & Concentration",
      status,
      expected: `IG >= ${minIg.toFixed(0)}%, Max Liner <= ${maxLiner.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Anchor shipping alliances and ocean carriers exhibit investment-grade credit quality and controlled concentration (${notes.join("; ")}).`
          : `Sub-investment-grade liner exposure, schedule sum mismatch, or reported-vs-schedule discrepancy (${notes.join("; ")}).`,
      refs: lRefs,
    });
  }

  // 9. PRT-NEG: Non-Negativity Gate (skipped when INCOMPLETE)
  if (state.negativeFindings.length > 0 && !isInsufficient) {
    const sample = state.negativeFindings
      .slice(0, 4)
      .map((f) => `${f.label}=${f.value}`)
      .join(", ");
    checks.push({
      id: "PRT-NEG",
      category: "Model Integrity",
      title: "Physical Capacity, Revenue, CapEx & Debt Non-Negativity Gate",
      status: "FAIL",
      expected: "All physical TEU, revenue, OpEx, CapEx & debt lines >= 0",
      actual: `${state.negativeFindings.length} negative line(s): ${sample}`,
      detail: `Negative values detected in non-negative container-port/concession fields (${sample}).`,
      refs: state.negativeFindings.slice(0, 6).map((f) => f.ref),
    });
  }

  // 10. PRT-INTEGRITY: Formula Error & Stale Cache Gate (skipped when INCOMPLETE)
  if (sourceType === "xlsx" && !isInsufficient) {
    const hasErr = state.formulaErrorCount > 0;
    const hasStale = state.staleCacheCount > 0;
    const status: MarinePortCheckStatus = hasErr ? "FAIL" : hasStale ? "WATCH" : "PASS";
    checks.push({
      id: "PRT-INTEGRITY",
      category: "Model Integrity",
      title: "Formula Error & Stale Cached Value Integrity Gate",
      status,
      expected: "0 Formula Errors, 0 Stale Caches",
      actual: `${state.formulaErrorCount} error(s), ${state.staleCacheCount} stale cache(s)`,
      detail:
        status === "PASS"
          ? "Zero Excel formula errors and zero stale cached values across the Container-Port / Marine-Terminal workbook."
          : `Workbook integrity issue: ${state.formulaErrorCount} formula error(s) and ${state.staleCacheCount} stale cached value(s) detected.`,
      refs: [...state.formulaErrorRefs.slice(0, 6), ...state.staleCacheRefs.slice(0, 4)],
    });
  }

  if (isInsufficient) {
    checks.length = 0;
  }

  let passCount = 0;
  let watchCount = 0;
  let failCount = 0;
  for (const ch of checks) {
    if (ch.status === "PASS") passCount++;
    else if (ch.status === "WATCH") watchCount++;
    else failCount++;
  }

  let overallStatus: MarinePortOverallStatus;
  if (isInsufficient || checks.length === 0) {
    overallStatus = "INCOMPLETE";
    warnings.push("Insufficient container-port / marine-terminal metrics detected. Provide TEU capacity/throughput, quay-crane metrics, terminal revenue/OpEx, CapEx, DSCR, or port-concession life.");
  } else if (failCount > 0) {
    overallStatus = "FAIL";
  } else if (watchCount > 0) {
    overallStatus = "WATCH";
  } else {
    overallStatus = "PASS";
  }

  let portScore = overallStatus === "INCOMPLETE" ? 0 : Math.max(0, 100 - failCount * 20 - watchCount * 8);
  if (state.formulaErrorCount > 0 && overallStatus !== "INCOMPLETE") portScore = Math.min(portScore, 45);
  const portGrade: MarinePortMetrics["portGrade"] =
    overallStatus === "INCOMPLETE"
      ? "F"
      : portScore >= 95
        ? "A+"
        : portScore >= 85
          ? "A"
          : portScore >= 75
            ? "B"
            : portScore >= 65
              ? "C"
              : portScore >= 50
                ? "D"
                : "F";

  return {
    engineVersion: CROSSFOOT_VERSION,
    sourceName,
    sourceType,
    periodLabel: state.periodLabel,
    currency: ccy,
    overallStatus,
    passCount,
    watchCount,
    failCount,
    metrics: {
      terminalType: state.terminalType,
      designCapacityTeu: capTeuVal,
      annualThroughputTeu: thruTeuVal,
      terminalUtilizationPct: utilVal,
      quayCraneCount: v("quayCraneCount"),
      craneProductivityMph: craneMph,
      berthDraftMeters: draftM,
      quayLengthMeters: v("quayLengthMeters"),
      realizedRevPerTeu: v("realizedRevPerTeu"),
      magContractedSharePct: v("magContractedSharePct"),
      containerHandlingRevenue: v("containerHandlingRevenue"),
      storageDemurrageRevenue: v("storageDemurrageRevenue"),
      reeferValueAddedRevenue: v("reeferValueAddedRevenue"),
      marineBerthRevenue: v("marineBerthRevenue"),
      totalRevenue: totalRevVal,
      concessionRoyaltyFee: v("concessionRoyaltyFee"),
      stevedoringLaborExpense: v("stevedoringLaborExpense"),
      energyCraneMaintenanceExpense: v("energyCraneMaintenanceExpense"),
      gaExpense: v("gaExpense"),
      totalOpex: v("totalOpex"),
      ebitda: ebitdaVal,
      ebitdaMarginPct: ebitdaMarginVal,
      craneOverhaulCapex: v("craneOverhaulCapex"),
      cashTaxes: v("cashTaxes"),
      cfads: cfadsVal,
      quayDredgingCapex: v("quayDredgingCapex"),
      stsCraneAutomationCapex: v("stsCraneAutomationCapex"),
      yardIntermodalRailCapex: v("yardIntermodalRailCapex"),
      totalProjectCapex: v("totalProjectCapex"),
      seniorDebt: v("seniorDebt"),
      ltcPct: ltcVal,
      annualDebtService: v("annualDebtService"),
      dscr: dscrVal,
      llcr: v("llcr"),
      dsraBalance: v("dsraBalance"),
      dsraMonths: dsraMonthsVal,
      concessionLifeYrs: v("concessionLifeYrs"),
      debtTenorYrs: v("debtTenorYrs"),
      tsaWaltYrs: v("tsaWaltYrs"),
      igLinerSharePct: igShareVal,
      maxLinerSharePct: maxLinerShareVal,
      maxLinerName,
      portScore,
      portGrade,
    },
    liners: state.liners,
    checks,
    warnings,
    formulaErrorCount: state.formulaErrorCount,
    staleCacheCount: state.staleCacheCount,
  };
}

export function runMarinePortTerminalAuditFromXlsx(
  wb: XlsxWorkbookModel,
  opts: MarinePortAuditOptions = {},
): MarinePortAuditReport {
  const state = extractFromXlsx(wb, opts);
  return evaluateMarinePort(state, wb.fileName || "marine_port.xlsx", "xlsx", opts);
}

export function runMarinePortTerminalAuditFromPdf(
  pdf: PdfExtractionResult,
  opts: MarinePortAuditOptions = {},
): MarinePortAuditReport {
  const state = extractFromPdf(pdf, opts);
  return evaluateMarinePort(state, pdf.fileName || "marine_port.pdf", "pdf", opts);
}

export function formatMarinePortTerminalAuditMarkdown(report: MarinePortAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const escMd = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  const escCode = (s: string) => escMd(s).replace(/`/g, "'");
  const lines: string[] = [
    `# Crossfoot Institutional Intermodal Container-Port & Automated Marine-Terminal Concession Audit`,
    ``,
    `- **Source:** \`${escCode(report.sourceName)}\` (${report.sourceType.toUpperCase()})`,
    `- **Terminal Type / Period / Currency:** ${m.terminalType ?? "UNKNOWN"} · ${escMd(report.periodLabel)} (${ccy})`,
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Score **${m.portScore}/100 (${m.portGrade})** (${report.passCount} PASS · ${report.watchCount} WATCH · ${report.failCount} FAIL)`,
    ``,
    `## Key Container-Port & Project-Finance Metrics`,
    ``,
    `| Metric | Value |`,
    `|---|---:|`,
  ];
  if (m.designCapacityTeu !== undefined) lines.push(`| Design Annual Capacity | ${fmtTeu(m.designCapacityTeu)} |`);
  if (m.annualThroughputTeu !== undefined) lines.push(`| Annual Container Throughput | ${fmtTeu(m.annualThroughputTeu)} |`);
  if (m.terminalUtilizationPct !== undefined) lines.push(`| Berth / Terminal Utilization | ${m.terminalUtilizationPct.toFixed(1)}% |`);
  if (m.quayCraneCount !== undefined) lines.push(`| STS Quay Cranes | ${Math.round(m.quayCraneCount)} |`);
  if (m.craneProductivityMph !== undefined) lines.push(`| Gross Crane Productivity | ${m.craneProductivityMph.toFixed(1)} moves/hr |`);
  if (m.berthDraftMeters !== undefined) lines.push(`| Berth / Channel Draft | ${m.berthDraftMeters.toFixed(1)} m |`);
  if (m.magContractedSharePct !== undefined) lines.push(`| MAG / Contracted Liner Share | ${m.magContractedSharePct.toFixed(1)}% |`);
  if (m.totalRevenue !== undefined) lines.push(`| Total Terminal Revenue | ${fmtMoney(m.totalRevenue, ccy)} |`);
  if (m.ebitda !== undefined) lines.push(`| Project EBITDA | ${fmtMoney(m.ebitda, ccy)} |`);
  if (m.ebitdaMarginPct !== undefined) lines.push(`| EBITDA Margin | ${m.ebitdaMarginPct.toFixed(1)}% |`);
  if (m.cfads !== undefined) lines.push(`| CFADS | ${fmtMoney(m.cfads, ccy)} |`);
  if (m.totalProjectCapex !== undefined) lines.push(`| Total Project CapEx | ${fmtMoney(m.totalProjectCapex, ccy)} |`);
  if (m.seniorDebt !== undefined) lines.push(`| Senior Debt | ${fmtMoney(m.seniorDebt, ccy)} |`);
  if (m.ltcPct !== undefined) lines.push(`| Loan-to-Cost (LTC) | ${m.ltcPct.toFixed(1)}% |`);
  if (m.dscr !== undefined) lines.push(`| Project DSCR | ${m.dscr.toFixed(2)}x |`);
  if (m.llcr !== undefined) lines.push(`| Project LLCR | ${m.llcr.toFixed(2)}x |`);
  if (m.dsraMonths !== undefined) lines.push(`| DSRA Runway | ${m.dsraMonths.toFixed(1)} months |`);
  if (m.concessionLifeYrs !== undefined) lines.push(`| Port Concession Remaining Life | ${m.concessionLifeYrs.toFixed(1)} yrs |`);
  if (m.debtTenorYrs !== undefined) lines.push(`| Senior Debt Tenor | ${m.debtTenorYrs.toFixed(1)} yrs |`);
  if (m.tsaWaltYrs !== undefined) lines.push(`| Shipping-Line TSA WALT | ${m.tsaWaltYrs.toFixed(1)} yrs |`);
  if (m.igLinerSharePct !== undefined) lines.push(`| Investment-Grade Liner Mix | ${m.igLinerSharePct.toFixed(1)}% |`);
  if (m.maxLinerSharePct !== undefined) lines.push(`| Top Liner Concentration | ${m.maxLinerName ? `${escMd(m.maxLinerName)} · ` : ""}${m.maxLinerSharePct.toFixed(1)}% |`);

  lines.push(``, `## Audit Proofs`, ``, `| ID | Status | Check | Expected | Actual |`, `|---|---|---|---|---|`);
  for (const ch of report.checks) {
    lines.push(`| ${escMd(ch.id)} | **${ch.status}** | ${escMd(ch.title)} | ${escMd(ch.expected ?? "—")} | ${escMd(ch.actual ?? "—")} |`);
  }

  if (report.liners.length > 0) {
    lines.push(``, `## Shipping-Alliance & Ocean-Carrier Schedule`, ``, `| Liner | Parent Group | Rating | IG | Contracted TEU | Annual Revenue | Share |`, `|---|---|---|---|---:|---:|---:|`);
    for (const row of report.liners) {
      lines.push(
        `| ${escMd(row.liner)} | ${escMd(row.linerGroup)} | ${escMd(row.creditRating ?? "—")} | ${row.isInvestmentGrade === true ? "Yes" : row.isInvestmentGrade === false && row.creditRating !== "NR" ? "No" : "Unrated"} | ${row.contractedTeu !== undefined ? Math.round(row.contractedTeu).toLocaleString("en-US") : "—"} | ${row.annualRevenue !== undefined ? fmtMoney(row.annualRevenue, ccy) : "—"} | ${row.sharePct !== undefined ? `${row.sharePct.toFixed(1)}%` : "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  return lines.join("\n") + "\n";
}

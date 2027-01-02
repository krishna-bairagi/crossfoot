/**
 * Crossfoot Institutional Pumped-Storage Hydropower (PSH), Run-of-River Hydro &
 * Long-Duration Energy-Storage (LDES) Concession Project-Finance Engine
 * (LANDMARK v21.5.0 — Enterprise Super-Engine #90 · 2,250 Canonical Functions!!)
 *
 * Audits institutional pumped-storage hydropower (PSH), reservoir / run-of-river hydro &
 * long-duration energy-storage (LDES) concession project-finance models (Brookfield Renewable,
 * Rye Development, Snowy Hydro 2.0, Drax Cruachan, EDF / Voith PSH, FirstLight Power,
 * Hydro-Québec / Statkraft):
 *  - Hydro & LDES Reservoir Physics: Installed Turbine Capacity (MW), Storage Duration
 *    (hours), Reservoir Energy Capacity (MWh/GWh — cross-checked vs MW × Hours!),
 *    Round-Trip Efficiency (>= 74.0%; fail < 65.0%; fail > 92.0% PSH physics ceiling),
 *    Turbine / Plant Availability (>= 94.0%; fail < 85.0%; fail > 100%), & Hydraulic Head (m)
 *  - Capacity-Market, Ancillary-Services, Energy-Arbitrage & Tolling/PPA Revenue Tie:
 *    Capacity Market + Ancillary/Black-Start Services + Energy Arbitrage + Tolling/PPA =
 *    Total Hydro/LDES Revenue (single-stream > Total guard), Dispatched MWh × Spread tie,
 *    & Contracted Capacity/Tolling/PPA Share (>= 70.0%; fail < 45.0%)
 *  - Pumping Power Cost, Turbine/Civil O&M, Water-Rights/FERC Fees, EBITDA Margin
 *    (>= 55.0%; fail < 35.0%) & CFADS Bridge (with Major Overhaul / Penstock CapEx + Taxes)
 *  - Civil/Tunneling/Dam + Electro-Mechanical Turbine/Generator + Grid Interconnect
 *    CapEx Tie & Loan-to-Cost (LTC <= 65.0%; fail > 75.0%, zero/non-positive CapEx guard)
 *  - Project-Finance DSCR (>= 1.35x; fail < 1.15x), LLCR (>= 1.45x; fail < 1.20x) &
 *    DSRA Runway (>= 6.0 mos; fail < 3.0 mos) with reported-vs-derived cross-checks
 *  - FERC / Hydro Concession License Remaining Life vs Senior Debt Tenor (Zero Tail Risk
 *    >= Debt + 10.0y; fail < Debt or <= 0) & Utility Tolling/PPA WALT (>= 12.0y; fail < 5.0y)
 *  - Regulated Utility / ISO / Sovereign Offtaker Credit Quality (IG >= 80.0%, exact BBB- IG,
 *    Non/Sub/Ex/No-IG shadow-rating immune!) & Concentration (<= 40.0%; fail > 60.0%)
 *    with reported-vs-schedule cross-checks & schedule share-sum [95%, 105%] integrity gate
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

export type PumpedHydroCheckStatus = "PASS" | "WATCH" | "FAIL";
export type PumpedHydroOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface PumpedHydroCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface HydroOfftakerRow {
  offtaker: string;
  offtakerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  contractedMw?: number;
  annualRevenue?: number;
  sharePct?: number;
  refs: PumpedHydroCellRef[];
  mwRef?: PumpedHydroCellRef;
  revenueRef?: PumpedHydroCellRef;
  shareRef?: PumpedHydroCellRef;
}

export interface PumpedHydroCheck {
  id: string;
  category: string;
  title: string;
  status: PumpedHydroCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: PumpedHydroCellRef[];
}

export interface PumpedHydroMetrics {
  facilityType?: "PUMPED_STORAGE_HYDRO" | "RUN_OF_RIVER_HYDRO" | "RESERVOIR_HYDRO" | "LDES_STORAGE" | "UNKNOWN";
  installedCapacityMw?: number;
  storageDurationHours?: number;
  reservoirCapacityMwh?: number;
  roundTripEfficiencyPct?: number;
  turbineAvailabilityPct?: number;
  hydraulicHeadMeters?: number;
  annualDispatchedMwh?: number;
  realizedSpreadPerMwh?: number;
  contractedRevenueSharePct?: number;
  capacityMarketRevenue?: number;
  ancillaryServicesRevenue?: number;
  energyArbitrageRevenue?: number;
  tollingPpaRevenue?: number;
  totalRevenue?: number;
  pumpingPowerCost?: number;
  turbineCivilOmExpense?: number;
  waterRightsFercFees?: number;
  gaExpense?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  majorOverhaulReserve?: number;
  cashTaxes?: number;
  cfads?: number;
  civilTunnelingCapex?: number;
  electroMechanicalCapex?: number;
  gridInterconnectCapex?: number;
  totalProjectCapex?: number;
  seniorDebt?: number;
  ltcPct?: number;
  annualDebtService?: number;
  dscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  fercLicenseLifeYrs?: number;
  debtTenorYrs?: number;
  tollingWaltYrs?: number;
  igOfftakerSharePct?: number;
  maxOfftakerSharePct?: number;
  maxOfftakerName?: string;
  hydroScore: number;
  hydroGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface PumpedHydroAuditOptions {
  /** Minimum round-trip efficiency % (default 74.0%; fail < 65.0%) */
  minRtePct?: number;
  failRtePct?: number;
  /** Minimum turbine/plant availability % (default 94.0%; fail < 85.0%) */
  minAvailabilityPct?: number;
  failAvailabilityPct?: number;
  /** Minimum contracted capacity/tolling/PPA share % (default 70.0%; fail < 45.0%) */
  minContractedSharePct?: number;
  failContractedSharePct?: number;
  /** Minimum EBITDA margin % (default 55.0%; fail < 35.0%) */
  minEbitdaMarginPct?: number;
  failEbitdaMarginPct?: number;
  /** Maximum Loan-to-Cost % (default 65.0%; fail > 75.0%) */
  maxLtcPct?: number;
  failLtcPct?: number;
  /** Minimum Project DSCR (default 1.35x; fail < 1.15x) */
  minDscr?: number;
  failDscr?: number;
  /** Minimum Project LLCR (default 1.45x; fail < 1.20x) */
  minLlcr?: number;
  failLlcr?: number;
  /** Minimum DSRA runway months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  failDsraMonths?: number;
  /** Minimum FERC/concession license tail buffer over debt tenor yrs (default 10.0; fail < 0) */
  minLicenseBufferYrs?: number;
  /** Minimum tolling/PPA WALT yrs (default 12.0; fail < 5.0) */
  minWaltYrs?: number;
  failWaltYrs?: number;
  /** Minimum IG utility/ISO offtaker share % (default 80.0%; fail < 55.0%) */
  minIgSharePct?: number;
  failIgSharePct?: number;
  /** Maximum single offtaker concentration % (default 40.0%; fail > 60.0%) */
  maxOfftakerSharePct?: number;
  failOfftakerSharePct?: number;
  /** Currency tie materiality threshold (default 1.0) */
  materiality?: number;
  currency?: string;
}

export interface PumpedHydroAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceType: "xlsx" | "pdf";
  periodLabel: string;
  currency: string;
  overallStatus: PumpedHydroOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: PumpedHydroMetrics;
  offtakers: HydroOfftakerRow[];
  checks: PumpedHydroCheck[];
  warnings: string[];
  formulaErrorCount: number;
  staleCacheCount: number;
}

interface ExtractedNumber {
  value: number;
  ref: PumpedHydroCellRef;
  isSummarySheet: boolean;
  priority: number;
}

interface HydroExtractedState {
  facilityType?: PumpedHydroMetrics["facilityType"];
  installedCapacityMw?: ExtractedNumber;
  storageDurationHours?: ExtractedNumber;
  reservoirCapacityMwh?: ExtractedNumber;
  roundTripEfficiencyPct?: ExtractedNumber;
  turbineAvailabilityPct?: ExtractedNumber;
  hydraulicHeadMeters?: ExtractedNumber;
  annualDispatchedMwh?: ExtractedNumber;
  realizedSpreadPerMwh?: ExtractedNumber;
  contractedRevenueSharePct?: ExtractedNumber;
  capacityMarketRevenue?: ExtractedNumber;
  ancillaryServicesRevenue?: ExtractedNumber;
  energyArbitrageRevenue?: ExtractedNumber;
  tollingPpaRevenue?: ExtractedNumber;
  totalRevenue?: ExtractedNumber;
  pumpingPowerCost?: ExtractedNumber;
  turbineCivilOmExpense?: ExtractedNumber;
  waterRightsFercFees?: ExtractedNumber;
  gaExpense?: ExtractedNumber;
  totalOpex?: ExtractedNumber;
  ebitda?: ExtractedNumber;
  ebitdaMarginPct?: ExtractedNumber;
  majorOverhaulReserve?: ExtractedNumber;
  cashTaxes?: ExtractedNumber;
  cfads?: ExtractedNumber;
  civilTunnelingCapex?: ExtractedNumber;
  electroMechanicalCapex?: ExtractedNumber;
  gridInterconnectCapex?: ExtractedNumber;
  totalProjectCapex?: ExtractedNumber;
  seniorDebt?: ExtractedNumber;
  ltcPct?: ExtractedNumber;
  annualDebtService?: ExtractedNumber;
  dscr?: ExtractedNumber;
  llcr?: ExtractedNumber;
  dsraBalance?: ExtractedNumber;
  dsraMonths?: ExtractedNumber;
  fercLicenseLifeYrs?: ExtractedNumber;
  debtTenorYrs?: ExtractedNumber;
  tollingWaltYrs?: ExtractedNumber;
  igOfftakerSharePct?: ExtractedNumber;
  maxOfftakerSharePct?: ExtractedNumber;
  offtakers: HydroOfftakerRow[];
  negativeFindings: Array<{ label: string; value: number; ref: PumpedHydroCellRef }>;
  warnings: string[];
  currency: string;
  currencyExplicit: boolean;
  periodLabel: string;
  formulaErrorCount: number;
  staleCacheCount: number;
  formulaErrorRefs: PumpedHydroCellRef[];
  staleCacheRefs: PumpedHydroCellRef[];
  hydroEvidenceScore: number;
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

const HYDRO_ANCHOR_RE =
  /\b(pumped[-\s]?storage(?:\s*hydro(?:power)?)?|\bpsh\b|hydro(?:power|electric)\s*(?:project|concession|station|plant|dam|reservoir|storage|turbine|facility)|run[-\s]?of[-\s]?river|long[-\s]?duration\s*energy\s*storage|\bldes\b|ferc\s*(?:hydro|license|part\s*i)|hydraulic\s*head|penstock|pumping\s*power|snowy\s*hydro|cruachan|francis\s*turbine|pelton\s*turbine|reservoir\s*(?:energy\s*)?capacity)\b/i;

const NEGATED_HYDRO_RE =
  /\b(?:no\s+|non-|not\s+|without\s+|excluding\s+|ex[-\s]+|zero\s+)(?:hydro(?:power|electric)?|pumped[-\s]?storage|\bpsh\b|\bldes\b|reservoir|dam|ferc)\b/i;

const UNRELATED_SHEET_RE =
  /^(?:_crossfoot_|instructions?|notes?|assumptions?_only|glossary|changelog|readme|toc|cover|disclaimer|index|contents)/i;

const SUMMARY_SHEET_RE =
  /(?:hydro|psh|ldes|reservoir|storage|concession|summary|overview|dashboard|model|exec|financials?|cf|cash\s*flow|project|credit)/i;

const NON_METRIC_HEADER_RE =
  /^(?:metric|item|description|category|line\s*item|parameter|kpi|assumptions?|notes?|source|comments?|units?|status|check|verdict|rating|offtaker|utility|counterparty|partner|region|fy\s*\d{2,4}|q[1-4]\s*\d{2,4}|20\d{2}e?|total)$/i;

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
    /\b(?:turbines?|units?|meters?|metres?|hours?|mw|gw|mwh|gwh|capacity|volume|dispatched|generation|output|head|flow|length|tunnel|area|reservoir|customers?|offtakers?|contracts?|plants?|sites?|projects?)\s*\(\s*[km]\s*\)/gi,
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

function classifyCreditRating(raw?: string): { rating?: string; isIg?: boolean } {
  if (!raw) return {};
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
  if (/(?<![a-z-])(?:investment\s*grade|ig)\b/i.test(raw)) return { rating: "IG", isIg: true };
  return {};
}

const AMBIGUOUS_PREFIX_TOKENS = new Set([
  "pacific", "southern", "northern", "eastern", "western", "national", "public",
  "american", "british", "scottish", "canadian", "australian", "new", "royal",
  "hydro", "energy", "power", "grid", "state", "federal", "clean", "green",
]);

function normalizeOfftakerGroup(name: string): string {
  const nfd = cleanText(name)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  const stripped = nfd
    .replace(/\b(inc\.?|corp\.?|corporation|llc|ltd\.?|limited|plc|sa|ag|nv|holdings?|group|electric|utility|power\s*(?:company|authority|commission|grid)|grid\s*operator|energy\s*services?|tolling|ppa|contract|tranche\s*[a-z0-9]+)\b/g, " ")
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
  | "installedCapacityMw"
  | "storageDurationHours"
  | "reservoirCapacityMwh"
  | "roundTripEfficiencyPct"
  | "turbineAvailabilityPct"
  | "hydraulicHeadMeters"
  | "annualDispatchedMwh"
  | "realizedSpreadPerMwh"
  | "contractedRevenueSharePct"
  | "capacityMarketRevenue"
  | "ancillaryServicesRevenue"
  | "energyArbitrageRevenue"
  | "tollingPpaRevenue"
  | "totalRevenue"
  | "pumpingPowerCost"
  | "turbineCivilOmExpense"
  | "waterRightsFercFees"
  | "gaExpense"
  | "totalOpex"
  | "ebitda"
  | "ebitdaMarginPct"
  | "majorOverhaulReserve"
  | "cashTaxes"
  | "cfads"
  | "civilTunnelingCapex"
  | "electroMechanicalCapex"
  | "gridInterconnectCapex"
  | "totalProjectCapex"
  | "seniorDebt"
  | "ltcPct"
  | "annualDebtService"
  | "dscr"
  | "llcr"
  | "dsraBalance"
  | "dsraMonths"
  | "fercLicenseLifeYrs"
  | "debtTenorYrs"
  | "tollingWaltYrs"
  | "igOfftakerSharePct"
  | "maxOfftakerSharePct";

const MONETARY_KEYS = new Set<MetricKey>([
  "capacityMarketRevenue",
  "ancillaryServicesRevenue",
  "energyArbitrageRevenue",
  "tollingPpaRevenue",
  "totalRevenue",
  "pumpingPowerCost",
  "turbineCivilOmExpense",
  "waterRightsFercFees",
  "gaExpense",
  "totalOpex",
  "ebitda",
  "majorOverhaulReserve",
  "cashTaxes",
  "cfads",
  "civilTunnelingCapex",
  "electroMechanicalCapex",
  "gridInterconnectCapex",
  "totalProjectCapex",
  "seniorDebt",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<MetricKey>([
  "roundTripEfficiencyPct",
  "turbineAvailabilityPct",
  "contractedRevenueSharePct",
  "ebitdaMarginPct",
  "ltcPct",
  "igOfftakerSharePct",
  "maxOfftakerSharePct",
]);

const SIGNED_ALLOWED_KEYS = new Set<MetricKey>(["ebitda", "ebitdaMarginPct", "cfads", "dscr", "llcr"]);

function classifyMetricLabel(rawLabel: string, unitHint = ""): { key: MetricKey; priority: number } | null {
  const l = cleanText(rawLabel).toLowerCase();
  const u = cleanText(unitHint).toLowerCase();
  if (!l || l.length < 3 || NON_METRIC_HEADER_RE.test(l)) return null;
  if (/\b(target|covenant|minimum|maximum|threshold|limit|floor|cap|benchmark|guideline|budget\s*variance|delta|diff)\b/.test(l)) {
    return null;
  }

  const PCT_SFX = "(?:\\(?%(?=$|[\\s)/,])|\\b(?:pct|percent|share|mix)\\b)";
  const SLASH_RATIO_RE = /(?:\$|€|£|¥|₹|usd|eur|gbp)?\s*\/\s*(?:mwh|kwh|gwh|mw|kw|kw[-\s]?mo|mo|yr|month|year|day|ebitda|rev(?:enue)?s?|debt(?:\s*service)?|sales|capex|opex)\b|\b(?:net\s*debt|total\s*debt|debt|ev|cfads|capex|opex|ebitda|price)\s*\//i;
  const RATIO_GUARD_RE = new RegExp(`(?:${SLASH_RATIO_RE.source}|\\b(multiple|ratio|growth|ev|per\\s*mwh|per\\s*mw|per\\s*kw|pct|percent|margin)\\b|%)`, "i");

  // Ratios, percentages & per-MWh metrics FIRST!
  if (/\bebitda\s*margin\b/.test(l)) return { key: "ebitdaMarginPct", priority: 10 };
  if (/\b(round[-\s]?trip\s*efficiency|\brte\b|cycle\s*efficiency|pumping\s*efficiency)\b/.test(l)) return { key: "roundTripEfficiencyPct", priority: 10 };
  if (/\b(realized|captured|peak[-\s/]?off[-\s]?peak|arbitrage)\s*(?:(?:peak[-\s/]?off[-\s]?peak|energy|power|arbitrage)\s*)*spread\b|\bspread\s*(?:\(?\s*(?:[$€£]|usd|eur|gbp)?\s*\/mwh|per\s*mwh)/i.test(l)) {
    return { key: "realizedSpreadPerMwh", priority: 10 };
  }
  if (!/\b(revolver|rcf|credit|liquidity|borrowing|line\s*of\s*credit|letter\s*of\s*credit|\bloc\b|facility\s*limit|debt|loan|bank|commitment|grant|funding|undrawn|capital|bond|note|tranche|equity|land|ebitda|dsra|cash|spare)\b/.test(l)) {
    if (
      /\b(turbine|plant|hydro|psh|ldes|unit|generator|station|mechanical|forced)\s*(?:availability|uptime)\b/.test(l) ||
      (/\b(?:availability|uptime)\b/.test(l) && (/%|\b(?:pct|percent)\b/.test(l) || /%|\b(?:pct|percent)\b/.test(u)))
    ) {
      return { key: "turbineAvailabilityPct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(contracted|tolling|capacity|ppa|regulated|fixed)\\s*(?:(?:capacity|tolling|ppa|hydro|rev(?:enue)?)\\s*)*${PCT_SFX}`, "i").test(l)) {
    return { key: "contractedRevenueSharePct", priority: 10 };
  }
  if (/\b(ltc|loan[-\s]?to[-\s]?cost|debt[-\s]?to[-\s]?capex)\b/.test(l)) return { key: "ltcPct", priority: 10 };
  if (!/\b(?:non|sub|ex|no|below|not|without|excluding|less|unrated|nr)[-\s]*(?:ig|investment[-\s]*grade)\b/.test(l)) {
    if (new RegExp(`(?<![a-z-])(?:ig|investment[-\\s]?grade)\\s*(?:(?:offtaker|utility|utilities|counterpart(?:y|ies)|iso|sovereign|customer|anchor)s?\\s*)*${PCT_SFX}`, "i").test(l)) {
      return { key: "igOfftakerSharePct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(max|top(?:[-\\s]?1)?|largest|single)\\s*(?:(?:offtaker|utility|utilities|counterpart(?:y|ies)|iso|customer|anchor)s?\\s*)+(?:concentration|exposure|${PCT_SFX})`, "i").test(l)) {
    return { key: "maxOfftakerSharePct", priority: 10 };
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
  if (!/\b(maturity\s*year|expiry\s*year|date)\b/.test(l) && /\b(ferc|hydro\s*concession|water\s*concession|concession)\s*(?:(?:license|permit)\s*(?:remaining\s*)?(?:life|tenor|term|maturity|\(?\s*(?:years?|yrs?|months?|mos\.?)\s*\)?)|(?:remaining\s*)?(?:life|tenor|term|maturity))\b/.test(l)) {
    return { key: "fercLicenseLifeYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(debt|senior\s*debt|loan|facility|bond|tranche)\s*(?:remaining\s*)?(?:tenor|term|maturity)\b/.test(l)) {
    return { key: "debtTenorYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(tolling|ppa|offtake|utility|capacity)\s*(?:contract\s*)?(?:walt|weighted\s*avg\s*(?:life|term)|tenor|term)\b|\bwalt\b/.test(l)) {
    return { key: "tollingWaltYrs", priority: 10 };
  }

  // Hydro & Reservoir Physical Specs
  if (!/\b(rev(?:enue)?|capex|cost|expense|fee)\b/.test(l)) {
    if (/\b(reservoir|storage|energy)\s*(?:energy\s*)?(?:capacity|volume)\b|\bstorage\s*(?:mwh|gwh)\b/.test(l)) {
      return { key: "reservoirCapacityMwh", priority: 10 };
    }
    if (/\b(storage|reservoir|discharge)\s*duration\b|\bduration\s*\(?\s*(?:hours?|hrs?)\s*\)?/.test(l)) {
      return { key: "storageDurationHours", priority: 10 };
    }
    if (/\b(installed|nameplate|rated|turbine|generating|pumping)\s*(?:turbine\s*|power\s*|hydro\s*)?capacity\b/.test(l)) {
      return { key: "installedCapacityMw", priority: 10 };
    }
    if (/\b(hydraulic|gross|net|static)\s*head\b/.test(l)) {
      return { key: "hydraulicHeadMeters", priority: 10 };
    }
    if (/\b(annual\s*)?(?:net\s*)?(?:dispatched|generated|generation|energy\s*output|discharge\s*volume)\b/.test(l)) {
      return { key: "annualDispatchedMwh", priority: 10 };
    }
  }

  // Revenue Stack (allow slash-paired labels like "Tolling / PPA Revenue", "Ancillary / Black-Start Revenue"!)
  if (!SLASH_RATIO_RE.test(l) && !/\b(per\s*mwh|per\s*mw|share|pct|percent|growth|deferred|multiple|ratio)\b|%|\bev\b/i.test(l)) {
    if (/\btotal\s+(?:hydro(?:power)?\s*|psh\s*|ldes\s*|storage\s*|project\s*|facility\s*|gross\s*|net\s*|operating\s*)?rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 10 };
    if (/\b(capacity\s*market|resource\s*adequacy|\bra\b|availability\s*payment)\s*(?:(?:\/|&|and)\s*(?:ra|capacity)\s*)?rev(?:enue)?\b/.test(l)) return { key: "capacityMarketRevenue", priority: 10 };
    if (/\b(ancillary|frequency|spinning\s*reserve|black[-\s]?start|grid\s*stability|inertia)\s*(?:(?:\/|&|and)\s*(?:black[-\s]?start|ancillary|services?)\s*)?(?:services?\s*)?rev(?:enue)?\b/.test(l)) return { key: "ancillaryServicesRevenue", priority: 10 };
    if (/\b(energy\s*arbitrage|peak[-\s]?shaving|merchant\s*(?:energy|arbitrage)|arbitrage)\s*(?:(?:\/|&|and)\s*(?:merchant|dispatch)\s*)?rev(?:enue)?\b/.test(l)) return { key: "energyArbitrageRevenue", priority: 10 };
    if (/\b(tolling|ppa|power\s*purchase|offtake|long[-\s]?term\s*storage)\s*(?:(?:\/|&|and)\s*(?:ppa|tolling|offtake)\s*)?(?:agreement\s*)?rev(?:enue)?\b/.test(l)) return { key: "tollingPpaRevenue", priority: 10 };
    if (/\b(?:hydro(?:power)?|psh|ldes|project|facility|operating|gross|net)\s*rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 9 };
  }

  // OpEx, EBITDA & CFADS
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\btotal\s+(?:hydro(?:power)?\s*|psh\s*|ldes\s*|plant\s*|project\s*)?(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(pumping\s*(?:power|energy|electricity)|charging\s*power|off[-\s]?peak\s*power)\s*(?:cost|costs|expense|opex)\b/.test(l)) return { key: "pumpingPowerCost", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(turbine|civil|dam|plant|hydro|psh|reservoir)\s*(?:(?:\/|&|and)\s*(?:civil|dam|turbine|plant)\s*)?(?:o&m|o\s*&\s*m|maintenance|operations?\s*(?:&|and)\s*maintenance|opex|expense|cost)\b/.test(l)) return { key: "turbineCivilOmExpense", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(water\s*rights?|ferc|licensing|environmental|royalty)\s*(?:(?:\/|&|and)\s*(?:ferc|water\s*rights?)\s*)?(?:(?:license|permit|regulatory)\s*)?(?:fees?|costs?|expense|opex)\b/.test(l)) return { key: "waterRightsFercFees", priority: 10 };
    if (!/\b(capex|headcount|fte)\b/.test(l) && /\b(g&a|g\s*&\s*a|general\s*(?:&|and)\s*admin|insurance|admin(?:istrative)?)\s*(?:expense|cost|opex)\b/.test(l)) return { key: "gaExpense", priority: 9 };
    if (/\b(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 9 };
    if (!/\b(debt|availability|coverage|headroom)\b/.test(l) && /\b(adjusted\s*|project\s*|operating\s*)?ebitda\b/.test(l)) return { key: "ebitda", priority: 10 };
    if (/\b(major\s*overhaul|penstock|runner\s*overhaul|maintenance\s*(?:capex|reserve)|sustaining\s*capex|lifecycle\s*capex)\b/.test(l)) return { key: "majorOverhaulReserve", priority: 10 };
    if (/\b(cash\s*tax(?:es)?|income\s*tax(?:es)?|tax\s*paid)\b/.test(l)) return { key: "cashTaxes", priority: 9 };
    if (!/\bdebt\s*service\b/.test(l) && /\b(cfads|cash\s*flow\s*available\s*for\s*debt\s*service)\b/.test(l)) return { key: "cfads", priority: 10 };
  }

  // CapEx & Debt
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(civil|tunneling|tunnelling|dam|cavern|reservoir|excavation)\s*(?:(?:\/|&|and)\s*(?:tunneling|tunnelling|dam|cavern|civil)\s*)?capex\b/.test(l)) return { key: "civilTunnelingCapex", priority: 10 };
    if (/\b(electro[-\s]?mechanical|e&m|turbine|generator|penstock|powerhouse)\s*(?:(?:\/|&|and)\s*(?:generator|turbine|mechanical)\s*)?capex\b/.test(l)) return { key: "electroMechanicalCapex", priority: 10 };
    if (/\b(grid|transmission|substation|interconnect(?:ion)?|switchyard)\s*(?:(?:\/|&|and)\s*(?:transmission|substation|grid)\s*)?capex\b/.test(l)) return { key: "gridInterconnectCapex", priority: 10 };
    if (/\btotal\s+(?:project\s*|development\s*|initial\s*|construction\s*)?capex\b|\btotal\s*project\s*cost\b/.test(l)) return { key: "totalProjectCapex", priority: 10 };
    if (/\b(?:project\s*|development\s*|initial\s*|construction\s*)?capex\b/.test(l)) return { key: "totalProjectCapex", priority: 8 };
  }
  if (!RATIO_GUARD_RE.test(l) && /\b(?:annual\s*|total\s*|senior\s*|project\s*)?debt\s*service\b|\bp&i\s*debt\s*service\b/.test(l)) return { key: "annualDebtService", priority: 10 };
  if (!/%|\b(rate|spread|coupon|yield|interest|amort\w*|fee|ebitda|pct|percent|multiple|ratio)\b/.test(l) && !SLASH_RATIO_RE.test(l) && /\b(senior\s*(?:secured\s*)?debt|project\s*debt|term\s*loan|total\s*debt|senior\s*notes|green\s*bonds?|bonds?\s*outstanding)\b(?!\s*service)/.test(l)) {
    return { key: "seniorDebt", priority: 9 };
  }

  return null;
}

function applyHydroUnitConversion(key: MetricKey, rawVal: number, label: string, unitHint: string, sheetScale: number, alreadyScaled = false): number {
  const lbl = label.toLowerCase();
  const u = unitHint.toLowerCase();
  const ctx = `${lbl} ${u}`;
  const ISO_LIST = "usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd";
  if (MONETARY_KEYS.has(key)) {
    if (alreadyScaled) return rawVal;
    const explicitScale = detectUnitScaleFromBanner(ctx);
    if (explicitScale !== 1) return rawVal * explicitScale;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nt\\$|[$€£¥₹₩])\\s*(?:bn|b|billions?)|(?:${ISO_LIST})\\s+(?:bn|b|billions?)|\\b(?:bn|billions?)\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e9;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nt\\$|[$€£¥₹₩])\\s*(?:mm|mn|m|millions?)|(?:${ISO_LIST})\\s+(?:mm|mn|m|millions?)|\\b(?:mm|mn|millions?)\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e6;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nt\\$|[$€£¥₹₩])\\s*(?:k|'?000s?|thousands?)|(?:${ISO_LIST})\\s+(?:k|'?000s?|thousands?)|\\(\\s*(?:k|'?000s?|thousands?)\\s*\\)|(?<![\\d.,])(?:'000s?|000s)\\b|\\bthousands?\\b)`, "i").test(ctx)) return rawVal * 1e3;
    return rawVal * sheetScale;
  }
  if (key === "installedCapacityMw") {
    if (alreadyScaled) return rawVal;
    const src = /\b(gw|mw|kw)\b/.test(lbl) ? lbl : u;
    if (/\bgw\b/.test(src)) return rawVal * 1e3;
    if (/\bkw\b/.test(src) && !/\bmw\b/.test(src)) return rawVal / 1e3;
    return rawVal;
  }
  if (key === "reservoirCapacityMwh" || key === "annualDispatchedMwh") {
    if (alreadyScaled) return rawVal;
    const src = /\b(twh|gwh|mwh|kwh)\b/.test(lbl) ? lbl : u;
    if (/\btwh\b/.test(src)) return rawVal * 1e6;
    if (/\bgwh\b/.test(src)) return rawVal * 1e3;
    if (/\bkwh\b/.test(src) && !/\bmwh\b/.test(src)) return rawVal / 1e3;
    return rawVal;
  }
  if (key === "hydraulicHeadMeters") {
    const src = /\b(feet|ft|meters?|metres?|m)\b/.test(lbl) ? lbl : u;
    if (/\b(feet|ft)\b/.test(src) && !/\b(meters?|metres?)\b/.test(src)) return rawVal * 0.3048;
    return rawVal;
  }
  if (key === "fercLicenseLifeYrs" || key === "debtTenorYrs" || key === "tollingWaltYrs") {
    const src = /\b(months?|mos\.?|years?|yrs?)\b/.test(lbl) ? lbl : u;
    if (/\bmonths?\b|\bmos\.?\b/.test(src) && !/\byears?\b|\byrs?\b/.test(src)) return rawVal / 12;
    return rawVal;
  }
  if (key === "dsraMonths") {
    const src = /\b(months?|mos\.?|years?|yrs?)\b/.test(lbl) ? lbl : u;
    if (/\byears?\b|\byrs?\b/.test(src) && !/\bmonths?\b|\bmos\.?\b/.test(src)) return rawVal * 12;
    return rawVal;
  }
  return rawVal;
}

function recordExtracted(
  state: HydroExtractedState,
  key: MetricKey,
  value: number,
  ref: PumpedHydroCellRef,
  isSummarySheet: boolean,
  priority: number,
): void {
  if (!Number.isFinite(value)) return;
  if (value < 0 && !SIGNED_ALLOWED_KEYS.has(key)) {
    if (!state.negativeFindings.some((f) => f.ref.sheet === ref.sheet && f.ref.address === ref.address)) {
      state.negativeFindings.push({ label: ref.label || key, value, ref });
    }
  }
  const existing = state[key];
  if (!existing) {
    state[key] = { value, ref, isSummarySheet, priority };
    return;
  }
  if ((isSummarySheet && !existing.isSummarySheet) || (isSummarySheet === existing.isSummarySheet && priority > existing.priority)) {
    state[key] = { value, ref, isSummarySheet, priority };
  }
}

function detectFacilityType(text: string): PumpedHydroMetrics["facilityType"] {
  if (/\b(pumped[-\s]?storage|\bpsh\b|cruachan|snowy\s*hydro\s*2)\b/i.test(text)) return "PUMPED_STORAGE_HYDRO";
  if (/\b(run[-\s]?of[-\s]?river|\bror\b)\b/i.test(text)) return "RUN_OF_RIVER_HYDRO";
  if (/\b(long[-\s]?duration\s*energy\s*storage|\bldes\b|compressed\s*air|gravity\s*storage|iron[-\s]?air)\b/i.test(text)) return "LDES_STORAGE";
  if (/\b(reservoir\s*hydro|hydroelectric|hydropower|hydro\s*concession)\b/i.test(text)) return "RESERVOIR_HYDRO";
  return "UNKNOWN";
}

function normalizeMultiCcyNumericText(trimmed: string): string {
  // RT202-03: Normalize recognized multi-currency prefixes (A$, C$, NZ$, HK$, S$, MX$, R$, NT$, US$, NOK/SEK/DKK/AED/PLN/TWD/etc.) for parseFinancialNumber
  let s = trimmed.replace(/(?<![A-Za-z])(?:US|NZ|HK|MX|NT|[ACSR])\$/gi, "$");
  s = s.replace(
    /^([+-]?\s*\(?)\s*(?:NOK|SEK|DKK|AED|PLN|TWD|KRW|INR|ZAR|BRL|MXN|SGD|HKD|NZD|CNY|JPY|CHF|CAD|AUD|USD|EUR|GBP)\s+(?=[+-]?\(?\d)/i,
    "$1",
  );
  s = s.replace(/^[+-]?\s*(?:zł|kr|CN¥|RMB|₹|₩)\s*(?=[+-]?\(?\d)/i, (m) => (m.trimStart().startsWith("-") ? "-" : ""));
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

function extractFromXlsx(wb: XlsxWorkbookModel, opts: PumpedHydroAuditOptions): HydroExtractedState {
  const state: HydroExtractedState = {
    offtakers: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    hydroEvidenceScore: 0,
  };

  let fullBannerText = "";
  const offtakerSummaryMap = new Map<string, boolean>();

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
    const pushNegUnique = (label: string, value: number, ref: PumpedHydroCellRef) => {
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
        if (NEGATED_HYDRO_RE.test(txt)) continue;
        if (HYDRO_ANCHOR_RE.test(txt)) state.hydroEvidenceScore += 3;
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

    let offHeaderRow = -1;
    let offCols = { name: -1, rating: -1, mw: -1, rev: -1, share: -1, mwHdr: "", revHdr: "" };
    const sortedRows = [...rowsMap.keys()].sort((a, b) => a - b);

    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).slice().sort((a, b) => a.col - b.col);
      let nameCol = -1, ratingCol = -1, mwCol = -1, revCol = -1, shareCol = -1;
      let mwHdr = "", revHdr = "";
      for (const c of cells) {
        const t = getCellStr(c).toLowerCase();
        if (!t) continue;
        if (/\b(offtaker|utility|iso|grid\s*operator|counterparty|anchor\s*customer|customer|buyer|partner)\b/.test(t) && !/\b(share|%|concentration|mix|rev|revenue)\b/.test(t)) {
          nameCol = c.col;
        } else if (/\b(credit\s*rating|rating|s&p|moody|fitch)\b/.test(t)) {
          ratingCol = c.col;
        } else if (/\b(mw|gw|kw|capacity|contracted\s*mw|committed\s*mw)\b/.test(t) && !/\b(rev|revenue|price|rate|per\s*mw)\b|\/mw/.test(t)) {
          mwCol = c.col;
          mwHdr = t;
        } else if (/\b(annual\s*)?(rev|revenue|payment|tolling|billing|contract\s*value)\b/.test(t) && !/\b(share|%|pct|per\s*mwh|\/mwh|per\s*mw|\/mw)\b/.test(t)) {
          if (revCol < 0 || /\brev(?:enue)?\b/.test(t)) {
            revCol = c.col;
            revHdr = t;
          }
        } else if (/\b(share|%|pct|weight|allocation|mix)\b/.test(t)) {
          shareCol = c.col;
        }
      }
      if (nameCol >= 0 && (ratingCol >= 0 || mwCol >= 0 || revCol >= 0 || shareCol >= 0)) {
        offHeaderRow = r;
        offCols = { name: nameCol, rating: ratingCol, mw: mwCol, rev: revCol, share: shareCol, mwHdr, revHdr };
        continue;
      }

      if (offHeaderRow > 0 && r > offHeaderRow) {
        const nameCell = cells.find((c) => c.col === offCols.name);
        const nameTxt = getCellStr(nameCell);
        if (!nameTxt || /^(total|subtotal|weighted\s*avg|summary|check|metric|notes?|warnings?)/i.test(nameTxt)) {
          offHeaderRow = -1;
        } else {
          const ratingCell = offCols.rating >= 0 ? cells.find((c) => c.col === offCols.rating) : undefined;
          const mwCell = offCols.mw >= 0 ? cells.find((c) => c.col === offCols.mw) : undefined;
          const revCell = offCols.rev >= 0 ? cells.find((c) => c.col === offCols.rev) : undefined;
          const shareCell = offCols.share >= 0 ? cells.find((c) => c.col === offCols.share) : undefined;

          const ratingTxtRaw = getCellStr(ratingCell);
          const ratingTxt = ratingTxtRaw || undefined;
          const parsedRat = classifyCreditRating(ratingTxt);
          const rawMw = mwCell ? getNumericCellValue(mwCell) : null;
          const rawRev = revCell ? getNumericCellValue(revCell) : null;
          const rawShare = shareCell ? getNumericCellValue(shareCell) : null;

          if (parsedRat.rating || rawMw !== null || rawRev !== null || rawShare !== null) {
            const refs: PumpedHydroCellRef[] = [];
            if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameTxt });
            let mwVal: number | undefined;
            let mwRef: PumpedHydroCellRef | undefined;
            if (rawMw !== null && mwCell) {
              mwVal = applyHydroUnitConversion("installedCapacityMw", rawMw.value, offCols.mwHdr, "", 1, rawMw.alreadyScaled);
              mwRef = { sheet: sheet.name, address: mwCell.address, label: `${nameTxt} Capacity (MW)` };
              refs.push(mwRef);
              if (mwVal < 0) pushNegUnique(`${nameTxt} Capacity (MW)`, mwVal, mwRef);
            }
            let revVal: number | undefined;
            let revRef: PumpedHydroCellRef | undefined;
            if (rawRev !== null && revCell) {
              revVal = applyHydroUnitConversion("totalRevenue", rawRev.value, offCols.revHdr, "", sheetScale, rawRev.alreadyScaled);
              revRef = { sheet: sheet.name, address: revCell.address, label: `${nameTxt} Annual Revenue` };
              refs.push(revRef);
              if (revVal < 0) pushNegUnique(`${nameTxt} Annual Revenue`, revVal, revRef);
            }
            let shareVal: number | undefined;
            let shareRef: PumpedHydroCellRef | undefined;
            if (rawShare !== null && shareCell) {
              shareVal = normalizePctValue(rawShare.value, shareCell.numFmt, rawShare.rawStr);
              shareRef = { sheet: sheet.name, address: shareCell.address, label: `${nameTxt} Share` };
              refs.push(shareRef);
              if (shareVal < 0) pushNegUnique(`${nameTxt} Share (%)`, shareVal, shareRef);
            }
            const normKey = cleanText(nameTxt).toLowerCase();
            const exIdx = state.offtakers.findIndex((ex) => cleanText(ex.offtaker).toLowerCase() === normKey);
            const cand: HydroOfftakerRow = {
              offtaker: nameTxt,
              offtakerGroup: normalizeOfftakerGroup(nameTxt),
              creditRating: parsedRat.rating ?? (ratingTxt && !/^[-—–]+$/.test(ratingTxt) ? ratingTxt : undefined),
              isInvestmentGrade: parsedRat.isIg,
              contractedMw: mwVal,
              annualRevenue: revVal,
              sharePct: shareVal,
              refs,
              mwRef,
              revenueRef: revRef,
              shareRef,
            };
            if (exIdx < 0) {
              state.offtakers.push(cand);
              offtakerSummaryMap.set(normKey, isSummarySheet);
            } else {
              const ex = state.offtakers[exIdx]!;
              const preferCand = isSummarySheet && !offtakerSummaryMap.get(normKey);
              state.offtakers[exIdx] = {
                offtaker: preferCand ? cand.offtaker : ex.offtaker,
                offtakerGroup: preferCand ? cand.offtakerGroup : ex.offtakerGroup,
                creditRating: preferCand ? (cand.creditRating ?? ex.creditRating) : (ex.creditRating ?? cand.creditRating),
                isInvestmentGrade: preferCand ? (cand.isInvestmentGrade ?? ex.isInvestmentGrade) : (ex.isInvestmentGrade ?? cand.isInvestmentGrade),
                contractedMw: preferCand ? (cand.contractedMw ?? ex.contractedMw) : (ex.contractedMw ?? cand.contractedMw),
                annualRevenue: preferCand ? (cand.annualRevenue ?? ex.annualRevenue) : (ex.annualRevenue ?? cand.annualRevenue),
                sharePct: preferCand ? (cand.sharePct ?? ex.sharePct) : (ex.sharePct ?? cand.sharePct),
                refs: [...ex.refs, ...cand.refs],
                mwRef: preferCand ? (cand.mwRef ?? ex.mwRef) : (ex.mwRef ?? cand.mwRef),
                revenueRef: preferCand ? (cand.revenueRef ?? ex.revenueRef) : (ex.revenueRef ?? cand.revenueRef),
                shareRef: preferCand ? (cand.shareRef ?? ex.shareRef) : (ex.shareRef ?? cand.shareRef),
              };
              if (isSummarySheet) offtakerSummaryMap.set(normKey, true);
            }
            continue;
          } else {
            offHeaderRow = -1;
          }
        }
      }

      for (let i = 0; i < cells.length; i++) {
        const labelCell = cells[i]!;
        const labelTxt = getCellStr(labelCell);
        if (!labelTxt || NEGATED_HYDRO_RE.test(labelTxt)) continue;
        if (HYDRO_ANCHOR_RE.test(labelTxt)) state.hydroEvidenceScore += 2;

        let unitHint = "";
        let valueCell: XlsxCellModel | undefined;
        let numParsed: { value: number; alreadyScaled: boolean; rawStr?: string } | null = null;
        for (let j = i + 1; j < cells.length; j++) {
          const cand = cells[j]!;
          if (cand.col - labelCell.col > 6) break;
          const n = getNumericCellValue(cand);
          if (n !== null) {
            valueCell = cand;
            numParsed = n;
            break;
          } else {
            const ct = getCellStr(cand);
            if (ct && ct.length <= 28) unitHint += " " + ct;
          }
        }
        if (!valueCell || numParsed === null) continue;

        const afterCell = cells.find((c) => c.col === valueCell!.col + 1);
        const afterStr = getCellStr(afterCell);
        if (afterStr && afterStr.length <= 24) {
          unitHint += " " + afterStr;
        }

        const cls = classifyMetricLabel(labelTxt, unitHint);
        if (!cls) continue;

        if (!state.currencyExplicit && valueCell.numFmt) {
          const det = detectCurrencyFromText(valueCell.numFmt);
          if (det) { state.currency = det; state.currencyExplicit = true; }
        }
        if (!state.currencyExplicit) {
          const det = detectCurrencyFromText(`${labelTxt} ${unitHint}`);
          if (det) { state.currency = det; state.currencyExplicit = true; }
        }

        let finalVal = numParsed.value;
        if (PCT_KEYS.has(cls.key)) {
          finalVal = normalizePctValue(numParsed.value, valueCell.numFmt, numParsed.rawStr);
        } else {
          finalVal = applyHydroUnitConversion(cls.key, numParsed.value, labelTxt, unitHint, sheetScale, numParsed.alreadyScaled);
        }

        recordExtracted(
          state,
          cls.key,
          finalVal,
          { sheet: sheet.name, address: valueCell.address, label: labelTxt },
          isSummarySheet,
          cls.priority,
        );
        break;
      }
    }
  }

  state.facilityType = detectFacilityType(fullBannerText + " " + wb.sheets.map((s) => s.name).join(" "));
  return state;
}

function extractFromPdf(pdf: PdfExtractionResult, opts: PumpedHydroAuditOptions): HydroExtractedState {
  const state: HydroExtractedState = {
    offtakers: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    hydroEvidenceScore: 0,
  };

  const pushPdfNegUnique = (label: string, value: number, ref: PumpedHydroCellRef) => {
    if (!state.negativeFindings.some((f) => f.ref.sheet === ref.sheet && f.ref.address === ref.address)) {
      state.negativeFindings.push({ label, value, ref });
    }
  };
  let allText = `${pdf.fileName} `;

  for (let tIdx = 0; tIdx < pdf.tables.length; tIdx++) {
    const tbl = pdf.tables[tIdx]!;
    const hdrText = `${tbl.title || ""} ${tbl.bannerText || ""} ${tbl.headers.join(" ")}`;
    allText += " " + hdrText;
    if (!NEGATED_HYDRO_RE.test(hdrText) && HYDRO_ANCHOR_RE.test(hdrText)) {
      state.hydroEvidenceScore += 3;
    }
    if (!state.currencyExplicit) {
      const det = detectCurrencyFromText(hdrText);
      if (det) { state.currency = det; state.currencyExplicit = true; }
    }
    if (state.periodLabel === "Current Period") {
      const pm = hdrText.match(DATE_HEADER_RE);
      if (pm) state.periodLabel = pm[1]!.trim();
    }

    const bannerScaleNum = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : detectUnitScaleFromBanner(hdrText);
    const headersLower = tbl.headers.map((h) => cleanText(h).toLowerCase());
    const allRowCells = tbl.rows.flatMap((rw) => rw.cells);
    const maxCellCol = allRowCells.reduce((mx, c) => (c.colIndex > mx ? c.colIndex : mx), -1);
    const hasZeroCol = allRowCells.some((c) => c.colIndex === 0);
    const tblUsesOneBased = !hasZeroCol && headersLower.length > 0 && maxCellCol >= headersLower.length;
    const normCol = (idx: number) => (tblUsesOneBased ? idx - 1 : idx);

    let ratingCol = -1, mwCol = -1, revCol = -1, shareCol = -1;
    let mwHdr = "", revHdr = "";
    let isOffTable = false;
    for (let hi = 0; hi < headersLower.length; hi++) {
      const h = headersLower[hi]!;
      if (/\b(offtaker|utility|iso|grid\s*operator|counterparty|anchor\s*customer|customer|buyer|partner)\b/.test(h) && !/\b(share|%|mix)\b/.test(h)) isOffTable = true;
      else if (/\b(credit\s*rating|rating)\b/.test(h)) ratingCol = hi;
      else if (/\b(mw|gw|kw|capacity)\b/.test(h) && !/\b(rev|revenue|price|rate|per\s*mw)\b|\/mw/.test(h)) { mwCol = hi; mwHdr = h; }
      else if (/\b(rev|revenue|payment|tolling|billing)\b/.test(h) && !/\b(share|%|per\s*mwh|\/mwh|per\s*mw|\/mw)\b/.test(h)) {
        if (revCol < 0 || /\brev(?:enue)?\b/.test(h)) { revCol = hi; revHdr = h; }
      }
      else if (/\b(share|%|pct|mix)\b/.test(h)) shareCol = hi;
    }

    if (isOffTable && (ratingCol >= 0 || mwCol >= 0 || revCol >= 0 || shareCol >= 0)) {
      for (const row of tbl.rows) {
        const nameTxt = cleanText(row.label);
        if (!nameTxt || row.isTotal || /^(total|subtotal|summary|weighted\s*avg)/i.test(nameTxt)) continue;
        let ratingTxt: string | undefined;
        let mwVal: number | undefined;
        let revVal: number | undefined;
        let shVal: number | undefined;
        let mwRef: PumpedHydroCellRef | undefined;
        let revRef: PumpedHydroCellRef | undefined;
        let shRef: PumpedHydroCellRef | undefined;
        const refs: PumpedHydroCellRef[] = [
          { sheet: `PDF p.${tbl.page}`, address: `T${tIdx + 1}R${row.rowIndex + 1}`, label: nameTxt },
        ];

        let cleanName = nameTxt;
        const parenMatch = nameTxt.match(/\(([^()]{1,24})\)\s*$/);
        if (parenMatch) {
          const parenRat = classifyCreditRating(parenMatch[1]!);
          if (parenRat.rating) {
            ratingTxt = parenRat.rating;
            cleanName = cleanText(nameTxt.slice(0, parenMatch.index!));
          }
        }

        for (const cell of row.cells) {
          const ci = normCol(cell.colIndex);
          const colHdr = cleanText(cell.colHeader || headersLower[ci] || "").toLowerCase();
          const cellRef: PumpedHydroCellRef = {
            sheet: `PDF p.${tbl.page}`,
            address: `T${tIdx + 1}R${row.rowIndex + 1}C${ci + 1}`,
            label: `${cleanName} ${colHdr || "value"}`,
          };
          if ((ci === ratingCol || /\brating\b/.test(colHdr)) && cell.rawText) {
            const cellRat = classifyCreditRating(cell.rawText);
            if (cellRat.rating) ratingTxt = cellRat.rating;
            continue;
          }
          if (!cell.parsed) continue;
          const numVal = Number(cell.parsed.valueMicro) / 1_000_000;
          const isPerUnitHdr = /\b(price|rate|fee|per\s*mwh|per\s*mw|per\s*kw)\b|\/mwh|\/mw|\/kw/.test(colHdr);
          const isMwHdr = /\b(mw|gw|kw|capacity)\b/.test(colHdr) && !/\b(rev|revenue)\b/.test(colHdr) && !isPerUnitHdr;
          const isRevHdr = /\b(rev|revenue|payment|tolling|billing)\b/.test(colHdr) && !/\b(share|%)\b/.test(colHdr) && !isPerUnitHdr;
          const isShHdr = /\b(share|%|pct|mix)\b/.test(colHdr) || cell.parsed.isPercent;
          if (isMwHdr || (!isPerUnitHdr && !isRevHdr && !isShHdr && ci === mwCol)) {
            mwVal = applyHydroUnitConversion("installedCapacityMw", numVal, mwHdr || colHdr, cell.rawText, 1, cell.parsed.scaleMultiplier > 1n);
            mwRef = cellRef;
            refs.push(cellRef);
            if (mwVal < 0) pushPdfNegUnique(`${cleanName} Capacity (MW)`, mwVal, cellRef);
          } else if (isRevHdr || (!isPerUnitHdr && !isShHdr && ci === revCol)) {
            revVal = applyHydroUnitConversion("totalRevenue", numVal, revHdr || colHdr, cell.rawText, bannerScaleNum, cell.parsed.scaleMultiplier > 1n);
            revRef = cellRef;
            refs.push(cellRef);
            if (revVal < 0) pushPdfNegUnique(`${cleanName} Annual Revenue`, revVal, cellRef);
          } else if (isShHdr || ci === shareCol) {
            shVal = cell.parsed.isPercent ? numVal : normalizePctValue(numVal, undefined, cell.rawText);
            shRef = cellRef;
            refs.push(cellRef);
            if (shVal < 0) pushPdfNegUnique(`${cleanName} Share (%)`, shVal, cellRef);
          }
        }
        const parsedRat = classifyCreditRating(ratingTxt);
        const effRating = parsedRat.rating ?? (ratingTxt && !/^[-—–]+$/.test(ratingTxt) ? ratingTxt : undefined);
        if (!effRating && mwVal === undefined && revVal === undefined && shVal === undefined) continue;
        const normKey = cleanText(cleanName).toLowerCase();
        const cand: HydroOfftakerRow = {
          offtaker: cleanName,
          offtakerGroup: normalizeOfftakerGroup(cleanName),
          creditRating: effRating,
          isInvestmentGrade: parsedRat.isIg,
          contractedMw: mwVal,
          annualRevenue: revVal,
          sharePct: shVal,
          refs,
          mwRef,
          revenueRef: revRef,
          shareRef: shRef,
        };
        const exIdx = state.offtakers.findIndex((ex) => cleanText(ex.offtaker).toLowerCase() === normKey);
        if (exIdx < 0) {
          state.offtakers.push(cand);
        } else {
          const ex = state.offtakers[exIdx]!;
          state.offtakers[exIdx] = {
            offtaker: ex.offtaker,
            offtakerGroup: ex.offtakerGroup,
            creditRating: ex.creditRating ?? cand.creditRating,
            isInvestmentGrade: ex.isInvestmentGrade ?? cand.isInvestmentGrade,
            contractedMw: ex.contractedMw ?? cand.contractedMw,
            annualRevenue: ex.annualRevenue ?? cand.annualRevenue,
            sharePct: ex.sharePct ?? cand.sharePct,
            refs: [...ex.refs, ...cand.refs],
            mwRef: ex.mwRef ?? cand.mwRef,
            revenueRef: ex.revenueRef ?? cand.revenueRef,
            shareRef: ex.shareRef ?? cand.shareRef,
          };
        }
      }
      continue;
    }

    for (const row of tbl.rows) {
      const lbl = cleanText(row.label);
      if (!lbl || NEGATED_HYDRO_RE.test(lbl)) continue;
      allText += " " + lbl;
      if (HYDRO_ANCHOR_RE.test(lbl)) state.hydroEvidenceScore += 2;
      const cell = row.cells.find((c) => c.parsed);
      if (!cell || !cell.parsed) continue;
      const cls = classifyMetricLabel(lbl, cell.rawText);
      if (!cls) continue;
      if (!state.currencyExplicit) {
        const det = detectCurrencyFromText(cell.parsed.currency || cell.rawText || lbl);
        if (det) { state.currency = det; state.currencyExplicit = true; }
      }
      const numVal = Number(cell.parsed.valueMicro) / 1_000_000;
      let finalVal: number;
      if (PCT_KEYS.has(cls.key)) {
        finalVal = cell.parsed.isPercent ? numVal : normalizePctValue(numVal, undefined, cell.rawText);
      } else {
        finalVal = applyHydroUnitConversion(cls.key, numVal, lbl, cell.rawText, bannerScaleNum, cell.parsed.scaleMultiplier > 1n);
      }
      recordExtracted(
        state,
        cls.key,
        finalVal,
        { sheet: `PDF p.${tbl.page}`, address: `T${tIdx + 1}R${row.rowIndex + 1}`, label: lbl },
        true,
        cls.priority,
      );
    }
  }

  for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
    const nc = pdf.narrativeClaims[ni]!;
    const snippet = cleanText(`${nc.label} ${nc.contextSnippet} ${nc.rawText}`);
    allText += " " + snippet;
    if (NEGATED_HYDRO_RE.test(snippet)) continue;
    if (HYDRO_ANCHOR_RE.test(snippet)) state.hydroEvidenceScore += 2;
    if (!state.currencyExplicit) {
      const det = detectCurrencyFromText(nc.parsed?.currency || snippet);
      if (det) { state.currency = det; state.currencyExplicit = true; }
    }
    if (state.periodLabel === "Current Period") {
      const pm = snippet.match(DATE_HEADER_RE);
      if (pm) state.periodLabel = pm[1]!.trim();
    }
    if (!nc.parsed) continue;
    const cls = classifyMetricLabel(nc.label, nc.rawText);
    if (!cls) continue;
    const numVal = Number(nc.parsed.valueMicro) / 1_000_000;
    let finalVal: number;
    if (PCT_KEYS.has(cls.key)) {
      finalVal = nc.parsed.isPercent ? numVal : normalizePctValue(numVal, undefined, nc.rawText);
    } else {
      finalVal = applyHydroUnitConversion(cls.key, numVal, nc.label, nc.rawText, 1, nc.parsed.scaleMultiplier > 1n);
    }
    recordExtracted(
      state,
      cls.key,
      finalVal,
      { sheet: `PDF p.${nc.page}`, address: `N${ni + 1}`, label: nc.label },
      true,
      cls.priority - 1,
    );
  }

  state.facilityType = detectFacilityType(allText);
  return state;
}

function fmtMoney(v: number, ccy: string): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  const neg = v < 0;
  const a = Math.abs(v);
  const sign = neg ? "-" : "";
  if (a >= 1e12) return `${sign}${sym}${(a / 1e12).toFixed(2)}T`;
  if (a >= 1e9) return `${sign}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${sign}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${sign}${sym}${a.toLocaleString("en-US", { maximumFractionDigits: 0 })}`;
  return `${sign}${sym}${isZeroDec ? Math.round(a).toLocaleString("en-US") : a.toFixed(2)}`;
}

function evaluatePumpedHydro(
  state: HydroExtractedState,
  sourceName: string,
  sourceType: "xlsx" | "pdf",
  opts: PumpedHydroAuditOptions,
): PumpedHydroAuditReport {
  const minRte = opts.minRtePct ?? 74.0;
  const failRte = Math.min(opts.failRtePct ?? 65.0, minRte);
  const minAvail = opts.minAvailabilityPct ?? 94.0;
  const failAvail = Math.min(opts.failAvailabilityPct ?? 85.0, minAvail);
  const minContracted = opts.minContractedSharePct ?? 70.0;
  const failContracted = Math.min(opts.failContractedSharePct ?? 45.0, minContracted);
  const minEbitdaMargin = opts.minEbitdaMarginPct ?? 55.0;
  const failEbitdaMargin = Math.min(opts.failEbitdaMarginPct ?? 35.0, minEbitdaMargin);
  const maxLtc = opts.maxLtcPct ?? 65.0;
  const failLtc = Math.max(opts.failLtcPct ?? 75.0, maxLtc);
  const minDscr = opts.minDscr ?? 1.35;
  const failDscr = Math.min(opts.failDscr ?? 1.15, minDscr);
  const minLlcr = opts.minLlcr ?? 1.45;
  const failLlcr = Math.min(opts.failLlcr ?? 1.20, minLlcr);
  const minDsraMonths = opts.minDsraMonths ?? 6.0;
  const failDsraMonths = Math.min(opts.failDsraMonths ?? 3.0, minDsraMonths);
  const minLicBuf = opts.minLicenseBufferYrs ?? 10.0;
  const minWalt = opts.minWaltYrs ?? 12.0;
  const failWalt = Math.min(opts.failWaltYrs ?? 5.0, minWalt);
  const minIg = opts.minIgSharePct ?? 80.0;
  const failIg = Math.min(opts.failIgSharePct ?? 55.0, minIg);
  const maxOff = opts.maxOfftakerSharePct ?? 40.0;
  const failOff = Math.max(opts.failOfftakerSharePct ?? 60.0, maxOff);
  const materiality = opts.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : 1.0;

  const ccy = state.currency;
  const checks: PumpedHydroCheck[] = [];
  const warnings = [...state.warnings];

  const v = (k: MetricKey): number | undefined => state[k]?.value;
  const refOf = (...keys: MetricKey[]): PumpedHydroCellRef[] => {
    const out: PumpedHydroCellRef[] = [];
    for (const k of keys) {
      if (state[k]?.ref) out.push(state[k]!.ref);
    }
    return out;
  };

  // Derived metrics
  const mwVal = v("installedCapacityMw");
  const hrsVal = v("storageDurationHours");
  const resMwhVal =
    v("reservoirCapacityMwh") ??
    (mwVal !== undefined && hrsVal !== undefined && mwVal > 0 && hrsVal > 0 ? mwVal * hrsVal : undefined);

  const totalRevVal = v("totalRevenue");
  const ebitdaVal =
    v("ebitda") ??
    (totalRevVal !== undefined && v("totalOpex") !== undefined ? totalRevVal - v("totalOpex")! : undefined);
  const ebitdaMarginVal =
    v("ebitdaMarginPct") ??
    (ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0 ? (ebitdaVal / totalRevVal) * 100 : undefined);

  const cfadsVal =
    v("cfads") ??
    (ebitdaVal !== undefined && (v("majorOverhaulReserve") !== undefined || v("cashTaxes") !== undefined)
      ? ebitdaVal - (v("majorOverhaulReserve") ?? 0) - (v("cashTaxes") ?? 0)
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

  // Offtaker schedule aggregation
  const repIgShareVal = v("igOfftakerSharePct");
  const repMaxOffShareVal = v("maxOfftakerSharePct");
  let igShareVal = repIgShareVal;
  let maxOffShareVal = repMaxOffShareVal;
  let maxOffName: string | undefined;
  let derivedIgShareVal: number | undefined;
  let derivedTopShareVal: number | undefined;
  let offHasExplicitShares = false;
  let offTotalShare = 0;

  if (state.offtakers.length > 0) {
    offHasExplicitShares = state.offtakers.some((o) => o.sharePct !== undefined);
    const totRev = state.offtakers.reduce((a, o) => a + (o.annualRevenue && o.annualRevenue > 0 ? o.annualRevenue : 0), 0);
    const totMw = state.offtakers.reduce((a, o) => a + (o.contractedMw && o.contractedMw > 0 ? o.contractedMw : 0), 0);

    for (const o of state.offtakers) {
      if (o.sharePct === undefined) {
        if (totRev > 0 && o.annualRevenue !== undefined && o.annualRevenue >= 0) o.sharePct = (o.annualRevenue / totRev) * 100;
        else if (totMw > 0 && o.contractedMw !== undefined && o.contractedMw >= 0) o.sharePct = (o.contractedMw / totMw) * 100;
      }
    }

    offTotalShare = state.offtakers.reduce((a, o) => a + (o.sharePct && o.sharePct > 0 ? o.sharePct : 0), 0);
    if (offHasExplicitShares && Math.abs(offTotalShare - 100) > 2.5) {
      warnings.push(`Utility/ISO offtaker schedule shares sum to ${offTotalShare.toFixed(1)}% (expected ~100.0%).`);
    }

    const groupTotals = new Map<string, { share: number; display: string }>();
    let igSum = 0;
    let ratedOrNr = 0;
    let igCount = 0;
    let ratedCount = 0;
    for (const o of state.offtakers) {
      const sh = o.sharePct ?? 0;
      const g = groupTotals.get(o.offtakerGroup);
      if (g) g.share += sh;
      else groupTotals.set(o.offtakerGroup, { share: sh, display: o.offtaker });
      if (o.isInvestmentGrade === true) { igSum += sh; ratedOrNr += sh; igCount++; ratedCount++; }
      else if (o.isInvestmentGrade === false || o.creditRating === "NR") { ratedOrNr += sh; ratedCount++; }
    }
    if (offTotalShare > 0 && ratedOrNr > 0) {
      derivedIgShareVal = (igSum / offTotalShare) * 100;
      if (igShareVal === undefined) igShareVal = derivedIgShareVal;
    } else if (offTotalShare === 0 && ratedCount > 0) {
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
      if (maxOffShareVal === undefined) maxOffShareVal = topShare;
      maxOffName = topDisplay;
    }
  }

  const coreMetricCount = [
    mwVal, hrsVal, resMwhVal, v("roundTripEfficiencyPct"), v("turbineAvailabilityPct"),
    totalRevVal, v("totalOpex"), ebitdaVal, cfadsVal, v("totalProjectCapex"),
    v("seniorDebt"), dscrVal, v("llcr"), dsraMonthsVal, v("fercLicenseLifeYrs"), v("tollingWaltYrs"),
  ].filter((x) => x !== undefined).length;

  // RT202-01: Only strictly hydro-exclusive metrics count as domain evidence without a hydro/PSH/LDES anchor!
  const hydroSpecificCount = [
    v("hydraulicHeadMeters"),
    v("fercLicenseLifeYrs"),
    v("pumpingPowerCost"),
    v("waterRightsFercFees"),
    v("civilTunnelingCapex"),
    v("electroMechanicalCapex"),
  ].filter((x) => x !== undefined).length;

  const isInsufficient = coreMetricCount < 3 || (state.hydroEvidenceScore === 0 && hydroSpecificCount < 2);

  // 1. HYD-01: Reservoir MW × Hours Physics, Round-Trip Efficiency & Turbine Availability
  const rteVal = v("roundTripEfficiencyPct");
  const availVal = v("turbineAvailabilityPct");
  const headVal = v("hydraulicHeadMeters");
  if (mwVal !== undefined || resMwhVal !== undefined || rteVal !== undefined || availVal !== undefined || headVal !== undefined) {
    let status: PumpedHydroCheckStatus = "PASS";
    const notes: string[] = [];

    if (mwVal !== undefined && mwVal <= 0) {
      status = "FAIL";
      notes.push(`Installed Capacity ${mwVal} MW (<= 0)`);
    }
    if (mwVal !== undefined && hrsVal !== undefined && v("reservoirCapacityMwh") !== undefined && mwVal > 0 && hrsVal > 0) {
      const calcMwh = mwVal * hrsVal;
      const repMwh = v("reservoirCapacityMwh")!;
      notes.push(`Reservoir ${(repMwh / 1e3).toFixed(2)} GWh (${Math.round(mwVal)} MW × ${hrsVal.toFixed(1)}h)`);
      if (Math.abs(calcMwh - repMwh) > Math.max(1.0, 0.03 * calcMwh)) {
        status = "FAIL";
        notes.push(`Reported Reservoir ${(repMwh / 1e3).toFixed(2)} GWh vs MW×Hrs ${(calcMwh / 1e3).toFixed(2)} GWh`);
      }
    } else if (resMwhVal !== undefined) {
      notes.push(`Reservoir ${(resMwhVal / 1e3).toFixed(2)} GWh`);
    }
    if (rteVal !== undefined) {
      notes.push(`RTE ${rteVal.toFixed(1)}%`);
      if (rteVal > 92.0 || rteVal < failRte) status = "FAIL";
      else if ((rteVal > 86.0 || rteVal < minRte) && status === "PASS") status = "WATCH";
    }
    if (availVal !== undefined) {
      notes.push(`Turbine Avail ${availVal.toFixed(1)}%`);
      if (availVal > 100 || availVal < failAvail) status = "FAIL";
      else if (availVal < minAvail && status === "PASS") status = "WATCH";
    }
    if (headVal !== undefined) {
      notes.push(`Head ${Math.round(headVal)}m`);
      if (headVal <= 0 || headVal > 2000) status = "FAIL";
    }

    checks.push({
      id: "HYD-01",
      category: "Hydro Reservoir & RTE Physics",
      title: "Pumped-Hydro Reservoir MW×Hours Tie, Round-Trip Efficiency & Turbine Availability",
      status,
      expected: `MW×Hrs Tie, RTE ${minRte.toFixed(0)}–86%, Avail >= ${minAvail.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Hydro reservoir energy capacity, round-trip efficiency, and turbine availability satisfy institutional engineering benchmarks (${notes.join("; ")}).`
          : `Hydro reservoir tie break, unphysical RTE, or turbine availability shortfall (${notes.join("; ")}).`,
      refs: refOf("installedCapacityMw", "storageDurationHours", "reservoirCapacityMwh", "roundTripEfficiencyPct", "turbineAvailabilityPct", "hydraulicHeadMeters"),
    });
  }

  // 2. HYD-02: Capacity-Market, Ancillary, Arbitrage & Tolling/PPA Revenue Stack Tie
  const revComps = [
    { label: "Capacity Market / RA", val: v("capacityMarketRevenue") },
    { label: "Ancillary / Black-Start", val: v("ancillaryServicesRevenue") },
    { label: "Energy Arbitrage", val: v("energyArbitrageRevenue") },
    { label: "Tolling / PPA", val: v("tollingPpaRevenue") },
  ].filter((x) => x.val !== undefined);

  const canCheckSpread = v("annualDispatchedMwh") !== undefined && v("realizedSpreadPerMwh") !== undefined && v("energyArbitrageRevenue") !== undefined;
  if ((totalRevVal !== undefined && revComps.length > 0) || canCheckSpread) {
    const sumRev = revComps.reduce((a, b) => a + b.val!, 0);
    let status: PumpedHydroCheckStatus = "PASS";
    let detail = "";
    let hasTotalRevPart = false;
    if (totalRevVal !== undefined && revComps.length > 0) {
      hasTotalRevPart = true;
      const diff = sumRev - totalRevVal;
      const singleExceeds = revComps.some((c) => c.val! - totalRevVal > materiality);
      if (singleExceeds) {
        status = "FAIL";
        detail = `Single hydro revenue stream exceeds Total Hydro/LDES Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      } else if (revComps.length >= 2) {
        if (Math.abs(diff) > materiality) {
          status = "FAIL";
          detail = `Sum of hydro revenue streams (${fmtMoney(sumRev, ccy)}) differs from Total Revenue (${fmtMoney(totalRevVal, ccy)}) by ${fmtMoney(diff, ccy)}.`;
        } else {
          detail = `Hydro/LDES revenue stack ties cleanly (${revComps.map((c) => `${c.label} ${fmtMoney(c.val!, ccy)}`).join(" + ")} = ${fmtMoney(totalRevVal, ccy)}).`;
        }
      } else {
        detail = `Reported stream ${revComps[0]!.label} (${fmtMoney(revComps[0]!.val!, ccy)}) is bounded within Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      }
    }
    if (canCheckSpread) {
      const calcArb = v("annualDispatchedMwh")! * v("realizedSpreadPerMwh")!;
      const repArb = v("energyArbitrageRevenue")!;
      if (repArb >= 0 && Math.abs(calcArb - repArb) > Math.max(materiality, 0.05 * Math.max(repArb, calcArb))) {
        status = "FAIL";
        const spreadMsg = `Implied Dispatched MWh×Spread (${fmtMoney(calcArb, ccy)}) diverges from Energy Arbitrage Revenue (${fmtMoney(repArb, ccy)}).`;
        detail = hasTotalRevPart ? `${detail} ${spreadMsg}` : spreadMsg;
      } else if (!hasTotalRevPart) {
        detail = `Dispatched MWh × realized spread reconciliation verified.`;
      }
    }
    checks.push({
      id: "HYD-02",
      category: "Capacity, Tolling & Arbitrage Revenue",
      title: "Capacity-Market, Ancillary, Arbitrage & Tolling/PPA Revenue Reconciliation",
      status,
      expected: totalRevVal !== undefined ? fmtMoney(totalRevVal, ccy) : fmtMoney(v("annualDispatchedMwh")! * v("realizedSpreadPerMwh")!, ccy),
      actual: totalRevVal !== undefined ? fmtMoney(sumRev, ccy) : fmtMoney(v("energyArbitrageRevenue")!, ccy),
      detail,
      refs: refOf("capacityMarketRevenue", "ancillaryServicesRevenue", "energyArbitrageRevenue", "tollingPpaRevenue", "totalRevenue", "annualDispatchedMwh", "realizedSpreadPerMwh"),
    });
  }

  // 3. HYD-02B: Contracted Capacity / Tolling / PPA Share
  if (v("contractedRevenueSharePct") !== undefined) {
    const cs = v("contractedRevenueSharePct")!;
    let status: PumpedHydroCheckStatus = "PASS";
    if (cs > 100.5 || cs < failContracted) status = "FAIL";
    else if (cs < minContracted) status = "WATCH";
    checks.push({
      id: "HYD-02B",
      category: "Capacity, Tolling & Arbitrage Revenue",
      title: "Contracted Capacity-Market, Tolling & PPA Revenue Share",
      status,
      expected: `Contracted Share >= ${minContracted.toFixed(0)}%`,
      actual: `${cs.toFixed(1)}%`,
      detail:
        status === "PASS"
          ? `High contracted capacity/tolling share (${cs.toFixed(1)}%) insulates debt service from merchant power volatility.`
          : `Elevated merchant arbitrage exposure (${cs.toFixed(1)}% contracted vs ${minContracted.toFixed(0)}% target).`,
      refs: refOf("contractedRevenueSharePct"),
    });
  }

  // 4. HYD-03: Pumping Power, Turbine/Civil O&M, Water-Rights/FERC Fees, EBITDA Margin & CFADS Bridge
  const opexComps = [
    { label: "Pumping Power", val: v("pumpingPowerCost") },
    { label: "Turbine & Civil O&M", val: v("turbineCivilOmExpense") },
    { label: "Water Rights & FERC", val: v("waterRightsFercFees") },
    { label: "G&A", val: v("gaExpense") },
  ].filter((x) => x.val !== undefined);

  if (v("totalOpex") !== undefined || ebitdaVal !== undefined || cfadsVal !== undefined) {
    let status: PumpedHydroCheckStatus = "PASS";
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
      if (v("majorOverhaulReserve") !== undefined || v("cashTaxes") !== undefined) {
        const calcCfads = ebitdaVal - (v("majorOverhaulReserve") ?? 0) - (v("cashTaxes") ?? 0);
        if (Math.abs(calcCfads - v("cfads")!) > materiality) {
          status = "FAIL";
          notes.push(`EBITDA - Major Overhaul - Taxes (${fmtMoney(calcCfads, ccy)}) != CFADS (${fmtMoney(v("cfads")!, ccy)})`);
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
      id: "HYD-03",
      category: "Hydro OpEx & CFADS",
      title: "Pumping Power, Turbine/Civil O&M, EBITDA Margin & Overhaul CFADS Bridge",
      status,
      expected: `EBITDA Margin >= ${minEbitdaMargin.toFixed(1)}%, Exact CFADS Tie`,
      actual: notes.join(" · ") || (ebitdaVal !== undefined ? fmtMoney(ebitdaVal, ccy) : "—"),
      detail:
        status === "PASS"
          ? `Pumping power, turbine/civil O&M, EBITDA margin, and major-overhaul CFADS bridge reconcile cleanly${noteSuffix}.`
          : `OpEx/CFADS reconciliation mismatch or sub-threshold hydro EBITDA margin${noteSuffix}.`,
      refs: refOf("totalRevenue", "pumpingPowerCost", "turbineCivilOmExpense", "waterRightsFercFees", "gaExpense", "totalOpex", "ebitda", "ebitdaMarginPct", "majorOverhaulReserve", "cashTaxes", "cfads"),
    });
  }

  // 5. HYD-04: Civil/Tunneling + Electro-Mechanical + Grid CapEx Tie & Loan-to-Cost (LTC)
  const capexComps = [
    { label: "Civil & Tunneling", val: v("civilTunnelingCapex") },
    { label: "Electro-Mechanical", val: v("electroMechanicalCapex") },
    { label: "Grid Interconnect", val: v("gridInterconnectCapex") },
  ].filter((x) => x.val !== undefined);

  if (v("totalProjectCapex") !== undefined || ltcVal !== undefined) {
    let status: PumpedHydroCheckStatus = "PASS";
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
      id: "HYD-04",
      category: "Civil/Tunneling CapEx & Leverage",
      title: "Civil/Tunneling, Electro-Mechanical & Grid CapEx Tie & Loan-to-Cost (LTC)",
      status,
      expected: `CapEx Tie & LTC <= ${maxLtc.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Hydro civil/tunneling and electro-mechanical CapEx tie cleanly and senior debt leverage fits project-finance guidelines (${notes.join("; ")}).`
          : `Hydro CapEx tie break or elevated Loan-to-Cost leverage (${notes.join("; ")}).`,
      refs: refOf("civilTunnelingCapex", "electroMechanicalCapex", "gridInterconnectCapex", "totalProjectCapex", "seniorDebt", "ltcPct"),
    });
  }

  // 6. HYD-05: Project DSCR, LLCR & DSRA Runway
  if (dscrVal !== undefined || v("llcr") !== undefined || dsraMonthsVal !== undefined) {
    let status: PumpedHydroCheckStatus = "PASS";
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
      id: "HYD-05",
      category: "Debt Service Coverage",
      title: "Project DSCR, LLCR & Debt Service Reserve Runway",
      status,
      expected: `DSCR >= ${minDscr.toFixed(2)}x, LLCR >= ${minLlcr.toFixed(2)}x, DSRA >= ${minDsraMonths.toFixed(0)} mos`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Hydro project coverage ratios and DSRA liquidity satisfy investment-grade infrastructure covenants (${notes.join("; ")}).`
          : `Coverage ratio mismatch or DSRA shortfall breaches hydro project-finance covenants (${notes.join("; ")}).`,
      refs: refOf("cfads", "annualDebtService", "dscr", "llcr", "dsraBalance", "dsraMonths"),
    });
  }

  // 7. HYD-06: FERC / Hydro Concession License Tail & Utility Tolling/PPA WALT
  if (v("fercLicenseLifeYrs") !== undefined || v("tollingWaltYrs") !== undefined || v("debtTenorYrs") !== undefined) {
    let status: PumpedHydroCheckStatus = "PASS";
    const notes: string[] = [];
    const licYrs = v("fercLicenseLifeYrs");
    const debtYrs = v("debtTenorYrs");
    const waltYrs = v("tollingWaltYrs");

    if (debtYrs !== undefined && debtYrs <= 0) {
      status = "FAIL";
      notes.push(`Senior Debt Tenor ${debtYrs.toFixed(1)}y (<= 0)`);
    }
    if (licYrs !== undefined && licYrs <= 0) {
      status = "FAIL";
      notes.push(`FERC License ${licYrs.toFixed(1)}y (expired/non-positive)`);
    } else if (licYrs !== undefined && debtYrs !== undefined) {
      const tail = licYrs - debtYrs;
      notes.push(`FERC License ${licYrs.toFixed(1)}y vs Debt ${debtYrs.toFixed(1)}y (Tail ${tail >= 0 ? "+" : ""}${tail.toFixed(1)}y)`);
      if (tail < 0) status = "FAIL";
      else if (tail < minLicBuf && status === "PASS") status = "WATCH";
    } else if (licYrs !== undefined) {
      notes.push(`FERC License ${licYrs.toFixed(1)}y`);
    }
    if (waltYrs !== undefined) {
      notes.push(`Tolling/PPA WALT ${waltYrs.toFixed(1)}y`);
      if (waltYrs < failWalt) status = "FAIL";
      else if (waltYrs < minWalt && status === "PASS") status = "WATCH";
      if (licYrs !== undefined && licYrs > 0 && waltYrs > licYrs + 0.5) {
        status = "FAIL";
        notes.push(`Tolling WALT (${waltYrs.toFixed(1)}y) exceeds FERC License (${licYrs.toFixed(1)}y)`);
      }
    }

    checks.push({
      id: "HYD-06",
      category: "FERC License & Tolling Tenor",
      title: "FERC / Hydro Concession License Tail & Utility Tolling/PPA WALT",
      status,
      expected: `License >= Debt + ${minLicBuf.toFixed(0)}y, WALT >= ${minWalt.toFixed(1)}y`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Multi-decade FERC/concession license cushion and utility tolling WALT eliminate refinancing tail risk (${notes.join("; ")}).`
          : `FERC license tail buffer or utility tolling WALT falls below institutional standards (${notes.join("; ")}).`,
      refs: refOf("fercLicenseLifeYrs", "debtTenorYrs", "tollingWaltYrs"),
    });
  }

  // 8. HYD-07: Regulated Utility / ISO / Sovereign Offtaker Credit Quality & Concentration
  if (igShareVal !== undefined || maxOffShareVal !== undefined || (offHasExplicitShares && Math.abs(offTotalShare - 100) > 2.5)) {
    let status: PumpedHydroCheckStatus = "PASS";
    const notes: string[] = [];
    if (offHasExplicitShares && Math.abs(offTotalShare - 100) > 2.5) {
      notes.push(`Schedule Shares Sum ${offTotalShare.toFixed(1)}%`);
      if (offTotalShare > 105 || offTotalShare < 95) status = "FAIL";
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
    if (maxOffShareVal !== undefined) {
      notes.push(`Top Offtaker ${maxOffName ? `${maxOffName} ` : ""}${maxOffShareVal.toFixed(1)}%`);
      if (repMaxOffShareVal !== undefined && derivedTopShareVal !== undefined && Math.abs(derivedTopShareVal - repMaxOffShareVal) > 1.0) {
        status = "FAIL";
        notes.push(`Reported Top ${repMaxOffShareVal.toFixed(1)}% vs Schedule Top ${derivedTopShareVal.toFixed(1)}%`);
      }
      const effMax = derivedTopShareVal !== undefined ? Math.max(maxOffShareVal, derivedTopShareVal) : maxOffShareVal;
      if (effMax > failOff) status = "FAIL";
      else if (effMax > maxOff && status === "PASS") status = "WATCH";
    }
    const oRefs = [
      ...refOf("igOfftakerSharePct", "maxOfftakerSharePct"),
      ...state.offtakers.slice(0, 6).flatMap((o) => o.refs.slice(0, 1)),
    ];
    checks.push({
      id: "HYD-07",
      category: "Utility & ISO Credit Mix",
      title: "Regulated Utility / ISO / Sovereign Offtaker IG Mix & Concentration",
      status,
      expected: `IG >= ${minIg.toFixed(0)}%, Max Offtaker <= ${maxOff.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Regulated utility and ISO counterparties exhibit investment-grade credit quality and controlled concentration (${notes.join("; ")}).`
          : `Sub-investment-grade counterparty exposure, schedule sum mismatch, or reported-vs-schedule discrepancy (${notes.join("; ")}).`,
      refs: oRefs,
    });
  }

  // 9. HYD-NEG: Non-Negativity Guard (skipped when INCOMPLETE so failCount === 0!)
  if (state.negativeFindings.length > 0 && !isInsufficient) {
    checks.push({
      id: "HYD-NEG",
      category: "Data Integrity",
      title: "Non-Negativity Guard on MW, GWh, Revenues, OpEx, CapEx & Reserves",
      status: "FAIL",
      expected: "All physical, revenue, OpEx, CapEx, debt & offtaker metrics >= 0",
      actual: `${state.negativeFindings.length} negative value(s)`,
      detail: `Negative values detected: ${state.negativeFindings
        .slice(0, 5)
        .map((f) => `${f.label}=${f.value} (${f.ref.sheet}!${f.ref.address})`)
        .join("; ")}.`,
      refs: state.negativeFindings.slice(0, 8).map((f) => f.ref),
    });
  } else if (state.negativeFindings.length > 0 && isInsufficient) {
    warnings.push(`${state.negativeFindings.length} negative non-signed metric value(s) detected on incomplete workbook.`);
  }

  // 10. HYD-INTEGRITY: Formula Error & Stale Cache Gate (skipped when INCOMPLETE so failCount === 0!)
  if (sourceType === "xlsx" && !isInsufficient) {
    const intStatus: PumpedHydroCheckStatus =
      state.formulaErrorCount > 0 ? "FAIL" : state.staleCacheCount > 0 ? "WATCH" : "PASS";
    checks.push({
      id: "HYD-INTEGRITY",
      category: "Model Integrity",
      title: "Formula Error & Stale Cached Value Integrity Gate",
      status: intStatus,
      expected: "0 Formula Errors, 0 Stale Caches",
      actual: `${state.formulaErrorCount} error(s), ${state.staleCacheCount} stale cache(s)`,
      detail:
        intStatus === "PASS"
          ? "Zero Excel formula errors and zero stale cached values across the Pumped-Hydro / LDES workbook."
          : intStatus === "FAIL"
            ? `${state.formulaErrorCount} Excel formula error(s) detected — model fails institutional audit integrity gate.`
            : `${state.staleCacheCount} stale cached formula value(s) detected — recalculate workbook before closing.`,
      refs: [...state.formulaErrorRefs.slice(0, 4), ...state.staleCacheRefs.slice(0, 4)],
    });
  }

  if (isInsufficient) {
    checks.length = 0;
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let overallStatus: PumpedHydroOverallStatus;
  if (isInsufficient) {
    overallStatus = "INCOMPLETE";
    warnings.push("Insufficient Pumped-Storage Hydropower (PSH) / LDES concession project-finance metrics detected for a full institutional audit.");
    if (state.formulaErrorCount > 0) warnings.push(`Workbook also contains ${state.formulaErrorCount} Excel formula error(s).`);
  } else if (failCount > 0) {
    overallStatus = "FAIL";
  } else if (watchCount > 0) {
    overallStatus = "WATCH";
  } else {
    overallStatus = "PASS";
  }

  let score = isInsufficient ? 0 : Math.max(0, Math.min(100, 100 - failCount * 16 - watchCount * 6));
  if (state.formulaErrorCount > 0 && !isInsufficient) score = Math.min(score, 40);
  const grade: PumpedHydroMetrics["hydroGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 60 ? "C" : score >= 45 ? "D" : "F";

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
      facilityType: state.facilityType,
      installedCapacityMw: mwVal,
      storageDurationHours: hrsVal,
      reservoirCapacityMwh: resMwhVal,
      roundTripEfficiencyPct: rteVal,
      turbineAvailabilityPct: availVal,
      hydraulicHeadMeters: headVal,
      annualDispatchedMwh: v("annualDispatchedMwh"),
      realizedSpreadPerMwh: v("realizedSpreadPerMwh"),
      contractedRevenueSharePct: v("contractedRevenueSharePct"),
      capacityMarketRevenue: v("capacityMarketRevenue"),
      ancillaryServicesRevenue: v("ancillaryServicesRevenue"),
      energyArbitrageRevenue: v("energyArbitrageRevenue"),
      tollingPpaRevenue: v("tollingPpaRevenue"),
      totalRevenue: totalRevVal,
      pumpingPowerCost: v("pumpingPowerCost"),
      turbineCivilOmExpense: v("turbineCivilOmExpense"),
      waterRightsFercFees: v("waterRightsFercFees"),
      gaExpense: v("gaExpense"),
      totalOpex: v("totalOpex"),
      ebitda: ebitdaVal,
      ebitdaMarginPct: ebitdaMarginVal,
      majorOverhaulReserve: v("majorOverhaulReserve"),
      cashTaxes: v("cashTaxes"),
      cfads: cfadsVal,
      civilTunnelingCapex: v("civilTunnelingCapex"),
      electroMechanicalCapex: v("electroMechanicalCapex"),
      gridInterconnectCapex: v("gridInterconnectCapex"),
      totalProjectCapex: v("totalProjectCapex"),
      seniorDebt: v("seniorDebt"),
      ltcPct: ltcVal,
      annualDebtService: v("annualDebtService"),
      dscr: dscrVal,
      llcr: v("llcr"),
      dsraBalance: v("dsraBalance"),
      dsraMonths: dsraMonthsVal,
      fercLicenseLifeYrs: v("fercLicenseLifeYrs"),
      debtTenorYrs: v("debtTenorYrs"),
      tollingWaltYrs: v("tollingWaltYrs"),
      igOfftakerSharePct: igShareVal,
      maxOfftakerSharePct: maxOffShareVal,
      maxOfftakerName: maxOffName,
      hydroScore: score,
      hydroGrade: grade,
    },
    offtakers: state.offtakers,
    checks,
    warnings,
    formulaErrorCount: state.formulaErrorCount,
    staleCacheCount: state.staleCacheCount,
  };
}

export function runPumpedHydroLdesAuditFromXlsx(
  wb: XlsxWorkbookModel,
  opts: PumpedHydroAuditOptions = {},
): PumpedHydroAuditReport {
  const state = extractFromXlsx(wb, opts);
  return evaluatePumpedHydro(state, wb.fileName || "pumped_hydro.xlsx", "xlsx", opts);
}

export function runPumpedHydroLdesAuditFromPdf(
  pdf: PdfExtractionResult,
  opts: PumpedHydroAuditOptions = {},
): PumpedHydroAuditReport {
  const state = extractFromPdf(pdf, opts);
  return evaluatePumpedHydro(state, pdf.fileName || "pumped_hydro.pdf", "pdf", opts);
}

export function formatPumpedHydroLdesAuditMarkdown(report: PumpedHydroAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const escMd = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  const escCode = (s: string) => escMd(s).replace(/`/g, "'");
  const lines: string[] = [
    `# Crossfoot Institutional Pumped-Storage Hydropower (PSH) & LDES Concession Audit`,
    ``,
    `- **Source:** \`${escCode(report.sourceName)}\` (${report.sourceType.toUpperCase()})`,
    `- **Facility Type / Period / Currency:** ${m.facilityType ?? "UNKNOWN"} · ${escMd(report.periodLabel)} (${ccy})`,
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Score **${m.hydroScore}/100 (${m.hydroGrade})** (${report.passCount} PASS · ${report.watchCount} WATCH · ${report.failCount} FAIL)`,
    ``,
    `## Key Pumped-Hydro / LDES & Project-Finance Metrics`,
    ``,
    `| Metric | Value |`,
    `|---|---:|`,
  ];
  if (m.installedCapacityMw !== undefined) lines.push(`| Installed Turbine Capacity | ${Math.round(m.installedCapacityMw).toLocaleString("en-US")} MW |`);
  if (m.storageDurationHours !== undefined) lines.push(`| Storage Duration | ${m.storageDurationHours.toFixed(1)} hrs |`);
  if (m.reservoirCapacityMwh !== undefined) lines.push(`| Reservoir Energy Capacity | ${(m.reservoirCapacityMwh / 1e3).toFixed(2)} GWh |`);
  if (m.roundTripEfficiencyPct !== undefined) lines.push(`| Round-Trip Efficiency (RTE) | ${m.roundTripEfficiencyPct.toFixed(1)}% |`);
  if (m.turbineAvailabilityPct !== undefined) lines.push(`| Turbine Availability | ${m.turbineAvailabilityPct.toFixed(1)}% |`);
  if (m.hydraulicHeadMeters !== undefined) lines.push(`| Hydraulic Head | ${Math.round(m.hydraulicHeadMeters).toLocaleString("en-US")} m |`);
  if (m.contractedRevenueSharePct !== undefined) lines.push(`| Contracted Capacity/Tolling Share | ${m.contractedRevenueSharePct.toFixed(1)}% |`);
  if (m.totalRevenue !== undefined) lines.push(`| Total Hydro/LDES Revenue | ${fmtMoney(m.totalRevenue, ccy)} |`);
  if (m.ebitda !== undefined) lines.push(`| Project EBITDA | ${fmtMoney(m.ebitda, ccy)} |`);
  if (m.ebitdaMarginPct !== undefined) lines.push(`| EBITDA Margin | ${m.ebitdaMarginPct.toFixed(1)}% |`);
  if (m.cfads !== undefined) lines.push(`| CFADS | ${fmtMoney(m.cfads, ccy)} |`);
  if (m.totalProjectCapex !== undefined) lines.push(`| Total Project CapEx | ${fmtMoney(m.totalProjectCapex, ccy)} |`);
  if (m.seniorDebt !== undefined) lines.push(`| Senior Debt | ${fmtMoney(m.seniorDebt, ccy)} |`);
  if (m.ltcPct !== undefined) lines.push(`| Loan-to-Cost (LTC) | ${m.ltcPct.toFixed(1)}% |`);
  if (m.dscr !== undefined) lines.push(`| Project DSCR | ${m.dscr.toFixed(2)}x |`);
  if (m.llcr !== undefined) lines.push(`| Project LLCR | ${m.llcr.toFixed(2)}x |`);
  if (m.dsraMonths !== undefined) lines.push(`| DSRA Runway | ${m.dsraMonths.toFixed(1)} months |`);
  if (m.fercLicenseLifeYrs !== undefined) lines.push(`| FERC / Hydro License Life | ${m.fercLicenseLifeYrs.toFixed(1)} yrs |`);
  if (m.debtTenorYrs !== undefined) lines.push(`| Senior Debt Tenor | ${m.debtTenorYrs.toFixed(1)} yrs |`);
  if (m.tollingWaltYrs !== undefined) lines.push(`| Utility Tolling / PPA WALT | ${m.tollingWaltYrs.toFixed(1)} yrs |`);
  if (m.igOfftakerSharePct !== undefined) lines.push(`| Investment-Grade Offtaker Mix | ${m.igOfftakerSharePct.toFixed(1)}% |`);
  if (m.maxOfftakerSharePct !== undefined) lines.push(`| Top Offtaker Concentration | ${m.maxOfftakerName ? `${escMd(m.maxOfftakerName)} · ` : ""}${m.maxOfftakerSharePct.toFixed(1)}% |`);

  lines.push(``, `## Audit Proofs`, ``, `| ID | Status | Check | Expected | Actual |`, `|---|---|---|---|---|`);
  for (const ch of report.checks) {
    lines.push(`| ${escMd(ch.id)} | **${ch.status}** | ${escMd(ch.title)} | ${escMd(ch.expected ?? "—")} | ${escMd(ch.actual ?? "—")} |`);
  }

  if (report.offtakers.length > 0) {
    lines.push(``, `## Regulated Utility & ISO Offtaker Schedule`, ``, `| Offtaker | Parent Group | Rating | IG | Contracted MW | Annual Revenue | Share |`, `|---|---|---|---|---:|---:|---:|`);
    for (const row of report.offtakers) {
      lines.push(
        `| ${escMd(row.offtaker)} | ${escMd(row.offtakerGroup)} | ${escMd(row.creditRating ?? "—")} | ${row.isInvestmentGrade === true ? "Yes" : row.isInvestmentGrade === false && row.creditRating !== "NR" ? "No" : "Unrated"} | ${row.contractedMw !== undefined ? Math.round(row.contractedMw).toLocaleString("en-US") : "—"} | ${row.annualRevenue !== undefined ? fmtMoney(row.annualRevenue, ccy) : "—"} | ${row.sharePct !== undefined ? `${row.sharePct.toFixed(1)}%` : "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  return lines.join("\n") + "\n";
}

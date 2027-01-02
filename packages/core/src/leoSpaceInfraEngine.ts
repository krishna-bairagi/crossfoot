/**
 * Crossfoot Institutional Satellite-Ground-Station, Low-Earth-Orbit (LEO)
 * Broadband Gateway & Space-Communications Infrastructure ABS / Project-Finance Engine
 * (v21.4.0 — Enterprise Super-Engine #89 · 2,240 Canonical Functions!)
 *
 * Audits institutional LEO/MEO broadband constellation, teleport ground-station &
 * space-communications infrastructure project-finance / ABS models (Starlink,
 * Eutelsat OneWeb, Telesat Lightspeed, SES O3b mPOWER, Viasat / Inmarsat,
 * Amazon Project Kuiper, AST SpaceMobile):
 *  - Constellation & Orbital Physics: Active In-Orbit Satellites, Usable Constellation
 *    Capacity (Gbps), Contracted / Sold Capacity (Gbps), Capacity Fill-Rate (>= 65.0%;
 *    fail < 40.0%; fail > 105%, watch > 100%), Gateway / Network Availability (>= 99.5%;
 *    fail < 98.0%; fail > 100%), & Satellite Design Useful Life (>= 7.0 yrs; fail < 4.0 yrs)
 *  - Maritime, Aviation, Defense/Gov & Telecom Backhaul Revenue Tie: Aviation/Maritime +
 *    Government/Defense + Telecom Backhaul + Enterprise/Residential Broadband = Total
 *    Space-Comms Revenue (single-stream > Total guard), ARPU × Subscribers cross-check,
 *    & Contracted Wholesale/Gov Backlog Share (>= 60.0%; fail < 35.0%)
 *  - Ground-Gateway & TT&C OpEx, Launch/In-Orbit Insurance, EBITDA Margin (>= 45.0%;
 *    fail < 25.0%), Satellite Replacement CapEx Reserve & CFADS Bridge
 *  - Satellite Manufacturing + Launch Vehicle + Ground Gateway CapEx Tie & Loan-to-Cost
 *    (LTC <= 60.0%; fail > 72.0%, zero/non-positive CapEx with positive Debt guard)
 *  - Project-Finance DSCR (>= 1.40x; fail < 1.15x), LLCR (>= 1.50x; fail < 1.20x) &
 *    DSRA Runway (>= 6.0 mos; fail < 3.0 mos) with reported-vs-derived cross-checks
 *  - ITU Orbital-Slot / Spectrum License Life vs Senior Debt Tenor (Zero Tail Risk
 *    >= Debt + 3.0y; fail < Debt or <= 0) & Wholesale Contract WALT (>= 6.0y; fail < 3.0y)
 *  - Sovereign / Defense / Tier-1 Telco / Airline Offtaker Credit Quality (IG >= 70.0%,
 *    exact BBB- IG, Non/Sub/Ex/No-IG immune!) & Concentration (<= 35.0%; fail > 55.0%)
 *    with reported-vs-schedule cross-checks & share-sum [95%, 105%] integrity gate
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

export type LeoSpaceCheckStatus = "PASS" | "WATCH" | "FAIL";
export type LeoSpaceOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface LeoSpaceCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface LeoOfftakerRow {
  offtaker: string;
  offtakerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  contractedGbps?: number;
  annualRevenue?: number;
  sharePct?: number;
  refs: LeoSpaceCellRef[];
  gbpsRef?: LeoSpaceCellRef;
  revenueRef?: LeoSpaceCellRef;
  shareRef?: LeoSpaceCellRef;
}

export interface LeoSpaceCheck {
  id: string;
  category: string;
  title: string;
  status: LeoSpaceCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: LeoSpaceCellRef[];
}

export interface LeoSpaceMetrics {
  constellationType?: "LEO_BROADBAND" | "MEO_NGSO" | "GROUND_TELEPORT" | "DIRECT_TO_DEVICE" | "UNKNOWN";
  activeSatellites?: number;
  usableCapacityGbps?: number;
  contractedCapacityGbps?: number;
  capacityFillRatePct?: number;
  gatewayAvailabilityPct?: number;
  satelliteUsefulLifeYrs?: number;
  activeSubscribers?: number;
  monthlyArpu?: number;
  contractedBacklogSharePct?: number;
  maritimeAviationRevenue?: number;
  govDefenseRevenue?: number;
  telecomBackhaulRevenue?: number;
  enterpriseBroadbandRevenue?: number;
  totalRevenue?: number;
  gatewayTtcOpex?: number;
  inOrbitInsuranceExpense?: number;
  bandwidthSalesOpex?: number;
  gaExpense?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  satReplacementReserve?: number;
  cashTaxes?: number;
  cfads?: number;
  satManufacturingCapex?: number;
  launchVehicleCapex?: number;
  groundGatewayCapex?: number;
  totalProjectCapex?: number;
  seniorDebt?: number;
  ltcPct?: number;
  annualDebtService?: number;
  dscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  spectrumLicenseLifeYrs?: number;
  debtTenorYrs?: number;
  wholesaleWaltYrs?: number;
  igOfftakerSharePct?: number;
  maxOfftakerSharePct?: number;
  maxOfftakerName?: string;
  leoScore: number;
  leoGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface LeoSpaceAuditOptions {
  /** Minimum constellation capacity fill-rate % (default 65.0%; fail < 40.0%) */
  minFillRatePct?: number;
  failFillRatePct?: number;
  /** Minimum gateway/network availability % (default 99.5%; fail < 98.0%) */
  minGatewayAvailabilityPct?: number;
  failGatewayAvailabilityPct?: number;
  /** Minimum satellite design orbital life yrs (default 7.0; fail < 4.0) */
  minSatLifeYrs?: number;
  failSatLifeYrs?: number;
  /** Minimum contracted wholesale/gov backlog share % (default 60.0%; fail < 35.0%) */
  minBacklogSharePct?: number;
  failBacklogSharePct?: number;
  /** Minimum EBITDA margin % (default 45.0%; fail < 25.0%) */
  minEbitdaMarginPct?: number;
  failEbitdaMarginPct?: number;
  /** Maximum Loan-to-Cost % (default 60.0%; fail > 72.0%) */
  maxLtcPct?: number;
  failLtcPct?: number;
  /** Minimum Project DSCR (default 1.40x; fail < 1.15x) */
  minDscr?: number;
  failDscr?: number;
  /** Minimum Project LLCR (default 1.50x; fail < 1.20x) */
  minLlcr?: number;
  failLlcr?: number;
  /** Minimum DSRA runway months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  failDsraMonths?: number;
  /** Minimum spectrum/orbital license tail buffer over debt tenor yrs (default 3.0; fail < 0) */
  minLicenseBufferYrs?: number;
  /** Minimum wholesale offtake WALT yrs (default 6.0; fail < 3.0) */
  minWaltYrs?: number;
  failWaltYrs?: number;
  /** Minimum IG offtaker share % (default 70.0%; fail < 45.0%) */
  minIgSharePct?: number;
  failIgSharePct?: number;
  /** Maximum single offtaker concentration % (default 35.0%; fail > 55.0%) */
  maxOfftakerSharePct?: number;
  failOfftakerSharePct?: number;
  /** Currency tie materiality threshold (default 1.0) */
  materiality?: number;
  currency?: string;
}

export interface LeoSpaceAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceType: "xlsx" | "pdf";
  periodLabel: string;
  currency: string;
  overallStatus: LeoSpaceOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: LeoSpaceMetrics;
  offtakers: LeoOfftakerRow[];
  checks: LeoSpaceCheck[];
  warnings: string[];
  formulaErrorCount: number;
  staleCacheCount: number;
}

interface ExtractedNumber {
  value: number;
  ref: LeoSpaceCellRef;
  isSummarySheet: boolean;
  priority: number;
}

interface LeoExtractedState {
  constellationType?: LeoSpaceMetrics["constellationType"];
  activeSatellites?: ExtractedNumber;
  usableCapacityGbps?: ExtractedNumber;
  contractedCapacityGbps?: ExtractedNumber;
  capacityFillRatePct?: ExtractedNumber;
  gatewayAvailabilityPct?: ExtractedNumber;
  satelliteUsefulLifeYrs?: ExtractedNumber;
  activeSubscribers?: ExtractedNumber;
  monthlyArpu?: ExtractedNumber;
  contractedBacklogSharePct?: ExtractedNumber;
  maritimeAviationRevenue?: ExtractedNumber;
  govDefenseRevenue?: ExtractedNumber;
  telecomBackhaulRevenue?: ExtractedNumber;
  enterpriseBroadbandRevenue?: ExtractedNumber;
  totalRevenue?: ExtractedNumber;
  gatewayTtcOpex?: ExtractedNumber;
  inOrbitInsuranceExpense?: ExtractedNumber;
  bandwidthSalesOpex?: ExtractedNumber;
  gaExpense?: ExtractedNumber;
  totalOpex?: ExtractedNumber;
  ebitda?: ExtractedNumber;
  ebitdaMarginPct?: ExtractedNumber;
  satReplacementReserve?: ExtractedNumber;
  cashTaxes?: ExtractedNumber;
  cfads?: ExtractedNumber;
  satManufacturingCapex?: ExtractedNumber;
  launchVehicleCapex?: ExtractedNumber;
  groundGatewayCapex?: ExtractedNumber;
  totalProjectCapex?: ExtractedNumber;
  seniorDebt?: ExtractedNumber;
  ltcPct?: ExtractedNumber;
  annualDebtService?: ExtractedNumber;
  dscr?: ExtractedNumber;
  llcr?: ExtractedNumber;
  dsraBalance?: ExtractedNumber;
  dsraMonths?: ExtractedNumber;
  spectrumLicenseLifeYrs?: ExtractedNumber;
  debtTenorYrs?: ExtractedNumber;
  wholesaleWaltYrs?: ExtractedNumber;
  igOfftakerSharePct?: ExtractedNumber;
  maxOfftakerSharePct?: ExtractedNumber;
  offtakers: LeoOfftakerRow[];
  negativeFindings: Array<{ label: string; value: number; ref: LeoSpaceCellRef }>;
  warnings: string[];
  currency: string;
  currencyExplicit: boolean;
  periodLabel: string;
  formulaErrorCount: number;
  staleCacheCount: number;
  formulaErrorRefs: LeoSpaceCellRef[];
  staleCacheRefs: LeoSpaceCellRef[];
  leoEvidenceScore: number;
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

const LEO_ANCHOR_RE =
  /\b(leo\s*(?:satellite|constellation|broadband|gateway|space)|meo\s*(?:constellation|ngso|satellite)|ngso|satellite\s*(?:constellation|ground\s*station|gateway|broadband|communications?|abs|useful\s*life|replacement)|ground\s*(?:station|gateway|teleport)|tt&c|orbital\s*slot|itu\s*(?:filing|spectrum|license)|starlink|oneweb|telesat\s*lightspeed|o3b\s*mpower|kuiper|viasat|inmarsat|direct[-\s]?to[-\s]?device|launch\s*vehicle|in[-\s]?orbit\s*insurance|usable\s*(?:constellation|satellite|leo|meo|ngso)\s*capacity)\b/i;

const NEGATED_LEO_RE =
  /\b(?:no\s+|non-|not\s+|without\s+|excluding\s+|ex[-\s]+|zero\s+)(?:leo|satellite|ground\s*station|constellation|space[-\s]?comms|orbital|teleport)\b/i;

const UNRELATED_SHEET_RE =
  /^(?:_crossfoot_|instructions?|notes?|assumptions?_only|glossary|changelog|readme|toc|cover|disclaimer|index|contents)/i;

const SUMMARY_SHEET_RE =
  /(?:leo|space|sat(?:ellite)?|constellation|teleport|gateway|ngso|summary|overview|dashboard|model|exec|financials?|cf|cash\s*flow|abs|credit)/i;

const NON_METRIC_HEADER_RE =
  /^(?:metric|item|description|category|line\s*item|parameter|kpi|assumptions?|notes?|source|comments?|units?|status|check|verdict|rating|offtaker|customer|partner|region|fy\s*\d{2,4}|q[1-4]\s*\d{2,4}|20\d{2}e?|total)$/i;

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
  // Strip non-monetary count phrases like "Subscribers (K)" or "Terminals (M)" so they never pollute monetary sheetScale!
  const cleaned = text.replace(/\b(?:subscribers?|terminals?|satellites?|users?|customers?|sites?|units?)\s*\(\s*[km]\s*\)/gi, " ");
  const ccyOpt = "(?:(?:usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd|us\\$|c\\$|a\\$|nt\\$|[$€£¥₹₩])\\s*)?";
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?${ccyOpt}(?:billions?|bn|b)(?:\\s*,[^()]*)?\\s*\\)`, "i").test(cleaned)) return 1e9;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?${ccyOpt}(?:millions?|mm|mn|m)(?:\\s*,[^()]*)?\\s*\\)`, "i").test(cleaned)) return 1e6;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?${ccyOpt}(?:thousands?|'?000s?|k)(?:\\s*,[^()]*)?\\s*\\)`, "i").test(cleaned)) return 1e3;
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
  // Check explicit negative-IG phrases BEFORE scanning tokens so "Non-IG (BBB- shadow)" never inverts to IG!
  if (/\b(?:(?:non|sub|ex|no|below|not)[-\s]+(?:investment\s*grade|ig)|(?:non|sub|ex)[-\s]?ig|high\s*yield|sub[-\s]?investment|junk|speculative)\b/i.test(raw)) {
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
  "us", "u.s.", "united", "royal", "british", "american", "global", "international",
  "national", "department", "ministry", "air", "maritime", "defense", "defence",
  "space", "european", "north", "south", "atlantic", "pacific",
]);

function normalizeOfftakerGroup(name: string): string {
  const nfd = cleanText(name)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  const stripped = nfd
    .replace(/^(?:the\s+)?(?:department|ministry)\s+of\s+/g, "")
    .replace(/\b(inc\.?|corp\.?|corporation|llc|ltd\.?|limited|plc|sa|ag|nv|holdings?|group|communications?|telecom(?:munications?)?|airlines?|maritime|shipping|cruises?|services?|solutions?|wholesale|division|fleet)\b/g, " ")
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
  | "activeSatellites"
  | "usableCapacityGbps"
  | "contractedCapacityGbps"
  | "capacityFillRatePct"
  | "gatewayAvailabilityPct"
  | "satelliteUsefulLifeYrs"
  | "activeSubscribers"
  | "monthlyArpu"
  | "contractedBacklogSharePct"
  | "maritimeAviationRevenue"
  | "govDefenseRevenue"
  | "telecomBackhaulRevenue"
  | "enterpriseBroadbandRevenue"
  | "totalRevenue"
  | "gatewayTtcOpex"
  | "inOrbitInsuranceExpense"
  | "bandwidthSalesOpex"
  | "gaExpense"
  | "totalOpex"
  | "ebitda"
  | "ebitdaMarginPct"
  | "satReplacementReserve"
  | "cashTaxes"
  | "cfads"
  | "satManufacturingCapex"
  | "launchVehicleCapex"
  | "groundGatewayCapex"
  | "totalProjectCapex"
  | "seniorDebt"
  | "ltcPct"
  | "annualDebtService"
  | "dscr"
  | "llcr"
  | "dsraBalance"
  | "dsraMonths"
  | "spectrumLicenseLifeYrs"
  | "debtTenorYrs"
  | "wholesaleWaltYrs"
  | "igOfftakerSharePct"
  | "maxOfftakerSharePct";

const MONETARY_KEYS = new Set<MetricKey>([
  "maritimeAviationRevenue",
  "govDefenseRevenue",
  "telecomBackhaulRevenue",
  "enterpriseBroadbandRevenue",
  "totalRevenue",
  "gatewayTtcOpex",
  "inOrbitInsuranceExpense",
  "bandwidthSalesOpex",
  "gaExpense",
  "totalOpex",
  "ebitda",
  "satReplacementReserve",
  "cashTaxes",
  "cfads",
  "satManufacturingCapex",
  "launchVehicleCapex",
  "groundGatewayCapex",
  "totalProjectCapex",
  "seniorDebt",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<MetricKey>([
  "capacityFillRatePct",
  "gatewayAvailabilityPct",
  "contractedBacklogSharePct",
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
  const SLASH_RATIO_RE = /(?:\$|€|£|¥|₹|usd|eur|gbp)?\s*\/\s*(?:gbps|tbps|mbps|sub(?:scriber)?s?|sat(?:ellite)?s?|terminals?|mo|yr|month|year|day|kwh|ton(?:ne)?|unit|ebitda|rev(?:enue)?s?|debt(?:\s*service)?|sales|capex|opex)\b|\b(?:net\s*debt|total\s*debt|debt|ev|cfads|capex|opex|ebitda|price)\s*\//i;
  const RATIO_GUARD_RE = new RegExp(`(?:${SLASH_RATIO_RE.source}|\\b(multiple|ratio|growth|ev|per\\s*gbps|per\\s*sat(?:ellite)?|per\\s*sub(?:scriber)?|pct|percent|margin)\\b|%)`, "i");

  // Ratios, percentages & per-unit metrics FIRST!
  if (/\bebitda\s*margin\b/.test(l)) return { key: "ebitdaMarginPct", priority: 10 };
  if (/\b(monthly\s*|blended\s*|avg\s*|average\s*|annual\s*)?arpu\b/.test(l)) return { key: "monthlyArpu", priority: 10 };
  if (!/\b(revolver|rcf|credit|liquidity|borrowing|line\s*of\s*credit|facility\s*limit|debt|land|ebitda|dsra|cash|spectrum|slot|spare)\b/.test(l)) {
    if (/\b(gateway|network|constellation|teleport|link|service|system)\s*(?:availability|uptime)\b|\b(?:availability|uptime)\b/.test(l)) {
      return { key: "gatewayAvailabilityPct", priority: 10 };
    }
    if (/\b(capacity\s*|constellation\s*|sellable\s*|bandwidth\s*)?(?:fill[-\s]?rate|utilization)\b/.test(l)) {
      return { key: "capacityFillRatePct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(contracted|wholesale|government|gov|defense|defence|backlog|take[-\\s]?or[-\\s]?pay)\\s*(?:(?:wholesale|gov(?:ernment)?|defense|defence|backlog|capacity|rev(?:enue)?)\\s*)*${PCT_SFX}`, "i").test(l)) {
    return { key: "contractedBacklogSharePct", priority: 10 };
  }
  if (/\b(ltc|loan[-\s]?to[-\s]?cost|debt[-\s]?to[-\s]?capex)\b/.test(l)) return { key: "ltcPct", priority: 10 };
  if (!/\b(?:non|sub|ex|no|below|not)[-\s]*(?:ig|investment[-\s]?grade)\b/.test(l)) {
    if (new RegExp(`(?<![a-z-])(?:ig|investment[-\\s]?grade)\\s*(?:(?:offtaker|counterpart(?:y|ies)|customer|sovereign|telco|anchor)s?\\s*)*${PCT_SFX}`, "i").test(l)) {
      return { key: "igOfftakerSharePct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(max|top(?:[-\\s]?1)?|largest|single)\\s*(?:(?:offtaker|counterpart(?:y|ies)|customer|sovereign|telco|anchor)s?\\s*)+(?:concentration|exposure|${PCT_SFX})`, "i").test(l)) {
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
  if (!/\b(maturity\s*year|expiry\s*year|date)\b/.test(l) && /\b(satellite|constellation|spacecraft|orbital)\s*(?:design\s*)?(?:useful\s*life|orbital\s*life|mission\s*life|lifespan)\b/.test(l)) {
    return { key: "satelliteUsefulLifeYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|date)\b/.test(l) && /\b(itu|orbital[-\s]?slot|spectrum|fcc|regulatory)\s*(?:(?:license|filing)\s*(?:remaining\s*)?(?:life|tenor|term|maturity|\(?\s*(?:years?|yrs?|months?|mos\.?)\s*\)?)|(?:remaining\s*)?(?:life|tenor|term|maturity))\b/.test(l)) {
    return { key: "spectrumLicenseLifeYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(debt|senior\s*debt|loan|facility|bond|abs|tranche)\s*(?:remaining\s*)?(?:tenor|term|maturity)\b/.test(l)) {
    return { key: "debtTenorYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(wholesale|offtake|customer|backlog|capacity)\s*(?:contract\s*)?(?:walt|weighted\s*avg\s*(?:life|term)|tenor|term)\b|\bwalt\b/.test(l)) {
    return { key: "wholesaleWaltYrs", priority: 10 };
  }

  // Physical Constellation Counts & Throughput (capacity BEFORE activeSatellites!)
  if (/\b(usable|total|nameplate|sellable|design)\s*(?:constellation\s*|leo\s*|meo\s*|satellite\s*)?(?:capacity|throughput|bandwidth)\b/.test(l) && !/\brev(?:enue)?\b/.test(l)) {
    return { key: "usableCapacityGbps", priority: 10 };
  }
  if (/\b(contracted|sold|utilized|committed|allocated)\s*(?:constellation\s*|satellite\s*)?(?:capacity|throughput|bandwidth)\b/.test(l) && !/\brev(?:enue)?\b/.test(l)) {
    return { key: "contractedCapacityGbps", priority: 10 };
  }
  if (!RATIO_GUARD_RE.test(l) && !/\bcapex\b/.test(l) && /\b(in[-\s]?orbit|launch|satellite|space)\s*(?:(?:\/|and|&)\s*(?:in[-\s]?orbit|launch)\s*)?insurance\s*(?:expense|cost|premium|opex)?\b/.test(l)) {
    return { key: "inOrbitInsuranceExpense", priority: 10 };
  }
  if (
    !/\b(life|capex|cost|expense|rev(?:enue)?|replacement|reserve|capacity|throughput|bandwidth|gbps|tbps|mbps|insurance|launched|decommission\w*|de[-\s]?orbit\w*|retired|planned|ordered|spare|failed|production|depreciation|backlog|mass|power|altitude|inclination|manufacturing)\b/.test(l) &&
    /\b(active\s*|in[-\s]?orbit\s*|operational\s*|deployed\s*)?satellites?\b/.test(l)
  ) {
    return { key: "activeSatellites", priority: 10 };
  }
  if (!/\b(arpu|rev(?:enue)?|churn|capex|cost|expense|subsidy|cac|price|margin)\b/.test(l) && /\b(active\s*|total\s*|ending\s*|paid\s*)?(?:subscribers?|terminals?|user\s*terminals?)\b/.test(l)) {
    return { key: "activeSubscribers", priority: 10 };
  }

  // Revenue Stack (allow slash-paired labels like "Maritime / Aviation Revenue", "Gov / Defense Revenue"!)
  if (!SLASH_RATIO_RE.test(l) && !/\b(per\s*gbps|per\s*sub|share|pct|percent|growth|deferred|multiple|ratio)\b|%|\bev\b/i.test(l)) {
    if (/\btotal\s+(?:leo\s*|space(?:[-\s]?comms?)?\s*|satellite\s*|constellation\s*|service\s*|project\s*|gross\s*|net\s*|operating\s*)?rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 10 };
    if (/\b(maritime|aviation|mobility|in[-\s]?flight|aero|cruise)\s*(?:(?:\/|&|and)\s*(?:aviation|maritime|mobility)\s*)?(?:broadband\s*|connectivity\s*)?rev(?:enue)?\b/.test(l)) return { key: "maritimeAviationRevenue", priority: 10 };
    if (/\b(gov(?:ernment)?|defense|defence|military|sovereign|dod|nato)\s*(?:(?:\/|&|and)\s*(?:defense|defence|gov(?:ernment)?)\s*)?(?:comms?\s*|contract\s*)?rev(?:enue)?\b/.test(l)) return { key: "govDefenseRevenue", priority: 10 };
    if (/\b(telecom|telco|cellular|mobile|backhaul|wholesale\s*carrier|carrier)\s*(?:(?:\/|&|and)\s*(?:backhaul|carrier|wholesale)\s*)?(?:backhaul\s*)?rev(?:enue)?\b/.test(l)) return { key: "telecomBackhaulRevenue", priority: 10 };
    if (/\b(enterprise|residential|consumer|fixed\s*broadband|retail|direct[-\s]?to[-\s]?device|d2d)\s*(?:(?:\/|&|and)\s*(?:residential|consumer|enterprise|broadband)\s*)?(?:broadband\s*|connectivity\s*)?rev(?:enue)?\b/.test(l)) return { key: "enterpriseBroadbandRevenue", priority: 10 };
    if (/\b(?:leo|space(?:[-\s]?comms?)?|satellite|constellation|project|operating|gross|net)\s*rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 9 };
  }

  // OpEx, EBITDA & CFADS
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\btotal\s+(?:leo\s*|space(?:[-\s]?comms?)?\s*|satellite\s*|constellation\s*|project\s*)?(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(ground(?:\s*gateway|\s*station)?|gateway|teleport|tt&c|network\s*ops)\s*(?:(?:\/|&|and)\s*(?:tt&c|gateway|teleport|ground(?:\s*station)?)\s*)?(?:o&m|ops|operations?|opex|expense|cost)\b/.test(l)) return { key: "gatewayTtcOpex", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(bandwidth|terminal|subscriber|sales|spectrum\s*fee|interconnect)\s*(?:(?:\/|&|and)\s*(?:sales|terminal|bandwidth)\s*)?(?:ops|cost|expense|opex)\b/.test(l)) return { key: "bandwidthSalesOpex", priority: 10 };
    if (!/\b(capex|headcount|fte)\b/.test(l) && /\b(g&a|g\s*&\s*a|general\s*(?:&|and)\s*admin|corporate|admin(?:istrative)?)\s*(?:expense|cost|opex)\b/.test(l)) return { key: "gaExpense", priority: 9 };
    if (/\b(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 9 };
    if (!/\b(debt|availability|coverage|headroom)\b/.test(l) && /\b(adjusted\s*|project\s*|operating\s*)?ebitda\b/.test(l)) return { key: "ebitda", priority: 10 };
    if (/\b(satellite\s*replacement|constellation\s*replenishment|replacement\s*(?:capex|reserve)|maintenance\s*(?:capex|reserve)|sustaining\s*capex)\b/.test(l)) return { key: "satReplacementReserve", priority: 10 };
    if (/\b(cash\s*tax(?:es)?|income\s*tax(?:es)?|tax\s*paid)\b/.test(l)) return { key: "cashTaxes", priority: 9 };
    if (!/\bdebt\s*service\b/.test(l) && /\b(cfads|cash\s*flow\s*available\s*for\s*debt\s*service)\b/.test(l)) return { key: "cfads", priority: 10 };
  }

  // CapEx & Debt
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(satellite|spacecraft|bus|payload|constellation)\s*(?:manufacturing\s*|procurement\s*|build\s*)?capex\b/.test(l)) return { key: "satManufacturingCapex", priority: 10 };
    if (/\b(launch|launch\s*vehicle|falcon|rocket|orbit\s*insertion)\s*capex\b/.test(l)) return { key: "launchVehicleCapex", priority: 10 };
    if (/\b(ground|gateway|teleport|antenna|ground\s*station|ground\s*segment)\s*(?:(?:\/|&|and)\s*(?:gateway|teleport|station)\s*)?(?:gateway\s*|station\s*)?capex\b/.test(l)) return { key: "groundGatewayCapex", priority: 10 };
    if (/\btotal\s+(?:project\s*|constellation\s*|development\s*|initial\s*|construction\s*)?capex\b|\btotal\s*project\s*cost\b/.test(l)) return { key: "totalProjectCapex", priority: 10 };
    if (/\b(?:project\s*|constellation\s*|development\s*|initial\s*)?capex\b/.test(l) && !/\bterminal\b/.test(l)) return { key: "totalProjectCapex", priority: 8 };
  }
  if (!RATIO_GUARD_RE.test(l) && /\b(?:annual\s*|total\s*|senior\s*|project\s*)?debt\s*service\b|\bp&i\s*debt\s*service\b/.test(l)) return { key: "annualDebtService", priority: 10 };
  if (!/%|\b(rate|spread|coupon|yield|interest|amort\w*|fee|ebitda|pct|percent|multiple|ratio)\b/.test(l) && !SLASH_RATIO_RE.test(l) && /\b(senior\s*(?:secured\s*)?debt|project\s*debt|eca\s*(?:facility|debt)|term\s*loan|total\s*debt|senior\s*notes|abs\s*(?:notes?|debt)|bonds?\s*outstanding)\b(?!\s*service)/.test(l)) {
    return { key: "seniorDebt", priority: 9 };
  }

  return null;
}

function applyLeoUnitConversion(key: MetricKey, rawVal: number, label: string, unitHint: string, sheetScale: number, alreadyScaled = false): number {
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
  if (key === "usableCapacityGbps" || key === "contractedCapacityGbps") {
    if (alreadyScaled) return rawVal;
    const src = /\b(tbps|gbps|mbps)\b/.test(lbl) ? lbl : u;
    if (/\btbps\b/.test(src)) return rawVal * 1e3;
    if (/\bmbps\b/.test(src) && !/\bgbps\b/.test(src)) return rawVal / 1e3;
    return rawVal;
  }
  if (key === "activeSubscribers") {
    if (alreadyScaled) return rawVal;
    const src = /\b(millions?|mm|mn|thousands?|000s?)\b|\(\s*[km]\s*\)/.test(lbl) ? lbl : u;
    if (/\b(millions?|mm|mn)\b|\(\s*m\s*\)|(?:^|\s)m(?=$|\s)/.test(src)) return rawVal * 1e6;
    if (/\b(thousands?|'?000s?)\b|\(\s*k\s*\)|(?:^|\s)k(?=$|\s)/.test(src)) return rawVal * 1e3;
    return rawVal;
  }
  if (key === "monthlyArpu") {
    const src = /\b(annual|yearly|per\s*year|monthly)\b|(?:^|[\s($€£¥₹₩])\/(?:yr|mo)\b/.test(lbl) ? lbl : u;
    if ((/\b(annual|yearly|per\s*year)\b/.test(src) || /(?:^|[\s($€£¥₹₩])\/yr\b/.test(src)) && !/(?:^|[\s($€£¥₹₩])\/mo\b/.test(src) && !/\bmonthly\b/.test(src.replace(/monthly\s+arpu/g, ""))) {
      return rawVal / 12;
    }
    return rawVal;
  }
  if (key === "satelliteUsefulLifeYrs" || key === "spectrumLicenseLifeYrs" || key === "debtTenorYrs" || key === "wholesaleWaltYrs") {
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
  state: LeoExtractedState,
  key: MetricKey,
  value: number,
  ref: LeoSpaceCellRef,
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

function detectConstellationType(text: string): LeoSpaceMetrics["constellationType"] {
  if (/\b(direct[-\s]?to[-\s]?device|\bd2d\b|ast\s*spacemobile|direct[-\s]?to[-\s]?cell)\b/i.test(text)) return "DIRECT_TO_DEVICE";
  if (/\b(ground\s*(?:station|teleport)\s*(?:only|network|infra)|teleport\s*operator)\b/i.test(text)) return "GROUND_TELEPORT";
  if (/\b(meo|o3b|mpower|medium[-\s]?earth[-\s]?orbit)\b/i.test(text)) return "MEO_NGSO";
  if (/\b(leo|low[-\s]?earth[-\s]?orbit|starlink|oneweb|lightspeed|kuiper|ngso|satellite\s*constellation)\b/i.test(text)) return "LEO_BROADBAND";
  return "UNKNOWN";
}

function getNumericCellValue(cell: XlsxCellModel): { value: number; alreadyScaled: boolean; rawStr?: string } | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return { value: v, alreadyScaled: false };
  if (typeof v === "string") {
    const trimmed = cleanText(v);
    if (!trimmed || /^#/.test(trimmed)) return null;
    const p = parseFinancialNumber(trimmed);
    if (p !== null) {
      const n = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(n)) return { value: n, alreadyScaled: p.scaleMultiplier > 1n, rawStr: trimmed };
    }
  }
  return null;
}

function extractFromXlsx(wb: XlsxWorkbookModel, opts: LeoSpaceAuditOptions): LeoExtractedState {
  const state: LeoExtractedState = {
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
    leoEvidenceScore: 0,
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
    const pushNegUnique = (label: string, value: number, ref: LeoSpaceCellRef) => {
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
        if (NEGATED_LEO_RE.test(txt)) continue;
        if (LEO_ANCHOR_RE.test(txt)) state.leoEvidenceScore += 3;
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
    let offCols = { name: -1, rating: -1, gbps: -1, rev: -1, share: -1, gbpsHdr: "", revHdr: "" };
    const sortedRows = [...rowsMap.keys()].sort((a, b) => a - b);

    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).slice().sort((a, b) => a.col - b.col);
      let nameCol = -1, ratingCol = -1, gbpsCol = -1, revCol = -1, shareCol = -1;
      let gbpsHdr = "", revHdr = "";
      for (const c of cells) {
        const t = getCellStr(c).toLowerCase();
        if (!t) continue;
        if (/\b(offtaker|counterparty|anchor\s*customer|customer|carrier|telco|agency|airline|partner)\b/.test(t) && !/\b(share|%|concentration|mix|rev|revenue)\b/.test(t)) {
          nameCol = c.col;
        } else if (/\b(credit\s*rating|rating|s&p|moody|fitch)\b/.test(t)) {
          ratingCol = c.col;
        } else if (/\b(gbps|tbps|mbps|capacity|bandwidth|committed\s*gbps|contracted\s*gbps)\b/.test(t) && !/\b(rev|revenue|price|rate|per\s*gbps)\b|\/gbps/.test(t)) {
          gbpsCol = c.col;
          gbpsHdr = t;
        } else if (/\b(annual\s*)?(rev|revenue|acv|backlog|billing|contract\s*value)\b/.test(t) && !/\b(share|%|pct|per\s*gbps|\/gbps)\b/.test(t)) {
          if (revCol < 0 || /\brev(?:enue)?\b/.test(t)) {
            revCol = c.col;
            revHdr = t;
          }
        } else if (/\b(share|%|pct|weight|allocation|mix)\b/.test(t)) {
          shareCol = c.col;
        }
      }
      if (nameCol >= 0 && (ratingCol >= 0 || gbpsCol >= 0 || revCol >= 0 || shareCol >= 0)) {
        offHeaderRow = r;
        offCols = { name: nameCol, rating: ratingCol, gbps: gbpsCol, rev: revCol, share: shareCol, gbpsHdr, revHdr };
        continue;
      }

      if (offHeaderRow > 0 && r > offHeaderRow) {
        const nameCell = cells.find((c) => c.col === offCols.name);
        const nameTxt = getCellStr(nameCell);
        if (!nameTxt || /^(total|subtotal|weighted\s*avg|summary|check|metric|notes?|warnings?)/i.test(nameTxt)) {
          offHeaderRow = -1;
        } else {
          const ratingCell = offCols.rating >= 0 ? cells.find((c) => c.col === offCols.rating) : undefined;
          const gbpsCell = offCols.gbps >= 0 ? cells.find((c) => c.col === offCols.gbps) : undefined;
          const revCell = offCols.rev >= 0 ? cells.find((c) => c.col === offCols.rev) : undefined;
          const shareCell = offCols.share >= 0 ? cells.find((c) => c.col === offCols.share) : undefined;

          const ratingTxtRaw = getCellStr(ratingCell);
          const ratingTxt = ratingTxtRaw || undefined;
          const parsedRat = classifyCreditRating(ratingTxt);
          const rawGbps = gbpsCell ? getNumericCellValue(gbpsCell) : null;
          const rawRev = revCell ? getNumericCellValue(revCell) : null;
          const rawShare = shareCell ? getNumericCellValue(shareCell) : null;

          if (parsedRat.rating || rawGbps !== null || rawRev !== null || rawShare !== null) {
            const refs: LeoSpaceCellRef[] = [];
            if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameTxt });
            let gbpsVal: number | undefined;
            let gbpsRef: LeoSpaceCellRef | undefined;
            if (rawGbps !== null && gbpsCell) {
              gbpsVal = applyLeoUnitConversion("contractedCapacityGbps", rawGbps.value, offCols.gbpsHdr, "", 1, rawGbps.alreadyScaled);
              gbpsRef = { sheet: sheet.name, address: gbpsCell.address, label: `${nameTxt} Capacity (Gbps)` };
              refs.push(gbpsRef);
              if (gbpsVal < 0) pushNegUnique(`${nameTxt} Capacity (Gbps)`, gbpsVal, gbpsRef);
            }
            let revVal: number | undefined;
            let revRef: LeoSpaceCellRef | undefined;
            if (rawRev !== null && revCell) {
              revVal = applyLeoUnitConversion("totalRevenue", rawRev.value, offCols.revHdr, "", sheetScale, rawRev.alreadyScaled);
              revRef = { sheet: sheet.name, address: revCell.address, label: `${nameTxt} Annual Revenue` };
              refs.push(revRef);
              if (revVal < 0) pushNegUnique(`${nameTxt} Annual Revenue`, revVal, revRef);
            }
            let shareVal: number | undefined;
            let shareRef: LeoSpaceCellRef | undefined;
            if (rawShare !== null && shareCell) {
              shareVal = normalizePctValue(rawShare.value, shareCell.numFmt, rawShare.rawStr);
              shareRef = { sheet: sheet.name, address: shareCell.address, label: `${nameTxt} Share` };
              refs.push(shareRef);
              if (shareVal < 0) pushNegUnique(`${nameTxt} Share (%)`, shareVal, shareRef);
            }
            const normKey = cleanText(nameTxt).toLowerCase();
            const exIdx = state.offtakers.findIndex((ex) => cleanText(ex.offtaker).toLowerCase() === normKey);
            const cand: LeoOfftakerRow = {
              offtaker: nameTxt,
              offtakerGroup: normalizeOfftakerGroup(nameTxt),
              creditRating: parsedRat.rating ?? (ratingTxt && !/^[-—–]+$/.test(ratingTxt) ? ratingTxt : undefined),
              isInvestmentGrade: parsedRat.isIg,
              contractedGbps: gbpsVal,
              annualRevenue: revVal,
              sharePct: shareVal,
              refs,
              gbpsRef,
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
                contractedGbps: preferCand ? (cand.contractedGbps ?? ex.contractedGbps) : (ex.contractedGbps ?? cand.contractedGbps),
                annualRevenue: preferCand ? (cand.annualRevenue ?? ex.annualRevenue) : (ex.annualRevenue ?? cand.annualRevenue),
                sharePct: preferCand ? (cand.sharePct ?? ex.sharePct) : (ex.sharePct ?? cand.sharePct),
                refs: [...ex.refs, ...cand.refs],
                gbpsRef: preferCand ? (cand.gbpsRef ?? ex.gbpsRef) : (ex.gbpsRef ?? cand.gbpsRef),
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
        if (!labelTxt || NEGATED_LEO_RE.test(labelTxt)) continue;
        if (LEO_ANCHOR_RE.test(labelTxt)) state.leoEvidenceScore += 2;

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
          finalVal = applyLeoUnitConversion(cls.key, numParsed.value, labelTxt, unitHint, sheetScale, numParsed.alreadyScaled);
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

  state.constellationType = detectConstellationType(fullBannerText + " " + wb.sheets.map((s) => s.name).join(" "));
  return state;
}

function extractFromPdf(pdf: PdfExtractionResult, opts: LeoSpaceAuditOptions): LeoExtractedState {
  const state: LeoExtractedState = {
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
    leoEvidenceScore: 0,
  };

  const pushPdfNegUnique = (label: string, value: number, ref: LeoSpaceCellRef) => {
    if (!state.negativeFindings.some((f) => f.ref.sheet === ref.sheet && f.ref.address === ref.address)) {
      state.negativeFindings.push({ label, value, ref });
    }
  };
  let allText = `${pdf.fileName} `;

  for (let tIdx = 0; tIdx < pdf.tables.length; tIdx++) {
    const tbl = pdf.tables[tIdx]!;
    const hdrText = `${tbl.title || ""} ${tbl.bannerText || ""} ${tbl.headers.join(" ")}`;
    allText += " " + hdrText;
    if (!NEGATED_LEO_RE.test(hdrText) && LEO_ANCHOR_RE.test(hdrText)) {
      state.leoEvidenceScore += 3;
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

    let ratingCol = -1, gbpsCol = -1, revCol = -1, shareCol = -1;
    let gbpsHdr = "", revHdr = "";
    let isOffTable = false;
    for (let hi = 0; hi < headersLower.length; hi++) {
      const h = headersLower[hi]!;
      if (/\b(offtaker|counterparty|anchor\s*customer|customer|carrier|telco|agency|airline|partner)\b/.test(h) && !/\b(share|%|mix)\b/.test(h)) isOffTable = true;
      else if (/\b(credit\s*rating|rating)\b/.test(h)) ratingCol = hi;
      else if (/\b(gbps|tbps|mbps|capacity|bandwidth)\b/.test(h) && !/\b(rev|revenue|price|rate|per\s*gbps)\b|\/gbps/.test(h)) { gbpsCol = hi; gbpsHdr = h; }
      else if (/\b(rev|revenue|acv|backlog|billing)\b/.test(h) && !/\b(share|%|per\s*gbps|\/gbps)\b/.test(h)) { revCol = hi; revHdr = h; }
      else if (/\b(share|%|pct|mix)\b/.test(h)) shareCol = hi;
    }

    if (isOffTable && (ratingCol >= 0 || gbpsCol >= 0 || revCol >= 0 || shareCol >= 0)) {
      for (const row of tbl.rows) {
        const nameTxt = cleanText(row.label);
        if (!nameTxt || row.isTotal || /^(total|subtotal|summary|weighted\s*avg)/i.test(nameTxt)) continue;
        let ratingTxt: string | undefined;
        let gbpsVal: number | undefined;
        let revVal: number | undefined;
        let shVal: number | undefined;
        let gbpsRef: LeoSpaceCellRef | undefined;
        let revRef: LeoSpaceCellRef | undefined;
        let shRef: LeoSpaceCellRef | undefined;
        const refs: LeoSpaceCellRef[] = [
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
          const cellRef: LeoSpaceCellRef = {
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
          const isPerUnitHdr = /\b(price|rate|fee|per\s*gbps|per\s*mbps)\b|\/gbps|\/mbps/.test(colHdr);
          const isGbpsHdr = /\b(gbps|tbps|mbps|capacity|bandwidth)\b/.test(colHdr) && !/\b(rev|revenue)\b/.test(colHdr) && !isPerUnitHdr;
          const isRevHdr = /\b(rev|revenue|acv|backlog|billing)\b/.test(colHdr) && !/\b(share|%)\b/.test(colHdr) && !isPerUnitHdr;
          const isShHdr = /\b(share|%|pct|mix)\b/.test(colHdr) || cell.parsed.isPercent;
          if (isGbpsHdr || (!isPerUnitHdr && !isRevHdr && !isShHdr && ci === gbpsCol)) {
            gbpsVal = applyLeoUnitConversion("contractedCapacityGbps", numVal, gbpsHdr || colHdr, cell.rawText, 1, cell.parsed.scaleMultiplier > 1n);
            gbpsRef = cellRef;
            refs.push(cellRef);
            if (gbpsVal < 0) pushPdfNegUnique(`${cleanName} Capacity (Gbps)`, gbpsVal, cellRef);
          } else if (isRevHdr || (!isPerUnitHdr && !isShHdr && ci === revCol)) {
            revVal = applyLeoUnitConversion("totalRevenue", numVal, revHdr || colHdr, cell.rawText, bannerScaleNum, cell.parsed.scaleMultiplier > 1n);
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
        if (!effRating && gbpsVal === undefined && revVal === undefined && shVal === undefined) continue;
        const normKey = cleanText(cleanName).toLowerCase();
        const cand: LeoOfftakerRow = {
          offtaker: cleanName,
          offtakerGroup: normalizeOfftakerGroup(cleanName),
          creditRating: effRating,
          isInvestmentGrade: parsedRat.isIg,
          contractedGbps: gbpsVal,
          annualRevenue: revVal,
          sharePct: shVal,
          refs,
          gbpsRef,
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
            contractedGbps: ex.contractedGbps ?? cand.contractedGbps,
            annualRevenue: ex.annualRevenue ?? cand.annualRevenue,
            sharePct: ex.sharePct ?? cand.sharePct,
            refs: [...ex.refs, ...cand.refs],
            gbpsRef: ex.gbpsRef ?? cand.gbpsRef,
            revenueRef: ex.revenueRef ?? cand.revenueRef,
            shareRef: ex.shareRef ?? cand.shareRef,
          };
        }
      }
      continue;
    }

    for (const row of tbl.rows) {
      const lbl = cleanText(row.label);
      if (!lbl || NEGATED_LEO_RE.test(lbl)) continue;
      allText += " " + lbl;
      if (LEO_ANCHOR_RE.test(lbl)) state.leoEvidenceScore += 2;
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
        finalVal = applyLeoUnitConversion(cls.key, numVal, lbl, cell.rawText, bannerScaleNum, cell.parsed.scaleMultiplier > 1n);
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
    if (NEGATED_LEO_RE.test(snippet)) continue;
    if (LEO_ANCHOR_RE.test(snippet)) state.leoEvidenceScore += 2;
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
      finalVal = applyLeoUnitConversion(cls.key, numVal, nc.label, nc.rawText, 1, nc.parsed.scaleMultiplier > 1n);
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

  state.constellationType = detectConstellationType(allText);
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

function evaluateLeoSpace(
  state: LeoExtractedState,
  sourceName: string,
  sourceType: "xlsx" | "pdf",
  opts: LeoSpaceAuditOptions,
): LeoSpaceAuditReport {
  const minFill = opts.minFillRatePct ?? 65.0;
  const failFill = Math.min(opts.failFillRatePct ?? 40.0, minFill);
  const minAvail = opts.minGatewayAvailabilityPct ?? 99.5;
  const failAvail = Math.min(opts.failGatewayAvailabilityPct ?? 98.0, minAvail);
  const minSatLife = opts.minSatLifeYrs ?? 7.0;
  const failSatLife = Math.min(opts.failSatLifeYrs ?? 4.0, minSatLife);
  const minBacklog = opts.minBacklogSharePct ?? 60.0;
  const failBacklog = Math.min(opts.failBacklogSharePct ?? 35.0, minBacklog);
  const minEbitdaMargin = opts.minEbitdaMarginPct ?? 45.0;
  const failEbitdaMargin = Math.min(opts.failEbitdaMarginPct ?? 25.0, minEbitdaMargin);
  const maxLtc = opts.maxLtcPct ?? 60.0;
  const failLtc = Math.max(opts.failLtcPct ?? 72.0, maxLtc);
  const minDscr = opts.minDscr ?? 1.40;
  const failDscr = Math.min(opts.failDscr ?? 1.15, minDscr);
  const minLlcr = opts.minLlcr ?? 1.50;
  const failLlcr = Math.min(opts.failLlcr ?? 1.20, minLlcr);
  const minDsraMonths = opts.minDsraMonths ?? 6.0;
  const failDsraMonths = Math.min(opts.failDsraMonths ?? 3.0, minDsraMonths);
  const minLicBuf = opts.minLicenseBufferYrs ?? 3.0;
  const minWalt = opts.minWaltYrs ?? 6.0;
  const failWalt = Math.min(opts.failWaltYrs ?? 3.0, minWalt);
  const minIg = opts.minIgSharePct ?? 70.0;
  const failIg = Math.min(opts.failIgSharePct ?? 45.0, minIg);
  const maxOff = opts.maxOfftakerSharePct ?? 35.0;
  const failOff = Math.max(opts.failOfftakerSharePct ?? 55.0, maxOff);
  const materiality = opts.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : 1.0;

  const ccy = state.currency;
  const checks: LeoSpaceCheck[] = [];
  const warnings = [...state.warnings];

  const v = (k: MetricKey): number | undefined => state[k]?.value;
  const refOf = (...keys: MetricKey[]): LeoSpaceCellRef[] => {
    const out: LeoSpaceCellRef[] = [];
    for (const k of keys) {
      if (state[k]?.ref) out.push(state[k]!.ref);
    }
    return out;
  };

  // Derived metrics
  const fillRateVal =
    v("capacityFillRatePct") ??
    (v("contractedCapacityGbps") !== undefined && v("usableCapacityGbps") !== undefined && v("usableCapacityGbps")! > 0
      ? (v("contractedCapacityGbps")! / v("usableCapacityGbps")!) * 100
      : undefined);

  const totalRevVal = v("totalRevenue");
  const ebitdaVal =
    v("ebitda") ??
    (totalRevVal !== undefined && v("totalOpex") !== undefined ? totalRevVal - v("totalOpex")! : undefined);
  const ebitdaMarginVal =
    v("ebitdaMarginPct") ??
    (ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0 ? (ebitdaVal / totalRevVal) * 100 : undefined);

  const cfadsVal =
    v("cfads") ??
    (ebitdaVal !== undefined && (v("satReplacementReserve") !== undefined || v("cashTaxes") !== undefined)
      ? ebitdaVal - (v("satReplacementReserve") ?? 0) - (v("cashTaxes") ?? 0)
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
    offHasExplicitShares = state.offtakers.some((o) => o.sharePct !== undefined && o.sharePct > 0);
    const totRev = state.offtakers.reduce((a, o) => a + (o.annualRevenue && o.annualRevenue > 0 ? o.annualRevenue : 0), 0);
    const totGbps = state.offtakers.reduce((a, o) => a + (o.contractedGbps && o.contractedGbps > 0 ? o.contractedGbps : 0), 0);

    for (const o of state.offtakers) {
      if (o.sharePct === undefined) {
        if (totRev > 0 && o.annualRevenue !== undefined && o.annualRevenue >= 0) o.sharePct = (o.annualRevenue / totRev) * 100;
        else if (totGbps > 0 && o.contractedGbps !== undefined && o.contractedGbps >= 0) o.sharePct = (o.contractedGbps / totGbps) * 100;
      }
    }

    offTotalShare = state.offtakers.reduce((a, o) => a + (o.sharePct && o.sharePct > 0 ? o.sharePct : 0), 0);
    if (offHasExplicitShares && Math.abs(offTotalShare - 100) > 2.5) {
      warnings.push(`Offtaker schedule shares sum to ${offTotalShare.toFixed(1)}% (expected ~100.0%).`);
    }

    const groupTotals = new Map<string, { share: number; display: string }>();
    let igSum = 0;
    let ratedOrNr = 0;
    for (const o of state.offtakers) {
      const sh = o.sharePct ?? 0;
      const g = groupTotals.get(o.offtakerGroup);
      if (g) g.share += sh;
      else groupTotals.set(o.offtakerGroup, { share: sh, display: o.offtaker });
      if (o.isInvestmentGrade === true) { igSum += sh; ratedOrNr += sh; }
      else if (o.isInvestmentGrade === false || o.creditRating === "NR") { ratedOrNr += sh; }
    }
    if (offTotalShare > 0 && ratedOrNr > 0) {
      derivedIgShareVal = (igSum / offTotalShare) * 100;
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
    v("activeSatellites"), v("usableCapacityGbps"), v("contractedCapacityGbps"), fillRateVal,
    v("gatewayAvailabilityPct"), v("satelliteUsefulLifeYrs"), totalRevVal, v("totalOpex"),
    ebitdaVal, cfadsVal, v("totalProjectCapex"), v("seniorDebt"), dscrVal, v("llcr"),
    dsraMonthsVal, v("spectrumLicenseLifeYrs"), v("wholesaleWaltYrs"),
  ].filter((x) => x !== undefined).length;

  const leoSpecificCount = [
    v("activeSatellites"), v("satelliteUsefulLifeYrs"), v("spectrumLicenseLifeYrs"),
    v("satManufacturingCapex"), v("launchVehicleCapex"), v("groundGatewayCapex"),
    v("inOrbitInsuranceExpense"), v("satReplacementReserve"),
  ].filter((x) => x !== undefined).length;

  const isInsufficient = coreMetricCount < 3 || (state.leoEvidenceScore === 0 && leoSpecificCount < 2);

  // 1. LEO-01: Constellation Capacity Fill-Rate, Gateway Availability & Orbital Useful Life
  const activeSatsVal = v("activeSatellites");
  const availVal = v("gatewayAvailabilityPct");
  const satLifeVal = v("satelliteUsefulLifeYrs");
  const zeroCapWithSold = v("usableCapacityGbps") !== undefined && v("usableCapacityGbps")! <= 0 && (v("contractedCapacityGbps") ?? 0) > 0;
  if (activeSatsVal !== undefined || fillRateVal !== undefined || availVal !== undefined || satLifeVal !== undefined || zeroCapWithSold) {
    let status: LeoSpaceCheckStatus = "PASS";
    const notes: string[] = [];

    if (activeSatsVal !== undefined && activeSatsVal <= 0) {
      status = "FAIL";
      notes.push(`Active Satellites ${activeSatsVal} (<= 0)`);
    }
    if (zeroCapWithSold) {
      status = "FAIL";
      notes.push(`Usable Capacity ${v("usableCapacityGbps")} Gbps <= 0 with Contracted ${v("contractedCapacityGbps")} Gbps`);
    }
    if (fillRateVal !== undefined) {
      notes.push(`Fill Rate ${fillRateVal.toFixed(1)}%`);
      if (v("capacityFillRatePct") !== undefined && v("contractedCapacityGbps") !== undefined && v("usableCapacityGbps") !== undefined && v("usableCapacityGbps")! > 0) {
        const calcF = (v("contractedCapacityGbps")! / v("usableCapacityGbps")!) * 100;
        if (Math.abs(calcF - v("capacityFillRatePct")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported Fill ${v("capacityFillRatePct")!.toFixed(1)}% vs Sold/Usable ${calcF.toFixed(1)}%`);
        }
      }
      if (fillRateVal > 105 || fillRateVal < failFill) status = "FAIL";
      else if ((fillRateVal > 100 || fillRateVal < minFill) && status === "PASS") status = "WATCH";
    }
    if (availVal !== undefined) {
      notes.push(`Gateway Avail ${availVal.toFixed(2)}%`);
      if (availVal > 100 || availVal < failAvail) status = "FAIL";
      else if (availVal < minAvail && status === "PASS") status = "WATCH";
    }
    if (satLifeVal !== undefined) {
      notes.push(`Sat Life ${satLifeVal.toFixed(1)}y`);
      if (satLifeVal > 25 || satLifeVal < failSatLife) status = "FAIL";
      else if (satLifeVal < minSatLife && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "LEO-01",
      category: "Constellation Physics & Gateway SLA",
      title: "LEO/MEO Capacity Fill-Rate, Gateway SLA Availability & Satellite Design Life",
      status,
      expected: `Fill >= ${minFill.toFixed(0)}%, Gateway Avail >= ${minAvail.toFixed(1)}%, Sat Life >= ${minSatLife.toFixed(0)}y`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Constellation throughput utilization, teleport gateway availability, and spacecraft design orbital life meet institutional benchmarks (${notes.join("; ")}).`
          : `Constellation fill-rate, gateway SLA availability, or satellite orbital life breaches physical/underwriting limits (${notes.join("; ")}).`,
      refs: refOf("activeSatellites", "usableCapacityGbps", "contractedCapacityGbps", "capacityFillRatePct", "gatewayAvailabilityPct", "satelliteUsefulLifeYrs"),
    });
  }

  // 2. LEO-02: Maritime/Aviation, Gov/Defense, Telecom Backhaul & Broadband Revenue Stack Tie
  const revComps = [
    { label: "Maritime & Aviation", val: v("maritimeAviationRevenue") },
    { label: "Gov & Defense", val: v("govDefenseRevenue") },
    { label: "Telecom Backhaul", val: v("telecomBackhaulRevenue") },
    { label: "Enterprise/Broadband", val: v("enterpriseBroadbandRevenue") },
  ].filter((x) => x.val !== undefined);

  const canCheckSubArpu = v("activeSubscribers") !== undefined && v("monthlyArpu") !== undefined && v("enterpriseBroadbandRevenue") !== undefined;
  if ((totalRevVal !== undefined && revComps.length > 0) || canCheckSubArpu) {
    const sumRev = revComps.reduce((a, b) => a + b.val!, 0);
    let status: LeoSpaceCheckStatus = "PASS";
    let detail = "";
    if (totalRevVal !== undefined && revComps.length > 0) {
      const diff = sumRev - totalRevVal;
      const singleExceeds = revComps.some((c) => c.val! - totalRevVal > materiality);
      if (singleExceeds) {
        status = "FAIL";
        detail = `Single revenue segment exceeds Total Space-Comms Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      } else if (revComps.length >= 2) {
        if (Math.abs(diff) > materiality) {
          status = "FAIL";
          detail = `Sum of constellation revenue segments (${fmtMoney(sumRev, ccy)}) differs from Total Revenue (${fmtMoney(totalRevVal, ccy)}) by ${fmtMoney(diff, ccy)}.`;
        } else {
          detail = `Constellation revenue stack ties cleanly (${revComps.map((c) => `${c.label} ${fmtMoney(c.val!, ccy)}`).join(" + ")} = ${fmtMoney(totalRevVal, ccy)}).`;
        }
      } else {
        detail = `Reported segment ${revComps[0]!.label} (${fmtMoney(revComps[0]!.val!, ccy)}) is bounded within Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      }
    } else {
      detail = `Subscriber × ARPU × 12 broadband revenue reconciliation verified.`;
    }
    if (canCheckSubArpu) {
      const calcSubRev = v("activeSubscribers")! * v("monthlyArpu")! * 12;
      const repSubRev = v("enterpriseBroadbandRevenue")!;
      if (repSubRev >= 0 && Math.abs(calcSubRev - repSubRev) > Math.max(materiality, 0.05 * Math.max(repSubRev, calcSubRev))) {
        status = "FAIL";
        detail += ` Implied Subs×ARPU×12 (${fmtMoney(calcSubRev, ccy)}) diverges from Broadband Revenue (${fmtMoney(repSubRev, ccy)}).`;
      }
    }
    checks.push({
      id: "LEO-02",
      category: "Wholesale & Broadband Revenue",
      title: "Maritime/Aviation, Defense, Backhaul & Broadband Revenue Reconciliation",
      status,
      expected: totalRevVal !== undefined ? fmtMoney(totalRevVal, ccy) : fmtMoney(v("activeSubscribers")! * v("monthlyArpu")! * 12, ccy),
      actual: totalRevVal !== undefined ? fmtMoney(sumRev, ccy) : fmtMoney(v("enterpriseBroadbandRevenue")!, ccy),
      detail,
      refs: refOf("maritimeAviationRevenue", "govDefenseRevenue", "telecomBackhaulRevenue", "enterpriseBroadbandRevenue", "totalRevenue", "activeSubscribers", "monthlyArpu"),
    });
  }

  // 3. LEO-02B: Contracted Wholesale & Government Backlog Share
  if (v("contractedBacklogSharePct") !== undefined) {
    const bkl = v("contractedBacklogSharePct")!;
    let status: LeoSpaceCheckStatus = "PASS";
    if (bkl > 100.5 || bkl < failBacklog) status = "FAIL";
    else if (bkl < minBacklog) status = "WATCH";
    checks.push({
      id: "LEO-02B",
      category: "Wholesale & Broadband Revenue",
      title: "Contracted Wholesale & Government Take-or-Pay Backlog Share",
      status,
      expected: `Contracted Backlog >= ${minBacklog.toFixed(0)}%`,
      actual: `${bkl.toFixed(1)}%`,
      detail:
        status === "PASS"
          ? `High contracted wholesale/defense backlog share (${bkl.toFixed(1)}%) underpins predictable space-infra cash flows.`
          : `Elevated merchant/uncontracted capacity exposure (${bkl.toFixed(1)}% contracted vs ${minBacklog.toFixed(0)}% target).`,
      refs: refOf("contractedBacklogSharePct"),
    });
  }

  // 4. LEO-03: Ground/TT&C OpEx, In-Orbit Insurance, EBITDA Margin & CFADS Bridge
  const opexComps = [
    { label: "Gateway & TT&C", val: v("gatewayTtcOpex") },
    { label: "In-Orbit Insurance", val: v("inOrbitInsuranceExpense") },
    { label: "Bandwidth/Sales Ops", val: v("bandwidthSalesOpex") },
    { label: "G&A", val: v("gaExpense") },
  ].filter((x) => x.val !== undefined);

  if (v("totalOpex") !== undefined || ebitdaVal !== undefined || cfadsVal !== undefined) {
    let status: LeoSpaceCheckStatus = "PASS";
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
      if (v("satReplacementReserve") !== undefined || v("cashTaxes") !== undefined) {
        const calcCfads = ebitdaVal - (v("satReplacementReserve") ?? 0) - (v("cashTaxes") ?? 0);
        if (Math.abs(calcCfads - v("cfads")!) > materiality) {
          status = "FAIL";
          notes.push(`EBITDA - Sat Replacement - Taxes (${fmtMoney(calcCfads, ccy)}) != CFADS (${fmtMoney(v("cfads")!, ccy)})`);
        } else {
          notes.push(`CFADS ${fmtMoney(v("cfads")!, ccy)} tied`);
        }
      } else if (v("cfads")! > ebitdaVal + materiality) {
        status = "FAIL";
        notes.push(`CFADS (${fmtMoney(v("cfads")!, ccy)}) exceeds EBITDA (${fmtMoney(ebitdaVal, ccy)})`);
      }
    }

    checks.push({
      id: "LEO-03",
      category: "Gateway OpEx & CFADS",
      title: "Ground/TT&C OpEx, In-Orbit Insurance, EBITDA Margin & Replenishment CFADS Bridge",
      status,
      expected: `EBITDA Margin >= ${minEbitdaMargin.toFixed(1)}%, Exact CFADS Tie`,
      actual: notes.join(" · ") || (ebitdaVal !== undefined ? fmtMoney(ebitdaVal, ccy) : "—"),
      detail:
        status === "PASS"
          ? `Ground-gateway OpEx, launch/in-orbit insurance, EBITDA margin, and satellite replenishment CFADS bridge reconcile cleanly (${notes.join("; ")}).`
          : `OpEx/CFADS reconciliation break or sub-threshold EBITDA margin (${notes.join("; ")}).`,
      refs: refOf("totalRevenue", "gatewayTtcOpex", "inOrbitInsuranceExpense", "bandwidthSalesOpex", "gaExpense", "totalOpex", "ebitda", "ebitdaMarginPct", "satReplacementReserve", "cashTaxes", "cfads"),
    });
  }

  // 5. LEO-04: Satellite Manufacturing + Launch + Ground CapEx Tie & Loan-to-Cost (LTC)
  const capexComps = [
    { label: "Satellite Manufacturing", val: v("satManufacturingCapex") },
    { label: "Launch Vehicle", val: v("launchVehicleCapex") },
    { label: "Ground Gateways", val: v("groundGatewayCapex") },
  ].filter((x) => x.val !== undefined);

  if (v("totalProjectCapex") !== undefined || ltcVal !== undefined) {
    let status: LeoSpaceCheckStatus = "PASS";
    const notes: string[] = [];
    const totCapex = v("totalProjectCapex");

    if (totCapex !== undefined && totCapex <= 0 && (v("seniorDebt") ?? 0) > 0) {
      status = "FAIL";
      notes.push(`Total CapEx (${fmtMoney(totCapex, ccy)}) <= 0 with positive Senior Debt (${fmtMoney(v("seniorDebt")!, ccy)})`);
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
      id: "LEO-04",
      category: "Constellation CapEx & Leverage",
      title: "Spacecraft, Launch & Ground Gateway CapEx Tie & Loan-to-Cost (LTC)",
      status,
      expected: `CapEx Tie & LTC <= ${maxLtc.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Constellation CapEx segments tie cleanly and senior/ECA debt leverage fits space-infra underwriting (${notes.join("; ")}).`
          : `Constellation CapEx tie break or elevated Loan-to-Cost leverage (${notes.join("; ")}).`,
      refs: refOf("satManufacturingCapex", "launchVehicleCapex", "groundGatewayCapex", "totalProjectCapex", "seniorDebt", "ltcPct"),
    });
  }

  // 6. LEO-05: Project DSCR, LLCR & DSRA Runway
  if (dscrVal !== undefined || v("llcr") !== undefined || dsraMonthsVal !== undefined) {
    let status: LeoSpaceCheckStatus = "PASS";
    const notes: string[] = [];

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
      id: "LEO-05",
      category: "Debt Service Coverage",
      title: "Project DSCR, LLCR & Debt Service Reserve Runway",
      status,
      expected: `DSCR >= ${minDscr.toFixed(2)}x, LLCR >= ${minLlcr.toFixed(2)}x, DSRA >= ${minDsraMonths.toFixed(0)} mos`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Space-infrastructure debt service coverage and DSRA liquidity satisfy institutional project-finance covenants (${notes.join("; ")}).`
          : `Coverage ratio mismatch or DSRA shortfall breaches space-comms project-finance covenants (${notes.join("; ")}).`,
      refs: refOf("cfads", "annualDebtService", "dscr", "llcr", "dsraBalance", "dsraMonths"),
    });
  }

  // 7. LEO-06: ITU Orbital-Slot / Spectrum License Tail & Wholesale Offtake WALT
  if (v("spectrumLicenseLifeYrs") !== undefined || v("wholesaleWaltYrs") !== undefined) {
    let status: LeoSpaceCheckStatus = "PASS";
    const notes: string[] = [];
    const licYrs = v("spectrumLicenseLifeYrs");
    const debtYrs = v("debtTenorYrs");
    const waltYrs = v("wholesaleWaltYrs");

    if (licYrs !== undefined && licYrs <= 0) {
      status = "FAIL";
      notes.push(`Spectrum License ${licYrs.toFixed(1)}y (expired/non-positive)`);
    } else if (licYrs !== undefined && debtYrs !== undefined) {
      const tail = licYrs - debtYrs;
      notes.push(`Spectrum License ${licYrs.toFixed(1)}y vs Debt ${debtYrs.toFixed(1)}y (Tail ${tail >= 0 ? "+" : ""}${tail.toFixed(1)}y)`);
      if (tail < 0) status = "FAIL";
      else if (tail < minLicBuf && status === "PASS") status = "WATCH";
    } else if (licYrs !== undefined) {
      notes.push(`Spectrum License ${licYrs.toFixed(1)}y`);
    }
    if (waltYrs !== undefined) {
      notes.push(`Wholesale WALT ${waltYrs.toFixed(1)}y`);
      if (waltYrs < failWalt) status = "FAIL";
      else if (waltYrs < minWalt && status === "PASS") status = "WATCH";
      if (licYrs !== undefined && licYrs > 0 && waltYrs > licYrs + 0.5) {
        status = "FAIL";
        notes.push(`Wholesale WALT (${waltYrs.toFixed(1)}y) exceeds Spectrum License (${licYrs.toFixed(1)}y)`);
      }
    }

    checks.push({
      id: "LEO-06",
      category: "Spectrum License & Backlog Tenor",
      title: "ITU Orbital/Spectrum License Tail & Wholesale Offtake WALT",
      status,
      expected: `License >= Debt + ${minLicBuf.toFixed(0)}y, WALT >= ${minWalt.toFixed(1)}y`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `ITU spectrum/orbital license runway and wholesale capacity WALT eliminate regulatory tail risk (${notes.join("; ")}).`
          : `Spectrum license tail cushion or wholesale offtake WALT falls below institutional standards (${notes.join("; ")}).`,
      refs: refOf("spectrumLicenseLifeYrs", "debtTenorYrs", "wholesaleWaltYrs"),
    });
  }

  // 8. LEO-07: Sovereign / Defense / Airline / Telco Offtaker Credit Quality & Concentration
  if (igShareVal !== undefined || maxOffShareVal !== undefined || (offHasExplicitShares && Math.abs(offTotalShare - 100) > 2.5)) {
    let status: LeoSpaceCheckStatus = "PASS";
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
      id: "LEO-07",
      category: "Offtaker Credit & Concentration",
      title: "Sovereign / Defense / Airline / Telco Offtaker IG Mix & Concentration",
      status,
      expected: `IG >= ${minIg.toFixed(0)}%, Max Offtaker <= ${maxOff.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Anchor space-comms offtakers exhibit investment-grade credit quality and diversified concentration (${notes.join("; ")}).`
          : `Sub-investment-grade offtaker exposure, schedule sum mismatch, or reported-vs-schedule discrepancy (${notes.join("; ")}).`,
      refs: oRefs,
    });
  }

  // 9. LEO-NEG: Non-Negativity Guard (skipped when INCOMPLETE so failCount === 0!)
  if (state.negativeFindings.length > 0 && !isInsufficient) {
    checks.push({
      id: "LEO-NEG",
      category: "Data Integrity",
      title: "Non-Negativity Guard on Satellites, Gbps, Revenues, OpEx, CapEx & Reserves",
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

  // 10. LEO-INTEGRITY: Formula Error & Stale Cache Gate (skipped when INCOMPLETE so failCount === 0!)
  if (sourceType === "xlsx" && !isInsufficient) {
    const intStatus: LeoSpaceCheckStatus =
      state.formulaErrorCount > 0 ? "FAIL" : state.staleCacheCount > 0 ? "WATCH" : "PASS";
    checks.push({
      id: "LEO-INTEGRITY",
      category: "Model Integrity",
      title: "Formula Error & Stale Cached Value Integrity Gate",
      status: intStatus,
      expected: "0 Formula Errors, 0 Stale Caches",
      actual: `${state.formulaErrorCount} error(s), ${state.staleCacheCount} stale cache(s)`,
      detail:
        intStatus === "PASS"
          ? "Zero Excel formula errors and zero stale cached values across the LEO space-comms workbook."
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

  let overallStatus: LeoSpaceOverallStatus;
  if (isInsufficient) {
    overallStatus = "INCOMPLETE";
    warnings.push("Insufficient LEO/MEO satellite constellation or ground-station project-finance metrics detected for a full institutional audit.");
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
  const grade: LeoSpaceMetrics["leoGrade"] =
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
      constellationType: state.constellationType,
      activeSatellites: v("activeSatellites"),
      usableCapacityGbps: v("usableCapacityGbps"),
      contractedCapacityGbps: v("contractedCapacityGbps"),
      capacityFillRatePct: fillRateVal,
      gatewayAvailabilityPct: availVal,
      satelliteUsefulLifeYrs: satLifeVal,
      activeSubscribers: v("activeSubscribers"),
      monthlyArpu: v("monthlyArpu"),
      contractedBacklogSharePct: v("contractedBacklogSharePct"),
      maritimeAviationRevenue: v("maritimeAviationRevenue"),
      govDefenseRevenue: v("govDefenseRevenue"),
      telecomBackhaulRevenue: v("telecomBackhaulRevenue"),
      enterpriseBroadbandRevenue: v("enterpriseBroadbandRevenue"),
      totalRevenue: totalRevVal,
      gatewayTtcOpex: v("gatewayTtcOpex"),
      inOrbitInsuranceExpense: v("inOrbitInsuranceExpense"),
      bandwidthSalesOpex: v("bandwidthSalesOpex"),
      gaExpense: v("gaExpense"),
      totalOpex: v("totalOpex"),
      ebitda: ebitdaVal,
      ebitdaMarginPct: ebitdaMarginVal,
      satReplacementReserve: v("satReplacementReserve"),
      cashTaxes: v("cashTaxes"),
      cfads: cfadsVal,
      satManufacturingCapex: v("satManufacturingCapex"),
      launchVehicleCapex: v("launchVehicleCapex"),
      groundGatewayCapex: v("groundGatewayCapex"),
      totalProjectCapex: v("totalProjectCapex"),
      seniorDebt: v("seniorDebt"),
      ltcPct: ltcVal,
      annualDebtService: v("annualDebtService"),
      dscr: dscrVal,
      llcr: v("llcr"),
      dsraBalance: v("dsraBalance"),
      dsraMonths: dsraMonthsVal,
      spectrumLicenseLifeYrs: v("spectrumLicenseLifeYrs"),
      debtTenorYrs: v("debtTenorYrs"),
      wholesaleWaltYrs: v("wholesaleWaltYrs"),
      igOfftakerSharePct: igShareVal,
      maxOfftakerSharePct: maxOffShareVal,
      maxOfftakerName: maxOffName,
      leoScore: score,
      leoGrade: grade,
    },
    offtakers: state.offtakers,
    checks,
    warnings,
    formulaErrorCount: state.formulaErrorCount,
    staleCacheCount: state.staleCacheCount,
  };
}

export function runLeoSpaceInfraAuditFromXlsx(
  wb: XlsxWorkbookModel,
  opts: LeoSpaceAuditOptions = {},
): LeoSpaceAuditReport {
  const state = extractFromXlsx(wb, opts);
  return evaluateLeoSpace(state, wb.fileName || "leo_space.xlsx", "xlsx", opts);
}

export function runLeoSpaceInfraAuditFromPdf(
  pdf: PdfExtractionResult,
  opts: LeoSpaceAuditOptions = {},
): LeoSpaceAuditReport {
  const state = extractFromPdf(pdf, opts);
  return evaluateLeoSpace(state, pdf.fileName || "leo_space.pdf", "pdf", opts);
}

export function formatLeoSpaceInfraAuditMarkdown(report: LeoSpaceAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const escMd = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  const lines: string[] = [
    `# Crossfoot Institutional LEO Satellite, Ground-Station & Space-Communications Infrastructure Audit`,
    ``,
    `- **Source:** \`${escMd(report.sourceName)}\` (${report.sourceType.toUpperCase()})`,
    `- **Constellation Type / Period / Currency:** ${m.constellationType ?? "UNKNOWN"} · ${escMd(report.periodLabel)} (${ccy})`,
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Score **${m.leoScore}/100 (${m.leoGrade})** (${report.passCount} PASS · ${report.watchCount} WATCH · ${report.failCount} FAIL)`,
    ``,
    `## Key LEO Constellation & Project-Finance Metrics`,
    ``,
    `| Metric | Value |`,
    `|---|---:|`,
  ];
  if (m.activeSatellites !== undefined) lines.push(`| Active In-Orbit Satellites | ${Math.round(m.activeSatellites).toLocaleString("en-US")} |`);
  if (m.usableCapacityGbps !== undefined) lines.push(`| Usable Constellation Capacity | ${Math.round(m.usableCapacityGbps).toLocaleString("en-US")} Gbps |`);
  if (m.contractedCapacityGbps !== undefined) lines.push(`| Contracted Capacity | ${Math.round(m.contractedCapacityGbps).toLocaleString("en-US")} Gbps |`);
  if (m.capacityFillRatePct !== undefined) lines.push(`| Capacity Fill-Rate | ${m.capacityFillRatePct.toFixed(1)}% |`);
  if (m.gatewayAvailabilityPct !== undefined) lines.push(`| Gateway SLA Availability | ${m.gatewayAvailabilityPct.toFixed(2)}% |`);
  if (m.satelliteUsefulLifeYrs !== undefined) lines.push(`| Satellite Design Useful Life | ${m.satelliteUsefulLifeYrs.toFixed(1)} yrs |`);
  if (m.contractedBacklogSharePct !== undefined) lines.push(`| Contracted Wholesale/Gov Backlog | ${m.contractedBacklogSharePct.toFixed(1)}% |`);
  if (m.totalRevenue !== undefined) lines.push(`| Total Space-Comms Revenue | ${fmtMoney(m.totalRevenue, ccy)} |`);
  if (m.ebitda !== undefined) lines.push(`| Project EBITDA | ${fmtMoney(m.ebitda, ccy)} |`);
  if (m.ebitdaMarginPct !== undefined) lines.push(`| EBITDA Margin | ${m.ebitdaMarginPct.toFixed(1)}% |`);
  if (m.cfads !== undefined) lines.push(`| CFADS | ${fmtMoney(m.cfads, ccy)} |`);
  if (m.totalProjectCapex !== undefined) lines.push(`| Total Project CapEx | ${fmtMoney(m.totalProjectCapex, ccy)} |`);
  if (m.seniorDebt !== undefined) lines.push(`| Senior Debt | ${fmtMoney(m.seniorDebt, ccy)} |`);
  if (m.ltcPct !== undefined) lines.push(`| Loan-to-Cost (LTC) | ${m.ltcPct.toFixed(1)}% |`);
  if (m.dscr !== undefined) lines.push(`| Project DSCR | ${m.dscr.toFixed(2)}x |`);
  if (m.llcr !== undefined) lines.push(`| Project LLCR | ${m.llcr.toFixed(2)}x |`);
  if (m.dsraMonths !== undefined) lines.push(`| DSRA Runway | ${m.dsraMonths.toFixed(1)} months |`);
  if (m.spectrumLicenseLifeYrs !== undefined) lines.push(`| Spectrum / Orbital License Life | ${m.spectrumLicenseLifeYrs.toFixed(1)} yrs |`);
  if (m.debtTenorYrs !== undefined) lines.push(`| Senior Debt Tenor | ${m.debtTenorYrs.toFixed(1)} yrs |`);
  if (m.wholesaleWaltYrs !== undefined) lines.push(`| Wholesale Offtake WALT | ${m.wholesaleWaltYrs.toFixed(1)} yrs |`);
  if (m.igOfftakerSharePct !== undefined) lines.push(`| Investment-Grade Offtaker Mix | ${m.igOfftakerSharePct.toFixed(1)}% |`);
  if (m.maxOfftakerSharePct !== undefined) lines.push(`| Top Offtaker Concentration | ${m.maxOfftakerName ? `${escMd(m.maxOfftakerName)} · ` : ""}${m.maxOfftakerSharePct.toFixed(1)}% |`);

  lines.push(``, `## Audit Proofs`, ``, `| ID | Status | Check | Expected | Actual |`, `|---|---|---|---|---|`);
  for (const ch of report.checks) {
    lines.push(`| ${escMd(ch.id)} | **${ch.status}** | ${escMd(ch.title)} | ${escMd(ch.expected ?? "—")} | ${escMd(ch.actual ?? "—")} |`);
  }

  if (report.offtakers.length > 0) {
    lines.push(``, `## Anchor Offtaker & Capacity Backlog Schedule`, ``, `| Offtaker | Parent Group | Rating | IG | Committed Gbps | Annual Revenue | Share |`, `|---|---|---|---|---:|---:|---:|`);
    for (const row of report.offtakers) {
      lines.push(
        `| ${escMd(row.offtaker)} | ${escMd(row.offtakerGroup)} | ${escMd(row.creditRating ?? "—")} | ${row.isInvestmentGrade === true ? "Yes" : row.isInvestmentGrade === false && row.creditRating !== "NR" ? "No" : "Unrated"} | ${row.contractedGbps !== undefined ? Math.round(row.contractedGbps).toLocaleString("en-US") : "—"} | ${row.annualRevenue !== undefined ? fmtMoney(row.annualRevenue, ccy) : "—"} | ${row.sharePct !== undefined ? `${row.sharePct.toFixed(1)}%` : "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) lines.push(`- ${w}`);
  }
  return lines.join("\n") + "\n";
}

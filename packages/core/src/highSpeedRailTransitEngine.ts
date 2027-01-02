/**
 * Crossfoot Institutional High-Speed Rail, Urban Metro & Rolling-Stock
 * Availability-Payment PPP Concession Project-Finance Engine
 * (v21.9.0 — Enterprise Super-Engine #94 · 2,290 Canonical Functions!!)
 *
 * Audits institutional high-speed rail, urban metro, light-rail & rolling-stock
 * availability-payment PPP concession project-finance models (Brightline Florida
 * & West, Eurostar / HS1, Italo NTV, Crossrail / Elizabeth Line, Canada Line,
 * Sydney Metro, REM Montréal, Purple Line Maryland, Gautrain, Thameslink):
 *  - Rail Corridor Physics, Fleet Reliability & Ridership: Route Track-km /
 *    Route-km (> 0), Annual Ridership (M / k riders), Annual Passenger-km (M pkm),
 *    Trainset Fleet Count (> 0), On-Time Performance / Punctuality (>= 94.0%;
 *    fail < 85.0%), & Availability-Payment Deduction Rate (<= 2.5%; fail > 6.0%)
 *  - Farebox Ticket, Availability-Payment / Unitary Charge, Track-Access &
 *    Station Retail/TOD Revenue Stack Tie (single-stream > Total guard), Scoped
 *    Ridership × Average Fare/Rider reconciliation (recordMetric returns boolean),
 *    & Farebox Recovery Ratio / Availability Share
 *  - Traction Power & Electrification, Signaling/CBTC & Track O&M, Train Crew &
 *    Station Ops, EBITDA Margin (>= 45.0%; fail < 25.0%, non-positive Revenue
 *    guard) & Heavy Rolling-Stock Overhaul / Mid-Life Refurbishment CapEx CFADS Bridge
 *  - Civil/Tunneling/Viaduct + Trackwork/Electrification/Signaling (CBTC/ERTMS) +
 *    Rolling-Stock Fleet CapEx Tie & Loan-to-Cost (LTC <= 68.0%; fail > 78.0%,
 *    zero CapEx guard)
 *  - Project-Finance DSCR (>= 1.30x; fail < 1.15x), LLCR (>= 1.40x; fail < 1.20x),
 *    PLCR & DSRA Runway (>= 6.0 mos; fail < 3.0 mos) with reported-vs-derived &
 *    zero-DS guards
 *  - Rail Concession Remaining Life vs Senior Debt Tenor (>= Debt + 7.0y;
 *    fail < Debt or <= 0 or Debt Tenor <= 0) & Rolling-Stock Maintenance Agreement
 *    (TSA/MSA) Term (>= 10.0y; fail < 4.0y)
 *  - Granting Transit Authority / Sovereign Credit Quality (IG >= 75.0%, exact
 *    BBB- IG, strict parenthetical rating guard rejecting Line A / Phase B / Stage C)
 *    & Single-Authority Concentration (<= 65.0%; fail > 85.0%) with authority-group
 *    canonicalization (TfL, UK DfT/Network Rail, SNCF Réseau/France State, RFI/Italy,
 *    Adif/Spain, Metrolinx/Ontario, CDPQ Infra/Québec, TransLink BC, Sydney Metro/TfNSW,
 *    Amtrak/FRA, FDOT, etc.), per-table decimal-share normalization, Summary-over-Detail
 *    dedup, Grand Total skip, negative-share fail & clamping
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

export type RailPppCheckStatus = "PASS" | "WATCH" | "FAIL";
export type RailPppOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface RailPppCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface RailPppAuthorityRow {
  authority: string;
  authorityGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  annualRidership?: number;
  annualRevenue?: number;
  sharePct?: number;
  refs: RailPppCellRef[];
  ridershipRef?: RailPppCellRef;
  revenueRef?: RailPppCellRef;
  shareRef?: RailPppCellRef;
}

export interface RailPppCheck {
  id: string;
  category: string;
  title: string;
  status: RailPppCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: RailPppCellRef[];
}

export interface RailPppMetrics {
  railType?: "HIGH_SPEED_RAIL" | "URBAN_METRO_PPP" | "LIGHT_RAIL_TRANSIT" | "ROLLING_STOCK_PPP" | "UNKNOWN";
  routeTrackKm?: number;
  annualRidership?: number;
  annualPassengerKm?: number;
  trainsetFleetCount?: number;
  onTimePerformancePct?: number;
  availabilityDeductionPct?: number;
  avgFarePerRider?: number;
  fareboxRecoveryPct?: number;
  fareboxTicketRevenue?: number;
  availabilityPaymentRevenue?: number;
  trackAccessRevenue?: number;
  stationTodRetailRevenue?: number;
  totalRevenue?: number;
  tractionPowerExpense?: number;
  signalingTrackOmExpense?: number;
  crewStationOpsExpense?: number;
  gaExpense?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  rollingStockOverhaulCapex?: number;
  cashTaxes?: number;
  cfads?: number;
  civilTunnelingCapex?: number;
  trackSignalingCapex?: number;
  rollingStockCapex?: number;
  totalProjectCapex?: number;
  seniorDebt?: number;
  ltcPct?: number;
  annualDebtService?: number;
  dscr?: number;
  llcr?: number;
  plcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  concessionLifeYrs?: number;
  debtTenorYrs?: number;
  rollingStockMsaYrs?: number;
  igAuthoritySharePct?: number;
  maxAuthoritySharePct?: number;
  railPppScore: number;
  railPppGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "NR";
}

export interface RailPppAuditOptions {
  materiality?: number;
  currency?: string;
  minOtpPct?: number;
  maxDeductionPct?: number;
  minEbitdaMarginPct?: number;
  maxLtcPct?: number;
  minDscr?: number;
  minLlcr?: number;
  minDsraMonths?: number;
  minConcessionTailYrs?: number;
  minMsaTermYrs?: number;
  minIgAuthorityPct?: number;
  maxSingleAuthorityPct?: number;
}

export interface RailPppAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceType: "xlsx" | "pdf";
  periodLabel: string;
  currency: string;
  overallStatus: RailPppOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: RailPppMetrics;
  authorities: RailPppAuthorityRow[];
  checks: RailPppCheck[];
  warnings: string[];
  formulaErrorCount: number;
  staleCacheCount: number;
}

interface ExtractedMetric {
  value: number;
  ref: RailPppCellRef;
  isSummarySheet: boolean;
  priority: number;
}

interface RailPppExtractedState {
  routeTrackKm?: ExtractedMetric;
  annualRidership?: ExtractedMetric;
  annualPassengerKm?: ExtractedMetric;
  trainsetFleetCount?: ExtractedMetric;
  onTimePerformancePct?: ExtractedMetric;
  availabilityDeductionPct?: ExtractedMetric;
  avgFarePerRider?: ExtractedMetric;
  avgFareScope?: "farebox" | "total" | "ambiguous";
  fareboxRecoveryPct?: ExtractedMetric;
  fareboxTicketRevenue?: ExtractedMetric;
  availabilityPaymentRevenue?: ExtractedMetric;
  trackAccessRevenue?: ExtractedMetric;
  stationTodRetailRevenue?: ExtractedMetric;
  totalRevenue?: ExtractedMetric;
  tractionPowerExpense?: ExtractedMetric;
  signalingTrackOmExpense?: ExtractedMetric;
  crewStationOpsExpense?: ExtractedMetric;
  gaExpense?: ExtractedMetric;
  totalOpex?: ExtractedMetric;
  ebitda?: ExtractedMetric;
  ebitdaMarginPct?: ExtractedMetric;
  rollingStockOverhaulCapex?: ExtractedMetric;
  cashTaxes?: ExtractedMetric;
  cfads?: ExtractedMetric;
  civilTunnelingCapex?: ExtractedMetric;
  trackSignalingCapex?: ExtractedMetric;
  rollingStockCapex?: ExtractedMetric;
  totalProjectCapex?: ExtractedMetric;
  seniorDebt?: ExtractedMetric;
  ltcPct?: ExtractedMetric;
  annualDebtService?: ExtractedMetric;
  dscr?: ExtractedMetric;
  llcr?: ExtractedMetric;
  plcr?: ExtractedMetric;
  dsraBalance?: ExtractedMetric;
  dsraMonths?: ExtractedMetric;
  concessionLifeYrs?: ExtractedMetric;
  debtTenorYrs?: ExtractedMetric;
  rollingStockMsaYrs?: ExtractedMetric;
  igAuthoritySharePct?: ExtractedMetric;
  maxAuthoritySharePct?: ExtractedMetric;
  authorities: RailPppAuthorityRow[];
  negativeFindings: Array<{ label: string; value: number; ref: RailPppCellRef }>;
  warnings: string[];
  currency: string;
  currencyExplicit: boolean;
  currencyLocked?: boolean;
  periodLabel: string;
  railType?: RailPppMetrics["railType"];
  formulaErrorCount: number;
  staleCacheCount: number;
  formulaErrorRefs: RailPppCellRef[];
  staleCacheRefs: RailPppCellRef[];
  railEvidenceScore: number;
  nonRailDomainPenalty?: boolean;
  nonRailBannerPenalty?: boolean;
  availabilityExplicit?: boolean;
}

type MetricKey = keyof Omit<
  RailPppExtractedState,
  | "authorities"
  | "negativeFindings"
  | "warnings"
  | "currency"
  | "currencyExplicit"
  | "currencyLocked"
  | "periodLabel"
  | "railType"
  | "formulaErrorCount"
  | "staleCacheCount"
  | "formulaErrorRefs"
  | "staleCacheRefs"
  | "railEvidenceScore"
  | "nonRailDomainPenalty"
  | "nonRailBannerPenalty"
  | "avgFareScope"
  | "availabilityExplicit"
>;

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$", EUR: "€", GBP: "£", CAD: "C$", AUD: "A$", CHF: "CHF ", JPY: "¥",
  CNY: "CN¥", HKD: "HK$", SGD: "S$", INR: "₹", SEK: "SEK ", NOK: "NOK ",
  DKK: "DKK ", NZD: "NZ$", MXN: "MX$", BRL: "R$", KRW: "₩", ZAR: "R ",
  AED: "AED ", PLN: "PLN ", TWD: "NT$",
};

const VALID_CCYS = new Set(Object.keys(CCY_SYMBOLS));

const SUMMARY_SHEET_RE = /summary|exec|overview|dashboard|rail|hsr|metro|transit|subway|lrt|train|rolling[\s_-]?stock|concession|ppp|model|cash[\s_-]?flow|cfads|debt|ridership|farebox|financial/i;
const UNRELATED_SHEET_RE = /^(?:instructions?|notes?|readme|cover|toc|table[\s_-]?of[\s_-]?contents|metadata|changelog|audit[\s_-]?log|_crossfoot)/i;

const RAIL_EVIDENCE_RE = /\b(high[-\s]?speed\s*rail|\bhsr\b|urban\s*metro|metro\s*ppp|light\s*rail|\blrt\b|commuter\s*rail|passenger\s*rail|rail\s*concession|rail\s*ppp|transit\s*ppp|rolling[-\s]?stock|trainset|brightline|eurostar|\bhs1\b|italo\s*ntv|crossrail|elizabeth\s*line|canada\s*line|sydney\s*metro|rem\s*montr[eé]al|purple\s*line|gautrain|thameslink|track[-\s]?access|traction\s*power|cbtc|ertms|electrification|passenger[-\s]?km|pkm\b)\b/i;

const NON_RAIL_DOMAIN_RE = /\b(airport|runway|enplanement|mppa\b|(?:airport|terminal|enplaned)\s*pax\b|container\s*port|seaport|berth\s*draft|teu\b|quay\s*crane|toll\s*road|tollway|turnpike|motorway|autoroute|managed\s*lanes?|express\s*lanes?|aadt\b|airline\s*fleet|available\s*seat\s*miles?|hotel\s*portfolio|revpar|cruise\s*line|saas\s*arr|cloud\s*arr|retail\s*bank|branch\s*network|dealership|auto\s*dealer|trucking\s*fleet|freight\s*brokerage|data\s*center|solar\s*farm|wind\s*farm|hydroelectric|nuclear\s*smr|refinery|railcar\s+(?:lease|pool|fleet|abs)\b|tank\s*cars?\b|boxcars?\b|hopper\s*cars?\b|bus\s*(?:rapid\s*)?transit|\bbrt\b|bus\s*fleet|ferry\s*(?:fleet|transit))\b/i;

const NON_METRIC_HEADER_RE = /^(?:metric|kpi|item|line\s*item|description|category|parameter|assumptions?|inputs?|outputs?|notes?|comments?|units?|basis|source|total|subtotal|authority|transit\s*authority|grantor|corridor|line|agency|credit\s*rating|rating|share|weight|status|check|verdict|period|year|fy\s*\d{2,4}|q[1-4]\s*\d{2,4})$/i;

const SCHEDULE_HEADER_AUTHORITY_RE = /\b(grantor|granting\s*authority|transit\s*authority|authority|rail\s*authority|ministry|corridor|concession|line\s*segment|sovereign|agency|counterpart(?:y|ies))\b/i;
const SCHEDULE_HEADER_RATING_RE = /\b(rating|credit\s*rating|s&p|moody|fitch|sp\s*rating|ig\/hy|grade|credit\s*quality)\b/i;
const SCHEDULE_HEADER_RIDER_RE = /\b(ridership|annual\s*riders?|passengers?|boardings?|trips?|passenger[-\s]?km|pkm)\b/i;
const SCHEDULE_HEADER_REV_RE = /\b(annual\s*rev(?:enue)?|farebox\s*rev(?:enue)?|rev(?:enue)?|availability\s*payment|unitary\s*charge|cash\s*flow)\b/i;
const SCHEDULE_HEADER_SHARE_RE = /\b(share|%|pct|percent|weight|mix|allocation|concentration|exposure)\b/i;

const IG_RATING_RE = /\b(AAA|AA[+-]?|A[+-]?|BBB[+-]?|Aaa|Aa[123]|A[123]|Baa[123])\b/;
const HY_RATING_RE = /\b(BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|Ba[123]|B[123]|Caa[123]|Ca|NR|N\/R|Unrated|Not\s*Rated)\b/;

function cleanText(raw: string): string {
  return raw.replace(/[\u0000-\u001f\u007f-\u009f\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff]/g, " ").replace(/\s+/g, " ").trim();
}

function classifyRatingIG(rawRating: string | undefined): { normalized?: string; isIG?: boolean } {
  if (!rawRating) return {};
  const t = cleanText(rawRating);
  if (!t || /^(-|—|–|n\/?a|none)$/i.test(t)) return {};
  if (/\b(nr|n\/r|unrated|not\s*rated|non[-\s]?ig|sub[-\s]?ig|below\s*ig|high\s*yield|hy|junk|speculative|non[-\s]?investment[-\s]?grade|sub[-\s]?investment[-\s]?grade)\b/i.test(t)) {
    return { normalized: /\b(nr|n\/r|unrated|not\s*rated)\b/i.test(t) ? "NR" : t.toUpperCase(), isIG: false };
  }
  const tokens = t.split(/[\s/,;|()]+/).filter(Boolean);
  for (const tok of tokens) {
    if (/^(?:BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|Ba[123]|B[123]|Caa[123]|Ca)$/.test(tok)) {
      return { normalized: tok, isIG: false };
    }
    if (/^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|Aaa|Aa[123]|A[123]|Baa[123])$/.test(tok)) {
      return { normalized: tok, isIG: true };
    }
  }
  if (/\binvestment[-\s]?grade\b/i.test(t) && !/\b(non|sub|below|ex|not|without)[-\s]*investment[-\s]?grade\b/i.test(t)) {
    return { normalized: "IG", isIG: true };
  }
  const mHy = t.match(HY_RATING_RE);
  if (mHy) return { normalized: mHy[1]!, isIG: false };
  const mIg = t.match(IG_RATING_RE);
  if (mIg) return { normalized: mIg[1]!, isIG: true };
  return {};
}

function extractParentheticalRatingFromName(name: string): { normalized?: string; isIG?: boolean } {
  const STRUCTURAL_NOUN_RE = /\b(line|corridor|phase|segment|series|lot|package|tranche|section|zone|group|part|option|alternative|class|north|south|east|west|stage|contract|route|branch|wing|tier|station|depot)\b/i;
  const RATING_PREFIX_RE = /^(?:(?:s&p|moody'?s?|fitch|dbrs|kbra|rated|rating)\s*[:=-]?\s*)+/i;
  const matches = [...name.matchAll(/\(([^)]+)\)/g)];
  for (const m of matches) {
    const raw = cleanText(m[1] ?? "");
    if (!raw) continue;
    const hasPrefix = RATING_PREFIX_RE.test(raw);
    if (!hasPrefix && STRUCTURAL_NOUN_RE.test(raw)) continue;
    const stripped = raw.replace(RATING_PREFIX_RE, "").trim();
    const parts = stripped.split(/[\s/,;|]+/).filter(Boolean);
    if (parts.length === 0) continue;
    // RT206-09: Reject unprefixed bare single/double letters like "(A)", "(B)", "(C)", "(D)", "(AA)", "(BB)" which commonly denote line/series labels!
    const allRatingShaped = parts.every((p) =>
      hasPrefix
        ? /^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|Aaa|Aa[123]|A[123]|Baa[123]|Ba[123]|B[123]|Caa[123]|Ca|NR|N\/R|Unrated|IG|HY)$/i.test(p) ||
          /^(?:investment[-\s]?grade|non[-\s]?ig|sub[-\s]?ig|high[-\s]?yield|not|rated)$/i.test(p)
        : /^(?:AAA|AA[+-]|A[+-]|BBB[+-]?|BB[+-]|B[+-]|CCC[+-]?|Aaa|Aa[123]|A[123]|Baa[123]|Ba[123]|B[123]|Caa[123]|NR|N\/R|Unrated|IG|HY)$/i.test(p) ||
          /^(?:investment[-\s]?grade|non[-\s]?ig|sub[-\s]?ig|high[-\s]?yield|not|rated)$/i.test(p),
    );
    if (!allRatingShaped) continue;
    const res = classifyRatingIG(stripped);
    if (res.isIG !== undefined) return res;
  }
  return {};
}

function normalizeAuthorityGroup(raw: string): string {
  // RT206-09: Normalize NFD diacritics BEFORE stripping punctuation so "Société du Grand Paris" & "Québec" canonicalize cleanly!
  const base = cleanText(raw)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\([^)]*\)/g, " ")
    .toLowerCase()
    .replace(/[^a-z0-9\s&.-]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!base) return "unknown";

  if (/\b(tfl|transport\s*for\s*london|crossrail|elizabeth\s*line)\b/.test(base)) return "tfl-london";
  if (/\b(uk\s*dft|department\s*for\s*transport|network\s*rail|hs1|high\s*speed\s*1|thameslink)\b/.test(base)) return "uk-dft";
  if (/\b(sncf|sncf\s*reseau|rff\b|ile[-\s]?de[-\s]?france|idfm|societe\s*du\s*grand\s*paris|france|french\s*state)\b/.test(base)) return "france-rail";
  if (/\b(rfi\b|rete\s*ferroviaria|ferrovie\s*dello\s*stato|italy|italian\s*state|mit\s*italy)\b/.test(base)) return "italy-rfi";
  if (/\b(adif|renfe|spain|spanish\s*state|mitma)\b/.test(base)) return "spain-adif";
  if (/\b(deutsche\s*bahn|db\s*netz|db\s*infra|germany|bundesrepublik)\b/.test(base)) return "germany-db";
  if (/\b(metrolinx|ontario|infrastructure\s*ontario|go\s*transit|eglinton|ontario\s*line)\b/.test(base)) return "ontario-metrolinx";
  if (/\b(cdpq\s*infra|artm|quebec|rem\s*montreal)\b/.test(base)) return "quebec-cdpq";
  if (/\b(translink|british\s*columbia|canada\s*line|skytrain)\b/.test(base)) return "bc-translink";
  if (/\b(sydney\s*metro|tfnsw|transport\s*for\s*nsw|new\s*south\s*wales)\b/.test(base)) return "nsw-sydney-metro";
  if (/\b(metro\s*tunnel\s*victoria|victoria\s*rail|ptv\s*victoria)\b/.test(base)) return "victoria-rail";
  if (/\b(amtrak|fra\b|federal\s*railroad)\b/.test(base)) return "us-fra-amtrak";
  if (/\b(fdot|florida\s*dot|brightline\s*florida)\b/.test(base)) return "florida-dot";
  if (/\b(caltrain|pcjpb)\b/.test(base)) return "caltrain-pcjpb";
  if (/\b(la\s*metro|los\s*angeles\s*metro|lacmta)\b/.test(base)) return "la-metro";
  if (/\b(chsra|california\s*high[-\s]?speed)\b/.test(base)) return "chsra";
  if (/\b(mdot|maryland\s*transit|mta\s*maryland|purple\s*line)\b/.test(base)) return "maryland-mta";
  if (/\b(mta\s*new\s*york|nyct|lirr|metro[-\s]?north)\b/.test(base)) return "ny-mta";
  if (/\b(wmata|washington\s*metro)\b/.test(base)) return "dc-wmata";
  if (/\b(jr\s*central|jr\s*east|jr\s*west|shinkansen|tokyo\s*metro)\b/.test(base)) return "japan-rail";
  if (/\b(mtr\s*corp|hong\s*kong\s*mtr)\b/.test(base)) return "hk-mtr";
  if (/\b(lta\s*singapore|smrt\s*singapore)\b/.test(base)) return "singapore-lta";
  if (/\b(gautrain|gauteng\s*province)\b/.test(base)) return "gauteng-gautrain";

  const stripped = base
    .replace(/\b(authority|transit|transport|transportation|rail|railway|metro|subway|department|dept|ministry|state|commission|agency|concession|corridor|line|ppp|llc|inc|ltd|corp|plc|sa|spv|holdings?)\b/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (stripped.length <= 1) return base;
  return stripped || base;
}

function detectCurrency(text: string, contextBanner = ""): string | undefined {
  if (!text) return undefined;
  if (/\[\$€(?:-|\])|€/.test(text)) return "EUR";
  if (/\[\$£(?:-|\])|£/.test(text)) return "GBP";
  if (/\[\$C\$(?:-|\])/.test(text)) return "CAD";
  if (/\[\$A\$(?:-|\])/.test(text)) return "AUD";
  if (/\[\$CHF(?:-|\])/.test(text)) return "CHF";
  if (/\[\$¥(?:-|\])/.test(text)) return "JPY";
  if (/\[\$₹(?:-|\])/.test(text)) return "INR";
  if (/\[\$₩(?:-|\])/.test(text)) return "KRW";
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
  if (/(?<![A-Za-z])kr\.?\s*[+-]?\(?\d|\d\s*kr\.?(?=$|[\s),;])/i.test(text)) {
    const geo = `${text} ${contextBanner}`;
    if (/\b(norway|oslo|norwegian|bane\s*nor)\b/i.test(geo)) return "NOK";
    if (/\b(denmark|danish|banedanmark|dsb|copenhagen)\b/i.test(geo)) return "DKK";
    return "SEK";
  }
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectUnitScaleFromBanner(text: string): number {
  if (!text) return 1;
  // RT206-04: Strip [bkm] AND spelled-out billions/millions/thousands on physical ridership/pkm banners so "(in B passenger-km)" and "ridership in millions" NEVER scale monetary rows!
  const MOD = "(?:(?:annual|daily|monthly|weekly|total|scheduled|rail|metro|transit|passenger|commuter|intercity|gross|net|projected|forecast|actual|average|avg)\\s+)*";
  const MAG = "(?:billions?|millions?|thousands?|bn|mm|mn|'?000s?|[bkm])";
  const cleaned = text
    .replace(/\b(?:not|never|no\s+longer)\s+in\s+(?:(?:usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd|us\$|c\$|a\$|nz\$|hk\$|s\$|mx\$|r\$|nt\$|[$€£¥₹₩])\s*)?(?:billions?|millions?|thousands?|bn|mm|mn|'?000s?|[bmk])\b/gi, " ")
    .replace(new RegExp(`\\b(?:ridership|riders?|passengers?|boardings?|trips?|passenger[-\\s]?km|pkm|train[-\\s]?km)\\s+in\\s+${MAG}\\b`, "gi"), " ")
    .replace(new RegExp(`\\b(?:in\\s+)?${MAG}\\s*${MOD}(?:riders?|ridership|passengers?|boardings?|trips?|passenger[-\\s]?km|pkm|train[-\\s]?km|track[-\\s]?km|route[-\\s]?km|km|miles?|trainsets?|trains?|cars?|stations?|depots?)\\b`, "gi"), " ")
    .replace(/\b(?:riders?|ridership|passengers?|boardings?|trips?|passenger[-\s]?km|pkm|train[-\s]?km|track[-\s]?km|route[-\s]?km|km|miles?|volume|traffic|capacity|trainsets?|trains?|stations?|lines?|projects?|units?)\s*\(\s*[bkm]\s*\)/gi, " ");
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

function normalizePctValue(raw: number, numFmt?: string, rawText?: string, isSmallRate = false): { val: number; autoScaledSmall: boolean } {
  if (!Number.isFinite(raw)) return { val: raw, autoScaledSmall: false };
  if (isLiteralPercentFmt(numFmt)) return { val: raw, autoScaledSmall: false };
  if (isTrueExcelPercentFmt(numFmt)) return { val: raw * 100, autoScaledSmall: false };
  if (rawText && /%/.test(rawText)) return { val: raw, autoScaledSmall: false };
  if (isSmallRate) {
    if (Math.abs(raw) > 0 && Math.abs(raw) <= 0.12) return { val: raw * 100, autoScaledSmall: true };
    return { val: raw, autoScaledSmall: false };
  }
  if (Math.abs(raw) > 0 && Math.abs(raw) <= 1.05) return { val: raw * 100, autoScaledSmall: false };
  return { val: raw, autoScaledSmall: false };
}

const MONETARY_KEYS = new Set<MetricKey>([
  "fareboxTicketRevenue",
  "availabilityPaymentRevenue",
  "trackAccessRevenue",
  "stationTodRetailRevenue",
  "totalRevenue",
  "tractionPowerExpense",
  "signalingTrackOmExpense",
  "crewStationOpsExpense",
  "gaExpense",
  "totalOpex",
  "ebitda",
  "rollingStockOverhaulCapex",
  "cashTaxes",
  "cfads",
  "civilTunnelingCapex",
  "trackSignalingCapex",
  "rollingStockCapex",
  "totalProjectCapex",
  "seniorDebt",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<MetricKey>([
  "onTimePerformancePct",
  "availabilityDeductionPct",
  "fareboxRecoveryPct",
  "ebitdaMarginPct",
  "ltcPct",
  "igAuthoritySharePct",
  "maxAuthoritySharePct",
]);

const SMALL_PCT_KEYS = new Set<MetricKey>(["availabilityDeductionPct"]);

const SIGNED_ALLOWED_KEYS = new Set<MetricKey>(["ebitda", "ebitdaMarginPct", "cfads", "dscr", "llcr", "plcr"]);

function classifyMetricLabel(rawLabel: string, unitHint = ""): { key: MetricKey; priority: number } | null {
  const l = cleanText(rawLabel).toLowerCase();
  const u = cleanText(unitHint).toLowerCase();
  if (!l || l.length < 3 || NON_METRIC_HEADER_RE.test(l)) return null;
  if (/\b(target|covenant|minimum|maximum|threshold|limit|floor|cap|benchmark|guideline|budget\s*variance|delta|diff)\b/.test(l)) {
    return null;
  }

  const PCT_SFX = "(?:\\(?%(?=$|[\\s)/,])|\\b(?:pct|percent|share|mix|rate|ratio)\\b)";
  const SLASH_RATIO_RE = /(?:\$|€|£|¥|₹|usd|eur|gbp)?\s*\/\s*(?:rider|passenger|trip|boarding|pkm|km|mile|trainset|train|mo|yr|month|year|day|ebitda|rev(?:enue)?s?|debt(?:\s*service)?|sales|capex|opex)\b|\b(?:net\s*debt|total\s*debt|debt|ev|cfads|capex|opex|ebitda|price)\s*\//i;
  const RATIO_GUARD_RE = new RegExp(`(?:${SLASH_RATIO_RE.source}|\\b(multiple|ratio|growth|ev|per\\s*(?:rider|passenger|trip|boarding|pkm|km|mile)|pct|percent|margin)\\b|%)`, "i");

  // Ratios, percentages & per-rider fare metrics FIRST!
  if (/\bebitda\s*margin\b/.test(l) && !/\b(station|retail|tod|ancillary|segment|sub[-\s]?corridor)\b/.test(l)) return { key: "ebitdaMarginPct", priority: 10 };
  if (/\b(avg|average|blended|realized|effective|ticket|farebox|total)\s*(?:fare|ticket\s*price|yield|rev(?:enue)?)\s*(?:per\s*(?:rider|passenger|trip|boarding)|\s*\/\s*(?:rider|passenger|trip|boarding))\b|\bfare\s*(?:per\s*(?:rider|passenger|trip)|\(?\s*(?:[$€£]|usd|eur|gbp)?\s*\/\s*(?:rider|passenger|trip))/i.test(l)) {
    return { key: "avgFarePerRider", priority: 10 };
  }
  if (/\b(on[-\s]?time\s*performance|\botp\b|punctuality|schedule\s*adherence|service\s*reliability|fleet\s*availability)\b/.test(l)) {
    return { key: "onTimePerformancePct", priority: 10 };
  }
  if (/\b(availability\s*(?:payment\s*)?deduction|kpi\s*deduction|performance\s*deduction|abatement|penalty\s*deduction)\s*(?:rate|pct|percent|%)?\b/.test(l)) {
    return { key: "availabilityDeductionPct", priority: 10 };
  }
  if (new RegExp(`\\bfarebox\\s*(?:recovery|ratio|coverage)|farebox\\s*${PCT_SFX}`, "i").test(l)) {
    return { key: "fareboxRecoveryPct", priority: 10 };
  }
  if (/\b(ltc|loan[-\s]?to[-\s]?cost|debt[-\s]?to[-\s]?(?:capex|cost))\b/.test(l)) return { key: "ltcPct", priority: 10 };
  if (!/\b(?:non|sub|ex|no|below|not|without|excluding|less|unrated|nr)[-\s]*(?:ig|investment[-\s]*grade)\b/.test(l)) {
    if (new RegExp(`(?<![a-z-])(?:ig|investment[-\\s]?grade)\\s*(?:(?:grantor|authority|transit|sovereign|state|counterpart(?:y|ies))s?\\s*)*${PCT_SFX}`, "i").test(l)) {
      return { key: "igAuthoritySharePct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(max|top(?:[-\\s]?1)?|largest|single)\\s*(?:(?:grantor|authority|transit|corridor|counterpart(?:y|ies))s?\\s*)+(?:concentration|exposure|${PCT_SFX})`, "i").test(l)) {
    return { key: "maxAuthoritySharePct", priority: 10 };
  }

  // Coverage & Tenor
  if (!/\b(min(?:imum)?|max(?:imum)?|lock[-\s]?up|default|covenant|distribution\s*lock)\b/.test(l)) {
    if (/\b(dscr|debt\s*service\s*coverage)\b/.test(l)) return { key: "dscr", priority: 10 };
    if (/\b(llcr|loan\s*life\s*coverage)\b/.test(l)) return { key: "llcr", priority: 10 };
    if (/\b(plcr|project\s*life\s*coverage|concession\s*life\s*coverage)\b/.test(l)) return { key: "plcr", priority: 10 };
  }
  if (
    /\b(?:dsra|debt\s*service\s*reserve)(?:\s+(?:account|coverage|balance))?[\s(-]*(?:runway|months?|mos\.?|years?|yrs?|coverage\s*months?)\b/.test(l) ||
    (/\b(?:dsra|debt\s*service\s*reserve)\b/.test(l) && /\b(?:months?|mos\.?|years?|yrs?)\b/.test(u) && !/[$€£¥₹₩]/.test(u))
  ) {
    return { key: "dsraMonths", priority: 10 };
  }
  if (/\b(dsra|debt\s*service\s*reserve\s*(?:account|balance|funded)?)\b/.test(l)) return { key: "dsraBalance", priority: 9 };
  if (!/\b(maturity\s*year|expiry\s*year|date|fee|royalty|cost|expense)\b/.test(l) && /\b(rail\s*concession|metro\s*concession|transit\s*concession|ppp\s*concession|concession)\s*(?:(?:remaining\s*)?(?:life|tenor|term|maturity|\(?\s*(?:years?|yrs?|months?|mos\.?)\s*\)?))\b/.test(l)) {
    return { key: "concessionLifeYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(debt|senior\s*debt|rrif|tifia|pab|loan|facility|bond|tranche)\s*(?:remaining\s*)?(?:tenor|term|maturity)\b/.test(l)) {
    return { key: "debtTenorYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date|cost|expense|fee)\b/.test(l) && /\b(rolling[-\s]?stock\s*(?:msa|tsa|maintenance)|tsa|msa|fleet\s*maintenance)\s*(?:(?:agreement|contract)\s*)?(?:term|tenor|life|walt|\(?\s*(?:years?|yrs?|months?|mos\.?)\s*\)?)\b/.test(l)) {
    return { key: "rollingStockMsaYrs", priority: 10 };
  }

  // Physical Rail Corridor, Fleet & Ridership Specs
  if (!/\b(rev(?:enue)?|capex|opex|o&m|maint\w*|overhaul|reserve|msa|tsa|cost|expense|fee|tariff|fare|rate|share|pct|percent|%)\b/.test(l)) {
    if (/\b(route|track|rail|metro|corridor|line)\s*(?:track[-\s]?)?(?:length|km|miles?|track[-\s]?km|route[-\s]?km|route[-\s]?miles?)\b|\b(?:total\s*)?(?:track[-\s]?km|route[-\s]?km|route[-\s]?miles?)\b/.test(l)) {
      return { key: "routeTrackKm", priority: 10 };
    }
    if (/\b(annual\s*passenger[-\s]?km|passenger[-\s]?km|annual\s*pkm|\bpkm\b|passenger[-\s]?miles?)\b/.test(l)) {
      return { key: "annualPassengerKm", priority: 10 };
    }
    if (/\b(annual\s*(?:rail\s*|metro\s*|transit\s*)?(?:ridership|riders?|passengers?|boardings?|passenger\s*trips?)|total\s*ridership)\b/.test(l)) {
      return { key: "annualRidership", priority: 10 };
    }
    if (/\b(?:trainset|train\s*set|rolling[-\s]?stock|electric\s*train|emu)\s*(?:fleet\s*)?(?:count|units?|size|number|sets?|fleet)\b|\b(?:trainset|train\s*set)\s*count\b|\b(?:fleet\s*(?:count|size|units?|sets?)|number\s*of\s*trainsets?|trainsets?)\b/.test(l)) {
      return { key: "trainsetFleetCount", priority: 10 };
    }
  }

  // Revenue Streams
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(total\s*(?:rail|metro|transit|corridor|concession|project)?\s*rev(?:enue)?s?|operating\s*rev(?:enue)?s?|net\s*rev(?:enue)?s?)\b/.test(l) && !/\b(farebox|ticket|availability|unitary|track[-\s]?access|station|tod|retail|ancillary)\b/.test(l)) {
      return { key: "totalRevenue", priority: 10 };
    }
    if (/\b(farebox|ticket|passenger\s*fare|rail\s*fare|ridership)\s*rev(?:enue)?s?\b/.test(l)) {
      return { key: "fareboxTicketRevenue", priority: 10 };
    }
    if (/\b(availability\s*payment|unitary\s*charge|grantor\s*payment|authority\s*subsidy|shadow\s*fare)\s*(?:rev(?:enue)?s?)?\b/.test(l)) {
      return { key: "availabilityPaymentRevenue", priority: 10 };
    }
    if (/\b(track[-\s]?access|infrastructure\s*access|path\s*charge|network\s*access)\s*(?:charge\s*|fee\s*)?rev(?:enue)?s?\b/.test(l)) {
      return { key: "trackAccessRevenue", priority: 10 };
    }
    if (/\b(station\s*(?:retail|commercial|tod)|transit[-\s]?oriented\s*dev\w*|\btod\b|ancillary|advertising|concourse\s*retail)(?:\s*(?:&|and)\s*(?:retail|commercial|tod|ancillary))?\s*rev(?:enue)?s?\b/.test(l)) {
      return { key: "stationTodRetailRevenue", priority: 9 };
    }
  }

  // OpEx & Cash Flow
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(traction\s*power|traction\s*energy|electrification\s*power|overhead\s*catenary\s*power|diesel\s*traction)\s*(?:cost|expense|opex)?\b/.test(l)) {
      return { key: "tractionPowerExpense", priority: 10 };
    }
    if (/\b(signaling|signalling|cbtc|ertms|track\s*(?:&|and)\s*(?:signaling|way)|infrastructure\s*o&m|way\s*(?:&|and)\s*structures?\s*o&m)\s*(?:cost|expense|opex|o&m)?\b/.test(l) && !/\bcapex\b/.test(l)) {
      return { key: "signalingTrackOmExpense", priority: 10 };
    }
    if (/\b(train\s*crew|crew\s*(?:&|and)\s*station|station\s*(?:ops|operations?)|rail\s*operations?|rolling[-\s]?stock\s*o&m|train\s*ops)\s*(?:cost|expense|opex)?\b/.test(l)) {
      return { key: "crewStationOpsExpense", priority: 9 };
    }
    if (/\b(g&a|sg&a|general\s*(?:&|and)\s*admin\w*|corporate\s*overhead|spv\s*admin\w*)\b/.test(l)) {
      return { key: "gaExpense", priority: 8 };
    }
    if (/\b(total\s*(?:operating\s*expenses?|opex|o&m)|operating\s*costs?)\b/.test(l)) {
      return { key: "totalOpex", priority: 10 };
    }
    if (/\b(project\s*ebitda|adjusted\s*ebitda|rail\s*ebitda|concession\s*ebitda|ebitda)\b/.test(l) && !/\b(station|retail|tod|ancillary|segment|sub[-\s]?corridor)\b/.test(l)) {
      return { key: "ebitda", priority: 10 };
    }
    if (/\b(rolling[-\s]?stock\s*(?:overhaul|refurb\w*|lifecycle)|heavy\s*(?:overhaul|maintenance)\s*capex|mid[-\s]?life\s*refurb\w*|lifecycle\s*capex|maintenance\s*capex)\b/.test(l)) {
      return { key: "rollingStockOverhaulCapex", priority: 10 };
    }
    if (/\b(cash\s*tax(?:es)?|income\s*tax(?:es)?\s*paid|corporate\s*tax(?:es)?)\b/.test(l)) {
      return { key: "cashTaxes", priority: 9 };
    }
    if (/\b(cfads|cash\s*flow\s*available\s*for\s*debt\s*service)\b/.test(l)) {
      return { key: "cfads", priority: 10 };
    }
  }

  // CapEx & Debt Stack
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(total\s*(?:project\s*|development\s*|construction\s*)?capex|total\s*project\s*cost|total\s*capital\s*expenditure)\b/.test(l)) {
      return { key: "totalProjectCapex", priority: 10 };
    }
    if (/\b(civil\s*(?:&|and)?\s*tunnel(?:ing|ling)?|tunnel(?:ing|ling)?\s*(?:&|and)?\s*viaduct|guideway|stations?\s*(?:&|and)?\s*civil|civil\s*works)\s*capex\b/.test(l)) {
      return { key: "civilTunnelingCapex", priority: 9 };
    }
    if (/\b(trackwork|(?:track|signaling|signalling|electrification|cbtc|ertms)(?:\s*(?:&|and)\s*(?:track|signaling|signalling|electrification|cbtc|ertms))+|(?:signaling|signalling|electrification|cbtc|ertms)|rail\s*systems?)\s*capex\b/.test(l)) {
      return { key: "trackSignalingCapex", priority: 9 };
    }
    if (/\b(rolling[-\s]?stock|trainset|train\s*fleet|locomotive)\s*(?:fleet\s*)?capex\b/.test(l)) {
      return { key: "rollingStockCapex", priority: 10 };
    }
  }

  if (!RATIO_GUARD_RE.test(l) && /\b(?:annual\s*|total\s*|senior\s*|project\s*)?debt\s*service\b|\bp&i\s*debt\s*service\b/.test(l)) return { key: "annualDebtService", priority: 10 };
  if (!/%|\b(rate|spread|coupon|yield|interest|amort\w*|fee|ebitda|pct|percent|multiple|ratio|repayment|prepayment|drawdown|proceeds|issuance|refinanc\w*|service)\b/.test(l) && !SLASH_RATIO_RE.test(l) && /\b(senior\s*(?:secured\s*)?debt|project\s*debt|rrif\s*(?:loan|debt)|tifia\s*(?:loan|debt)|pab\s*bonds?|private\s*activity\s*bonds?|term\s*loan|total\s*debt|senior\s*notes|rail\s*bonds?|bonds?\s*outstanding)\b(?!\s*service)/.test(l)) {
    return { key: "seniorDebt", priority: 9 };
  }

  return null;
}

function applyRailPppUnitConversion(key: MetricKey, rawVal: number, label: string, unitHint: string, sheetScale: number, alreadyScaled = false): number {
  const lbl = label.toLowerCase();
  const u = unitHint.toLowerCase();
  const ctx = `${lbl} ${u}`;
  const ISO_LIST = "usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd";
  if (MONETARY_KEYS.has(key)) {
    if (alreadyScaled) return rawVal;
    if (new RegExp(`\\b(?:exact|unscaled|actual\\s*(?:${ISO_LIST}|dollars?|euros?|pounds?)|in\\s*(?:exact\\s*)?(?:dollars?|euros?|pounds?|units?)|exact\\s*(?:${ISO_LIST}))\\b`, "i").test(ctx)) {
      return rawVal;
    }
    const explicitScale = detectUnitScaleFromBanner(ctx);
    if (explicitScale !== 1) return rawVal * explicitScale;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*(?:bn|b|billions?)|(?:${ISO_LIST})\\s+(?:bn|b|billions?)|\\b(?:bn|billions?)\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e9;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*(?:mm|mn|m|millions?)|(?:${ISO_LIST})\\s+(?:mm|mn|m|millions?)|\\b(?:mm|mn|millions?)\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e6;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*(?:k|'?000s?|thousands?)|(?:${ISO_LIST})\\s+(?:k|'?000s?|thousands?)|(?<![\\d.,])(?:'000s?|000s)\\b|\\bthousands?\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e3;
    return rawVal * sheetScale;
  }
  if (key === "annualRidership" || key === "annualPassengerKm") {
    let val = rawVal;
    if (!alreadyScaled) {
      if (/\b(?:(?:in\s+)?billions?|bn|b\s*(?:pkm|passenger[-\s]?km|passenger[-\s]?miles?|riders?|passengers?))\b|\(\s*(?:bn|b)\s*\)/i.test(ctx)) val = rawVal * 1e9;
      else if (/\b(?:(?:in\s+)?millions?|m\s*(?:riders?|passengers?|boardings?|trips?|pkm|passenger[-\s]?km|passenger[-\s]?miles?)|mpkm)\b|\(\s*(?:(?:in\s+)?millions?|m\s*(?:riders?|pkm|pax)?|m)\s*\)/i.test(ctx)) val = rawVal * 1e6;
      else if (/\b(?:(?:in\s+)?thousands?|k\s*(?:riders?|passengers?|boardings?|trips?|pkm)|'?000s?)\b|\(\s*(?:k|'?000s?)\s*\)/i.test(ctx)) val = rawVal * 1e3;
    }
    // RT206-10: Convert passenger-miles -> passenger-km when explicitly labeled in miles (and not km)
    if (key === "annualPassengerKm" && /\b(?:passenger[-\s]?miles?|pmi|miles?)\b/i.test(ctx) && !/\b(?:km|pkm|kilomet(?:er|re)s?)\b/i.test(ctx)) {
      val *= 1.609344;
    }
    return val;
  }
  if (key === "routeTrackKm") {
    // RT206-10: Honor explicit unit-cell "mi"/"miles" even when row label says "Route Track-km"!
    const unitIsMiles = /\b(?:miles?|mi\b)\b/i.test(u) && !/\b(?:km|kilomet(?:er|re)s?)\b/i.test(u);
    const ctxIsMiles = /\b(?:route[-\s]?miles?|track[-\s]?miles?|miles?|mi\b)\b/i.test(ctx) && !/\b(?:km|kilomet(?:er|re)s?)\b/i.test(ctx);
    if (unitIsMiles || ctxIsMiles) {
      return rawVal * 1.609344;
    }
    return rawVal;
  }
  if (key === "dsraMonths") {
    if (/\b(?:years?|yrs?)\b/i.test(ctx) && !/\b(?:months?|mos\.?)\b/i.test(ctx)) return rawVal * 12;
    return rawVal;
  }
  if (key === "concessionLifeYrs" || key === "debtTenorYrs" || key === "rollingStockMsaYrs") {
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

function fmtRiders(val: number): string {
  if (Math.abs(val) >= 1e6) return `${(val / 1e6).toFixed(2)}M riders`;
  if (Math.abs(val) >= 1e3) return `${(val / 1e3).toFixed(0)}k riders`;
  return `${Math.round(val).toLocaleString("en-US")} riders`;
}

function recordMetric(
  state: RailPppExtractedState,
  key: MetricKey,
  value: number,
  ref: RailPppCellRef,
  isSummarySheet: boolean,
  priority: number,
): boolean {
  if (!Number.isFinite(value)) return false;
  const existing = state[key];
  if (!existing) {
    state[key] = { value, ref, isSummarySheet, priority };
    return true;
  }
  if ((isSummarySheet && !existing.isSummarySheet) || (isSummarySheet === existing.isSummarySheet && priority > existing.priority)) {
    state[key] = { value, ref, isSummarySheet, priority };
    return true;
  }
  return false;
}

function detectRailType(text: string): RailPppMetrics["railType"] {
  if (/\b(high[-\s]?speed\s*rail|\bhsr\b|brightline|eurostar|\bhs1\b|italo\s*ntv|shinkansen|tgv)\b/i.test(text)) return "HIGH_SPEED_RAIL";
  if (/\b(rolling[-\s]?stock\s*ppp|fleet\s*ppp|thameslink|iepp?|intercity\s*express\s*programme)\b/i.test(text)) return "ROLLING_STOCK_PPP";
  if (/\b(light\s*rail|\blrt\b|purple\s*line|eglinton|tramway|streetcar)\b/i.test(text)) return "LIGHT_RAIL_TRANSIT";
  if (/\b(urban\s*metro|metro\s*ppp|sydney\s*metro|canada\s*line|crossrail|elizabeth\s*line|rem\s*montr[eé]al|gautrain|subway|commuter\s*rail)\b/i.test(text)) return "URBAN_METRO_PPP";
  return "UNKNOWN";
}

function normalizeMultiCcyNumericText(trimmed: string): string {
  let s = trimmed.replace(/(?<![A-Za-z])(?:US|NZ|HK|MX|NT|[ACSR])\$/gi, "$");
  s = s.replace(
    /^([+-]?\s*\(?)\s*(?:NOK|SEK|DKK|AED|PLN|TWD|KRW|INR|ZAR|BRL|MXN|SGD|HKD|NZD|CNY|JPY|CHF|CAD|AUD|USD|EUR|GBP)\s+(?=[+-]?\(?\d)/i,
    "$1",
  );
  s = s.replace(/^([+-]?\s*\(?)\s*(?:zł|kr\.?|CN¥|RMB|₹|₩)\s*(?=[+-]?\(?\d)/i, "$1");
  s = s.replace(/\s*(?:kr\.?|zł)\s*(\)?)$/i, "$1");
  s = s.replace(/^-\s*[$€£¥₹₩]?\s*\(\s*[$€£¥₹₩]?\s*([^()]+)\s*\)$/, "-$1");
  return s.trim();
}

function getNumericCellValue(cell: XlsxCellModel): { value: number; alreadyScaled: boolean; rawStr?: string } | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return { value: v, alreadyScaled: false };
  if (typeof v === "string") {
    const trimmed = cleanText(v);
    if (!trimmed || /^#/.test(trimmed)) return null;
    // RT206-10: Also parse scaled physical quantities with trailing unit nouns like "35M riders", "2.1B pkm", "48 trainsets"
    const strippedPhys = trimmed.replace(/\s+(?:riders?|passengers?|boardings?|trips?|pkm|km|miles?|trainsets?|trains?|sets?)$/i, "").trim();
    const p =
      parseFinancialNumber(trimmed) ??
      parseFinancialNumber(normalizeMultiCcyNumericText(trimmed)) ??
      (strippedPhys !== trimmed ? parseFinancialNumber(strippedPhys) : null);
    if (p !== null) {
      const n = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(n)) return { value: n, alreadyScaled: p.scaleMultiplier > 1n, rawStr: trimmed };
    }
  }
  return null;
}

function extractFromXlsx(wb: XlsxWorkbookModel, opts: RailPppAuditOptions): RailPppExtractedState {
  const state: RailPppExtractedState = {
    authorities: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    railEvidenceScore: 0,
  };

  let fullBannerText = "";
  const authByKey = new Map<string, { idx: number; isSummary: boolean }>();

  // RT206-03: Buffer each schedule table's own rows, normalize unformatted decimal shares on that table's slice FIRST, and THEN upsert into state.authorities (Summary wins over Detail)!
  const flushBufferedSchedule = (
    sheet: XlsxWorkbookModel["sheets"][number],
    buffered: RailPppAuthorityRow[],
    isSummarySheet: boolean,
  ) => {
    if (buffered.length === 0) return;
    const unformattedShares = buffered.filter((a) => {
      if (a.sharePct === undefined || !a.shareRef || a.shareRef.sheet !== sheet.name) return false;
      const cell = sheet.cells.get(a.shareRef.address);
      if (!cell) return false;
      if (isTrueExcelPercentFmt(cell.numFmt)) return false;
      const rawV = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      if (typeof rawV === "string" && /%/.test(rawV)) return false;
      return true;
    });
    if (unformattedShares.length > 0) {
      const posSum = unformattedShares.reduce((s, a) => s + Math.max(0, a.sharePct!), 0);
      const maxAbs = Math.max(...unformattedShares.map((a) => Math.abs(a.sharePct!)));
      if (posSum > 0 && posSum <= 1.5 && maxAbs <= 1.5) {
        for (const a of unformattedShares) a.sharePct = a.sharePct! * 100;
      }
    }
    for (const authRowObj of buffered) {
      const authKey = authRowObj.authority.toLowerCase();
      const existingAuth = authByKey.get(authKey);
      if (!existingAuth) {
        authByKey.set(authKey, { idx: state.authorities.length, isSummary: isSummarySheet });
        state.authorities.push(authRowObj);
      } else if (isSummarySheet && !existingAuth.isSummary) {
        state.authorities[existingAuth.idx] = authRowObj;
        existingAuth.isSummary = true;
      }
    }
  };

  for (const sheet of wb.sheets) {
    if (UNRELATED_SHEET_RE.test(sheet.name) && !SUMMARY_SHEET_RE.test(sheet.name)) continue;
    const isSummarySheet = SUMMARY_SHEET_RE.test(sheet.name);

    const rowsMap = new Map<number, XlsxCellModel[]>();
    for (const cell of sheet.cells.values()) {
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
          state.formulaErrorRefs.push({ sheet: sheet.name, address: cell.address, label: `Formula Error (${String(effVal ?? "ERR")})` });
        }
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        state.staleCacheCount++;
        if (state.staleCacheRefs.length < 10) {
          state.staleCacheRefs.push({ sheet: sheet.name, address: cell.address, label: "Stale Cached Formula" });
        }
      }
    }

    const sortedRows = [...rowsMap.keys()].sort((a, b) => a - b);
    let sheetBanner = `${sheet.name} `;
    let titleBanner = `${sheet.name} `;
    for (const r of sortedRows.slice(0, 6)) {
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      for (const c of cells) {
        const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
        if (typeof v === "string") {
          const ct = cleanText(v);
          sheetBanner += `${ct} `;
          if (r <= 2) titleBanner += `${ct} `;
        }
      }
    }
    fullBannerText += `${sheetBanner} `;
    if (RAIL_EVIDENCE_RE.test(sheetBanner)) state.railEvidenceScore += 2;
    if (NON_RAIL_DOMAIN_RE.test(sheetBanner)) state.nonRailDomainPenalty = true;
    if (NON_RAIL_DOMAIN_RE.test(titleBanner) && !/\b(high[-\s]?speed\s*rail|\bhsr\b|urban\s*metro|metro\s*ppp|light\s*rail|commuter\s*rail|rail\s*concession|rail\s*ppp|rolling\s*stock)\b/i.test(titleBanner)) {
      state.nonRailBannerPenalty = true;
    }

    const sheetScale = detectUnitScaleFromBanner(sheetBanner);
    if (!state.currencyExplicit && !state.currencyLocked) {
      const detCcy = detectCurrency(sheetBanner, fullBannerText);
      if (detCcy) {
        state.currency = detCcy;
        if (isSummarySheet) state.currencyLocked = true;
      }
    }
    const periodMatch = sheetBanner.match(/\b((?:FY|CY|Q[1-4]|LTM|TTM)\s*20\d{2}[AE]?|20\d{2}[AE]?)\b/i);
    if (periodMatch && (isSummarySheet || state.periodLabel === "Current Period")) {
      state.periodLabel = periodMatch[1]!.toUpperCase();
    }

    const colHeaders = new Map<number, string>();
    let activeSchedule: {
      nameCol: number;
      ratingCol?: number;
      riderCol?: number;
      revCol?: number;
      shareCol?: number;
      revHeaderScale: number;
      riderHeaderScale: number;
      rows: RailPppAuthorityRow[];
    } | null = null;

    const negSeen = new Set<string>();
    const pushNegUnique = (label: string, value: number, ref: RailPppCellRef) => {
      const k = `${ref.sheet}!${ref.address}`;
      if (negSeen.has(k)) return;
      negSeen.add(k);
      state.negativeFindings.push({ label, value, ref });
    };

    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      if (cells.length === 0) continue;

      const textCells = cells
        .map((c) => {
          const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
          return typeof v === "string" ? { cell: c, text: cleanText(v) } : null;
        })
        .filter((x): x is { cell: XlsxCellModel; text: string } => Boolean(x && x.text));

      const numCells = cells
        .map((c) => {
          const num = getNumericCellValue(c);
          return num ? { cell: c, ...num } : null;
        })
        .filter((x): x is { cell: XlsxCellModel; value: number; alreadyScaled: boolean; rawStr?: string } => Boolean(x));

      const rowText = textCells.map((t) => t.text).join(" ");
      if (RAIL_EVIDENCE_RE.test(rowText) && (numCells.length > 0 || r <= 4)) state.railEvidenceScore += 1;
      if (NON_RAIL_DOMAIN_RE.test(rowText)) state.nonRailDomainPenalty = true;

      if (!state.currencyExplicit && !state.currencyLocked) {
        for (const c of cells) {
          const fmtCcy = detectCurrency(c.numFmt ?? "", sheetBanner);
          if (fmtCcy) { state.currency = fmtCcy; if (isSummarySheet) state.currencyLocked = true; break; }
          const rawV = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
          if (typeof rawV === "string") {
            const valCcy = detectCurrency(rawV, sheetBanner);
            if (valCcy) { state.currency = valCcy; if (isSummarySheet) state.currencyLocked = true; break; }
          }
        }
      }

      if (numCells.length === 0 && textCells.length >= 2) {
        const periodCols = textCells.filter((t) => /\b(fy|cy|q[1-4]|ltm|ttm|20\d{2}|base\s*case|actual|projected|forecast)\b/i.test(t.text));
        if (periodCols.length >= 1) {
          for (const tc of textCells) colHeaders.set(tc.cell.col, tc.text);
        }
      }

      // Detect Granting Transit Authority Schedule Header
      if (textCells.length >= 2 && numCells.length === 0) {
        const nameHdr = textCells.find((t) => SCHEDULE_HEADER_AUTHORITY_RE.test(t.text));
        const ratingHdr = textCells.find((t) => t !== nameHdr && SCHEDULE_HEADER_RATING_RE.test(t.text));
        const riderHdr = textCells.find((t) => t !== nameHdr && t !== ratingHdr && SCHEDULE_HEADER_RIDER_RE.test(t.text));
        const revHdr = textCells.find((t) => t !== nameHdr && t !== ratingHdr && t !== riderHdr && SCHEDULE_HEADER_REV_RE.test(t.text));
        const shareHdr = textCells.find((t) => t !== nameHdr && t !== ratingHdr && t !== riderHdr && t !== revHdr && SCHEDULE_HEADER_SHARE_RE.test(t.text));
        if (nameHdr && (ratingHdr || shareHdr || revHdr || riderHdr)) {
          if (activeSchedule) flushBufferedSchedule(sheet, activeSchedule.rows, isSummarySheet);
          const revScale = revHdr ? detectUnitScaleFromBanner(revHdr.text) : 1;
          const riderScale = riderHdr && /\b(m\b|millions?)\b|\(\s*m\s*\)/i.test(riderHdr.text)
            ? 1e6
            : riderHdr && /\b(k\b|thousands?)\b|\(\s*k\s*\)/i.test(riderHdr.text)
              ? 1e3
              : 1;
          activeSchedule = {
            nameCol: nameHdr.cell.col,
            ratingCol: ratingHdr?.cell.col,
            riderCol: riderHdr?.cell.col,
            revCol: revHdr?.cell.col,
            shareCol: shareHdr?.cell.col,
            revHeaderScale: revScale > 1 ? revScale : sheetScale,
            riderHeaderScale: riderScale,
            rows: [],
          };
          continue;
        }
      }

      // Parse Granting Transit Authority Schedule Row
      if (activeSchedule) {
        const nameCell = cells.find((c) => c.col === activeSchedule!.nameCol);
        const rawName = nameCell ? cleanText(String(nameCell.evaluatedValue ?? nameCell.cachedValue ?? "")) : "";
        const ratingCell = activeSchedule.ratingCol ? cells.find((c) => c.col === activeSchedule!.ratingCol) : undefined;
        const ratingRawVal = ratingCell ? (ratingCell.evaluatedValue !== undefined ? ratingCell.evaluatedValue : ratingCell.cachedValue) : undefined;
        const ratingText = typeof ratingRawVal === "string" ? cleanText(ratingRawVal) : undefined;
        const hasValidRatingCell = Boolean(ratingText && classifyRatingIG(ratingText).normalized !== undefined);
        // RT206-09: Close unclosed activeSchedule on BOTH normal AND guarded KPI labels (e.g. Min DSCR, Senior Debt Repayment, Station Retail EBITDA)!
        const isGuardedKpiLabel = /\b(?:(?:min(?:imum)?|max(?:imum)?|lock[-\s]?up|default|covenant|target)\s*(?:dscr|llcr|plcr|ltc|ebitda|otp)|senior\s*debt\s*(?:repayment|amort\w*)|(?:station|retail|tod)\s*ebitda)\b/i.test(rawName);
        if (rawName && !hasValidRatingCell && (classifyMetricLabel(rawName) !== null || isGuardedKpiLabel)) {
          flushBufferedSchedule(sheet, activeSchedule.rows, isSummarySheet);
          activeSchedule = null;
        } else if (!rawName || /^(?:grand\s*total|total|subtotal|sum|weighted\s*avg|average|portfolio|all\s*(?:authorities|corridors|grantors))\b/i.test(rawName)) {
          if (/^(?:grand\s*total|total|subtotal|sum)\b/i.test(rawName)) {
            flushBufferedSchedule(sheet, activeSchedule.rows, isSummarySheet);
            activeSchedule = null;
          }
          continue;
        } else {
          const riderCell = activeSchedule.riderCol ? cells.find((c) => c.col === activeSchedule!.riderCol) : undefined;
          const revCell = activeSchedule.revCol ? cells.find((c) => c.col === activeSchedule!.revCol) : undefined;
          const shareCell = activeSchedule.shareCol ? cells.find((c) => c.col === activeSchedule!.shareCol) : undefined;
          const riderNum = riderCell ? getNumericCellValue(riderCell) : null;
          const revNum = revCell ? getNumericCellValue(revCell) : null;
          const shareNum = shareCell ? getNumericCellValue(shareCell) : null;
          const ratingInfo = ratingText ? classifyRatingIG(ratingText) : extractParentheticalRatingFromName(rawName);

          if (riderNum || revNum || shareNum || ratingInfo.normalized) {
            const refs: RailPppCellRef[] = [];
            if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: rawName });
            let riderVal: number | undefined;
            let ridershipRef: RailPppCellRef | undefined;
            if (riderNum && riderCell) {
              riderVal = riderNum.alreadyScaled ? riderNum.value : riderNum.value * activeSchedule.riderHeaderScale;
              ridershipRef = { sheet: sheet.name, address: riderCell.address, label: `${rawName} Ridership` };
              refs.push(ridershipRef);
              if (riderVal < 0) pushNegUnique(`${rawName} Ridership`, riderVal, ridershipRef);
            }
            let revVal: number | undefined;
            let revRef: RailPppCellRef | undefined;
            if (revNum && revCell) {
              revVal = revNum.alreadyScaled ? revNum.value : revNum.value * activeSchedule.revHeaderScale;
              revRef = { sheet: sheet.name, address: revCell.address, label: `${rawName} Revenue` };
              refs.push(revRef);
              if (revVal < 0) pushNegUnique(`${rawName} Revenue`, revVal, revRef);
            }
            let shareVal: number | undefined;
            let shareRef: RailPppCellRef | undefined;
            if (shareNum && shareCell) {
              shareVal = isTrueExcelPercentFmt(shareCell.numFmt)
                ? shareNum.value * 100
                : shareNum.rawStr && /%/.test(shareNum.rawStr)
                  ? shareNum.value
                  : shareNum.value;
              shareRef = { sheet: sheet.name, address: shareCell.address, label: `${rawName} Share` };
              refs.push(shareRef);
              if (shareVal < 0) pushNegUnique(`${rawName} Share`, shareVal, shareRef);
            }
            activeSchedule.rows.push({
              authority: rawName,
              authorityGroup: normalizeAuthorityGroup(rawName),
              creditRating: ratingInfo.normalized,
              isInvestmentGrade: ratingInfo.isIG,
              annualRidership: riderVal,
              annualRevenue: revVal,
              sharePct: shareVal,
              refs,
              ridershipRef,
              revenueRef: revRef,
              shareRef,
            });
            continue;
          }
        }
      }

      // Standard KPI row extraction
      if (textCells.length === 0 || numCells.length === 0) continue;
      const labelCell = textCells[0]!;
      const labelText = labelCell.text;
      if (labelText.length > 140) continue;

      const unitCell = textCells.find((t) => t.cell.col > labelCell.cell.col && t.text.length <= 24 && /^(?:[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|sek|nok|dkk|%|x|yrs?|years?|mos?\.?|months?|km|miles?|pkm|m|k|mm|mn|bn|\/rider)/i.test(t.text));
      const unitHint = unitCell?.text ?? "";

      const classified = classifyMetricLabel(labelText, unitHint);
      if (!classified) continue;

      const rightNums = numCells.filter((n) => n.cell.col > labelCell.cell.col);
      if (rightNums.length === 0) continue;
      const chosen = rightNums[rightNums.length - 1]!;
      const chosenCell = chosen.cell;
      const colHdr = colHeaders.get(chosenCell.col) ?? "";

      let finalVal = chosen.value;
      if (PCT_KEYS.has(classified.key)) {
        const np = normalizePctValue(finalVal, chosenCell.numFmt, chosen.rawStr, SMALL_PCT_KEYS.has(classified.key));
        finalVal = np.val;
        if (np.autoScaledSmall) {
          state.warnings.push(`Auto-scaled unformatted decimal '${labelText}' (${chosen.value}) to ${finalVal.toFixed(2)}% — format cell as percentage to remove ambiguity.`);
        }
      } else {
        const cellBanner = `${labelText} ${unitHint} ${colHdr}`;
        const cellScale = detectUnitScaleFromBanner(cellBanner);
        finalVal = applyRailPppUnitConversion(
          classified.key,
          finalVal,
          labelText,
          `${unitHint} ${colHdr}`,
          cellScale > 1 ? cellScale : sheetScale,
          chosen.alreadyScaled,
        );
      }

      const ref: RailPppCellRef = { sheet: sheet.name, address: chosenCell.address, label: labelText };
      if (!SIGNED_ALLOWED_KEYS.has(classified.key) && finalVal < 0) pushNegUnique(labelText, finalVal, ref);
      if (classified.key === "availabilityPaymentRevenue" && /\b(availability\s*payment|unitary\s*charge)\b/i.test(labelText)) {
        state.availabilityExplicit = true;
      }
      const recorded = recordMetric(state, classified.key, finalVal, ref, isSummarySheet, classified.priority);
      if (recorded && classified.key === "avgFarePerRider") {
        const ll = labelText.toLowerCase();
        state.avgFareScope = /\b(farebox|ticket|passenger\s*fare)\b/.test(ll)
          ? "farebox"
          : /\b(total|all[-\s]?in|blended|corridor)\b/.test(ll)
            ? "total"
            : "ambiguous";
      }
    }

    if (activeSchedule) flushBufferedSchedule(sheet, activeSchedule.rows, isSummarySheet);
  }

  state.railType = detectRailType(fullBannerText);
  return state;
}

function extractFromPdf(pdf: PdfExtractionResult, opts: RailPppAuditOptions): RailPppExtractedState {
  const state: RailPppExtractedState = {
    authorities: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    railEvidenceScore: 0,
  };

  let fullBannerText = `${pdf.fileName} `;
  const pdfNegSeen = new Set<string>();
  const pushPdfNegUnique = (label: string, value: number, ref: RailPppCellRef) => {
    const k = `${ref.sheet}!${ref.address}`;
    if (pdfNegSeen.has(k)) return;
    pdfNegSeen.add(k);
    state.negativeFindings.push({ label, value, ref });
  };

  for (const tbl of pdf.tables ?? []) {
    const tBanner = `${tbl.title ?? ""} ${(tbl.headers ?? []).join(" ")}`;
    fullBannerText += `${tBanner} `;
    if (RAIL_EVIDENCE_RE.test(tBanner)) state.railEvidenceScore += 2;
    if (NON_RAIL_DOMAIN_RE.test(tBanner)) state.nonRailDomainPenalty = true;
    if (NON_RAIL_DOMAIN_RE.test(tbl.title ?? "") && !/\b(high[-\s]?speed\s*rail|\bhsr\b|urban\s*metro|metro\s*ppp|light\s*rail|commuter\s*rail|rail\s*concession|rail\s*ppp|rolling\s*stock)\b/i.test(tbl.title ?? "")) {
      state.nonRailBannerPenalty = true;
    }

    const rawBs = Number(tbl.bannerScale ?? 1n);
    const tblScale = rawBs > 1 ? rawBs : detectUnitScaleFromBanner(tBanner);
    if (!state.currencyExplicit && !state.currencyLocked) {
      const det = detectCurrency(tBanner, fullBannerText);
      if (det) { state.currency = det; state.currencyLocked = true; }
    }
    const pm = tBanner.match(/\b((?:FY|CY|Q[1-4]|LTM|TTM)\s*20\d{2}[AE]?|20\d{2}[AE]?)\b/i);
    if (pm && state.periodLabel === "Current Period") state.periodLabel = pm[1]!.toUpperCase();

    const hdrs = tbl.headers ?? [];
    const isAuthTable =
      hdrs.some((h) => SCHEDULE_HEADER_AUTHORITY_RE.test(h)) &&
      hdrs.some((h) => SCHEDULE_HEADER_SHARE_RE.test(h) || SCHEDULE_HEADER_REV_RE.test(h) || SCHEDULE_HEADER_RIDER_RE.test(h) || SCHEDULE_HEADER_RATING_RE.test(h));

    const tblStartIdx = state.authorities.length;

    if (isAuthTable) {
      const shareColIdx = hdrs.findIndex((h) => SCHEDULE_HEADER_SHARE_RE.test(h));
      const revColIdx = hdrs.findIndex((h) => SCHEDULE_HEADER_REV_RE.test(h));
      const riderColIdx = hdrs.findIndex((h) => SCHEDULE_HEADER_RIDER_RE.test(h));
      const revColScale = revColIdx >= 0 ? detectUnitScaleFromBanner(hdrs[revColIdx]!) : 1;
      const effRevScale = revColScale > 1 ? revColScale : tblScale;
      const riderColScale = riderColIdx >= 0 && /\b(m\b|millions?)\b|\(\s*m\s*\)/i.test(hdrs[riderColIdx]!)
        ? 1e6
        : riderColIdx >= 0 && /\b(k\b|thousands?)\b|\(\s*k\s*\)/i.test(hdrs[riderColIdx]!)
          ? 1e3
          : 1;

      for (const row of tbl.rows ?? []) {
        const name = cleanText(row.label ?? "");
        if (!name || /^(?:grand\s*total|total|subtotal|sum|weighted\s*avg|average)\b/i.test(name)) continue;
        const ratingInfo = extractParentheticalRatingFromName(name);
        let shareVal: number | undefined;
        let shareRawPct = false;
        let revVal: number | undefined;
        let riderVal: number | undefined;
        const refs: RailPppCellRef[] = [];
        let shareRef: RailPppCellRef | undefined;
        let revRef: RailPppCellRef | undefined;
        let ridershipRef: RailPppCellRef | undefined;

        for (const c of row.cells ?? []) {
          const v = Number(c.parsed.valueMicro) / 1_000_000;
          if (!Number.isFinite(v)) continue;
          const ref: RailPppCellRef = { sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}C${c.colIndex + 1}`, label: `${name} ${c.colHeader ?? ""}`.trim() };
          if (c.colIndex === shareColIdx || (shareColIdx < 0 && SCHEDULE_HEADER_SHARE_RE.test(c.colHeader ?? ""))) {
            shareVal = v;
            shareRawPct = /%/.test(c.rawText);
            shareRef = ref;
            refs.push(ref);
            if (v < 0) pushPdfNegUnique(`${name} Share`, v, ref);
          } else if (c.colIndex === revColIdx || (revColIdx < 0 && SCHEDULE_HEADER_REV_RE.test(c.colHeader ?? ""))) {
            revVal = c.parsed.scaleMultiplier > 1n ? v : v * effRevScale;
            revRef = ref;
            refs.push(ref);
            if (revVal < 0) pushPdfNegUnique(`${name} Revenue`, revVal, ref);
          } else if (c.colIndex === riderColIdx || (riderColIdx < 0 && SCHEDULE_HEADER_RIDER_RE.test(c.colHeader ?? ""))) {
            riderVal = c.parsed.scaleMultiplier > 1n ? v : v * riderColScale;
            ridershipRef = ref;
            refs.push(ref);
            if (riderVal < 0) pushPdfNegUnique(`${name} Ridership`, riderVal, ref);
          }
        }
        if (shareVal !== undefined || revVal !== undefined || riderVal !== undefined || ratingInfo.normalized) {
          const rowObj: RailPppAuthorityRow & { _rawPct?: boolean } = {
            authority: name,
            authorityGroup: normalizeAuthorityGroup(name),
            creditRating: ratingInfo.normalized,
            isInvestmentGrade: ratingInfo.isIG,
            annualRidership: riderVal,
            annualRevenue: revVal,
            sharePct: shareVal,
            refs,
            ridershipRef,
            revenueRef: revRef,
            shareRef,
            _rawPct: shareRawPct,
          };
          state.authorities.push(rowObj);
        }
      }

      const tblAuths = state.authorities.slice(tblStartIdx) as Array<RailPppAuthorityRow & { _rawPct?: boolean }>;
      const unfmt = tblAuths.filter((a) => a.sharePct !== undefined && !a._rawPct);
      if (unfmt.length > 0) {
        const posSum = unfmt.reduce((s, a) => s + Math.max(0, a.sharePct!), 0);
        const maxAbs = Math.max(...unfmt.map((a) => Math.abs(a.sharePct!)));
        if (posSum > 0 && posSum <= 1.5 && maxAbs <= 1.5) {
          for (const a of unfmt) a.sharePct = a.sharePct! * 100;
        }
      }
      for (const a of tblAuths) delete a._rawPct;
      continue;
    }

    for (const row of tbl.rows ?? []) {
      const lbl = cleanText(row.label ?? "");
      if (!lbl) continue;
      if (RAIL_EVIDENCE_RE.test(lbl)) state.railEvidenceScore += 1;
      if (NON_RAIL_DOMAIN_RE.test(lbl)) state.nonRailDomainPenalty = true;
      const classified = classifyMetricLabel(lbl);
      if (!classified) continue;
      const validCells = (row.cells ?? []).filter((c) => Number.isFinite(Number(c.parsed.valueMicro) / 1_000_000));
      if (validCells.length === 0) continue;
      const cell = validCells.reduce((best, cur) => (cur.colIndex >= best.colIndex ? cur : best), validCells[0]!);
      if (!state.currencyExplicit && !state.currencyLocked) {
        const det = detectCurrency(cell.rawText, tBanner) ?? detectCurrency(cell.colHeader ?? "", tBanner);
        if (det) { state.currency = det; state.currencyLocked = true; }
      }
      const rawVal = Number(cell.parsed.valueMicro) / 1_000_000;
      let finalVal = rawVal;
      if (PCT_KEYS.has(classified.key)) {
        const np = normalizePctValue(rawVal, undefined, cell.rawText, SMALL_PCT_KEYS.has(classified.key));
        finalVal = np.val;
        if (np.autoScaledSmall) {
          state.warnings.push(`Auto-scaled unformatted decimal '${lbl}' (${rawVal}) to ${finalVal.toFixed(2)}%.`);
        }
      } else {
        const hdrScale = detectUnitScaleFromBanner(cell.colHeader ?? "");
        finalVal = applyRailPppUnitConversion(
          classified.key,
          rawVal,
          lbl,
          cell.colHeader ?? "",
          hdrScale > 1 ? hdrScale : tblScale,
          cell.parsed.scaleMultiplier > 1n,
        );
      }
      const ref: RailPppCellRef = { sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}C${cell.colIndex + 1}`, label: lbl };
      if (!SIGNED_ALLOWED_KEYS.has(classified.key) && finalVal < 0) pushPdfNegUnique(lbl, finalVal, ref);
      if (classified.key === "availabilityPaymentRevenue" && /\b(availability\s*payment|unitary\s*charge)\b/i.test(lbl)) {
        state.availabilityExplicit = true;
      }
      const recorded = recordMetric(state, classified.key, finalVal, ref, true, classified.priority);
      if (recorded && classified.key === "avgFarePerRider") {
        const ll = lbl.toLowerCase();
        state.avgFareScope = /\b(farebox|ticket|passenger\s*fare)\b/.test(ll)
          ? "farebox"
          : /\b(total|all[-\s]?in|blended|corridor)\b/.test(ll)
            ? "total"
            : "ambiguous";
      }
    }
  }

  for (const nc of pdf.narrativeClaims ?? []) {
    const txt = nc.contextSnippet ?? "";
    fullBannerText += `${txt} `;
    if (RAIL_EVIDENCE_RE.test(txt)) state.railEvidenceScore += 1;
    if (NON_RAIL_DOMAIN_RE.test(txt)) state.nonRailDomainPenalty = true;
  }

  state.railType = detectRailType(fullBannerText);
  return state;
}

function evaluateRailPppState(
  state: RailPppExtractedState,
  sourceName: string,
  sourceType: "xlsx" | "pdf",
  opts: RailPppAuditOptions = {},
): RailPppAuditReport {
  const materiality = Math.max(0, opts.materiality ?? 1000);
  const minOtp = opts.minOtpPct ?? 94.0;
  const failOtp = Math.min(85.0, minOtp);
  const maxDed = opts.maxDeductionPct ?? 2.5;
  const failDed = Math.max(6.0, maxDed);
  const minEbitdaMargin = opts.minEbitdaMarginPct ?? 45.0;
  const failEbitdaMargin = Math.min(25.0, minEbitdaMargin);
  const maxLtc = opts.maxLtcPct ?? 68.0;
  const failLtc = Math.max(78.0, maxLtc);
  const minDscr = opts.minDscr ?? 1.30;
  const failDscr = Math.min(1.15, minDscr);
  const minLlcr = opts.minLlcr ?? 1.40;
  const failLlcr = Math.min(1.20, minLlcr);
  const minDsraMos = opts.minDsraMonths ?? 6.0;
  const failDsraMos = Math.min(3.0, minDsraMos);
  const minTail = opts.minConcessionTailYrs ?? 7.0;
  const minMsa = opts.minMsaTermYrs ?? 10.0;
  const failMsa = Math.min(4.0, minMsa);
  const minIgAuth = opts.minIgAuthorityPct ?? 75.0;
  const failIgAuth = Math.min(45.0, minIgAuth);
  const maxSingleAuth = opts.maxSingleAuthorityPct ?? 65.0;
  const failSingleAuth = Math.max(85.0, maxSingleAuth);

  const ccy = state.currency;
  const checks: RailPppCheck[] = [];
  const warnings: string[] = [...state.warnings];

  const v = (k: MetricKey): number | undefined => state[k]?.value;
  const refOf = (...keys: MetricKey[]): RailPppCellRef[] => {
    const out: RailPppCellRef[] = [];
    const seen = new Set<string>();
    for (const k of keys) {
      const m = state[k];
      if (!m) continue;
      const id = `${m.ref.sheet}!${m.ref.address}`;
      if (!seen.has(id)) {
        seen.add(id);
        out.push(m.ref);
      }
    }
    return out;
  };

  const routeKmVal = v("routeTrackKm");
  const riderVal = v("annualRidership");
  const pkmVal = v("annualPassengerKm");
  const fleetVal = v("trainsetFleetCount");
  const otpVal = v("onTimePerformancePct");
  const dedVal = v("availabilityDeductionPct");
  const totalRevVal = v("totalRevenue");
  const fareboxRevVal = v("fareboxTicketRevenue");
  const fareboxRecVal =
    v("fareboxRecoveryPct") ??
    (fareboxRevVal !== undefined && v("totalOpex") !== undefined && v("totalOpex")! > 0
      ? (fareboxRevVal / v("totalOpex")!) * 100
      : undefined);

  const ebitdaVal =
    v("ebitda") ?? (totalRevVal !== undefined && v("totalOpex") !== undefined ? totalRevVal - v("totalOpex")! : undefined);
  const ebitdaMarginVal =
    v("ebitdaMarginPct") ?? (ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0 ? (ebitdaVal / totalRevVal) * 100 : undefined);
  const cfadsVal =
    v("cfads") ??
    (ebitdaVal !== undefined && (v("rollingStockOverhaulCapex") !== undefined || v("cashTaxes") !== undefined)
      ? ebitdaVal - (v("rollingStockOverhaulCapex") ?? 0) - (v("cashTaxes") ?? 0)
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

  // Authority schedule aggregation
  let igAuthShareVal = v("igAuthoritySharePct");
  let maxAuthShareVal = v("maxAuthoritySharePct");
  let derivedIgShareVal: number | undefined;
  let derivedTopShareVal: number | undefined;
  let maxAuthName = "";
  let authShareSum: number | undefined;
  let hasNegAuthShare = false;

  if (state.authorities.length > 0) {
    const revTotal = state.authorities.reduce((s, a) => s + Math.max(0, a.annualRevenue ?? 0), 0);
    const riderTotal = state.authorities.reduce((s, a) => s + Math.max(0, a.annualRidership ?? 0), 0);
    const hasExplicitShares = state.authorities.some((a) => a.sharePct !== undefined);
    const rawExplicitSum = state.authorities.reduce((s, a) => s + (a.sharePct ?? 0), 0);
    if (hasExplicitShares) authShareSum = rawExplicitSum;
    hasNegAuthShare = state.authorities.some((a) => a.sharePct !== undefined && a.sharePct < 0);

    let igSum = 0;
    let ratedWeightSum = 0;
    const groupTotals = new Map<string, { display: string; share: number }>();

    for (const a of state.authorities) {
      let w = 0;
      if (hasExplicitShares && a.sharePct !== undefined) {
        w = Math.max(0, a.sharePct);
      } else if (revTotal > 0 && a.annualRevenue !== undefined) {
        w = (Math.max(0, a.annualRevenue) / revTotal) * 100;
      } else if (riderTotal > 0 && a.annualRidership !== undefined) {
        w = (Math.max(0, a.annualRidership) / riderTotal) * 100;
      } else {
        w = 100 / state.authorities.length;
      }
      if (a.isInvestmentGrade !== undefined) {
        ratedWeightSum += w;
        if (a.isInvestmentGrade) igSum += w;
      }
      const prev = groupTotals.get(a.authorityGroup);
      if (prev) prev.share += w;
      else groupTotals.set(a.authorityGroup, { display: a.authority, share: w });
    }

    if (ratedWeightSum > 0) {
      const clampedIg = Math.min(100, igSum);
      derivedIgShareVal = clampedIg;
      if (igAuthShareVal === undefined) igAuthShareVal = clampedIg;
    }
    let topShare = -1;
    let topDisplay = "";
    for (const g of groupTotals.values()) {
      if (g.share > topShare) {
        topShare = g.share;
        topDisplay = g.display;
      }
    }
    if (topShare >= 0) {
      const clampedTop = Math.min(100, topShare);
      derivedTopShareVal = clampedTop;
      if (maxAuthShareVal === undefined) maxAuthShareVal = clampedTop;
      maxAuthName = topDisplay;
    }
  }

  const coreMetricCount = [
    routeKmVal, riderVal, pkmVal, fleetVal, otpVal, dedVal,
    totalRevVal, v("totalOpex"), ebitdaVal, cfadsVal, v("totalProjectCapex"),
    v("seniorDebt"), dscrVal, v("llcr"), dsraMonthsVal, v("concessionLifeYrs"),
  ].filter((x) => x !== undefined).length;

  const railSpecificCount = [
    routeKmVal !== undefined && routeKmVal > 0 ? 1 : undefined,
    riderVal !== undefined && riderVal > 0 ? 1 : undefined,
    pkmVal !== undefined && pkmVal > 0 ? 1 : undefined,
    fleetVal !== undefined && fleetVal > 0 ? 1 : undefined,
    otpVal,
    dedVal,
    fareboxRevVal,
    v("trackAccessRevenue"),
    v("tractionPowerExpense"),
    v("signalingTrackOmExpense"),
    v("rollingStockCapex"),
    v("rollingStockOverhaulCapex"),
    v("trackSignalingCapex"),
  ].filter((x) => x !== undefined).length;

  // RT206-06: Require rail-exclusive operations (NOT generic farebox/ridership alone!) when a non-rail domain banner (Airport/BRT/Railcar Lease ABS) is present!
  const hasExplicitRailOps =
    v("trackAccessRevenue") !== undefined ||
    v("tractionPowerExpense") !== undefined ||
    v("signalingTrackOmExpense") !== undefined ||
    v("rollingStockCapex") !== undefined ||
    v("trackSignalingCapex") !== undefined ||
    fleetVal !== undefined;

  const isInsufficient =
    coreMetricCount < 3 ||
    (state.nonRailBannerPenalty && !hasExplicitRailOps) ||
    (state.nonRailDomainPenalty && (state.railEvidenceScore < 3 || railSpecificCount < 2 || !hasExplicitRailOps)) ||
    (state.railEvidenceScore === 0 && railSpecificCount < 2);

  // 1. HSR-01: Rail Corridor Physics, Fleet Reliability, OTP & Availability Deductions
  if (routeKmVal !== undefined || riderVal !== undefined || pkmVal !== undefined || fleetVal !== undefined || otpVal !== undefined || dedVal !== undefined) {
    let status: RailPppCheckStatus = "PASS";
    const notes: string[] = [];

    if (routeKmVal !== undefined) {
      if (routeKmVal <= 0) { status = "FAIL"; notes.push(`Route ${routeKmVal} km (<= 0)`); }
      else notes.push(`${routeKmVal.toFixed(1)} route-km`);
    }
    if (fleetVal !== undefined) {
      if (fleetVal <= 0) { status = "FAIL"; notes.push(`Fleet ${fleetVal} trainsets (<= 0)`); }
      else notes.push(`${Math.round(fleetVal)} trainsets`);
    }
    if (riderVal !== undefined) {
      if (riderVal <= 0) { status = "FAIL"; notes.push(`Ridership ${riderVal} (<= 0)`); }
      else notes.push(`Ridership ${fmtRiders(riderVal)}`);
    }
    if (pkmVal !== undefined) {
      if (pkmVal <= 0) { status = "FAIL"; notes.push(`Passenger-km ${pkmVal} (<= 0)`); }
      else notes.push(`${(pkmVal / 1e6).toFixed(1)}M pkm`);
    }
    if (otpVal !== undefined) {
      notes.push(`OTP ${otpVal.toFixed(1)}%`);
      if (otpVal > 100.5 || otpVal < failOtp) status = "FAIL";
      else if (otpVal < minOtp && status === "PASS") status = "WATCH";
    }
    if (dedVal !== undefined) {
      notes.push(`Avail. Deduction ${dedVal.toFixed(2)}%`);
      if (dedVal < 0 || dedVal > failDed) status = "FAIL";
      else if (dedVal > maxDed && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "HSR-01",
      category: "Rail Operations & Ridership",
      title: "Rail Corridor Track-km, Fleet, Ridership, OTP & Availability Deductions",
      status,
      expected: `OTP >= ${minOtp.toFixed(0)}%, Deductions <= ${maxDed.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Rail corridor physical specifications, trainset punctuality, and KPI deduction regime satisfy institutional rail PPP benchmarks (${notes.join("; ")}).`
          : `Punctuality shortfall, elevated availability-payment deductions, or invalid route/fleet/ridership spec (${notes.join("; ")}).`,
      refs: refOf("routeTrackKm", "trainsetFleetCount", "annualRidership", "annualPassengerKm", "onTimePerformancePct", "availabilityDeductionPct"),
    });
  }

  // 2. HSR-02: Farebox, Availability Payment, Track-Access & Station TOD Revenue Tie
  const revComps = [
    { label: "Farebox Ticket", val: fareboxRevVal },
    { label: "Availability Payment", val: v("availabilityPaymentRevenue") },
    { label: "Track-Access", val: v("trackAccessRevenue") },
    { label: "Station TOD & Retail", val: v("stationTodRetailRevenue") },
  ].filter((x) => x.val !== undefined);

  const canCheckFareRev =
    riderVal !== undefined &&
    v("avgFarePerRider") !== undefined &&
    (totalRevVal !== undefined || fareboxRevVal !== undefined);

  if ((totalRevVal !== undefined && revComps.length > 0) || canCheckFareRev) {
    const sumRev = revComps.reduce((a, b) => a + b.val!, 0);
    let status: RailPppCheckStatus = "PASS";
    let detail = "";
    let hasTotalRevPart = false;

    if (totalRevVal !== undefined && revComps.length > 0) {
      hasTotalRevPart = true;
      const diff = sumRev - totalRevVal;
      const singleExceeds = revComps.some((c) => c.val! - totalRevVal > materiality);
      if (singleExceeds) {
        status = "FAIL";
        detail = `Single rail revenue stream exceeds Total Corridor Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      } else if (revComps.length >= 2) {
        if (Math.abs(diff) > materiality) {
          status = "FAIL";
          detail = `Sum of rail revenue streams (${fmtMoney(sumRev, ccy)}) differs from Total Revenue (${fmtMoney(totalRevVal, ccy)}) by ${fmtMoney(diff, ccy)}.`;
        } else {
          detail = `Rail PPP revenue stack ties cleanly (${revComps.map((c) => `${c.label} ${fmtMoney(c.val!, ccy)}`).join(" + ")} = ${fmtMoney(totalRevVal, ccy)}).`;
        }
      } else {
        detail = `Reported stream ${revComps[0]!.label} (${fmtMoney(revComps[0]!.val!, ccy)}) is bounded within Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      }
    }

    let fareMismatch = false;
    let fareExpStr: string | undefined;
    let fareActStr: string | undefined;
    if (canCheckFareRev) {
      const calcRev = riderVal! * v("avgFarePerRider")!;
      const scope = state.avgFareScope ?? "ambiguous";
      const tolOf = (refV: number) => Math.max(materiality, 0.05 * Math.max(Math.abs(refV), Math.abs(calcRev)));
      const matchesTotal = totalRevVal !== undefined && Math.abs(calcRev - totalRevVal) <= tolOf(totalRevVal);
      const matchesFarebox = fareboxRevVal !== undefined && Math.abs(calcRev - fareboxRevVal) <= tolOf(fareboxRevVal);
      let okTie: boolean;
      let targetRev: number;
      if (scope === "farebox" && fareboxRevVal !== undefined) {
        okTie = matchesFarebox;
        targetRev = fareboxRevVal;
      } else if (scope === "total" && totalRevVal !== undefined) {
        okTie = matchesTotal;
        targetRev = totalRevVal;
      } else {
        okTie = matchesFarebox || matchesTotal;
        targetRev = fareboxRevVal ?? totalRevVal!;
      }
      if (!okTie) {
        status = "FAIL";
        fareMismatch = true;
        fareExpStr = fmtMoney(calcRev, ccy);
        fareActStr = fmtMoney(targetRev, ccy);
        const msg = `Implied Ridership × Avg Fare/Rider (${fareExpStr}) diverges from reported ${scope === "farebox" ? "farebox" : "total rail"} revenue (${fareActStr}).`;
        detail = hasTotalRevPart ? `${detail} ${msg}` : msg;
      } else if (!hasTotalRevPart) {
        detail = `Annual ridership × average fare/rider reconciliation verified (${fmtMoney(calcRev, ccy)}).`;
      }
    }

    checks.push({
      id: "HSR-02",
      category: "Farebox & Availability Revenue",
      title: "Farebox Ticket, Availability-Payment, Track-Access & TOD Revenue Tie",
      status,
      expected: fareMismatch && fareExpStr ? fareExpStr : totalRevVal !== undefined ? fmtMoney(totalRevVal, ccy) : fmtMoney(riderVal! * v("avgFarePerRider")!, ccy),
      actual: fareMismatch && fareActStr ? fareActStr : totalRevVal !== undefined && revComps.length > 0 ? fmtMoney(sumRev, ccy) : fmtMoney(fareboxRevVal ?? totalRevVal!, ccy),
      detail,
      refs: refOf("fareboxTicketRevenue", "availabilityPaymentRevenue", "trackAccessRevenue", "stationTodRetailRevenue", "totalRevenue", "annualRidership", "avgFarePerRider"),
    });
  }

  // 3. HSR-03: Traction Power / Signaling / Crew OpEx Tie, EBITDA Margin & Rolling-Stock Overhaul CFADS Bridge
  const opexComps = [
    { label: "Traction Power", val: v("tractionPowerExpense") },
    { label: "Signaling & Track O&M", val: v("signalingTrackOmExpense") },
    { label: "Crew & Station Ops", val: v("crewStationOpsExpense") },
    { label: "G&A", val: v("gaExpense") },
  ].filter((x) => x.val !== undefined);

  if (totalRevVal !== undefined || v("totalOpex") !== undefined || ebitdaVal !== undefined || cfadsVal !== undefined) {
    let status: RailPppCheckStatus = "PASS";
    const notes: string[] = [];

    if (v("totalOpex") !== undefined && opexComps.length >= 2) {
      const sumOpex = opexComps.reduce((a, b) => a + b.val!, 0);
      if (Math.abs(sumOpex - v("totalOpex")!) > materiality) {
        status = "FAIL";
        notes.push(`OpEx sum ${fmtMoney(sumOpex, ccy)} != Total OpEx ${fmtMoney(v("totalOpex")!, ccy)}`);
      }
    }
    if (totalRevVal !== undefined && v("totalOpex") !== undefined && v("ebitda") !== undefined) {
      const calcEb = totalRevVal - v("totalOpex")!;
      if (Math.abs(calcEb - v("ebitda")!) > materiality) {
        status = "FAIL";
        notes.push(`Rev - OpEx (${fmtMoney(calcEb, ccy)}) != EBITDA (${fmtMoney(v("ebitda")!, ccy)})`);
      }
    }
    if (ebitdaVal !== undefined && v("cfads") !== undefined && (v("rollingStockOverhaulCapex") !== undefined || v("cashTaxes") !== undefined)) {
      const calcCfads = ebitdaVal - (v("rollingStockOverhaulCapex") ?? 0) - (v("cashTaxes") ?? 0);
      if (Math.abs(calcCfads - v("cfads")!) > materiality) {
        status = "FAIL";
        notes.push(`EBITDA - Overhaul CapEx - Taxes (${fmtMoney(calcCfads, ccy)}) != CFADS (${fmtMoney(v("cfads")!, ccy)})`);
      }
    }
    if (totalRevVal !== undefined && totalRevVal <= 0) {
      status = "FAIL";
      notes.push(`Non-positive Total Revenue (${fmtMoney(totalRevVal, ccy)})`);
    }
    if (ebitdaMarginVal !== undefined) {
      notes.push(`EBITDA Margin ${ebitdaMarginVal.toFixed(1)}%`);
      if (v("ebitdaMarginPct") !== undefined && ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0) {
        const calcM = (ebitdaVal / totalRevVal) * 100;
        if (Math.abs(calcM - v("ebitdaMarginPct")!) > 1.0) {
          status = "FAIL";
          notes.push(`Reported Margin ${v("ebitdaMarginPct")!.toFixed(1)}% vs EBITDA/Rev ${calcM.toFixed(1)}%`);
        }
      }
      if (ebitdaMarginVal < failEbitdaMargin) status = "FAIL";
      else if (ebitdaMarginVal < minEbitdaMargin && status === "PASS") status = "WATCH";
    }
    if (cfadsVal !== undefined) notes.push(`CFADS ${fmtMoney(cfadsVal, ccy)}`);

    checks.push({
      id: "HSR-03",
      category: "Rail OpEx & CFADS",
      title: "Traction/Signaling OpEx Tie, EBITDA Margin & Rolling-Stock Overhaul CFADS",
      status,
      expected: `EBITDA Margin >= ${minEbitdaMargin.toFixed(0)}%, CFADS Tie`,
      actual: notes.join(" · ") || "Reconciled",
      detail:
        status === "PASS"
          ? `Rail operating costs, EBITDA margin, and heavy rolling-stock overhaul CFADS bridge reconcile cleanly (${notes.join("; ")}).`
          : `Rail OpEx/EBITDA/CFADS tie break, non-positive revenue, or margin compression below transit PPP benchmark (${notes.join("; ")}).`,
      refs: refOf("tractionPowerExpense", "signalingTrackOmExpense", "crewStationOpsExpense", "gaExpense", "totalOpex", "ebitda", "ebitdaMarginPct", "rollingStockOverhaulCapex", "cashTaxes", "cfads"),
    });
  }

  // 4. HSR-04: Civil/Tunneling + Track/Signaling + Rolling-Stock CapEx Tie & LTC
  const capexComps = [
    { label: "Civil/Tunneling", val: v("civilTunnelingCapex") },
    { label: "Track & Signaling", val: v("trackSignalingCapex") },
    { label: "Rolling Stock", val: v("rollingStockCapex") },
  ].filter((x) => x.val !== undefined);

  if (v("totalProjectCapex") !== undefined || v("seniorDebt") !== undefined || ltcVal !== undefined || capexComps.length > 0) {
    let status: RailPppCheckStatus = "PASS";
    const notes: string[] = [];

    if (v("totalProjectCapex") !== undefined && v("totalProjectCapex")! <= 0) {
      status = "FAIL";
      notes.push(`Total Project CapEx ${fmtMoney(v("totalProjectCapex")!, ccy)} (<= 0)`);
    }
    if (v("totalProjectCapex") !== undefined && capexComps.length >= 2) {
      const sumCap = capexComps.reduce((a, b) => a + b.val!, 0);
      if (Math.abs(sumCap - v("totalProjectCapex")!) > materiality) {
        status = "FAIL";
        notes.push(`CapEx sum ${fmtMoney(sumCap, ccy)} != Total CapEx ${fmtMoney(v("totalProjectCapex")!, ccy)}`);
      } else {
        notes.push(`CapEx ${fmtMoney(v("totalProjectCapex")!, ccy)} tied`);
      }
    } else if (v("totalProjectCapex") !== undefined) {
      notes.push(`CapEx ${fmtMoney(v("totalProjectCapex")!, ccy)}`);
    }

    if (ltcVal !== undefined) {
      notes.push(`LTC ${ltcVal.toFixed(1)}%`);
      if (v("ltcPct") !== undefined && v("seniorDebt") !== undefined && v("totalProjectCapex") !== undefined && v("totalProjectCapex")! > 0) {
        const calcLtc = (v("seniorDebt")! / v("totalProjectCapex")!) * 100;
        if (Math.abs(calcLtc - v("ltcPct")!) > 1.0) {
          status = "FAIL";
          notes.push(`Reported LTC ${v("ltcPct")!.toFixed(1)}% vs Debt/CapEx ${calcLtc.toFixed(1)}%`);
        }
      }
      if (ltcVal > failLtc) status = "FAIL";
      else if (ltcVal > maxLtc && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "HSR-04",
      category: "CapEx & Leverage",
      title: "Civil/Tunneling, Track/CBTC & Rolling-Stock CapEx Tie & LTC",
      status,
      expected: `CapEx Tie, LTC <= ${maxLtc.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Civil tunneling, electrification/signaling, and rolling-stock CapEx tie cleanly with disciplined project leverage (${notes.join("; ")}).`
          : `CapEx tie break, invalid zero/negative CapEx, or elevated Loan-to-Cost leverage (${notes.join("; ")}).`,
      refs: refOf("civilTunnelingCapex", "trackSignalingCapex", "rollingStockCapex", "totalProjectCapex", "seniorDebt", "ltcPct"),
    });
  }

  // 5. HSR-05: Project-Finance DSCR, LLCR, PLCR & DSRA Runway
  if (dscrVal !== undefined || v("llcr") !== undefined || v("plcr") !== undefined || dsraMonthsVal !== undefined || v("annualDebtService") !== undefined) {
    let status: RailPppCheckStatus = "PASS";
    const notes: string[] = [];

    if (v("annualDebtService") !== undefined && v("annualDebtService")! <= 0) {
      status = "FAIL";
      notes.push(`Annual Debt Service ${fmtMoney(v("annualDebtService")!, ccy)} (<= 0)`);
    }
    if (dscrVal !== undefined) {
      notes.push(`DSCR ${dscrVal.toFixed(2)}x`);
      if (v("dscr") !== undefined && cfadsVal !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0) {
        const calcDscr = cfadsVal / v("annualDebtService")!;
        if (Math.abs(calcDscr - v("dscr")!) > 0.05) {
          status = "FAIL";
          notes.push(`Reported DSCR ${v("dscr")!.toFixed(2)}x vs CFADS/DS ${calcDscr.toFixed(2)}x`);
        }
      }
      if (dscrVal < failDscr) status = "FAIL";
      else if (dscrVal < minDscr && status === "PASS") status = "WATCH";
    }
    if (v("llcr") !== undefined) {
      notes.push(`LLCR ${v("llcr")!.toFixed(2)}x`);
      if (v("llcr")! < failLlcr) status = "FAIL";
      else if (v("llcr")! < minLlcr && status === "PASS") status = "WATCH";
    }
    if (v("plcr") !== undefined) {
      notes.push(`PLCR ${v("plcr")!.toFixed(2)}x`);
      if (v("plcr")! < 1.25) status = "FAIL";
    }
    if (dsraMonthsVal !== undefined) {
      notes.push(`DSRA ${dsraMonthsVal.toFixed(1)} mos`);
      if (v("dsraMonths") !== undefined && v("dsraBalance") !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0) {
        const calcMos = (v("dsraBalance")! / v("annualDebtService")!) * 12;
        if (Math.abs(calcMos - v("dsraMonths")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported DSRA ${v("dsraMonths")!.toFixed(1)}m vs Bal/DS ${calcMos.toFixed(1)}m`);
        }
      }
      if (dsraMonthsVal < failDsraMos) status = "FAIL";
      else if (dsraMonthsVal < minDsraMos && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "HSR-05",
      category: "Debt Service Coverage",
      title: "Project-Finance DSCR, LLCR, PLCR & DSRA Liquidity Runway",
      status,
      expected: `DSCR >= ${minDscr.toFixed(2)}x, LLCR >= ${minLlcr.toFixed(2)}x, DSRA >= ${minDsraMos.toFixed(0)}m`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Senior rail PPP debt coverage ratios and DSRA liquidity runway satisfy investment-grade infrastructure covenants (${notes.join("; ")}).`
          : `DSCR/LLCR/PLCR covenant breach, reported-vs-derived discrepancy, zero debt service, or insufficient DSRA runway (${notes.join("; ")}).`,
      refs: refOf("cfads", "annualDebtService", "dscr", "llcr", "plcr", "dsraBalance", "dsraMonths"),
    });
  }

  // 6. HSR-06: Rail Concession Tail vs Senior Debt Tenor & Rolling-Stock MSA Term
  const concYrs = v("concessionLifeYrs");
  const debtYrs = v("debtTenorYrs");
  const msaYrs = v("rollingStockMsaYrs");
  if (concYrs !== undefined || debtYrs !== undefined || msaYrs !== undefined) {
    let status: RailPppCheckStatus = "PASS";
    const notes: string[] = [];

    if (concYrs !== undefined && concYrs <= 0) { status = "FAIL"; notes.push(`Concession Life ${concYrs.toFixed(1)}y (<= 0)`); }
    if (debtYrs !== undefined && debtYrs <= 0) { status = "FAIL"; notes.push(`Debt Tenor ${debtYrs.toFixed(1)}y (<= 0)`); }
    if (concYrs !== undefined && debtYrs !== undefined && concYrs > 0 && debtYrs > 0) {
      const tail = concYrs - debtYrs;
      notes.push(`Concession ${concYrs.toFixed(1)}y vs Debt ${debtYrs.toFixed(1)}y (Tail ${tail >= 0 ? "+" : ""}${tail.toFixed(1)}y)`);
      if (tail < 0) status = "FAIL";
      else if (tail < minTail && status === "PASS") status = "WATCH";
    } else if (concYrs !== undefined && concYrs > 0) {
      notes.push(`Concession ${concYrs.toFixed(1)}y`);
    } else if (debtYrs !== undefined && debtYrs > 0) {
      notes.push(`Debt Tenor ${debtYrs.toFixed(1)}y`);
    }
    if (msaYrs !== undefined) {
      notes.push(`Rolling-Stock MSA ${msaYrs.toFixed(1)}y`);
      if (msaYrs < failMsa) status = "FAIL";
      else if (msaYrs < minMsa && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "HSR-06",
      category: "Concession Tail & MSA",
      title: "Rail Concession Remaining Life vs Debt Tenor & Rolling-Stock MSA Term",
      status,
      expected: `Concession >= Debt + ${minTail.toFixed(0)}y, MSA >= ${minMsa.toFixed(0)}y`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Rail concession tail cushion and OEM rolling-stock maintenance contract term eliminate refinancing and fleet-maintenance tail risk (${notes.join("; ")}).`
          : `Concession expires before/too close to debt maturity, invalid tenor, or short rolling-stock MSA coverage (${notes.join("; ")}).`,
      refs: refOf("concessionLifeYrs", "debtTenorYrs", "rollingStockMsaYrs"),
    });
  }

  // 7. HSR-07: Granting Transit Authority Credit Quality & Single-Authority Concentration
  if (igAuthShareVal !== undefined || maxAuthShareVal !== undefined || state.authorities.length > 0) {
    let status: RailPppCheckStatus = "PASS";
    const notes: string[] = [];

    if (hasNegAuthShare) {
      status = "FAIL";
      notes.push("Negative authority share detected in schedule");
    }
    if (authShareSum !== undefined && (authShareSum < 95.0 || authShareSum > 105.0)) {
      status = "FAIL";
      notes.push(`Authority share sum ${authShareSum.toFixed(1)}% outside [95%, 105%]`);
    }
    if (igAuthShareVal !== undefined) {
      notes.push(`IG Transit Grantor Mix ${igAuthShareVal.toFixed(1)}%`);
      if (v("igAuthoritySharePct") !== undefined && derivedIgShareVal !== undefined && Math.abs(v("igAuthoritySharePct")! - derivedIgShareVal) > 2.0) {
        status = "FAIL";
        notes.push(`Reported IG ${v("igAuthoritySharePct")!.toFixed(1)}% vs Schedule ${derivedIgShareVal.toFixed(1)}%`);
      }
      if (igAuthShareVal < failIgAuth) status = "FAIL";
      else if (igAuthShareVal < minIgAuth && status === "PASS") status = "WATCH";
    }
    if (maxAuthShareVal !== undefined) {
      notes.push(`Top Authority${maxAuthName ? ` (${maxAuthName})` : ""} ${maxAuthShareVal.toFixed(1)}%`);
      if (v("maxAuthoritySharePct") !== undefined && derivedTopShareVal !== undefined && Math.abs(v("maxAuthoritySharePct")! - derivedTopShareVal) > 2.0) {
        status = "FAIL";
        notes.push(`Reported Max ${v("maxAuthoritySharePct")!.toFixed(1)}% vs Schedule ${derivedTopShareVal.toFixed(1)}%`);
      }
      if (maxAuthShareVal > failSingleAuth) status = "FAIL";
      else if (maxAuthShareVal > maxSingleAuth && status === "PASS") status = "WATCH";
    }

    const authRefs: RailPppCellRef[] = [...refOf("igAuthoritySharePct", "maxAuthoritySharePct")];
    for (const a of state.authorities.slice(0, 6)) {
      if (a.refs[0]) authRefs.push(a.refs[0]);
    }

    checks.push({
      id: "HSR-07",
      category: "Transit Authority Credit Mix",
      title: "Granting Transit Authority IG Credit Mix & Single-Authority Concentration",
      status,
      expected: `IG >= ${minIgAuth.toFixed(0)}%, Max Authority <= ${maxSingleAuth.toFixed(0)}%`,
      actual: notes.join(" · ") || `${state.authorities.length} authority(ies)`,
      detail:
        status === "PASS"
          ? `Granting sovereign/transit authorities exhibit strong investment-grade credit quality and balanced counterparty diversification (${notes.join("; ")}).`
          : `Sub-investment-grade transit grantor exposure, excessive concentration, or schedule share mismatch (${notes.join("; ")}).`,
      refs: authRefs,
    });
  }

  if (!isInsufficient && state.negativeFindings.length > 0) {
    const sample = state.negativeFindings.slice(0, 4).map((f) => `${f.label}: ${f.value}`).join("; ");
    checks.push({
      id: "HSR-NEG",
      category: "Data Integrity",
      title: "Non-Negativity Gate (Ridership, Fleet, Revenue, CapEx, Debt & Share Inputs)",
      status: "FAIL",
      expected: "All non-signed rail PPP metrics >= 0",
      actual: `${state.negativeFindings.length} negative input(s)`,
      detail: `Negative values detected in strictly non-negative rail concession fields: ${sample}.`,
      refs: state.negativeFindings.slice(0, 8).map((f) => f.ref),
    });
  }

  if (!isInsufficient && sourceType === "xlsx") {
    const hasErr = state.formulaErrorCount > 0;
    const hasStale = state.staleCacheCount > 0;
    checks.push({
      id: "HSR-INTEGRITY",
      category: "Model Integrity",
      title: "Formula Error & Stale Cached Value Integrity Gate",
      status: hasErr || hasStale ? "FAIL" : "PASS",
      expected: "0 Formula Errors, 0 Stale Caches",
      actual: `${state.formulaErrorCount} error(s), ${state.staleCacheCount} stale cache(s)`,
      detail:
        hasErr || hasStale
          ? `Fail-closed integrity breach: ${state.formulaErrorCount} Excel formula error(s) and ${state.staleCacheCount} stale cached value(s) detected.`
          : "Zero Excel formula errors and zero stale cached values across the High-Speed Rail / Metro PPP workbook.",
      refs: [...state.formulaErrorRefs, ...state.staleCacheRefs].slice(0, 10),
    });
  }

  if (isInsufficient) {
    checks.length = 0;
    warnings.push(
      "Insufficient High-Speed Rail / Urban Metro / Rolling-Stock PPP concession metrics detected to produce an institutional verdict (requires rail/metro/rolling-stock evidence and >= 3 core project-finance metrics).",
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let overallStatus: RailPppOverallStatus;
  let score = 0;
  let grade: RailPppMetrics["railPppGrade"] = "NR";

  if (isInsufficient || checks.length === 0) {
    overallStatus = "INCOMPLETE";
    score = 0;
    grade = "NR";
  } else {
    if (failCount > 0) overallStatus = "FAIL";
    else if (watchCount > 0) overallStatus = "WATCH";
    else overallStatus = "PASS";

    score = Math.round(((passCount + watchCount * 0.5) / checks.length) * 100);
    if (state.formulaErrorCount > 0 || state.staleCacheCount > 0 || state.negativeFindings.length > 0) {
      score = Math.min(score, 40);
    }
    if (overallStatus === "FAIL") score = Math.min(score, 65);
    grade =
      score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  }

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
      railType: state.railType,
      routeTrackKm: routeKmVal,
      annualRidership: riderVal,
      annualPassengerKm: pkmVal,
      trainsetFleetCount: fleetVal,
      onTimePerformancePct: otpVal,
      availabilityDeductionPct: dedVal,
      avgFarePerRider: v("avgFarePerRider"),
      fareboxRecoveryPct: fareboxRecVal,
      fareboxTicketRevenue: fareboxRevVal,
      availabilityPaymentRevenue: v("availabilityPaymentRevenue"),
      trackAccessRevenue: v("trackAccessRevenue"),
      stationTodRetailRevenue: v("stationTodRetailRevenue"),
      totalRevenue: totalRevVal,
      tractionPowerExpense: v("tractionPowerExpense"),
      signalingTrackOmExpense: v("signalingTrackOmExpense"),
      crewStationOpsExpense: v("crewStationOpsExpense"),
      gaExpense: v("gaExpense"),
      totalOpex: v("totalOpex"),
      ebitda: ebitdaVal,
      ebitdaMarginPct: ebitdaMarginVal,
      rollingStockOverhaulCapex: v("rollingStockOverhaulCapex"),
      cashTaxes: v("cashTaxes"),
      cfads: cfadsVal,
      civilTunnelingCapex: v("civilTunnelingCapex"),
      trackSignalingCapex: v("trackSignalingCapex"),
      rollingStockCapex: v("rollingStockCapex"),
      totalProjectCapex: v("totalProjectCapex"),
      seniorDebt: v("seniorDebt"),
      ltcPct: ltcVal,
      annualDebtService: v("annualDebtService"),
      dscr: dscrVal,
      llcr: v("llcr"),
      plcr: v("plcr"),
      dsraBalance: v("dsraBalance"),
      dsraMonths: dsraMonthsVal,
      concessionLifeYrs: concYrs,
      debtTenorYrs: debtYrs,
      rollingStockMsaYrs: msaYrs,
      igAuthoritySharePct: igAuthShareVal,
      maxAuthoritySharePct: maxAuthShareVal,
      railPppScore: score,
      railPppGrade: grade,
    },
    authorities: state.authorities,
    checks,
    warnings,
    formulaErrorCount: state.formulaErrorCount,
    staleCacheCount: state.staleCacheCount,
  };
}

export function runHighSpeedRailTransitAuditFromXlsx(
  wb: XlsxWorkbookModel,
  opts: RailPppAuditOptions = {},
): RailPppAuditReport {
  const state = extractFromXlsx(wb, opts);
  return evaluateRailPppState(state, wb.fileName ?? "model.xlsx", "xlsx", opts);
}

export function runHighSpeedRailTransitAuditFromPdf(
  pdf: PdfExtractionResult,
  opts: RailPppAuditOptions = {},
): RailPppAuditReport {
  const state = extractFromPdf(pdf, opts);
  return evaluateRailPppState(state, pdf.fileName ?? "document.pdf", "pdf", opts);
}

function escMd(s: string): string {
  return cleanText(s).replace(/([|\\`*_{}[\]()#<>])/g, "\\$1");
}

export function formatHighSpeedRailTransitMemoMarkdown(report: RailPppAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const dash = "—";
  const fM = (x: number | undefined) => (x !== undefined ? fmtMoney(x, ccy) : dash);
  const fP = (x: number | undefined, d = 1) => (x !== undefined ? `${x.toFixed(d)}%` : dash);
  const fX = (x: number | undefined) => (x !== undefined ? `${x.toFixed(2)}x` : dash);

  const lines: string[] = [
    `# Crossfoot Institutional High-Speed Rail, Urban Metro & Rolling-Stock PPP Audit Memo`,
    ``,
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Source:** ${escMd(report.sourceName)} (${report.sourceType.toUpperCase()})`,
    `- **Period / Currency:** ${escMd(report.periodLabel)} · ${ccy}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Rail PPP Integrity Score **${m.railPppScore}/100 (${m.railPppGrade === "NR" ? "Unrated" : m.railPppGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    ``,
    `## Key Rail Corridor, Farebox, CFADS & Project-Finance Metrics (${ccy})`,
    ``,
    `| Metric | Value |`,
    `| --- | --- |`,
    `| Rail Type / Route Track-km / Fleet | ${escMd(m.railType ?? "UNKNOWN")} / ${m.routeTrackKm !== undefined ? `${m.routeTrackKm.toFixed(1)} km` : dash} / ${m.trainsetFleetCount !== undefined ? `${Math.round(m.trainsetFleetCount)} trainsets` : dash} |`,
    `| Annual Ridership / On-Time Performance / Avail. Deductions | ${m.annualRidership !== undefined ? fmtRiders(m.annualRidership) : dash} / ${fP(m.onTimePerformancePct)} / ${fP(m.availabilityDeductionPct, 2)} |`,
    `| Total Revenue (Farebox / Availability / Track-Access) | ${fM(m.totalRevenue)} (${fM(m.fareboxTicketRevenue)} / ${fM(m.availabilityPaymentRevenue)} / ${fM(m.trackAccessRevenue)}) |`,
    `| Total OpEx / Project EBITDA (Margin) | ${fM(m.totalOpex)} / ${fM(m.ebitda)} (${fP(m.ebitdaMarginPct)}) |`,
    `| Rolling-Stock Overhaul CapEx / CFADS | ${fM(m.rollingStockOverhaulCapex)} / ${fM(m.cfads)} |`,
    `| Total Project CapEx / Senior Debt (LTC) | ${fM(m.totalProjectCapex)} / ${fM(m.seniorDebt)} (${fP(m.ltcPct)}) |`,
    `| DSCR / LLCR / PLCR / DSRA Runway | ${fX(m.dscr)} / ${fX(m.llcr)} / ${fX(m.plcr)} / ${m.dsraMonths !== undefined ? `${m.dsraMonths.toFixed(1)} mos` : dash} |`,
    `| Concession Life / Debt Tenor / Rolling-Stock MSA | ${m.concessionLifeYrs !== undefined ? `${m.concessionLifeYrs.toFixed(1)}y` : dash} / ${m.debtTenorYrs !== undefined ? `${m.debtTenorYrs.toFixed(1)}y` : dash} / ${m.rollingStockMsaYrs !== undefined ? `${m.rollingStockMsaYrs.toFixed(1)}y` : dash} |`,
    `| IG Transit Authority Share / Top Authority Concentration | ${fP(m.igAuthoritySharePct)} / ${fP(m.maxAuthoritySharePct)} |`,
    ``,
    `## Deterministic Audit Proofs (${report.checks.length} Checks)`,
    ``,
    `| ID | Category | Proof | Expected | Actual | Status | Cells |`,
    `| --- | --- | --- | --- | --- | --- | --- |`,
  ];

  for (const c of report.checks) {
    const refs = c.refs.slice(0, 4).map((r) => `${escMd(r.sheet)}!${escMd(r.address)}`).join(", ") || dash;
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${escMd(c.expected ?? dash)} | ${escMd(c.actual ?? dash)} | **${c.status}** | ${refs} |`,
    );
  }

  if (report.authorities.length > 0) {
    lines.push(
      ``,
      `## Granting Transit Authorities & Corridor Schedule (${report.authorities.length} Entries)`,
      ``,
      `| Transit Authority / Corridor | Group | Rating | IG | Ridership | Annual Revenue | Share (%) |`,
      `| --- | --- | --- | --- | --- | --- | --- |`,
    );
    for (const a of report.authorities) {
      lines.push(
        `| ${escMd(a.authority)} | ${escMd(a.authorityGroup)} | ${escMd(a.creditRating ?? "Unrated")} | ${a.isInvestmentGrade === undefined ? dash : a.isInvestmentGrade ? "Yes" : "No"} | ${a.annualRidership !== undefined ? fmtRiders(a.annualRidership) : dash} | ${fM(a.annualRevenue)} | ${fP(a.sharePct)} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }

  return lines.join("\n");
}

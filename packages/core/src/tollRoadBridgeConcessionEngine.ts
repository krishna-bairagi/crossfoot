/**
 * Crossfoot Institutional Toll-Road, Managed-Lanes, Bridge & Tunnel PPP
 * Highway Concession Project-Finance Engine
 * (v21.8.0 — Enterprise Super-Engine #93 · 2,280 Canonical Functions!!)
 *
 * Audits institutional toll-road, managed-lanes, bridge & tunnel PPP highway
 * concession project-finance models (Ferrovial / 407 ETR, Transurban, VINCI
 * Autoroutes, Abertis, Atlas Arteria, I-66 / I-95 / LBJ Express Lanes,
 * Øresund Bridge, Channel Tunnel / Getlink, Dulles Greenway):
 *  - Corridor Traffic Volume & Capacity Physics: Corridor Lane-km / Route-km
 *    (> 0), Annual Average Daily Traffic (AADT > 0), Annual Vehicle Transactions
 *    (M / k vehicles), Corridor Capacity Utilization (55–95%; fail < 35% or > 105%),
 *    Heavy-Vehicle / Commercial Truck Mix (%), & Electronic Toll Collection
 *    (ETC / Free-Flow) Leakage Rate (<= 3.5%; fail > 7.5%)
 *  - Real-Toll, Managed-Lane Dynamic Pricing, Shadow-Toll & Availability-Payment
 *    Revenue Stack Tie (single-stream > Total guard), Scoped Transactions ×
 *    Average Toll/Vehicle ($/veh: total vs passenger vs heavy-vehicle scope,
 *    recordMetric returns boolean so scope never drifts!), & Contracted /
 *    Availability Payment Share
 *  - Concession Authority Fee / Revenue-Share, Highway Operations & Tolling,
 *    Routine Maintenance / Winter Ops, EBITDA Margin (>= 65.0%; fail < 40.0%,
 *    non-positive Revenue guard) & Major Pavement Resurfacing / Bridge Lifecycle
 *    CapEx CFADS Bridge
 *  - Highway Civil / Pavement + Bridge / Viaduct / Tunnel + Electronic Tolling /
 *    ITS Systems CapEx Tie & Loan-to-Cost / Debt-to-CapEx (LTC <= 68.0%;
 *    fail > 78.0%, zero CapEx guard)
 *  - Project-Finance DSCR (>= 1.35x; fail < 1.15x), LLCR (>= 1.45x; fail < 1.20x),
 *    PLCR & DSRA Runway (>= 6.0 mos; fail < 3.0 mos) with reported-vs-derived &
 *    zero-DS guards
 *  - Highway Concession Remaining Life vs Senior Debt Tenor (>= Debt + 7.0y;
 *    fail < Debt or <= 0 or Debt Tenor <= 0) & Toll Escalation CPI/GDP Linkage
 *  - Granting Sovereign / State DOT / Corridor Authority Credit Quality
 *    (IG >= 75.0%, exact BBB- IG, full negative-IG & parenthetical-name-only
 *    guards) & Single-Authority / Corridor Concentration (<= 60.0%; fail > 85.0%)
 *    with authority-group alias canonicalization (TxDOT, VDOT, FDOT, Caltrans,
 *    Ontario MTO, NSW TfNSW, France ART/État, Spain MITMA, Italy MIT, etc.),
 *    per-sheet/per-table decimal-share consistency, [95%, 105%] sum check,
 *    negative-share clamping & zero-share fallback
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

export type TollRoadCheckStatus = "PASS" | "WATCH" | "FAIL";
export type TollRoadOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface TollRoadCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface TollRoadAuthorityRow {
  authority: string;
  authorityGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  annualTransactions?: number;
  annualRevenue?: number;
  sharePct?: number;
  refs: TollRoadCellRef[];
  txRef?: TollRoadCellRef;
  revenueRef?: TollRoadCellRef;
  shareRef?: TollRoadCellRef;
}

export interface TollRoadCheck {
  id: string;
  category: string;
  title: string;
  status: TollRoadCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: TollRoadCellRef[];
}

export interface TollRoadMetrics {
  corridorType?: "MANAGED_LANES" | "TOLL_MOTORWAY" | "BRIDGE_TUNNEL_PPP" | "AVAILABILITY_HIGHWAY" | "UNKNOWN";
  corridorLaneKm?: number;
  aadtVehicles?: number;
  annualTransactions?: number;
  corridorUtilizationPct?: number;
  heavyVehicleSharePct?: number;
  etcLeakagePct?: number;
  avgTollPerVehicle?: number;
  availabilityRevSharePct?: number;
  realTollRevenue?: number;
  managedLanesRevenue?: number;
  availabilityPaymentRevenue?: number;
  serviceAreaAncillaryRevenue?: number;
  totalRevenue?: number;
  concessionFeeExpense?: number;
  tollingOpsExpense?: number;
  routineMaintenanceExpense?: number;
  gaExpense?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  pavementLifecycleCapex?: number;
  cashTaxes?: number;
  cfads?: number;
  highwayCivilCapex?: number;
  bridgeTunnelCapex?: number;
  tollingItsCapex?: number;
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
  tollEscalationCpiPct?: number;
  igAuthoritySharePct?: number;
  maxAuthoritySharePct?: number;
  tollRoadScore: number;
  tollRoadGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "NR";
}

export interface TollRoadAuditOptions {
  materiality?: number;
  currency?: string;
  minUtilPct?: number;
  maxLeakagePct?: number;
  minEbitdaMarginPct?: number;
  maxLtcPct?: number;
  minDscr?: number;
  minLlcr?: number;
  minDsraMonths?: number;
  minConcessionTailYrs?: number;
  minIgAuthorityPct?: number;
  maxSingleAuthorityPct?: number;
}

export interface TollRoadAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceType: "xlsx" | "pdf";
  periodLabel: string;
  currency: string;
  overallStatus: TollRoadOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: TollRoadMetrics;
  authorities: TollRoadAuthorityRow[];
  checks: TollRoadCheck[];
  warnings: string[];
  formulaErrorCount: number;
  staleCacheCount: number;
}

interface ExtractedMetric {
  value: number;
  ref: TollRoadCellRef;
  isSummarySheet: boolean;
  priority: number;
}

interface TollRoadExtractedState {
  corridorLaneKm?: ExtractedMetric;
  aadtVehicles?: ExtractedMetric;
  annualTransactions?: ExtractedMetric;
  corridorUtilizationPct?: ExtractedMetric;
  heavyVehicleSharePct?: ExtractedMetric;
  etcLeakagePct?: ExtractedMetric;
  avgTollPerVehicle?: ExtractedMetric;
  avgTollScope?: "total" | "real_toll" | "managed" | "ambiguous";
  availabilityRevSharePct?: ExtractedMetric;
  realTollRevenue?: ExtractedMetric;
  managedLanesRevenue?: ExtractedMetric;
  availabilityPaymentRevenue?: ExtractedMetric;
  serviceAreaAncillaryRevenue?: ExtractedMetric;
  totalRevenue?: ExtractedMetric;
  concessionFeeExpense?: ExtractedMetric;
  tollingOpsExpense?: ExtractedMetric;
  routineMaintenanceExpense?: ExtractedMetric;
  gaExpense?: ExtractedMetric;
  totalOpex?: ExtractedMetric;
  ebitda?: ExtractedMetric;
  ebitdaMarginPct?: ExtractedMetric;
  pavementLifecycleCapex?: ExtractedMetric;
  cashTaxes?: ExtractedMetric;
  cfads?: ExtractedMetric;
  highwayCivilCapex?: ExtractedMetric;
  bridgeTunnelCapex?: ExtractedMetric;
  tollingItsCapex?: ExtractedMetric;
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
  tollEscalationCpiPct?: ExtractedMetric;
  igAuthoritySharePct?: ExtractedMetric;
  maxAuthoritySharePct?: ExtractedMetric;
  authorities: TollRoadAuthorityRow[];
  negativeFindings: Array<{ label: string; value: number; ref: TollRoadCellRef }>;
  warnings: string[];
  currency: string;
  currencyExplicit: boolean;
  periodLabel: string;
  corridorType?: TollRoadMetrics["corridorType"];
  formulaErrorCount: number;
  staleCacheCount: number;
  formulaErrorRefs: TollRoadCellRef[];
  staleCacheRefs: TollRoadCellRef[];
  tollRoadEvidenceScore: number;
  nonTollRoadDomainPenalty?: boolean;
  nonTollRoadBannerPenalty?: boolean;
  availabilityExplicit?: boolean;
}

type MetricKey = keyof Omit<
  TollRoadExtractedState,
  | "authorities"
  | "negativeFindings"
  | "warnings"
  | "currency"
  | "currencyExplicit"
  | "periodLabel"
  | "corridorType"
  | "formulaErrorCount"
  | "staleCacheCount"
  | "formulaErrorRefs"
  | "staleCacheRefs"
  | "tollRoadEvidenceScore"
  | "nonTollRoadDomainPenalty"
  | "nonTollRoadBannerPenalty"
  | "avgTollScope"
  | "availabilityExplicit"
>;

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$", EUR: "€", GBP: "£", CAD: "C$", AUD: "A$", CHF: "CHF ", JPY: "¥",
  CNY: "CN¥", HKD: "HK$", SGD: "S$", INR: "₹", SEK: "SEK ", NOK: "NOK ",
  DKK: "DKK ", NZD: "NZ$", MXN: "MX$", BRL: "R$", KRW: "₩", ZAR: "R ",
  AED: "AED ", PLN: "PLN ", TWD: "NT$",
};

const VALID_CCYS = new Set(Object.keys(CCY_SYMBOLS));

const SUMMARY_SHEET_RE = /summary|exec|overview|dashboard|toll|road|highway|motorway|express|managed[\s_-]?lane|bridge|tunnel|corridor|concession|ppp|model|cash[\s_-]?flow|cfads|debt|traffic|aadt|financial/i;
const UNRELATED_SHEET_RE = /^(?:instructions?|notes?|readme|cover|toc|table[\s_-]?of[\s_-]?contents|metadata|changelog|audit[\s_-]?log|_crossfoot)/i;

const TOLLROAD_EVIDENCE_RE = /\b(toll\s*road|tollway|turnpike|motorway|autoroute|autopista|autostrada|managed\s*lanes?|express\s*lanes?|hot\s*lanes?|toll\s*bridge|toll\s*tunnel|highway\s*concession|road\s*ppp|407\s*etr|transurban|ferrovial|vinci\s*autoroutes|abertis|atlas\s*arteria|dulles\s*greenway|i[-\s]?(?:66|95|495|77)\s*express|lbj\s*express|ø?resund|oresund|getlink|channel\s*tunnel|aadt|annual\s*average\s*daily\s*traffic|electronic\s*toll|etc\s*leakage|free[-\s]?flow\s*toll|shadow\s*toll|availability\s*payment\s*highway|lane[-\s]?km|lane[-\s]?miles?|viaduct\s*capex|pavement\s*resurfacing)\b/i;

const NON_TOLLROAD_DOMAIN_RE = /\b(airport|runway|enplanement|pax\b|container\s*port|seaport|berth\s*draft|teu\b|quay\s*crane|airline\s*fleet|available\s*seat\s*miles?|hotel\s*portfolio|revpar|cruise\s*line|saas\s*arr|cloud\s*arr|retail\s*bank|branch\s*network|dealership|auto\s*dealer|trucking\s*fleet|freight\s*brokerage|data\s*center|solar\s*farm|wind\s*farm|hydroelectric|nuclear\s*smr|refinery|commuter\s*rail|light\s*rail|high[-\s]?speed\s*rail|freight\s*rail|passenger\s*rail|rail\s*tunnel|rail\s*ppp|metro\s*line|subway|transit\s*ppp|rolling\s*stock)\b/i;

const NON_METRIC_HEADER_RE = /^(?:metric|kpi|item|line\s*item|description|category|parameter|assumptions?|inputs?|outputs?|notes?|comments?|units?|basis|source|total|subtotal|authority|corridor|grantor|state|agency|credit\s*rating|rating|share|weight|status|check|verdict|period|year|fy\s*\d{2,4}|q[1-4]\s*\d{2,4})$/i;

const SCHEDULE_HEADER_AUTHORITY_RE = /\b(grantor|granting\s*authority|authority|dot\b|department\s*of\s*transportation|corridor|concession|highway\s*asset|toll\s*asset|road\s*asset|bridge|tunnel|sovereign|ministry|state\s*agency|counterpart(?:y|ies))\b/i;
const SCHEDULE_HEADER_RATING_RE = /\b(rating|credit\s*rating|s&p|moody|fitch|sp\s*rating|ig\/hy|grade|credit\s*quality)\b/i;
const SCHEDULE_HEADER_TX_RE = /\b(transactions?|annual\s*vehicles?|vehicle\s*trips?|aadt|traffic|volume|trips?|crossings?)\b/i;
const SCHEDULE_HEADER_REV_RE = /\b(annual\s*rev(?:enue)?|toll\s*rev(?:enue)?|rev(?:enue)?|availability\s*payment|cash\s*flow)\b/i;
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
  const STRUCTURAL_NOUN_RE = /\b(corridor|phase|segment|series|lot|package|tranche|section|zone|group|part|option|alternative|class|north|south|east|west|lane|stage|contract|route|exit|link|wing|tier)\b/i;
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
    const allRatingShaped = parts.every((p) =>
      /^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|Aaa|Aa[123]|A[123]|Baa[123]|Ba[123]|B[123]|Caa[123]|Ca|NR|N\/R|Unrated|IG|HY)$/i.test(p) ||
      /^(?:investment[-\s]?grade|non[-\s]?ig|sub[-\s]?ig|high[-\s]?yield|not|rated)$/i.test(p),
    );
    if (!allRatingShaped && !hasPrefix) continue;
    const res = classifyRatingIG(stripped);
    if (res.isIG !== undefined) return res;
  }
  return {};
}

function normalizeAuthorityGroup(raw: string): string {
  const base = cleanText(raw)
    .replace(/\([^)]*\)/g, " ")
    .toLowerCase()
    .replace(/[^a-z0-9\s&.-]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!base) return "unknown";

  if (/\b(txdot|texas\s*(?:dot|dept|department\s*of\s*transp\w*|turnpike|mobility)|ntta|north\s*texas\s*tollway|lbj\s*infrastructure|i[-\s]?635|sh\s*130)\b/.test(base)) return "txdot";
  if (/\b(vdot|virginia\s*(?:dot|dept|department\s*of\s*transp\w*)|i[-\s]?(?:66|95|495|395)\s*express|dulles\s*greenway)\b/.test(base)) return "vdot";
  if (/\b(fdot|florida\s*(?:dot|dept|department\s*of\s*transp\w*|turnpike)|i[-\s]?4\s*ultimate|i[-\s]?595)\b/.test(base)) return "fdot";
  if (/\b(caltrans|california\s*(?:dot|dept|department\s*of\s*transp\w*)|bay\s*area\s*toll|octa\s*91\s*express)\b/.test(base)) return "caltrans";
  if (/\b(ontario|mto\b|ministry\s*of\s*transportation\s*ontario|407\s*etr|highway\s*407)\b/.test(base)) return "ontario-mto";
  if (/\b(tfnsw|transport\s*for\s*nsw|new\s*south\s*wales|westconnex|northconnex|sydney\s*harbour|transurban\s*nsw)\b/.test(base)) return "nsw-tfnsw";
  if (/\b(victoria|citylink|eastlink|transurban\s*vic|west\s*gate\s*tunnel)\b/.test(base)) return "victoria-dot";
  if (/\b(queensland|transurban\s*qld|logan\s*motorway|airportlink)\b/.test(base)) return "qld-tmr";
  if (/\b(france|french\s*state|état\s*français|etat\s*francais|art\b|asf\b|cofiroute|escota|aprr|sanef|vinci\s*autoroutes)\b/.test(base)) return "france-state";
  if (/\b(spain|spanish\s*state|mitma|ministerio\s*de\s*transportes|autopistas|abertis\s*spain)\b/.test(base)) return "spain-mitma";
  if (/\b(italy|italian\s*state|mit\b|anas\b|autostrade|aspi\b|astm\b)\b/.test(base)) return "italy-mit";
  if (/\b(uk\s*dft|department\s*for\s*transport|national\s*highways|m6\s*toll|dartford)\b/.test(base)) return "uk-dft";
  if (/\b(denmark|danish|sund\s*&\s*bælt|sund\s*and\s*baelt|storebælt)\b/.test(base)) return "denmark-transport";
  if (/\b(sweden|swedish|trafikverket)\b/.test(base)) return "sweden-trafikverket";
  if (/\b(ø?resund|oresund)\b/.test(base)) return "oresund-consortium";
  if (/\b(getlink|eurotunnel|channel\s*tunnel)\b/.test(base)) return "channel-tunnel";
  if (/\b(ncdot|north\s*carolina\s*dot|i[-\s]?77\s*mobility)\b/.test(base)) return "ncdot";
  if (/\b(panynj|port\s*authority\s*of\s*ny)\b/.test(base)) return "panynj";
  if (/\b(mta\s*bridges|triborough\s*bridge)\b/.test(base)) return "mta-bridges";
  if (/\b(nj\s*turnpike|new\s*jersey\s*turnpike|njta)\b/.test(base)) return "njta";
  if (/\b(pa\s*turnpike|pennsylvania\s*turnpike|ptc\b)\b/.test(base)) return "pa-turnpike";
  if (/\b(indiana\s*finance|itr\s*concession|indiana\s*toll\s*road)\b/.test(base)) return "indiana-toll-road";
  if (/\b(chicago\s*skyway|skyway\s*concession)\b/.test(base)) return "chicago-skyway";
  if (/\b(chile|mop\s*chile|autopista\s*central|costanera\s*norte)\b/.test(base)) return "chile-mop";
  if (/\b(mexico|sct\b|sict\b|capufe|fonadin|aleatica)\b/.test(base)) return "mexico-sict";
  if (/\b(brazil|antt\b|artesp|ccr\b|ecorvias|ecorodovias)\b/.test(base)) return "brazil-antt";
  if (/\b(india|nhai\b|national\s*highways\s*authority\s*of\s*india|irb\s*infra)\b/.test(base)) return "india-nhai";

  const stripped = base
    .replace(/\b(authority|department|dept|ministry|state|commission|agency|concession|tollway|turnpike|highway|motorway|corridor|express|lanes?|bridge|tunnel|ppp|llc|inc|ltd|corp|plc|sa|spv|holdings?)\b/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  // Single-letter guard (RT204-09): prevent "Authority A" and "A Authority" from collapsing to the same key
  if (stripped.length <= 1) return base;
  return stripped || base;
}

function detectCurrency(text: string): string | undefined {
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
    if (/\b(norway|oslo|norwegian|nye\s*veier)\b/i.test(text)) return "NOK";
    if (/\b(denmark|danish|storebælt|sund\s*&\s*bælt|copenhagen)\b/i.test(text)) return "DKK";
    return "SEK";
  }
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectUnitScaleFromBanner(text: string): number {
  if (!text) return 1;
  // RT205-02: Strip negated scale phrases, optional traffic modifiers ("in M annual transactions", "in k daily AADT"), and "traffic in M" phrases before matching monetary banner scale!
  const MOD = "(?:(?:annual|daily|monthly|weekly|total|tolled|toll|highway|corridor|passenger|commercial|heavy|gross|net|projected|forecast|actual|average|avg)\\s+)*";
  const cleaned = text
    .replace(/\b(?:not|never|no\s+longer)\s+in\s+(?:(?:usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd|us\$|c\$|a\$|nz\$|hk\$|s\$|mx\$|r\$|nt\$|[$€£¥₹₩])\s*)?(?:billions?|millions?|thousands?|bn|mm|mn|'?000s?|[bmk])\b/gi, " ")
    .replace(/\b(?:traffic|volume|transactions?|vehicles?|trips?|crossings?|aadt)\s+in\s+[bmk]\b/gi, " ")
    .replace(new RegExp(`\\b(?:in\\s+)?[km]\\s*${MOD}(?:vehicles?|vehs?|trips?|transactions?|crossings?|aadt|vkt|vmt|lane[-\\s]?km|lane[-\\s]?miles?|km|miles?|trucks?|cars?|axles?|plazas?|gantries)\\b`, "gi"), " ")
    .replace(/\b(?:vehicles?|vehs?|trips?|transactions?|crossings?|aadt|vkt|vmt|lane[-\s]?km|lane[-\s]?miles?|km|miles?|traffic|volume|throughput|capacity|trucks?|cars?|gantries|plazas?|corridors?|projects?|units?)\s*\(\s*[km]\s*\)/gi, " ");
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
    // RT205-13: Conservative cutoff <= 0.12 avoids 100x cliff at 0.25 vs 0.26 while scaling standard decimals like 0.015 (1.5%) / 0.0325 (3.25%)
    if (Math.abs(raw) > 0 && Math.abs(raw) <= 0.12) return { val: raw * 100, autoScaledSmall: true };
    return { val: raw, autoScaledSmall: false };
  }
  if (Math.abs(raw) > 0 && Math.abs(raw) <= 1.05) return { val: raw * 100, autoScaledSmall: false };
  return { val: raw, autoScaledSmall: false };
}

const MONETARY_KEYS = new Set<MetricKey>([
  "realTollRevenue",
  "managedLanesRevenue",
  "availabilityPaymentRevenue",
  "serviceAreaAncillaryRevenue",
  "totalRevenue",
  "concessionFeeExpense",
  "tollingOpsExpense",
  "routineMaintenanceExpense",
  "gaExpense",
  "totalOpex",
  "ebitda",
  "pavementLifecycleCapex",
  "cashTaxes",
  "cfads",
  "highwayCivilCapex",
  "bridgeTunnelCapex",
  "tollingItsCapex",
  "totalProjectCapex",
  "seniorDebt",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<MetricKey>([
  "corridorUtilizationPct",
  "heavyVehicleSharePct",
  "etcLeakagePct",
  "availabilityRevSharePct",
  "ebitdaMarginPct",
  "ltcPct",
  "tollEscalationCpiPct",
  "igAuthoritySharePct",
  "maxAuthoritySharePct",
]);

const SMALL_PCT_KEYS = new Set<MetricKey>(["etcLeakagePct", "tollEscalationCpiPct"]);

const SIGNED_ALLOWED_KEYS = new Set<MetricKey>(["ebitda", "ebitdaMarginPct", "cfads", "dscr", "llcr", "plcr"]);

function classifyMetricLabel(rawLabel: string, unitHint = ""): { key: MetricKey; priority: number } | null {
  const l = cleanText(rawLabel).toLowerCase();
  const u = cleanText(unitHint).toLowerCase();
  if (!l || l.length < 3 || NON_METRIC_HEADER_RE.test(l)) return null;
  if (/\b(target|covenant|minimum|maximum|threshold|limit|floor|cap|benchmark|guideline|budget\s*variance|delta|diff)\b/.test(l)) {
    return null;
  }

  const PCT_SFX = "(?:\\(?%(?=$|[\\s)/,])|\\b(?:pct|percent|share|mix|rate)\\b)";
  const SLASH_RATIO_RE = /(?:\$|€|£|¥|₹|usd|eur|gbp)?\s*\/\s*(?:veh(?:icle)?|trip|tx|transaction|crossing|km|mile|lane|mo|yr|month|year|day|ebitda|rev(?:enue)?s?|debt(?:\s*service)?|sales|capex|opex)\b|\b(?:net\s*debt|total\s*debt|debt|ev|cfads|capex|opex|ebitda|price)\s*\//i;
  const RATIO_GUARD_RE = new RegExp(`(?:${SLASH_RATIO_RE.source}|\\b(multiple|ratio|growth|ev|per\\s*(?:vehicle|trip|transaction|crossing|km|mile)|pct|percent|margin)\\b|%)`, "i");

  // Ratios, percentages & per-vehicle toll rates FIRST!
  // RT205-09: Exclude sub-segment/service-area EBITDA margins from hijacking corridor EBITDA Margin; accept spaces around `/` in Average Toll / Vehicle!
  if (/\bebitda\s*margin\b/.test(l) && !/\b(service\s*area|rest\s*area|ancillary|retail|segment|sub[-\s]?corridor)\b/.test(l)) return { key: "ebitdaMarginPct", priority: 10 };
  if (/\b(avg|average|blended|realized|effective|weighted\s*avg|total|real[-\s]?toll|managed[-\s]?lane|express[-\s]?lane)\s*(?:toll|tariff|rate|rev(?:enue)?)\s*(?:per\s*(?:veh(?:icle)?|trip|tx|transaction|crossing)|\s*\/\s*(?:veh(?:icle)?|trip|tx|transaction|crossing))\b|\btoll\s*(?:per\s*(?:veh(?:icle)?|trip|crossing)|\(?\s*(?:[$€£]|usd|eur|gbp)?\s*\/\s*(?:veh|trip))/i.test(l)) {
    return { key: "avgTollPerVehicle", priority: 10 };
  }
  if (!/\b(revolver|rcf|credit|liquidity|borrowing|line\s*of\s*credit|letter\s*of\s*credit|\bloc\b|facility\s*limit|debt|loan|bank|commitment|grant|funding|undrawn|capital|bond|note|tranche|equity|ebitda|dsra|cash)\b/.test(l)) {
    if (/\b(corridor|highway|motorway|toll\s*road|lane|bridge|tunnel|roadway|capacity)\s*(?:utilization|utilisation|occupancy)\b/.test(l)) {
      return { key: "corridorUtilizationPct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(heavy[-\\s]?vehicle|commercial\\s*(?:truck|vehicle)|truck|hgv|class\\s*[3-9])\\s*(?:(?:traffic|volume)\\s*)*${PCT_SFX}`, "i").test(l)) {
    return { key: "heavyVehicleSharePct", priority: 10 };
  }
  if (/\b(etc|electronic\s*toll|free[-\s]?flow|video\s*toll|uncollected|collection|toll)\s*(?:revenue\s*)?(?:leakage|evasion|uncollectible\s*rate|bad\s*debt\s*rate)\b/.test(l)) {
    return { key: "etcLeakagePct", priority: 10 };
  }
  if (new RegExp(`\\b(availability(?:\\s*payment)?|contracted|shadow[-\\s]?toll)\\s*(?:(?:rev(?:enue)?|payment)\\s*)*${PCT_SFX}`, "i").test(l)) {
    return { key: "availabilityRevSharePct", priority: 10 };
  }
  if (/\b(toll\s*(?:escalation|indexation)|cpi\s*(?:escalation|indexation)|annual\s*toll\s*increase|tariff\s*escalation)\b/.test(l)) {
    return { key: "tollEscalationCpiPct", priority: 10 };
  }
  if (/\b(ltc|loan[-\s]?to[-\s]?cost|debt[-\s]?to[-\s]?(?:capex|cost))\b/.test(l)) return { key: "ltcPct", priority: 10 };
  if (!/\b(?:non|sub|ex|no|below|not|without|excluding|less|unrated|nr)[-\s]*(?:ig|investment[-\s]*grade)\b/.test(l)) {
    if (new RegExp(`(?<![a-z-])(?:ig|investment[-\\s]?grade)\\s*(?:(?:grantor|authority|sovereign|dot|state|corridor|counterpart(?:y|ies))s?\\s*)*${PCT_SFX}`, "i").test(l)) {
      return { key: "igAuthoritySharePct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(max|top(?:[-\\s]?1)?|largest|single)\\s*(?:(?:grantor|authority|dot|corridor|asset|state|counterpart(?:y|ies))s?\\s*)+(?:concentration|exposure|${PCT_SFX})`, "i").test(l)) {
    return { key: "maxAuthoritySharePct", priority: 10 };
  }

  // Coverage & Tenor (RT205-09: reject Min/Max/Lock-Up/Default covenant rows from hijacking actual DSCR/LLCR/PLCR!)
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
  if (!/\b(maturity\s*year|expiry\s*year|date|fee|royalty|cost|expense)\b/.test(l) && /\b(highway\s*concession|toll\s*road\s*concession|motorway\s*concession|bridge\s*concession|tunnel\s*concession|ppp\s*concession|concession)\s*(?:(?:remaining\s*)?(?:life|tenor|term|maturity|\(?\s*(?:years?|yrs?|months?|mos\.?)\s*\)?))\b/.test(l)) {
    return { key: "concessionLifeYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(debt|senior\s*debt|tifia|pab|loan|facility|bond|tranche)\s*(?:remaining\s*)?(?:tenor|term|maturity)\b/.test(l)) {
    return { key: "debtTenorYrs", priority: 10 };
  }

  // Physical Highway, Bridge & Traffic Specs
  if (!/\b(rev(?:enue)?|capex|cost|expense|fee|tariff|rate|share|pct|percent|%)\b/.test(l)) {
    if (/\b(corridor|highway|motorway|toll\s*road|express\s*lane|bridge|tunnel|route)\s*(?:length|lane[-\s]?km|lane[-\s]?miles?|centerline\s*km|km|miles?)\b|\b(?:total\s*)?(?:lane[-\s]?km|lane[-\s]?miles?)\b/.test(l)) {
      return { key: "corridorLaneKm", priority: 10 };
    }
    if (/\b(aadt|annual\s*average\s*daily\s*traffic|average\s*daily\s*traffic|daily\s*vehicle\s*traffic|daily\s*crossings?)\b/.test(l)) {
      return { key: "aadtVehicles", priority: 10 };
    }
    if (/\b(annual\s*(?:toll\s*)?(?:vehicle\s*)?transactions?|annual\s*(?:tolled\s*)?(?:vehicles?|trips?|crossings?)|total\s*toll\s*transactions?|annual\s*traffic\s*volume)\b/.test(l)) {
      return { key: "annualTransactions", priority: 10 };
    }
  }

  // Revenue Streams
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(total\s*(?:toll\s*road|highway|motorway|corridor|concession|project)?\s*rev(?:enue)?s?|gross\s*toll\s*rev(?:enue)?s?|operating\s*rev(?:enue)?s?|net\s*rev(?:enue)?s?)\b/.test(l) && !/\b(real[-\s]?toll|managed[-\s]?lane|express[-\s]?lane|availability|shadow|service\s*area|ancillary|rest\s*area)\b/.test(l)) {
      return { key: "totalRevenue", priority: 10 };
    }
    if (/\b(real[-\s]?toll|mainline\s*toll|base\s*toll|bridge\s*toll|tunnel\s*toll|general\s*purpose\s*toll|motorway\s*toll)\s*rev(?:enue)?s?\b|\btoll\s*rev(?:enue)?s?\b/.test(l)) {
      return { key: "realTollRevenue", priority: 9 };
    }
    if (/\b(managed[-\s]?lanes?|express[-\s]?lanes?|hot\s*lanes?|dynamic\s*toll(?:ing)?|congestion\s*pricing)\s*(?:toll\s*)?rev(?:enue)?s?\b/.test(l)) {
      return { key: "managedLanesRevenue", priority: 10 };
    }
    if (/\b(availability\s*payment|shadow[-\s]?toll|grantor\s*payment|authority\s*payment|unitary\s*charge)\s*(?:rev(?:enue)?s?)?\b/.test(l)) {
      return { key: "availabilityPaymentRevenue", priority: 10 };
    }
    if (/\b(service\s*area|rest\s*area|motorway\s*plaza|ancillary|fiber\s*right[-\s]?of[-\s]?way|commercial\s*plaza|advertising|other\s*corridor)\s*rev(?:enue)?s?\b/.test(l)) {
      return { key: "serviceAreaAncillaryRevenue", priority: 9 };
    }
  }

  // OpEx & Cash Flow
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(concession\s*(?:fee|royalty|payment|lease)|authority\s*rev(?:enue)?\s*share|grantor\s*rev(?:enue)?\s*share|state\s*rev(?:enue)?\s*share)\b/.test(l)) {
      return { key: "concessionFeeExpense", priority: 10 };
    }
    if (/\b(tolling\s*(?:(?:&|and)\s*highway\s*)?(?:ops|operations?)|highway\s*operations?|etc\s*collection|back[-\s]?office\s*tolling|traffic\s*management|patrol\s*(?:&|and)\s*ops)\s*(?:cost|expense|opex)?\b/.test(l)) {
      return { key: "tollingOpsExpense", priority: 9 };
    }
    if (/\b(routine\s*maintenance|winter\s*(?:ops|operations?|maintenance)|roadway\s*maintenance|o&m\s*(?:cost|expense)|highway\s*maintenance)\b/.test(l) && !/\b(major|lifecycle|capex|resurfacing|rehab\w*)\b/.test(l)) {
      return { key: "routineMaintenanceExpense", priority: 9 };
    }
    if (/\b(g&a|sg&a|general\s*(?:&|and)\s*admin\w*|corporate\s*overhead|spv\s*admin\w*)\b/.test(l)) {
      return { key: "gaExpense", priority: 8 };
    }
    if (/\b(total\s*(?:operating\s*expenses?|opex|o&m)|operating\s*costs?)\b/.test(l)) {
      return { key: "totalOpex", priority: 10 };
    }
    if (/\b(project\s*ebitda|adjusted\s*ebitda|corridor\s*ebitda|concession\s*ebitda|ebitda)\b/.test(l)) {
      return { key: "ebitda", priority: 10 };
    }
    if (/\b(major\s*(?:pavement|maintenance|resurfacing|rehab\w*)|pavement\s*(?:resurfacing|lifecycle|renewal)|bridge\s*lifecycle|mmra\s*(?:funding|deposit|capex)|lifecycle\s*capex|maintenance\s*capex)\b/.test(l)) {
      return { key: "pavementLifecycleCapex", priority: 10 };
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
    if (/\b(highway\s*civil|roadway\s*(?:civil|pavement|construction)|earthworks|pavement\s*construction|lane\s*widening|civil\s*works)\s*capex\b|\bhighway\s*construction\s*cost\b/.test(l)) {
      return { key: "highwayCivilCapex", priority: 9 };
    }
    if (/\b(bridge|viaduct|tunnel|interchange|overpass|underpass|structures?)\s*(?:civil\s*|construction\s*)?capex\b/.test(l)) {
      return { key: "bridgeTunnelCapex", priority: 9 };
    }
    if (/\b(tolling\s*(?:&|and)?\s*its|electronic\s*tolling|etc\s*gantr(?:y|ies)|free[-\s]?flow\s*gantr(?:y|ies)|its\s*systems?|toll\s*plaza)\s*(?:systems?\s*)?capex\b/.test(l)) {
      return { key: "tollingItsCapex", priority: 9 };
    }
  }

  if (!RATIO_GUARD_RE.test(l) && /\b(?:annual\s*|total\s*|senior\s*|project\s*)?debt\s*service\b|\bp&i\s*debt\s*service\b/.test(l)) return { key: "annualDebtService", priority: 10 };
  if (!/%|\b(rate|spread|coupon|yield|interest|amort\w*|fee|ebitda|pct|percent|multiple|ratio|repayment|prepayment|drawdown|proceeds|issuance|refinanc\w*|service)\b/.test(l) && !SLASH_RATIO_RE.test(l) && /\b(senior\s*(?:secured\s*)?debt|project\s*debt|tifia\s*(?:loan|debt)|pab\s*bonds?|private\s*activity\s*bonds?|term\s*loan|total\s*debt|senior\s*notes|toll\s*road\s*bonds?|bonds?\s*outstanding)\b(?!\s*service)/.test(l)) {
    return { key: "seniorDebt", priority: 9 };
  }

  return null;
}

function applyTollRoadUnitConversion(key: MetricKey, rawVal: number, label: string, unitHint: string, sheetScale: number, alreadyScaled = false): number {
  const lbl = label.toLowerCase();
  const u = unitHint.toLowerCase();
  const ctx = `${lbl} ${u}`;
  const ISO_LIST = "usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd";
  if (MONETARY_KEYS.has(key)) {
    if (alreadyScaled) return rawVal;
    // RT205-12: Honor explicit exact/unscaled currency labels so sheet-level $M banner never multiplies exact-USD rows!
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
  if (key === "annualTransactions") {
    // RT205-03: Never double-scale alreadyScaled traffic strings ("120M") and recognize "(in millions)" / "(000s)"!
    if (alreadyScaled) return rawVal;
    if (/\b(?:(?:in\s+)?millions?|m\s*(?:vehicles?|vehs?|trips?|transactions?|crossings?)|million\s*(?:vehicles?|trips?|transactions?|crossings?)|mveh)\b|\(\s*(?:(?:in\s+)?millions?|m\s*(?:veh|tx|trips?)|m)\s*\)/i.test(ctx)) return rawVal * 1e6;
    if (/\b(?:(?:in\s+)?thousands?|k\s*(?:vehicles?|vehs?|trips?|transactions?|crossings?)|thousand\s*(?:vehicles?|trips?|transactions?|crossings?)|'?000s?)\b|\(\s*(?:k\s*(?:veh|tx|trips?)|k|'?000s?)\s*\)/i.test(ctx)) return rawVal * 1e3;
    return rawVal;
  }
  if (key === "aadtVehicles") {
    if (alreadyScaled) return rawVal;
    if (/\b(?:(?:in\s+)?thousands?|k\s*aadt|k\s*veh(?:icle)?s?|'?000s?)\b|\(\s*(?:k|'?000s?)\s*\)/i.test(ctx)) return rawVal * 1e3;
    return rawVal;
  }
  if (key === "corridorLaneKm") {
    // Convert lane-miles / miles to lane-km if explicitly labeled in miles (and not km)
    if (/\b(?:lane[-\s]?miles?|miles?|mi\b)\b/i.test(ctx) && !/\b(?:km|kilomet(?:er|re)s?)\b/i.test(ctx)) {
      return rawVal * 1.609344;
    }
    return rawVal;
  }
  if (key === "dsraMonths") {
    if (/\b(?:years?|yrs?)\b/i.test(ctx) && !/\b(?:months?|mos\.?)\b/i.test(ctx)) return rawVal * 12;
    return rawVal;
  }
  if (key === "concessionLifeYrs" || key === "debtTenorYrs") {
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

function fmtTx(val: number): string {
  if (Math.abs(val) >= 1e6) return `${(val / 1e6).toFixed(2)}M tx`;
  if (Math.abs(val) >= 1e3) return `${(val / 1e3).toFixed(0)}k tx`;
  return `${Math.round(val).toLocaleString("en-US")} tx`;
}

function recordMetric(
  state: TollRoadExtractedState,
  key: MetricKey,
  value: number,
  ref: TollRoadCellRef,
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

function detectCorridorType(text: string): TollRoadMetrics["corridorType"] {
  if (/\b(managed\s*lanes?|express\s*lanes?|hot\s*lanes?|i[-\s]?(?:66|95|495|77)|lbj\s*express|dynamic\s*toll)\b/i.test(text)) return "MANAGED_LANES";
  if (/\b(toll\s*bridge|toll\s*tunnel|ø?resund|oresund|channel\s*tunnel|getlink|viaduct\s*ppp|bridge\s*concession|tunnel\s*concession)\b/i.test(text)) return "BRIDGE_TUNNEL_PPP";
  if (/\b(availability\s*payment\s*highway|availability\s*ppp|shadow[-\s]?toll)\b/i.test(text)) return "AVAILABILITY_HIGHWAY";
  if (/\b(toll\s*road|tollway|turnpike|motorway|autoroute|autopista|autostrada|407\s*etr|transurban|vinci\s*autoroutes|abertis|highway\s*concession)\b/i.test(text)) return "TOLL_MOTORWAY";
  return "UNKNOWN";
}

function normalizeMultiCcyNumericText(trimmed: string): string {
  // RT205-11: Support trailing kr/kr., leading kr., and "-A$ (500)" / "-$ (500)" / "-€ (500)" negated parenthetical currency strings!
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
    const p = parseFinancialNumber(trimmed) ?? parseFinancialNumber(normalizeMultiCcyNumericText(trimmed));
    if (p !== null) {
      const n = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(n)) return { value: n, alreadyScaled: p.scaleMultiplier > 1n, rawStr: trimmed };
    }
  }
  return null;
}

function extractFromXlsx(wb: XlsxWorkbookModel, opts: TollRoadAuditOptions): TollRoadExtractedState {
  const state: TollRoadExtractedState = {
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
    tollRoadEvidenceScore: 0,
  };

  let fullBannerText = "";
  // RT205-08: Deduplicate authorities across sheets (Summary sheet wins over Detail sheet)
  const authByKey = new Map<string, { idx: number; isSummary: boolean }>();

  const normalizeShareSlice = (sheet: XlsxWorkbookModel["sheets"][number], startIdx: number) => {
    const slice = state.authorities.slice(startIdx);
    const unformattedShares = slice.filter((a) => {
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
        for (const a of unformattedShares) {
          a.sharePct = a.sharePct! * 100;
        }
      }
    }
  };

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
    if (TOLLROAD_EVIDENCE_RE.test(sheetBanner)) state.tollRoadEvidenceScore += 2;
    if (NON_TOLLROAD_DOMAIN_RE.test(sheetBanner)) state.nonTollRoadDomainPenalty = true;
    if (NON_TOLLROAD_DOMAIN_RE.test(titleBanner) && !/\b(toll\s*road|tollway|turnpike|motorway|autoroute|managed\s*lanes?|express\s*lanes?|highway\s*concession|toll\s*bridge|toll\s*tunnel)\b/i.test(titleBanner)) {
      state.nonTollRoadBannerPenalty = true;
    }

    const sheetScale = detectUnitScaleFromBanner(sheetBanner);
    if (!state.currencyExplicit) {
      const detCcy = detectCurrency(sheetBanner);
      if (detCcy && (isSummarySheet || state.currency === "USD")) state.currency = detCcy;
    }

    const periodMatch = sheetBanner.match(/\b((?:FY|CY|Q[1-4]|LTM|TTM)\s*20\d{2}[AE]?|20\d{2}[AE]?)\b/i);
    if (periodMatch && (isSummarySheet || state.periodLabel === "Current Period")) {
      state.periodLabel = periodMatch[1]!.toUpperCase();
    }

    // Track column headers for multi-period tables
    const colHeaders = new Map<number, string>();
    let activeSchedule: {
      nameCol: number;
      ratingCol?: number;
      txCol?: number;
      revCol?: number;
      shareCol?: number;
      revHeaderScale: number;
      txHeaderScale: number;
      sheetStartIdx: number;
    } | null = null;
    const sheetStartIdx = state.authorities.length;

    const negSeen = new Set<string>();
    const pushNegUnique = (label: string, value: number, ref: TollRoadCellRef) => {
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
      // RT205-05: Only credit body rows with numeric data (or top banner rows) toward tollRoadEvidenceScore so incidental note rows on an Airport sheet cannot bypass domain gating!
      if (TOLLROAD_EVIDENCE_RE.test(rowText) && (numCells.length > 0 || r <= 4)) state.tollRoadEvidenceScore += 1;
      if (NON_TOLLROAD_DOMAIN_RE.test(rowText)) state.nonTollRoadDomainPenalty = true;

      if (!state.currencyExplicit) {
        for (const c of cells) {
          const fmtCcy = detectCurrency(c.numFmt ?? "");
          if (fmtCcy && (isSummarySheet || state.currency === "USD")) {
            state.currency = fmtCcy;
            break;
          }
          const rawV = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
          if (typeof rawV === "string") {
            const valCcy = detectCurrency(rawV);
            if (valCcy && (isSummarySheet || state.currency === "USD")) {
              state.currency = valCcy;
              break;
            }
          }
        }
      }

      // Detect period header row
      if (numCells.length === 0 && textCells.length >= 2) {
        const periodCols = textCells.filter((t) => /\b(fy|cy|q[1-4]|ltm|ttm|20\d{2}|base\s*case|actual|projected|forecast)\b/i.test(t.text));
        if (periodCols.length >= 1) {
          for (const tc of textCells) colHeaders.set(tc.cell.col, tc.text);
        }
      }

      // Detect Grantor / Authority / Corridor Schedule Header
      if (textCells.length >= 2 && numCells.length === 0) {
        const nameHdr = textCells.find((t) => SCHEDULE_HEADER_AUTHORITY_RE.test(t.text));
        const ratingHdr = textCells.find((t) => t !== nameHdr && SCHEDULE_HEADER_RATING_RE.test(t.text));
        const txHdr = textCells.find((t) => t !== nameHdr && t !== ratingHdr && SCHEDULE_HEADER_TX_RE.test(t.text));
        const revHdr = textCells.find((t) => t !== nameHdr && t !== ratingHdr && t !== txHdr && SCHEDULE_HEADER_REV_RE.test(t.text));
        const shareHdr = textCells.find((t) => t !== nameHdr && t !== ratingHdr && t !== txHdr && t !== revHdr && SCHEDULE_HEADER_SHARE_RE.test(t.text));
        if (nameHdr && (ratingHdr || shareHdr || revHdr || txHdr)) {
          if (activeSchedule) normalizeShareSlice(sheet, activeSchedule.sheetStartIdx);
          const revScale = revHdr ? detectUnitScaleFromBanner(revHdr.text) : 1;
          const txScale = txHdr && /\b(m\b|millions?)\b|\(\s*m\s*\)/i.test(txHdr.text)
            ? 1e6
            : txHdr && /\b(k\b|thousands?)\b|\(\s*k\s*\)/i.test(txHdr.text)
              ? 1e3
              : 1;
          activeSchedule = {
            nameCol: nameHdr.cell.col,
            ratingCol: ratingHdr?.cell.col,
            txCol: txHdr?.cell.col,
            revCol: revHdr?.cell.col,
            shareCol: shareHdr?.cell.col,
            revHeaderScale: revScale > 1 ? revScale : sheetScale,
            txHeaderScale: txScale,
            sheetStartIdx: state.authorities.length,
          };
          continue;
        }
      }

      // Parse Grantor / Authority schedule row
      if (activeSchedule) {
        const nameCell = cells.find((c) => c.col === activeSchedule!.nameCol);
        const rawName = nameCell ? cleanText(String(nameCell.evaluatedValue ?? nameCell.cachedValue ?? "")) : "";
        const ratingCell = activeSchedule.ratingCol ? cells.find((c) => c.col === activeSchedule!.ratingCol) : undefined;
        const ratingRawVal = ratingCell ? (ratingCell.evaluatedValue !== undefined ? ratingCell.evaluatedValue : ratingCell.cachedValue) : undefined;
        const ratingText = typeof ratingRawVal === "string" ? cleanText(ratingRawVal) : undefined;
        const hasValidRatingCell = Boolean(ratingText && classifyRatingIG(ratingText).normalized !== undefined);
        // RT205-04: Close unclosed activeSchedule BEFORE total-row skipping whenever we hit a KPI row (e.g. DSCR, Senior Debt, Total Project CapEx)!
        if (rawName && !hasValidRatingCell && classifyMetricLabel(rawName) !== null) {
          normalizeShareSlice(sheet, activeSchedule.sheetStartIdx);
          activeSchedule = null;
        } else if (!rawName || /^(?:grand\s*total|total|subtotal|sum|weighted\s*avg|average|portfolio|all\s*(?:authorities|corridors|grantors))\b/i.test(rawName)) {
          if (/^(?:grand\s*total|total|subtotal|sum)\b/i.test(rawName)) {
            normalizeShareSlice(sheet, activeSchedule.sheetStartIdx);
            activeSchedule = null;
          }
          continue;
        } else {
          const txCell = activeSchedule.txCol ? cells.find((c) => c.col === activeSchedule!.txCol) : undefined;
          const revCell = activeSchedule.revCol ? cells.find((c) => c.col === activeSchedule!.revCol) : undefined;
          const shareCell = activeSchedule.shareCol ? cells.find((c) => c.col === activeSchedule!.shareCol) : undefined;
          const txNum = txCell ? getNumericCellValue(txCell) : null;
          const revNum = revCell ? getNumericCellValue(revCell) : null;
          const shareNum = shareCell ? getNumericCellValue(shareCell) : null;
          const ratingInfo = ratingText ? classifyRatingIG(ratingText) : extractParentheticalRatingFromName(rawName);

          if (txNum || revNum || shareNum || ratingInfo.normalized) {
            const refs: TollRoadCellRef[] = [];
            if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: rawName });
            let txVal: number | undefined;
            let txRef: TollRoadCellRef | undefined;
            if (txNum && txCell) {
              txVal = txNum.alreadyScaled ? txNum.value : txNum.value * activeSchedule.txHeaderScale;
              txRef = { sheet: sheet.name, address: txCell.address, label: `${rawName} Transactions` };
              refs.push(txRef);
              if (txVal < 0) pushNegUnique(`${rawName} Transactions`, txVal, txRef);
            }
            let revVal: number | undefined;
            let revRef: TollRoadCellRef | undefined;
            if (revNum && revCell) {
              revVal = revNum.alreadyScaled ? revNum.value : revNum.value * activeSchedule.revHeaderScale;
              revRef = { sheet: sheet.name, address: revCell.address, label: `${rawName} Revenue` };
              refs.push(revRef);
              if (revVal < 0) pushNegUnique(`${rawName} Revenue`, revVal, revRef);
            }
            let shareVal: number | undefined;
            let shareRef: TollRoadCellRef | undefined;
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
            const grp = normalizeAuthorityGroup(rawName);
            const authRowObj: TollRoadAuthorityRow = {
              authority: rawName,
              authorityGroup: grp,
              creditRating: ratingInfo.normalized,
              isInvestmentGrade: ratingInfo.isIG,
              annualTransactions: txVal,
              annualRevenue: revVal,
              sharePct: shareVal,
              refs,
              txRef,
              revenueRef: revRef,
              shareRef,
            };
            const authKey = rawName.toLowerCase();
            const existingAuth = authByKey.get(authKey);
            if (!existingAuth) {
              authByKey.set(authKey, { idx: state.authorities.length, isSummary: isSummarySheet });
              state.authorities.push(authRowObj);
            } else if (isSummarySheet && !existingAuth.isSummary) {
              state.authorities[existingAuth.idx] = authRowObj;
              existingAuth.isSummary = true;
            }
            continue;
          }
        }
      }

      // Standard KPI row extraction
      if (textCells.length === 0 || numCells.length === 0) continue;
      const labelCell = textCells[0]!;
      const labelText = labelCell.text;
      if (labelText.length > 140) continue;

      const unitCell = textCells.find((t) => t.cell.col > labelCell.cell.col && t.text.length <= 24 && /^(?:[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|sek|nok|dkk|%|x|yrs?|years?|mos?\.?|months?|km|miles?|lane[-\s]?km|aadt|m|k|mm|mn|bn|m\s*veh|k\s*veh|\/veh)/i.test(t.text));
      const unitHint = unitCell?.text ?? "";

      const classified = classifyMetricLabel(labelText, unitHint);
      if (!classified) continue;

      // Pick rightmost valid numeric column (latest period) or first after label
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
        finalVal = applyTollRoadUnitConversion(
          classified.key,
          finalVal,
          labelText,
          `${unitHint} ${colHdr}`,
          cellScale > 1 ? cellScale : sheetScale,
          chosen.alreadyScaled,
        );
      }

      const ref: TollRoadCellRef = { sheet: sheet.name, address: chosenCell.address, label: labelText };
      if (!SIGNED_ALLOWED_KEYS.has(classified.key) && finalVal < 0) {
        pushNegUnique(labelText, finalVal, ref);
      }
      if (classified.key === "availabilityPaymentRevenue" && /\b(availability\s*payment|shadow[-\s]?toll|unitary\s*charge)\b/i.test(labelText)) {
        state.availabilityExplicit = true;
      }
      if (classified.key === "availabilityRevSharePct" && /\b(availability|shadow[-\s]?toll)\b/i.test(labelText)) {
        state.availabilityExplicit = true;
      }
      const recorded = recordMetric(state, classified.key, finalVal, ref, isSummarySheet, classified.priority);
      if (recorded && classified.key === "avgTollPerVehicle") {
        const ll = labelText.toLowerCase();
        state.avgTollScope = /\b(managed[-\s]?lane|express[-\s]?lane|hot\s*lane|dynamic)\b/.test(ll)
          ? "managed"
          : /\b(real[-\s]?toll|mainline|base\s*toll|bridge|tunnel)\b/.test(ll)
            ? "real_toll"
            : /\b(total|all[-\s]?in|blended|corridor|average|avg)\b/.test(ll)
              ? "total"
              : "ambiguous";
      }
    }

    // Per-table column-wide unformatted decimal share normalization (RT203-14, RT204-08, RT205-08!)
    if (activeSchedule) {
      normalizeShareSlice(sheet, activeSchedule.sheetStartIdx);
    } else if (state.authorities.length > sheetStartIdx) {
      normalizeShareSlice(sheet, sheetStartIdx);
    }
  }

  state.corridorType = detectCorridorType(fullBannerText);
  return state;
}

function extractFromPdf(pdf: PdfExtractionResult, opts: TollRoadAuditOptions): TollRoadExtractedState {
  const state: TollRoadExtractedState = {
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
    tollRoadEvidenceScore: 0,
  };

  let fullBannerText = `${pdf.fileName} `;
  const pdfNegSeen = new Set<string>();
  const pushPdfNegUnique = (label: string, value: number, ref: TollRoadCellRef) => {
    const k = `${ref.sheet}!${ref.address}`;
    if (pdfNegSeen.has(k)) return;
    pdfNegSeen.add(k);
    state.negativeFindings.push({ label, value, ref });
  };

  for (const tbl of pdf.tables ?? []) {
    const tBanner = `${tbl.title ?? ""} ${(tbl.headers ?? []).join(" ")}`;
    fullBannerText += `${tBanner} `;
    if (TOLLROAD_EVIDENCE_RE.test(tBanner)) state.tollRoadEvidenceScore += 2;
    if (NON_TOLLROAD_DOMAIN_RE.test(tBanner)) state.nonTollRoadDomainPenalty = true;

    const rawBs = Number(tbl.bannerScale ?? 1n);
    const tblScale = rawBs > 1 ? rawBs : detectUnitScaleFromBanner(tBanner);
    // RT205-11: Do not overwrite an already-detected non-USD currency from a primary KPI table with a later schedule table's column symbol!
    if (!state.currencyExplicit && state.currency === "USD") {
      const det = detectCurrency(tBanner);
      if (det) state.currency = det;
    }
    const pm = tBanner.match(/\b((?:FY|CY|Q[1-4]|LTM|TTM)\s*20\d{2}[AE]?|20\d{2}[AE]?)\b/i);
    if (pm && state.periodLabel === "Current Period") state.periodLabel = pm[1]!.toUpperCase();

    const hdrs = tbl.headers ?? [];
    const isAuthTable =
      hdrs.some((h) => SCHEDULE_HEADER_AUTHORITY_RE.test(h)) &&
      hdrs.some((h) => SCHEDULE_HEADER_SHARE_RE.test(h) || SCHEDULE_HEADER_REV_RE.test(h) || SCHEDULE_HEADER_TX_RE.test(h) || SCHEDULE_HEADER_RATING_RE.test(h));

    const tblStartIdx = state.authorities.length;

    if (isAuthTable) {
      const shareColIdx = hdrs.findIndex((h) => SCHEDULE_HEADER_SHARE_RE.test(h));
      const revColIdx = hdrs.findIndex((h) => SCHEDULE_HEADER_REV_RE.test(h));
      const txColIdx = hdrs.findIndex((h) => SCHEDULE_HEADER_TX_RE.test(h));
      const revColScale = revColIdx >= 0 ? detectUnitScaleFromBanner(hdrs[revColIdx]!) : 1;
      const effRevScale = revColScale > 1 ? revColScale : tblScale;
      const txColScale = txColIdx >= 0 && /\b(m\b|millions?)\b|\(\s*m\s*\)/i.test(hdrs[txColIdx]!)
        ? 1e6
        : txColIdx >= 0 && /\b(k\b|thousands?)\b|\(\s*k\s*\)/i.test(hdrs[txColIdx]!)
          ? 1e3
          : 1;

      for (const row of tbl.rows ?? []) {
        const name = cleanText(row.label ?? "");
        if (!name || /^(?:grand\s*total|total|subtotal|sum|weighted\s*avg|average)\b/i.test(name)) continue;
        const ratingInfo = extractParentheticalRatingFromName(name);
        let shareVal: number | undefined;
        let shareRawPct = false;
        let revVal: number | undefined;
        let txVal: number | undefined;
        const refs: TollRoadCellRef[] = [];
        let shareRef: TollRoadCellRef | undefined;
        let revRef: TollRoadCellRef | undefined;
        let txRef: TollRoadCellRef | undefined;

        for (const c of row.cells ?? []) {
          const v = Number(c.parsed.valueMicro) / 1_000_000;
          if (!Number.isFinite(v)) continue;
          const ref: TollRoadCellRef = { sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}C${c.colIndex + 1}`, label: `${name} ${c.colHeader ?? ""}`.trim() };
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
          } else if (c.colIndex === txColIdx || (txColIdx < 0 && SCHEDULE_HEADER_TX_RE.test(c.colHeader ?? ""))) {
            txVal = c.parsed.scaleMultiplier > 1n ? v : v * txColScale;
            txRef = ref;
            refs.push(ref);
            if (txVal < 0) pushPdfNegUnique(`${name} Transactions`, txVal, ref);
          }
        }
        if (shareVal !== undefined || revVal !== undefined || txVal !== undefined || ratingInfo.normalized) {
          const rowObj: TollRoadAuthorityRow & { _rawPct?: boolean } = {
            authority: name,
            authorityGroup: normalizeAuthorityGroup(name),
            creditRating: ratingInfo.normalized,
            isInvestmentGrade: ratingInfo.isIG,
            annualTransactions: txVal,
            annualRevenue: revVal,
            sharePct: shareVal,
            refs,
            txRef,
            revenueRef: revRef,
            shareRef,
            _rawPct: shareRawPct,
          };
          state.authorities.push(rowObj);
        }
      }

      // Per-table decimal share scaling in PDF (RT204-07!)
      const tblAuths = state.authorities.slice(tblStartIdx) as Array<TollRoadAuthorityRow & { _rawPct?: boolean }>;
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

    // KPI table rows — pick rightmost (latest period) cell on multi-period tables (RT204-07!)
    for (const row of tbl.rows ?? []) {
      const lbl = cleanText(row.label ?? "");
      if (!lbl) continue;
      if (TOLLROAD_EVIDENCE_RE.test(lbl)) state.tollRoadEvidenceScore += 1;
      if (NON_TOLLROAD_DOMAIN_RE.test(lbl)) state.nonTollRoadDomainPenalty = true;
      const classified = classifyMetricLabel(lbl);
      if (!classified) continue;
      const validCells = (row.cells ?? []).filter((c) => Number.isFinite(Number(c.parsed.valueMicro) / 1_000_000));
      if (validCells.length === 0) continue;
      const cell = validCells.reduce((best, cur) => (cur.colIndex >= best.colIndex ? cur : best), validCells[0]!);
      if (!state.currencyExplicit && state.currency === "USD") {
        const det = detectCurrency(cell.rawText) ?? detectCurrency(cell.colHeader ?? "");
        if (det) state.currency = det;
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
        finalVal = applyTollRoadUnitConversion(
          classified.key,
          rawVal,
          lbl,
          cell.colHeader ?? "",
          hdrScale > 1 ? hdrScale : tblScale,
          cell.parsed.scaleMultiplier > 1n,
        );
      }
      const ref: TollRoadCellRef = { sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}C${cell.colIndex + 1}`, label: lbl };
      if (!SIGNED_ALLOWED_KEYS.has(classified.key) && finalVal < 0) {
        pushPdfNegUnique(lbl, finalVal, ref);
      }
      if (classified.key === "availabilityPaymentRevenue" && /\b(availability\s*payment|shadow[-\s]?toll|unitary\s*charge)\b/i.test(lbl)) {
        state.availabilityExplicit = true;
      }
      if (classified.key === "availabilityRevSharePct" && /\b(availability|shadow[-\s]?toll)\b/i.test(lbl)) {
        state.availabilityExplicit = true;
      }
      const recorded = recordMetric(state, classified.key, finalVal, ref, true, classified.priority);
      if (recorded && classified.key === "avgTollPerVehicle") {
        const ll = lbl.toLowerCase();
        state.avgTollScope = /\b(managed[-\s]?lane|express[-\s]?lane|hot\s*lane|dynamic)\b/.test(ll)
          ? "managed"
          : /\b(real[-\s]?toll|mainline|base\s*toll|bridge|tunnel)\b/.test(ll)
            ? "real_toll"
            : /\b(total|all[-\s]?in|blended|corridor|average|avg)\b/.test(ll)
              ? "total"
              : "ambiguous";
      }
    }
  }

  for (const nc of pdf.narrativeClaims ?? []) {
    const txt = nc.contextSnippet ?? "";
    fullBannerText += `${txt} `;
    if (TOLLROAD_EVIDENCE_RE.test(txt)) state.tollRoadEvidenceScore += 1;
    if (NON_TOLLROAD_DOMAIN_RE.test(txt)) state.nonTollRoadDomainPenalty = true;
  }

  state.corridorType = detectCorridorType(fullBannerText);
  return state;
}

function evaluateTollRoadState(
  state: TollRoadExtractedState,
  sourceName: string,
  sourceType: "xlsx" | "pdf",
  opts: TollRoadAuditOptions = {},
): TollRoadAuditReport {
  const materiality = Math.max(0, opts.materiality ?? 1000);
  const minUtil = opts.minUtilPct ?? 55.0;
  const failUtil = Math.min(35.0, minUtil);
  const maxLeakage = opts.maxLeakagePct ?? 3.5;
  const failLeakage = Math.max(7.5, maxLeakage);
  const minEbitdaMargin = opts.minEbitdaMarginPct ?? 65.0;
  const failEbitdaMargin = Math.min(40.0, minEbitdaMargin);
  const maxLtc = opts.maxLtcPct ?? 68.0;
  const failLtc = Math.max(78.0, maxLtc);
  const minDscr = opts.minDscr ?? 1.35;
  const failDscr = Math.min(1.15, minDscr);
  const minLlcr = opts.minLlcr ?? 1.45;
  const failLlcr = Math.min(1.20, minLlcr);
  const minDsraMos = opts.minDsraMonths ?? 6.0;
  const failDsraMos = Math.min(3.0, minDsraMos);
  const minTail = opts.minConcessionTailYrs ?? 7.0;
  const minIgAuth = opts.minIgAuthorityPct ?? 75.0;
  const failIgAuth = Math.min(45.0, minIgAuth);
  const maxSingleAuth = opts.maxSingleAuthorityPct ?? 60.0;
  const failSingleAuth = Math.max(85.0, maxSingleAuth);

  const ccy = state.currency;
  const checks: TollRoadCheck[] = [];
  const warnings: string[] = [...state.warnings];

  const v = (k: MetricKey): number | undefined => state[k]?.value;
  const refOf = (...keys: MetricKey[]): TollRoadCellRef[] => {
    const out: TollRoadCellRef[] = [];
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

  // Derived metrics
  const laneKmVal = v("corridorLaneKm");
  const aadtVal = v("aadtVehicles");
  const txVal = v("annualTransactions");
  const utilVal = v("corridorUtilizationPct");
  const totalRevVal = v("totalRevenue");
  const availRevVal = v("availabilityPaymentRevenue");
  const availShareVal =
    v("availabilityRevSharePct") ??
    (availRevVal !== undefined && totalRevVal !== undefined && totalRevVal > 0 ? (availRevVal / totalRevVal) * 100 : undefined);

  const ebitdaVal =
    v("ebitda") ?? (totalRevVal !== undefined && v("totalOpex") !== undefined ? totalRevVal - v("totalOpex")! : undefined);
  const ebitdaMarginVal =
    v("ebitdaMarginPct") ?? (ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0 ? (ebitdaVal / totalRevVal) * 100 : undefined);
  const cfadsVal =
    v("cfads") ??
    (ebitdaVal !== undefined && (v("pavementLifecycleCapex") !== undefined || v("cashTaxes") !== undefined)
      ? ebitdaVal - (v("pavementLifecycleCapex") ?? 0) - (v("cashTaxes") ?? 0)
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

  // Authority schedule aggregation (clamp negative shares to 0 while still flagging TRD-NEG!)
  let igAuthShareVal = v("igAuthoritySharePct");
  let maxAuthShareVal = v("maxAuthoritySharePct");
  let derivedIgShareVal: number | undefined;
  let derivedTopShareVal: number | undefined;
  let maxAuthName = "";
  let authShareSum: number | undefined;
  let hasNegAuthShare = false;

  if (state.authorities.length > 0) {
    const revTotal = state.authorities.reduce((s, a) => s + Math.max(0, a.annualRevenue ?? 0), 0);
    const txTotal = state.authorities.reduce((s, a) => s + Math.max(0, a.annualTransactions ?? 0), 0);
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
      } else if (txTotal > 0 && a.annualTransactions !== undefined) {
        w = (Math.max(0, a.annualTransactions) / txTotal) * 100;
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
    laneKmVal, aadtVal, txVal, utilVal, v("heavyVehicleSharePct"), v("etcLeakagePct"),
    totalRevVal, v("totalOpex"), ebitdaVal, cfadsVal, v("totalProjectCapex"),
    v("seniorDebt"), dscrVal, v("llcr"), dsraMonthsVal, v("concessionLifeYrs"),
  ].filter((x) => x !== undefined).length;

  const tollRoadSpecificCount = [
    laneKmVal !== undefined && laneKmVal > 0 ? 1 : undefined,
    aadtVal !== undefined && aadtVal > 0 ? 1 : undefined,
    txVal !== undefined && txVal > 0 ? 1 : undefined,
    v("etcLeakagePct"),
    v("realTollRevenue"),
    v("managedLanesRevenue"),
    state.availabilityExplicit ? availRevVal : undefined,
    v("highwayCivilCapex"),
    v("bridgeTunnelCapex"),
    v("tollingItsCapex"),
    v("pavementLifecycleCapex"),
  ].filter((x) => x !== undefined).length;

  // RT205-05: When nonTollRoadDomainPenalty is set (Airport / Commuter Rail Tunnel / Seaport / etc.), require BOTH strong toll-road evidence (>= 3) AND >= 2 toll-road-specific metrics; if the sheet title itself belongs to another domain (e.g. Airport Access / Commuter Rail Tunnel), require explicit toll revenue or ETC leakage!
  const hasExplicitTollOps =
    v("realTollRevenue") !== undefined ||
    v("managedLanesRevenue") !== undefined ||
    v("etcLeakagePct") !== undefined;
  const isInsufficient =
    coreMetricCount < 3 ||
    (state.nonTollRoadBannerPenalty && !hasExplicitTollOps) ||
    (state.nonTollRoadDomainPenalty && (state.tollRoadEvidenceScore < 3 || tollRoadSpecificCount < 2)) ||
    (state.tollRoadEvidenceScore === 0 && tollRoadSpecificCount < 2);

  // 1. TRD-01: Corridor Traffic Volume, Lane-km Capacity, AADT, Heavy Mix & ETC Leakage
  const hgvVal = v("heavyVehicleSharePct");
  const leakVal = v("etcLeakagePct");
  if (laneKmVal !== undefined || aadtVal !== undefined || txVal !== undefined || utilVal !== undefined || hgvVal !== undefined || leakVal !== undefined) {
    let status: TollRoadCheckStatus = "PASS";
    const notes: string[] = [];

    if (laneKmVal !== undefined) {
      if (laneKmVal <= 0) {
        status = "FAIL";
        notes.push(`Corridor ${laneKmVal} lane-km (<= 0)`);
      } else {
        notes.push(`${laneKmVal.toFixed(1)} lane-km`);
      }
    }
    if (aadtVal !== undefined) {
      if (aadtVal <= 0) {
        status = "FAIL";
        notes.push(`AADT ${aadtVal} (<= 0)`);
      } else {
        notes.push(`AADT ${Math.round(aadtVal).toLocaleString("en-US")}`);
      }
    }
    if (txVal !== undefined) {
      if (txVal <= 0) {
        status = "FAIL";
        notes.push(`Transactions ${txVal} (<= 0)`);
      } else {
        notes.push(`Traffic ${fmtTx(txVal)}`);
      }
    }
    if (utilVal !== undefined) {
      notes.push(`Util ${utilVal.toFixed(1)}%`);
      if (utilVal > 105.0 || utilVal < failUtil) status = "FAIL";
      else if ((utilVal > 95.0 || utilVal < minUtil) && status === "PASS") status = "WATCH";
    }
    if (hgvVal !== undefined) {
      notes.push(`Heavy Veh ${hgvVal.toFixed(1)}%`);
      if (hgvVal < 0 || hgvVal > 100.5) status = "FAIL";
    }
    if (leakVal !== undefined) {
      notes.push(`ETC Leakage ${leakVal.toFixed(2)}%`);
      if (leakVal > failLeakage || leakVal < 0) status = "FAIL";
      else if (leakVal > maxLeakage && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "TRD-01",
      category: "Traffic & Corridor Physics",
      title: "Corridor Lane-km, AADT Traffic, Utilization & ETC Leakage",
      status,
      expected: `Util ${minUtil.toFixed(0)}–95%, ETC Leakage <= ${maxLeakage.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Highway corridor physical capacity, AADT traffic volume, and electronic toll collection efficiency satisfy institutional toll-road benchmarks (${notes.join("; ")}).`
          : `Corridor utilization shortfall/congestion, invalid traffic/lane-km spec, or elevated ETC toll leakage (${notes.join("; ")}).`,
      refs: refOf("corridorLaneKm", "aadtVehicles", "annualTransactions", "corridorUtilizationPct", "heavyVehicleSharePct", "etcLeakagePct"),
    });
  }

  // 2. TRD-02: Real-Toll, Managed-Lanes, Availability-Payment & Ancillary Revenue Stack Tie
  const revComps = [
    { label: "Real-Toll", val: v("realTollRevenue") },
    { label: "Managed-Lanes", val: v("managedLanesRevenue") },
    { label: "Availability Payment", val: v("availabilityPaymentRevenue") },
    { label: "Service Area & Ancillary", val: v("serviceAreaAncillaryRevenue") },
  ].filter((x) => x.val !== undefined);

  const canCheckTxRev =
    txVal !== undefined &&
    v("avgTollPerVehicle") !== undefined &&
    (totalRevVal !== undefined || v("realTollRevenue") !== undefined || v("managedLanesRevenue") !== undefined);

  if ((totalRevVal !== undefined && revComps.length > 0) || canCheckTxRev) {
    const sumRev = revComps.reduce((a, b) => a + b.val!, 0);
    let status: TollRoadCheckStatus = "PASS";
    let detail = "";
    let hasTotalRevPart = false;

    if (totalRevVal !== undefined && revComps.length > 0) {
      hasTotalRevPart = true;
      const diff = sumRev - totalRevVal;
      const singleExceeds = revComps.some((c) => c.val! - totalRevVal > materiality);
      if (singleExceeds) {
        status = "FAIL";
        detail = `Single highway revenue stream exceeds Total Corridor Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      } else if (revComps.length >= 2) {
        if (Math.abs(diff) > materiality) {
          status = "FAIL";
          detail = `Sum of highway revenue streams (${fmtMoney(sumRev, ccy)}) differs from Total Revenue (${fmtMoney(totalRevVal, ccy)}) by ${fmtMoney(diff, ccy)}.`;
        } else {
          detail = `Highway revenue stack ties cleanly (${revComps.map((c) => `${c.label} ${fmtMoney(c.val!, ccy)}`).join(" + ")} = ${fmtMoney(totalRevVal, ccy)}).`;
        }
      } else {
        detail = `Reported stream ${revComps[0]!.label} (${fmtMoney(revComps[0]!.val!, ccy)}) is bounded within Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      }
    }

    let txMismatch = false;
    let txExpectedStr: string | undefined;
    let txActualStr: string | undefined;
    if (canCheckTxRev) {
      const calcRev = txVal! * v("avgTollPerVehicle")!;
      const scope = state.avgTollScope ?? "ambiguous";
      const tolOf = (refV: number) => Math.max(materiality, 0.05 * Math.max(Math.abs(refV), Math.abs(calcRev)));
      const matchesTotal = totalRevVal !== undefined && Math.abs(calcRev - totalRevVal) <= tolOf(totalRevVal);
      const matchesReal = v("realTollRevenue") !== undefined && Math.abs(calcRev - v("realTollRevenue")!) <= tolOf(v("realTollRevenue")!);
      const matchesManaged = v("managedLanesRevenue") !== undefined && Math.abs(calcRev - v("managedLanesRevenue")!) <= tolOf(v("managedLanesRevenue")!);
      let okTie: boolean;
      let targetRev: number;
      if (scope === "real_toll" && v("realTollRevenue") !== undefined) {
        okTie = matchesReal;
        targetRev = v("realTollRevenue")!;
      } else if (scope === "managed" && v("managedLanesRevenue") !== undefined) {
        okTie = matchesManaged;
        targetRev = v("managedLanesRevenue")!;
      } else if (scope === "total" && totalRevVal !== undefined) {
        okTie = matchesTotal;
        targetRev = totalRevVal;
      } else {
        okTie = matchesTotal || matchesReal || matchesManaged;
        targetRev = totalRevVal ?? v("realTollRevenue") ?? v("managedLanesRevenue")!;
      }
      if (!okTie) {
        status = "FAIL";
        txMismatch = true;
        txExpectedStr = fmtMoney(calcRev, ccy);
        txActualStr = fmtMoney(targetRev, ccy);
        const txMsg = `Implied Transactions × Avg Toll/Vehicle (${txExpectedStr}) diverges from reported ${scope === "real_toll" ? "real-toll" : scope === "managed" ? "managed-lanes" : "total corridor"} revenue (${txActualStr}).`;
        detail = hasTotalRevPart ? `${detail} ${txMsg}` : txMsg;
      } else if (!hasTotalRevPart) {
        detail = `Annual transactions × average toll/vehicle reconciliation verified (${fmtMoney(calcRev, ccy)}).`;
      }
    }

    checks.push({
      id: "TRD-02",
      category: "Toll & Availability Revenue",
      title: "Real-Toll, Managed-Lanes, Availability & Ancillary Revenue Reconciliation",
      status,
      expected: txMismatch && txExpectedStr ? txExpectedStr : totalRevVal !== undefined ? fmtMoney(totalRevVal, ccy) : fmtMoney(txVal! * v("avgTollPerVehicle")!, ccy),
      actual: txMismatch && txActualStr ? txActualStr : totalRevVal !== undefined && revComps.length > 0 ? fmtMoney(sumRev, ccy) : fmtMoney(totalRevVal ?? v("realTollRevenue") ?? v("managedLanesRevenue")!, ccy),
      detail,
      refs: refOf("realTollRevenue", "managedLanesRevenue", "availabilityPaymentRevenue", "serviceAreaAncillaryRevenue", "totalRevenue", "annualTransactions", "avgTollPerVehicle"),
    });
  }

  // 3. TRD-03: OpEx Stack, EBITDA Margin & Major Pavement Lifecycle CapEx CFADS Bridge
  const opexComps = [
    { label: "Concession Fee", val: v("concessionFeeExpense") },
    { label: "Tolling & Highway Ops", val: v("tollingOpsExpense") },
    { label: "Routine Maintenance", val: v("routineMaintenanceExpense") },
    { label: "G&A", val: v("gaExpense") },
  ].filter((x) => x.val !== undefined);

  if (totalRevVal !== undefined || v("totalOpex") !== undefined || ebitdaVal !== undefined || cfadsVal !== undefined) {
    let status: TollRoadCheckStatus = "PASS";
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
    if (ebitdaVal !== undefined && v("cfads") !== undefined && (v("pavementLifecycleCapex") !== undefined || v("cashTaxes") !== undefined)) {
      const calcCfads = ebitdaVal - (v("pavementLifecycleCapex") ?? 0) - (v("cashTaxes") ?? 0);
      if (Math.abs(calcCfads - v("cfads")!) > materiality) {
        status = "FAIL";
        notes.push(`EBITDA - Lifecycle CapEx - Taxes (${fmtMoney(calcCfads, ccy)}) != CFADS (${fmtMoney(v("cfads")!, ccy)})`);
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
      id: "TRD-03",
      category: "Operating Margin & CFADS",
      title: "Highway OpEx Tie, EBITDA Margin & Pavement Lifecycle CFADS Bridge",
      status,
      expected: `EBITDA Margin >= ${minEbitdaMargin.toFixed(0)}%, CFADS Tie`,
      actual: notes.join(" · ") || "Reconciled",
      detail:
        status === "PASS"
          ? `Highway concession operating costs, EBITDA margin, and major pavement lifecycle CapEx CFADS bridge reconcile cleanly (${notes.join("; ")}).`
          : `OpEx/EBITDA/CFADS tie break, non-positive revenue, or margin compression below toll-road benchmark (${notes.join("; ")}).`,
      refs: refOf("concessionFeeExpense", "tollingOpsExpense", "routineMaintenanceExpense", "gaExpense", "totalOpex", "ebitda", "ebitdaMarginPct", "pavementLifecycleCapex", "cashTaxes", "cfads"),
    });
  }

  // 4. TRD-04: Civil / Bridge / Tunnel / Tolling ITS CapEx Tie & Loan-to-Cost (LTC)
  const capexComps = [
    { label: "Highway Civil", val: v("highwayCivilCapex") },
    { label: "Bridge/Tunnel", val: v("bridgeTunnelCapex") },
    { label: "Tolling/ITS", val: v("tollingItsCapex") },
  ].filter((x) => x.val !== undefined);

  if (v("totalProjectCapex") !== undefined || v("seniorDebt") !== undefined || ltcVal !== undefined || capexComps.length > 0) {
    let status: TollRoadCheckStatus = "PASS";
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
      id: "TRD-04",
      category: "CapEx & Leverage",
      title: "Highway/Bridge/ITS CapEx Reconciliation & Loan-to-Cost (LTC)",
      status,
      expected: `CapEx Tie, LTC <= ${maxLtc.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Highway civil, bridge/tunnel, and ITS CapEx tie cleanly with disciplined project leverage (${notes.join("; ")}).`
          : `CapEx tie break, invalid zero/negative CapEx, or elevated Loan-to-Cost leverage (${notes.join("; ")}).`,
      refs: refOf("highwayCivilCapex", "bridgeTunnelCapex", "tollingItsCapex", "totalProjectCapex", "seniorDebt", "ltcPct"),
    });
  }

  // 5. TRD-05: Project-Finance Debt Service Coverage (DSCR, LLCR, PLCR & DSRA Runway)
  if (dscrVal !== undefined || v("llcr") !== undefined || v("plcr") !== undefined || dsraMonthsVal !== undefined || v("annualDebtService") !== undefined) {
    let status: TollRoadCheckStatus = "PASS";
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
      id: "TRD-05",
      category: "Debt Service Coverage",
      title: "Project-Finance DSCR, LLCR, PLCR & DSRA Liquidity Runway",
      status,
      expected: `DSCR >= ${minDscr.toFixed(2)}x, LLCR >= ${minLlcr.toFixed(2)}x, DSRA >= ${minDsraMos.toFixed(0)}m`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Senior toll-road debt coverage ratios and DSRA liquidity runway satisfy investment-grade infrastructure covenants (${notes.join("; ")}).`
          : `DSCR/LLCR/PLCR covenant breach, reported-vs-derived discrepancy, zero debt service, or insufficient DSRA runway (${notes.join("; ")}).`,
      refs: refOf("cfads", "annualDebtService", "dscr", "llcr", "plcr", "dsraBalance", "dsraMonths"),
    });
  }

  // 6. TRD-06: Highway Concession Tail vs Senior Debt Tenor & Toll Escalation Formula
  const concYrs = v("concessionLifeYrs");
  const debtYrs = v("debtTenorYrs");
  const cpiEsc = v("tollEscalationCpiPct");
  if (concYrs !== undefined || debtYrs !== undefined || cpiEsc !== undefined) {
    let status: TollRoadCheckStatus = "PASS";
    const notes: string[] = [];

    if (concYrs !== undefined && concYrs <= 0) {
      status = "FAIL";
      notes.push(`Concession Life ${concYrs.toFixed(1)}y (<= 0)`);
    }
    if (debtYrs !== undefined && debtYrs <= 0) {
      status = "FAIL";
      notes.push(`Debt Tenor ${debtYrs.toFixed(1)}y (<= 0)`);
    }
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
    if (cpiEsc !== undefined) {
      notes.push(`Toll Escalation ${cpiEsc.toFixed(2)}%/yr`);
      if (cpiEsc < 0 || cpiEsc > 15.0) status = "FAIL";
      else if (cpiEsc < 1.5 && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "TRD-06",
      category: "Concession Tail & Escalation",
      title: "Highway Concession Remaining Life vs Senior Debt Tenor & Toll Escalation",
      status,
      expected: `Concession >= Debt + ${minTail.toFixed(0)}y`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Highway concession tail cushion and toll-rate indexation protect against refinancing tail risk (${notes.join("; ")}).`
          : `Concession expires before/too close to debt maturity, invalid tenor, or weak toll escalation (${notes.join("; ")}).`,
      refs: refOf("concessionLifeYrs", "debtTenorYrs", "tollEscalationCpiPct"),
    });
  }

  // 7. TRD-07: Granting Sovereign / State DOT Credit Quality & Single-Authority Concentration
  if (igAuthShareVal !== undefined || maxAuthShareVal !== undefined || state.authorities.length > 0) {
    let status: TollRoadCheckStatus = "PASS";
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
      notes.push(`IG Grantor Mix ${igAuthShareVal.toFixed(1)}%`);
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

    const authRefs: TollRoadCellRef[] = [...refOf("igAuthoritySharePct", "maxAuthoritySharePct")];
    for (const a of state.authorities.slice(0, 6)) {
      if (a.refs[0]) authRefs.push(a.refs[0]);
    }

    checks.push({
      id: "TRD-07",
      category: "Grantor Credit & Concentration",
      title: "Granting Sovereign/DOT IG Credit Quality & Single-Authority Concentration",
      status,
      expected: `IG >= ${minIgAuth.toFixed(0)}%, Max Authority <= ${maxSingleAuth.toFixed(0)}%`,
      actual: notes.join(" · ") || `${state.authorities.length} grantor(s)`,
      detail:
        status === "PASS"
          ? `Granting sovereign/state DOT authorities exhibit strong investment-grade credit quality and prudent corridor diversification (${notes.join("; ")}).`
          : `Sub-investment-grade grantor exposure, excessive single-authority concentration, or schedule share mismatch (${notes.join("; ")}).`,
      refs: authRefs,
    });
  }

  // Non-negativity gate (only emitted when not INCOMPLETE!)
  if (!isInsufficient && state.negativeFindings.length > 0) {
    const sample = state.negativeFindings.slice(0, 4).map((f) => `${f.label}: ${f.value}`).join("; ");
    checks.push({
      id: "TRD-NEG",
      category: "Data Integrity",
      title: "Non-Negativity Gate (Traffic, Revenue, CapEx, Debt & Share Inputs)",
      status: "FAIL",
      expected: "All non-signed highway metrics >= 0",
      actual: `${state.negativeFindings.length} negative input(s)`,
      detail: `Negative values detected in strictly non-negative highway concession fields: ${sample}.`,
      refs: state.negativeFindings.slice(0, 8).map((f) => f.ref),
    });
  }

  // Formula Error & Stale Cache Integrity Gate (skipped when INCOMPLETE so paired-mode PDF fallback triggers cleanly!)
  if (!isInsufficient && sourceType === "xlsx") {
    const hasErr = state.formulaErrorCount > 0;
    const hasStale = state.staleCacheCount > 0;
    checks.push({
      id: "TRD-INTEGRITY",
      category: "Model Integrity",
      title: "Formula Error & Stale Cached Value Integrity Gate",
      status: hasErr || hasStale ? "FAIL" : "PASS",
      expected: "0 Formula Errors, 0 Stale Caches",
      actual: `${state.formulaErrorCount} error(s), ${state.staleCacheCount} stale cache(s)`,
      detail:
        hasErr || hasStale
          ? `Fail-closed integrity breach: ${state.formulaErrorCount} Excel formula error(s) and ${state.staleCacheCount} stale cached value(s) detected.`
          : "Zero Excel formula errors and zero stale cached values across the Toll-Road / Managed-Lanes / Bridge-Tunnel PPP workbook.",
      refs: [...state.formulaErrorRefs, ...state.staleCacheRefs].slice(0, 10),
    });
  }

  // If INCOMPLETE, clear checks so paired-mode PDF fallback triggers cleanly
  if (isInsufficient) {
    checks.length = 0;
    warnings.push(
      "Insufficient Toll-Road / Managed-Lanes / Bridge-Tunnel PPP concession metrics detected to produce an institutional verdict (requires highway/traffic/toll-concession evidence and >= 3 core project-finance metrics).",
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let overallStatus: TollRoadOverallStatus;
  let score = 0;
  let grade: TollRoadMetrics["tollRoadGrade"] = "NR";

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
      corridorType: state.corridorType,
      corridorLaneKm: laneKmVal,
      aadtVehicles: aadtVal,
      annualTransactions: txVal,
      corridorUtilizationPct: utilVal,
      heavyVehicleSharePct: hgvVal,
      etcLeakagePct: leakVal,
      avgTollPerVehicle: v("avgTollPerVehicle"),
      availabilityRevSharePct: availShareVal,
      realTollRevenue: v("realTollRevenue"),
      managedLanesRevenue: v("managedLanesRevenue"),
      availabilityPaymentRevenue: availRevVal,
      serviceAreaAncillaryRevenue: v("serviceAreaAncillaryRevenue"),
      totalRevenue: totalRevVal,
      concessionFeeExpense: v("concessionFeeExpense"),
      tollingOpsExpense: v("tollingOpsExpense"),
      routineMaintenanceExpense: v("routineMaintenanceExpense"),
      gaExpense: v("gaExpense"),
      totalOpex: v("totalOpex"),
      ebitda: ebitdaVal,
      ebitdaMarginPct: ebitdaMarginVal,
      pavementLifecycleCapex: v("pavementLifecycleCapex"),
      cashTaxes: v("cashTaxes"),
      cfads: cfadsVal,
      highwayCivilCapex: v("highwayCivilCapex"),
      bridgeTunnelCapex: v("bridgeTunnelCapex"),
      tollingItsCapex: v("tollingItsCapex"),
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
      tollEscalationCpiPct: cpiEsc,
      igAuthoritySharePct: igAuthShareVal,
      maxAuthoritySharePct: maxAuthShareVal,
      tollRoadScore: score,
      tollRoadGrade: grade,
    },
    authorities: state.authorities,
    checks,
    warnings,
    formulaErrorCount: state.formulaErrorCount,
    staleCacheCount: state.staleCacheCount,
  };
}

export function runTollRoadBridgeAuditFromXlsx(
  wb: XlsxWorkbookModel,
  opts: TollRoadAuditOptions = {},
): TollRoadAuditReport {
  const state = extractFromXlsx(wb, opts);
  return evaluateTollRoadState(state, wb.fileName ?? "model.xlsx", "xlsx", opts);
}

export function runTollRoadBridgeAuditFromPdf(
  pdf: PdfExtractionResult,
  opts: TollRoadAuditOptions = {},
): TollRoadAuditReport {
  const state = extractFromPdf(pdf, opts);
  return evaluateTollRoadState(state, pdf.fileName ?? "document.pdf", "pdf", opts);
}

function escMd(s: string): string {
  return cleanText(s).replace(/([|\\`*_{}[\]()#<>])/g, "\\$1");
}

export function formatTollRoadBridgeMemoMarkdown(report: TollRoadAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const dash = "—";
  const fM = (x: number | undefined) => (x !== undefined ? fmtMoney(x, ccy) : dash);
  const fP = (x: number | undefined, d = 1) => (x !== undefined ? `${x.toFixed(d)}%` : dash);
  const fX = (x: number | undefined) => (x !== undefined ? `${x.toFixed(2)}x` : dash);

  const lines: string[] = [
    `# Crossfoot Institutional Toll-Road, Managed-Lanes, Bridge & Tunnel PPP Audit Memo`,
    ``,
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Source:** ${escMd(report.sourceName)} (${report.sourceType.toUpperCase()})`,
    `- **Period / Currency:** ${escMd(report.periodLabel)} · ${ccy}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Toll-Road Integrity Score **${m.tollRoadScore}/100 (${m.tollRoadGrade === "NR" ? "Unrated" : m.tollRoadGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    ``,
    `## Key Corridor Traffic, Revenue, CFADS & Project-Finance Metrics (${ccy})`,
    ``,
    `| Metric | Value |`,
    `| --- | --- |`,
    `| Corridor Type / Lane-km | ${escMd(m.corridorType ?? "UNKNOWN")} / ${m.corridorLaneKm !== undefined ? `${m.corridorLaneKm.toFixed(1)} lane-km` : dash} |`,
    `| AADT / Annual Transactions | ${m.aadtVehicles !== undefined ? Math.round(m.aadtVehicles).toLocaleString("en-US") : dash} / ${m.annualTransactions !== undefined ? fmtTx(m.annualTransactions) : dash} |`,
    `| Corridor Util / Heavy-Vehicle Mix / ETC Leakage | ${fP(m.corridorUtilizationPct)} / ${fP(m.heavyVehicleSharePct)} / ${fP(m.etcLeakagePct, 2)} |`,
    `| Total Revenue (Real-Toll / Managed-Lanes / Availability) | ${fM(m.totalRevenue)} (${fM(m.realTollRevenue)} / ${fM(m.managedLanesRevenue)} / ${fM(m.availabilityPaymentRevenue)}) |`,
    `| Total OpEx / Project EBITDA (Margin) | ${fM(m.totalOpex)} / ${fM(m.ebitda)} (${fP(m.ebitdaMarginPct)}) |`,
    `| Pavement Lifecycle CapEx / CFADS | ${fM(m.pavementLifecycleCapex)} / ${fM(m.cfads)} |`,
    `| Total Project CapEx / Senior Debt (LTC) | ${fM(m.totalProjectCapex)} / ${fM(m.seniorDebt)} (${fP(m.ltcPct)}) |`,
    `| DSCR / LLCR / PLCR / DSRA Runway | ${fX(m.dscr)} / ${fX(m.llcr)} / ${fX(m.plcr)} / ${m.dsraMonths !== undefined ? `${m.dsraMonths.toFixed(1)} mos` : dash} |`,
    `| Concession Life / Debt Tenor / Toll Escalation | ${m.concessionLifeYrs !== undefined ? `${m.concessionLifeYrs.toFixed(1)}y` : dash} / ${m.debtTenorYrs !== undefined ? `${m.debtTenorYrs.toFixed(1)}y` : dash} / ${fP(m.tollEscalationCpiPct, 2)} |`,
    `| IG Grantor Share / Top Authority Concentration | ${fP(m.igAuthoritySharePct)} / ${fP(m.maxAuthoritySharePct)} |`,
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
      `## Granting Authorities & Corridor Concentration Schedule (${report.authorities.length} Entries)`,
      ``,
      `| Authority / Corridor | Group | Rating | IG | Transactions | Annual Revenue | Share (%) |`,
      `| --- | --- | --- | --- | --- | --- | --- |`,
    );
    for (const a of report.authorities) {
      lines.push(
        `| ${escMd(a.authority)} | ${escMd(a.authorityGroup)} | ${escMd(a.creditRating ?? "Unrated")} | ${a.isInvestmentGrade === undefined ? dash : a.isInvestmentGrade ? "Yes" : "No"} | ${a.annualTransactions !== undefined ? fmtTx(a.annualTransactions) : dash} | ${fM(a.annualRevenue)} | ${fP(a.sharePct)} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }

  return lines.join("\n");
}

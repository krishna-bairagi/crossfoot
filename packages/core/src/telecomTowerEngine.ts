/**
 * Crossfoot v19.3.0 — 68th Enterprise Super-Engine:
 * Institutional Telecom-Tower, Subsea-Fiber & Digital-Infra ABS / Whole-Business Financing Engine.
 *
 * Audits towerco / digital-infra ABS & whole-business securitization models (American Tower, Crown Castle,
 * SBA Communications, Cellnex, Vantage Towers, DigitalBridge) across:
 *   - Tenancy Ratio = Total Tenant Leases / Total Tower Sites (>= 2.00x / hard breach < 1.35x)
 *   - Site Leasing Revenue Stack (Anchor + Co-Location/Amendment + Subsea/Backhaul Fiber)
 *   - Tower Cash Flow (TCF) Bridge = Site Leasing Revenue - Ground Rent - Site Operating/Power Expense
 *   - TCF Margin (%) >= 70.0% / hard breach < 55.0%
 *   - Anchor-Carrier Master Lease Agreement (MLA) WALT >= 7.0 yrs / hard breach < 4.0 yrs
 *   - Contractual Annual Escalator (%) >= 2.0% / watch < 2.0% / fail <= 0%
 *   - Ground-Lease Control (Fee-Owned + Perpetual Easement Share >= 60.0% / hard breach < 35.0%)
 *   - Maintenance CapEx Intensity (<= 8.0% of Site Leasing Revenue / watch <= 12.0% / fail > 12.0%)
 *   - ABS Debt Service Coverage Ratio (DSCR >= 1.80x / rapid-amortization trigger < 1.30x)
 *   - ABS Loan-to-Value (LTV <= 65.0% / hard breach > 75.0%)
 *   - MNO / Carrier Schedule Tie, Single-MNO Concentration (<= 40.0% / hard breach > 55.0%) & Share Sum <= 100%
 *   - Fail-Closed Formula Error Gate & Negative Parameter Guard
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

export interface TelecomTowerCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
  page?: number;
}

export type TelecomTowerCheckKind =
  | "TOWER_TENANCY"
  | "TOWER_TCF_BRIDGE"
  | "TOWER_MLA_WALT"
  | "TOWER_GROUND_LEASE"
  | "TOWER_ABS_DSCR_LTV"
  | "TOWER_MNO_CONCENTRATION"
  | "TOWER_FORMULA_INTEGRITY";

export interface TelecomTowerAuditOptions {
  /** Dollar materiality tolerance for monetary tie-outs (default $1). */
  materialityDollars?: number;
  /** Minimum institutional Tenancy Ratio (default 2.00x; hard breach < 1.35x). */
  minTenancyRatio?: number;
  /** Minimum Tower Cash Flow (TCF) Margin % (default 70.0%; hard breach < 55.0%). */
  minTcfMarginPct?: number;
  /** Minimum Anchor-Carrier MLA WALT in years (default 7.0 yrs; hard breach < 4.0 yrs). */
  minMlaWaltYears?: number;
  /** Minimum Fee-Owned / Perpetual-Easement Ground Control % (default 60.0%; hard breach < 35.0%). */
  minGroundControlPct?: number;
  /** Minimum ABS DSCR covenant (default 1.80x; rapid-amortization breach < 1.30x). */
  minAbsDscrX?: number;
  /** Maximum ABS LTV % (default 65.0%; hard breach > 75.0%). */
  maxAbsLtvPct?: number;
  /** Maximum Single-MNO / Carrier-Group concentration % (default 40.0%; hard breach > 55.0%). */
  maxSingleMnoPct?: number;
  /** Explicit ISO-4217 currency override. */
  currency?: string;
}

export interface TelecomTowerCheck {
  id: string;
  kind: TelecomTowerCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "COUNT";
  detail: string;
  refs: TelecomTowerCellRef[];
}

export interface TelecomTowerTenant {
  tenantName: string;
  carrierGroup?: string;
  creditRating?: string;
  annualizedRent?: number;
  sitesOccupied?: number;
  portfolioSharePct?: number;
  /** Internal flag: single-row tenant schedule had bare numeric `1` (no % / not %-fmt) needing revenue-ratio disambiguation (RT180-04). */
  _singleBareOneShare?: boolean;
  remainingTermYrs?: number;
  tableIdx?: number;
  refs: TelecomTowerCellRef[];
}

export interface TelecomTowerMetrics {
  totalTowerSites?: number;
  totalTenantLeases?: number;
  tenancyRatioX?: number;
  anchorTenantRevenue?: number;
  colocationRevenue?: number;
  subseaFiberRevenue?: number;
  siteLeasingRevenue?: number;
  groundRentExpense?: number;
  siteOpexExpense?: number;
  towerCashFlow?: number;
  tcfMarginPct?: number;
  mlaWaltYears?: number;
  annualEscalatorPct?: number;
  ownedEasementSites?: number;
  groundControlPct?: number;
  maintenanceCapex?: number;
  maintCapexPct?: number;
  absNotesBalance?: number;
  appraisedPortfolioValue?: number;
  absLtvPct?: number;
  annualAbsDebtService?: number;
  absDscrX?: number;
  tenantCount: number;
  scheduleSumRent?: number;
  maxMnoSharePct?: number;
  towerScore: number;
  towerGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface TelecomTowerReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: TelecomTowerMetrics;
  tenants: TelecomTowerTenant[];
  checks: TelecomTowerCheck[];
  warnings: string[];
}

interface MetricPoint {
  value: number;
  ref: TelecomTowerCellRef;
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
  AED: "AED ",
  SAR: "SAR ",
};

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

function formatVal(v: number | undefined, unit: TelecomTowerCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  if (unit === "MONEY") return formatMoney(v, ccy);
  if (unit === "PCT") return `${v.toFixed(2)}%`;
  if (unit === "MULTIPLE") return `${v.toFixed(2)}x`;
  if (unit === "YEARS") return `${v.toFixed(2)} yrs`;
  return Math.round(v).toLocaleString("en-US");
}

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
const ROW_BILLIONS_RE = new RegExp(
  `\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:billions?|bn?)\\s*\\)`,
  "i",
);
const ROW_MILLIONS_RE = new RegExp(
  `\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:millions?|mm|m)\\s*\\)`,
  "i",
);
const ROW_THOUSANDS_RE = new RegExp(
  `\\(\\s*(?:${SCALE_CCY_PREFIX}\\s*)?(?:in\\s+)?(?:thousands?|'?000'?s?|k)\\s*\\)`,
  "i",
);
const ROW_BARE_CCY_RE = new RegExp(`\\(\\s*${SCALE_CCY_PREFIX}\\s*\\)`, "i");

function detectCurrency(text: string): string | undefined {
  // RT179-04 + RT180-02: Support all 23 ISO currencies, anchor all short prefixes with (?<![A-Z]),
  // and pick the EARLIEST (leading) primary currency token in the banner while keeping US$/CA$/AU$/NZ$/SG$/HK$/NT$/MX$ ahead of bare $/S$/A$!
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
  // RT179-01 + RT180-01: Preserve ($B)/(€B)/(C$M)/(S$M)/($'000) title banners across all 23 currencies!
  if (SCALE_BILLIONS_RE.test(text)) return 1_000_000_000n;
  if (SCALE_MILLIONS_RE.test(text)) return 1_000_000n;
  if (SCALE_THOUSANDS_RE.test(text)) return 1_000n;
  return 1n;
}

function detectRowExplicitMonetaryScale(label: string): bigint | undefined {
  if (ROW_BILLIONS_RE.test(label)) return 1_000_000_000n;
  if (ROW_MILLIONS_RE.test(label)) return 1_000_000n;
  if (ROW_THOUSANDS_RE.test(label)) return 1_000n;
  // RT179-06 + RT180-01: Bare "($)" / "(S$)" / "(C$)" / "(USD)" on a row explicitly overrides a $M/$K sheet banner to $1!
  if (ROW_BARE_CCY_RE.test(label)) return 1n;
  return undefined;
}

function detectCountUnitScale(label: string): bigint {
  // RT180-15: Scale physical counts when explicitly labeled "(000s)" / "(in thousands)" / "(K)"
  if (/\(\s*(?:in\s+)?(?:thousands?|'?000'?s?|k)\s*\)/i.test(label)) return 1_000n;
  return 1n;
}

function isPlaceholderCarrier(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return (
    !s ||
    /^(?:-|–|—|n\/a|na|tbd|tba|none|unknown|other\s*\/\s*tbd|null|blank|\.+)$/.test(s)
  );
}

function isAggregateBucketCarrier(raw: string): boolean {
  const s = raw.trim().toLowerCase();
  return /^(?:all\s+other|others?|other\s+(?:tenants?|carriers?|mnos?|customers?)|various|misc(?:ellaneous)?|remaining|unallocated)$/.test(s);
}

function normalizeCarrierGroup(raw: string): string {
  const cleaned = sanitizeText(raw, 80);
  const low = cleaned.toLowerCase();
  if (/\bat\s*&\s*t\b|\batt\b/.test(low)) return "AT&T";
  if (/\bverizon\b|\bvzw\b/.test(low)) return "Verizon";
  if (/\bt[\s-]*mobile\b|\btmus\b|\bsprint\b/.test(low)) return "T-Mobile";
  if (/\bdish\b|\bechostar\b|\bboost\b/.test(low)) return "DISH / EchoStar";
  if (/\bvodafone\b/.test(low)) return "Vodafone";
  if (/\btelefonica\b|\btelefónica\b|\bo2\b/.test(low)) return "Telefonica";
  if (/\borange\b/.test(low)) return "Orange";
  if (/\bdeutsche\s+telekom\b|\bdt\b/.test(low)) return "Deutsche Telekom";
  if (/\bsoftbank\b/.test(low)) return "SoftBank";
  if (/\bntt\s*docomo\b|\bdocomo\b/.test(low)) return "NTT Docomo";
  if (/\bkddi\b/.test(low)) return "KDDI";
  if (/\bjio\b|\breliance\s+jio\b/.test(low)) return "Reliance Jio";
  if (/\bairtel\b|\bbharti\b/.test(low)) return "Bharti Airtel";
  if (/\btelstra\b/.test(low)) return "Telstra";
  if (/\brogers\b/.test(low)) return "Rogers";
  if (/\bbell\s+canada\b|\bbce\b/.test(low)) return "Bell Canada";
  if (/\btelus\b/.test(low)) return "TELUS";
  // RT180-09: Canonicalize hyperscaler aliases to parent group!
  if (/\bmeta\b|\bfacebook\b/.test(low)) return "Meta";
  if (/\bgoogle\b|\balphabet\b/.test(low)) return "Google";
  if (/\bamazon\b|\baws\b/.test(low)) return "Amazon";
  if (/\bmicrosoft\b|\bazure\b/.test(low)) return "Microsoft";
  return cleaned;
}

function normalizePct(
  pt: MetricPoint | undefined,
  opts?: { smallRate?: boolean; pureDecimalSheet?: boolean },
): number | undefined {
  if (!pt || !Number.isFinite(pt.value)) return undefined;
  const v = pt.value;
  const raw = pt.rawText ?? "";
  // RT180-03: Explicit `%` string or Excel `%` number format MUST take precedence over `(bps)` row labels!
  if (/%/.test(raw)) return v;
  if (pt.isPctFormatted) return v * 100;
  if (pt.isBpsLabeled) return v / 100;
  const abs = Math.abs(v);
  if (opts?.smallRate) {
    // Only multiply bare decimal rates by 100 when pureDecimalSheet OR clearly decimal (abs < 0.25 and sheet isn't whole-percent)
    if (opts.pureDecimalSheet && abs > 0 && abs < 0.5) return v * 100;
    return v;
  }
  // RT180-03: Gate decimal-to-percent scaling strictly on pureDecimalSheet so whole-percent sheets never multiply 0.8% -> 80%!
  if (opts?.pureDecimalSheet && abs > 0 && abs <= 1.0) {
    return v * 100;
  }
  return v;
}

function normalizeYears(pt: MetricPoint | undefined): number | undefined {
  if (!pt || !Number.isFinite(pt.value)) return undefined;
  return pt.isMonthsLabeled ? pt.value / 12 : pt.value;
}

interface ParsedTowerData {
  sourceName: string;
  periodLabel: string;
  currency: string;
  pureDecimalSheet: boolean;
  hasTowerDomainAnchor: boolean;
  formulaErrors: TelecomTowerCellRef[];
  metrics: {
    totalTowerSites?: MetricPoint;
    totalTenantLeases?: MetricPoint;
    tenancyRatioX?: MetricPoint;
    anchorTenantRevenue?: MetricPoint;
    colocationRevenue?: MetricPoint;
    subseaFiberRevenue?: MetricPoint;
    siteLeasingRevenue?: MetricPoint;
    groundRentExpense?: MetricPoint;
    siteOpexExpense?: MetricPoint;
    towerCashFlow?: MetricPoint;
    tcfMarginPct?: MetricPoint;
    mlaWaltYears?: MetricPoint;
    annualEscalatorPct?: MetricPoint;
    ownedEasementSites?: MetricPoint;
    groundControlPct?: MetricPoint;
    maintenanceCapex?: MetricPoint;
    maintCapexPct?: MetricPoint;
    absNotesBalance?: MetricPoint;
    appraisedPortfolioValue?: MetricPoint;
    absLtvPct?: MetricPoint;
    annualAbsDebtService?: MetricPoint;
    absDscrX?: MetricPoint;
  };
  tenants: TelecomTowerTenant[];
  carrierTableIndices?: Set<number>;
  warnings: string[];
}

function matchTowerMetricKey(rawLabel: string): keyof ParsedTowerData["metrics"] | null {
  const s = sanitizeText(rawLabel, 180).toLowerCase();
  if (!s || s.length < 3) return null;

  // RT180-05: Strict negative guard against targets, bonuses, acquisitions/churn, per-tower unit metrics, yield/maturity/interest, and covenant definitions!
  if (
    /\b(?:note|footnote|assumption\s+header|covenant\s+(?:floor|min|max|trigger|threshold)|minimum\s+covenant|maximum\s+covenant|breach\s+threshold|guideline|target|bonus|guidance|acquired|sold|churned|added|decommissioned|growth|change|delta|variance|improvement|haircut|cushion|lock[\s-]*up|sweep|shortfall|savings|reserve|yield|maturity|issued|amortized|interest\s+expense|per\s+(?:tower|site))\b|\/\s*(?:tower|site)\b/.test(
      s,
    )
  ) {
    return null;
  }

  // 1. Sites, Leases & Tenancy Ratio
  if (/\b(?:fee[\s-]*owned|owned\s*(?:&|and)\s*(?:perpetual\s+)?easement|perpetual\s+easement|land[\s-]*controlled)\s+(?:tower\s+)?sites?\b/.test(s) && !/%|\b(?:pct|percent|share|ratio)\b/.test(s)) {
    return "ownedEasementSites";
  }
  if (
    /\b(?:ground[\s-]*(?:lease\s+)?control|fee[\s-]*owned(?:\s*(?:&|and|\+|\/)\s*easement)?\s*(?:land\s*)?(?:share|mix|control|%|pct|percent)|owned\s*(?:&|and)\s*easement\s*(?:share|%|pct|percent)|land\s+control\s*(?:share|%|pct|percent|ratio)|ground\s+lease\s+buyout\s*(?:share|ratio|%|pct|percent))\b/.test(
      s,
    ) &&
    !/\b(?:expense|cost|rent|capex|dollars?|amount)\b/.test(s) &&
    !ROW_BILLIONS_RE.test(s) &&
    !ROW_MILLIONS_RE.test(s) &&
    !ROW_THOUSANDS_RE.test(s) &&
    !ROW_BARE_CCY_RE.test(s)
  ) {
    return "groundControlPct";
  }
  if (/\b(?:tenancy\s+ratio|colocation\s+ratio|tenants?\s+per\s+(?:tower|site)|leases?\s+per\s+(?:tower|site)|average\s+tenancy)\b/.test(s)) {
    return "tenancyRatioX";
  }
  if (/\b(?:total\s+)?(?:tenant\s+(?:leases?|colocations?|contracts?)|active\s+(?:tenant\s+)?leases?|colocation\s+tenants?|billed\s+tenants?)\b/.test(s) && !/\b(?:revenue|rent|income|term|walt|share|%|pct|percent)\b/.test(s)) {
    return "totalTenantLeases";
  }
  if (/\b(?:total\s+)?(?:macro\s+)?(?:tower\s+sites?|towers?|telecom\s+towers?|communications?\s+sites?|wireless\s+sites?|tower\s+count|macro\s+sites?)\b/.test(s) && !/\b(?:revenue|rent|income|expense|opex|cost|cash\s+flow|value|valuation|capex|owned|easement|share|%|pct|percent|ratio)\b/.test(s)) {
    return "totalTowerSites";
  }

  // 2. Site Leasing Revenue Stack & Tower Cash Flow (TCF) Bridge
  if (/\b(?:anchor[\s-]*(?:tenant|carrier|mno)\s+(?:leasing\s+)?(?:revenue|rent)|primary\s+tenant\s+(?:leasing\s+)?(?:revenue|rent))\b/.test(s)) {
    return "anchorTenantRevenue";
  }
  if (/\b(?:co[\s-]*location(?:\s*(?:&|and|\/)\s*amendment)?|amendment(?:\s*(?:&|and|\/)\s*co[\s-]*location)?|secondary\s+tenant)\s+(?:leasing\s+)?(?:revenue|rent)\b/.test(s)) {
    return "colocationRevenue";
  }
  if (/\b(?:subsea(?:\s*(?:&|and|\/)\s*(?:terrestrial|backhaul))?\s+fiber|dark\s+fiber|fiber\s+backhaul|subsea\s+cable|fiber\s+lit\s+capacity)\s+(?:leasing\s+)?(?:revenue|rent|iru\s+revenue)\b/.test(s)) {
    return "subseaFiberRevenue";
  }
  if (/\b(?:total\s+)?(?:site\s+leasing|tower\s+(?:leasing|rental)|recurring\s+site|digital\s+infra\s+leasing)\s+rev(?:enue)?s?\b|^annualized\s+run[\s-]*rate\s+(?:site\s+)?rev(?:enue)?s?$/.test(s) && !/%|\b(?:margin|growth|share|pct|percent|intensity)\b/.test(s)) {
    return "siteLeasingRevenue";
  }
  // RT180-05: Exclude escalator lines from groundRentExpense!
  if (/\b(?:ground\s+(?:lease\s+)?rent|land\s+lease\s+(?:rent|expense)|site\s+ground\s+(?:rent|lease))\b/.test(s) && !/%|\b(?:control|share|ratio|pct|percent|buyout|escalator)\b/.test(s)) {
    return "groundRentExpense";
  }
  if (/\b(?:site\s+(?:operating|opex|o&m|maintenance\s*(?:&|and)\s*power|direct\s+operating)|tower\s+(?:operating|opex|direct\s+operating)|power\s*(?:&|and)\s*site\s+(?:opex|maintenance|operating)|total\s+site\s+(?:opex|operating\s+expenses?))\b/.test(s) && !/\bcapex\b/.test(s)) {
    return "siteOpexExpense";
  }
  if (/\b(?:tcf\s+margin|tower\s+cash\s+flow\s+margin|site\s+(?:gross|cash\s+flow)\s+margin)\b/.test(s)) {
    return "tcfMarginPct";
  }
  if (
    /\b(?:tower\s+cash\s+flow|\btcf\b|annualized\s+run[\s-]*rate\s+tcf|net\s+tower\s+cash\s+flow|site\s+net\s+operating\s+income|tower\s+noi)\b/.test(s) &&
    !/%|\b(?:margin|ratio|multiple|dscr|pct|percent|leverage)\b|\bdebt\s*(?:\/|to)\s*tcf\b/.test(s)
  ) {
    return "towerCashFlow";
  }

  // 3. MLA WALT & Annual Escalator
  if (/\b(?:(?:anchor[\s-]*(?:carrier|tenant|mno)\s+)?(?:mla\s+)?(?:weighted[\s-]+(?:average|avg\.?)\s+(?:remaining\s+)?(?:lease\s+)?(?:term|tenor)|walt|remaining\s+(?:mla|lease)\s+(?:term|tenor))|mla\s+(?:remaining\s+)?(?:term|tenor))\b/.test(s)) {
    return "mlaWaltYears";
  }
  if (/\b(?:(?:contractual|weighted[\s-]+(?:average|avg\.?)|average|annual|fixed|cpi)\s+)?(?:rent\s+|lease\s+|mla\s+|ground\s+lease\s+rent\s+)?escalator(?:\s+rate)?\b/.test(s)) {
    return "annualEscalatorPct";
  }

  // 4. Maintenance CapEx & Intensity
  if (/\b(?:maintenance|sustaining|recurring)\s+capex\s*(?:intensity|(?:\s*(?:%|pct|percent)\s+of\s+rev(?:enue)?)|ratio|\(\s*%\s*\)|%)\b/.test(s)) {
    return "maintCapexPct";
  }
  if (/\b(?:maintenance|sustaining|recurring|structural)\s+capex\b/.test(s) && !/%|\b(?:intensity|ratio|pct|percent)\b/.test(s)) {
    return "maintenanceCapex";
  }

  // 5. ABS DSCR, Debt Service, Notes Balance, Appraised Value & LTV
  if (/\b(?:(?:tower|digital[\s-]*infra|securitization|wbs|whole[\s-]*business)?\s*abs\s+dscr|tower\s+dscr|tcf\s+dscr|securitized\s+dscr|debt\s+service\s+coverage(?:\s+ratio)?(?:\s*\(\s*dscr\s*\))?)\b/.test(s)) {
    return "absDscrX";
  }
  if (/\b(?:annual\s+)?(?:abs\s+|tower\s+(?:abs\s+)?|securitized\s+|wbs\s+)?debt\s+service\b/.test(s) && !/\b(?:coverage|dscr|reserve|dsra|ratio)\b/.test(s)) {
    return "annualAbsDebtService";
  }
  if (/\b(?:(?:tower|digital[\s-]*infra|securitization|wbs)?\s*abs\s+ltv|tower\s+ltv|securitized\s+ltv|loan[\s-]*to[\s-]*value)\b/.test(s)) {
    return "absLtvPct";
  }
  if (/\b(?:total\s+)?(?:abs\s+(?:notes?|bonds?|debt)(?:\s+balance)?|securitized\s+(?:notes?|debt)(?:\s+balance)?|tower\s+abs\s+(?:notes?|debt|principal)|wbs\s+notes?\s+balance)\b/.test(s) && !/\b(?:ltv|dscr|coupon|rate|spread|service)\b/.test(s)) {
    return "absNotesBalance";
  }
  if (/\b(?:appraised\s+(?:tower\s+)?(?:portfolio|asset|enterprise)\s+value|tower\s+portfolio\s+(?:appraised\s+)?(?:value|valuation)|appraised\s+collateral\s+value|digital[\s-]*infra\s+portfolio\s+value)\b/.test(s)) {
    return "appraisedPortfolioValue";
  }

  return null;
}

function hasExplicitTowerDomainSignal(allText: string): boolean {
  const low = allText.toLowerCase();
  // RT180-06: Require genuine telecom-tower / subsea-fiber anchors; never trigger on generic Data Center "Colocation" or SaaS "Total Cash Flow (TCF)"!
  const hasHardTowerOrSubsea =
    /\b(?:macro\s+tower|telecom[\s-]*tower|tower\s+sites?|tower\s+cash\s+flow|tower\s+abs|wireless\s+sites?|tenancy\s+ratio|subsea\s+(?:fiber|cable)|dark\s+fiber|backhaul\s+fiber|digital[\s-]*infra\s+abs|communications?\s+sites?)\b/.test(
      low,
    );
  const hasNonTowerExclusion =
    /\b(?:data\s+center|hyperscale\s+campus|saas\b|arr\b|total\s+cash\s+flow\s*\(\s*tcf\s*\)|hotel\s+reit|hospitality\s+reit|multifamily\s+reit|office\s+reit)\b/.test(
      low,
    );
  if (hasNonTowerExclusion && !hasHardTowerOrSubsea) return false;

  let hits = 0;
  if (/\b(?:tower\s+cash\s+flow|site\s+leasing\s+rev(?:enue)?|tenancy\s+ratio)\b/.test(low)) hits += 2;
  if (/\b(?:macro\s+tower|telecom[\s-]*tower|tower\s+sites?|wireless\s+sites?|anchor[\s-]*carrier|mno\s+(?:concentration|schedule|tenants?))\b/.test(low)) hits += 2;
  if (/\b(?:subsea\s+(?:fiber|cable)|dark\s+fiber|backhaul\s+fiber|digital[\s-]*infra\s+abs|tower\s+abs)\b/.test(low)) hits += 2;
  if (/\b(?:ground\s+(?:lease\s+)?(?:rent|control|buyout)|perpetual\s+easement|fee[\s-]*owned|mla\s+walt|master\s+lease\s+agreement)\b/.test(low)) hits += 1;
  if (/\bcolocation\s+(?:ratio|tenants?|rev(?:enue)?|amendment)\b/.test(low)) hits += 1;
  if (/\btcf\s+margin\b/.test(low)) hits += 1;
  return hits >= 2;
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
  countScale: bigint = 1n,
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
    ? countScale
    : cell.inlineSuffixScaled
      ? 1n
      : rowExplicitMoney !== undefined
        ? rowExplicitMoney
        : rowOverride !== undefined
          ? rowOverride
          : sheetScale;

  if (typeof effVal === "number" && Number.isFinite(effVal)) {
    const scaled = isPctFmt || isBpsFmt ? effVal : effVal * Number(effScale);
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
      bannerScale: /%|\bbps\b/i.test(rawStr) ? 1n : effScale,
      allowYearLikeNumber: true,
    });
    if (!parsed) return null;
    // RT180-11: Never parse em-dash/en-dash "—" as 0 for dimensionless/ratio/duration metrics!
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

function extractTenantsFromSheet(
  sheet: XlsxSheetModel,
  sheetScale: bigint,
  startTableIdx: number,
  warnings: string[],
): { tenants: TelecomTowerTenant[]; nextTableIdx: number; carrierTableIndices: Set<number> } {
  const tenants: TelecomTowerTenant[] = [];
  const carrierTableIndices = new Set<number>();
  let tableIdx = startTableIdx;
  const maxR = Math.min(sheet.rowCount, 500);
  const maxC = Math.min(sheet.colCount, 24);

  const getCell = (r: number, c: number) => sheet.cells.get(`${colToLetter(c)}${r}`);

  let r = 1;
  while (r <= maxR) {
    let colTenant = -1;
    let colCarrier = -1;
    let colRating = -1;
    let colRent = -1;
    let colSites = -1;
    let colShare = -1;
    let colWalt = -1;
    let rentColScale = sheetScale;
    let shareColBps = false;
    let waltColMonths = false;
    let hasExplicitCarrierHeader = false;

    for (let c = 1; c <= maxC; c++) {
      const cell = getCell(r, c);
      const cellVal = getCellEffectiveValue(cell);
      if (typeof cellVal !== "string") continue;
      const h = sanitizeText(cellVal, 80).toLowerCase();
      if (!h) continue;
      if (colTenant < 0 && /\b(?:tenant(?:\s+name)?|carrier(?:\s+name)?|mno(?:\s+name)?|lessee|counterparty)\b/.test(h) && !/\b(?:group|parent|rating|share|rent|revenue|sites?|walt|term)\b/.test(h)) {
        colTenant = c;
        if (/\b(?:carrier|mno|tenant)\b/.test(h)) hasExplicitCarrierHeader = true;
      } else if (colCarrier < 0 && /\b(?:carrier\s+group|mno\s+group|parent\s+(?:carrier|mno)|mno|operator\s+group)\b/.test(h)) {
        colCarrier = c;
        hasExplicitCarrierHeader = true;
      } else if (colRating < 0 && /\b(?:credit\s+rating|rating|s&p|moody|fitch)\b/.test(h)) {
        colRating = c;
      } else if (colRent < 0 && /\b(?:annual(?:ized)?\s+(?:rent|revenue)|leasing\s+rev(?:enue)?|site\s+rev(?:enue)?|rent|revenue)\b/.test(h) && !/%|\b(?:share|pct|percent|mix|growth)\b/.test(h)) {
        colRent = c;
        const explicit = detectRowExplicitMonetaryScale(h);
        if (explicit !== undefined) rentColScale = explicit;
      } else if (colSites < 0 && /\b(?:sites?(?:\s+occupied)?|towers?|leases?|colocations?)\b/.test(h) && !/%|\b(?:share|pct|percent|rent|revenue)\b/.test(h)) {
        colSites = c;
        hasExplicitCarrierHeader = true;
      } else if (colShare < 0 && /\b(?:share|mix|concentration|weight|%\s*of\s*(?:rev|rent|total))\b|%/.test(h)) {
        colShare = c;
        if (/\bbps\b|basis\s+points?/i.test(h)) shareColBps = true;
      } else if (colWalt < 0 && /\b(?:walt|remaining\s+term|mla\s+term|tenor|term\s*\(\s*(?:yrs?|mos?|months?)\s*\))\b/.test(h)) {
        colWalt = c;
        if (/\b(?:mos?|months?)\b/i.test(h)) waltColMonths = true;
      }
    }

    if (colTenant > 0 && (colRent > 0 || colShare > 0 || colSites > 0)) {
      const curTable = tableIdx++;
      if (hasExplicitCarrierHeader) carrierTableIndices.add(curTable);
      const parsedRows: Array<{ tenant: TelecomTowerTenant; shareRaw?: { num: number; rawText: string; isPctFmt: boolean; isBpsFmt: boolean } }> = [];
      let rr = r + 1;
      for (; rr <= maxR; rr++) {
        const nameCellVal = getCellEffectiveValue(getCell(rr, colTenant));
        const nameVal = nameCellVal !== null && nameCellVal !== undefined ? sanitizeText(nameCellVal, 100) : "";
        if (!nameVal) break;
        if (/^(?:total|subtotal|grand\s+total|portfolio\s+total|all\s+(?:tenants|carriers|mnos)|sum)\b/i.test(nameVal)) {
          break;
        }
        const refs: TelecomTowerCellRef[] = [{ sheet: sheet.name, address: `${colToLetter(colTenant)}${rr}`, label: nameVal, sourceKind: "xlsx" }];
        const carrierVal = colCarrier > 0 ? getCellEffectiveValue(getCell(rr, colCarrier)) : undefined;
        const carrierRaw = carrierVal != null ? sanitizeText(carrierVal, 80) : "";
        const ratingCellVal = colRating > 0 ? getCellEffectiveValue(getCell(rr, colRating)) : undefined;
        const ratingVal = ratingCellVal != null ? sanitizeText(ratingCellVal, 24) : undefined;

        let annualizedRent: number | undefined;
        if (colRent > 0) {
          const rc = getCell(rr, colRent);
          if (rc) {
            const p = parseCellNumeric(rc, "Annualized Rent", rentColScale, false);
            if (p) {
              annualizedRent = p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colRent)}${rr}`, label: `${nameVal} Rent`, sourceKind: "xlsx" });
            }
          }
        }
        let sitesOccupied: number | undefined;
        if (colSites > 0) {
          const sc = getCell(rr, colSites);
          if (sc) {
            const p = parseCellNumeric(sc, "Sites Occupied", 1n, true);
            if (p) {
              sitesOccupied = p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colSites)}${rr}`, label: `${nameVal} Sites`, sourceKind: "xlsx" });
            }
          }
        }
        let shareRaw: { num: number; rawText: string; isPctFmt: boolean; isBpsFmt: boolean } | undefined;
        if (colShare > 0) {
          const shc = getCell(rr, colShare);
          if (shc) {
            const p = parseCellNumeric(shc, "Revenue Share (%)", 1n, true);
            if (p) {
              shareRaw = { num: p.num, rawText: p.rawText, isPctFmt: p.isPctFormatted, isBpsFmt: p.isBpsFormatted || shareColBps };
              refs.push({ sheet: sheet.name, address: `${colToLetter(colShare)}${rr}`, label: `${nameVal} Share`, sourceKind: "xlsx" });
            }
          }
        }
        let remainingTermYrs: number | undefined;
        if (colWalt > 0) {
          const wc = getCell(rr, colWalt);
          if (wc) {
            const p = parseCellNumeric(wc, "WALT (Years)", 1n, true);
            if (p) {
              // RT180-15: Convert months to years when WALT column or cell is in months!
              const isMos = waltColMonths || /\b(?:mos?|months?)\b/i.test(p.rawText);
              remainingTermYrs = isMos ? p.num / 12 : p.num;
              refs.push({ sheet: sheet.name, address: `${colToLetter(colWalt)}${rr}`, label: `${nameVal} WALT`, sourceKind: "xlsx" });
            }
          }
        }

        if (annualizedRent === undefined && shareRaw === undefined && sitesOccupied === undefined) continue;

        const effectiveCarrierRaw = !isPlaceholderCarrier(carrierRaw)
          ? carrierRaw
          : !isPlaceholderCarrier(nameVal)
            ? nameVal
            : "";

        parsedRows.push({
          tenant: {
            tenantName: nameVal,
            carrierGroup: effectiveCarrierRaw ? normalizeCarrierGroup(effectiveCarrierRaw) : undefined,
            creditRating: ratingVal || undefined,
            annualizedRent,
            sitesOccupied,
            remainingTermYrs,
            tableIdx: curTable,
            refs,
          },
          shareRaw,
        });
      }

      // RT179-09 + RT180-04 + RT180-15: Normalize tenant share % (supporting bps, explicit %, Excel %-fmt, decimal schedules, and single-row bare `1` disambiguation!)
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

      for (const row of parsedRows) {
        if (row.shareRaw) {
          if (/%/.test(row.shareRaw.rawText)) {
            row.tenant.portfolioSharePct = row.shareRaw.num;
          } else if (row.shareRaw.isPctFmt) {
            row.tenant.portfolioSharePct = row.shareRaw.num * 100;
          } else if (row.shareRaw.isBpsFmt) {
            row.tenant.portfolioSharePct = row.shareRaw.num / 100;
          } else if (rawShares.length === 1 && row.shareRaw.num === 1) {
            // RT180-04: Defer bare `1` on a 1-row table to runTelecomTowerAudit where siteLeasingRevenue disambiguates 1% vs 100%!
            row.tenant.portfolioSharePct = 100;
            row.tenant._singleBareOneShare = true;
          } else if (isDecimalSchedule) {
            row.tenant.portfolioSharePct = row.shareRaw.num * 100;
          } else {
            row.tenant.portfolioSharePct = row.shareRaw.num;
          }
        }
        tenants.push(row.tenant);
      }

      if (parsedRows.length === 0) {
        warnings.push(`Tenant schedule header on '${sheet.name}' row ${r} contained no parseable MNO rows.`);
      }
      r = rr + 1;
      continue;
    }
    r++;
  }

  return { tenants, nextTableIdx: tableIdx, carrierTableIndices };
}

function parseWorkbookTower(wb: XlsxWorkbookModel, explicitCurrency?: string): ParsedTowerData {
  const warnings: string[] = [];
  const formulaErrors: TelecomTowerCellRef[] = [];
  const metrics: ParsedTowerData["metrics"] = {};
  const tenants: TelecomTowerTenant[] = [];
  const carrierTableIndices = new Set<number>();
  let tableIdx = 0;

  let detectedCurrency = explicitCurrency;
  let periodLabel = "Current Period";
  let allHeaderText = "";
  let totalPctCandidates = 0;
  let decimalPctCandidates = 0;

  const DIMENSIONLESS_KEYS = new Set<keyof ParsedTowerData["metrics"]>([
    "totalTowerSites",
    "totalTenantLeases",
    "tenancyRatioX",
    "tcfMarginPct",
    "mlaWaltYears",
    "annualEscalatorPct",
    "ownedEasementSites",
    "groundControlPct",
    "maintCapexPct",
    "absLtvPct",
    "absDscrX",
  ]);
  const COUNT_KEYS = new Set<keyof ParsedTowerData["metrics"]>([
    "totalTowerSites",
    "totalTenantLeases",
    "ownedEasementSites",
  ]);
  const PCT_KEYS = new Set<keyof ParsedTowerData["metrics"]>([
    "tcfMarginPct",
    "annualEscalatorPct",
    "groundControlPct",
    "maintCapexPct",
    "absLtvPct",
  ]);

  for (const sheet of wb.sheets) {
    // 1. Scan for formula errors across ALL cells (fail-closed!)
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

    // 2. Banner scan (RT180-08: ONLY title/header rows that contain NO metric key-value data cells!)
    let bannerText = sheet.name;
    const maxR = Math.min(sheet.rowCount, 500);
    const maxC = Math.min(sheet.colCount, 24);
    for (let r = 1; r <= Math.min(6, maxR); r++) {
      let rowHasNumericData = false;
      let rowMatchesMetric = false;
      const rowTexts: string[] = [];
      for (let c = 1; c <= Math.min(10, maxC); c++) {
        const cellVal = getCellEffectiveValue(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (typeof cellVal === "number" && Number.isFinite(cellVal)) {
          // Year headers like 2026 / 2027 in banner rows don't disqualify a header row
          if (cellVal < 1900 || cellVal > 2100 || !Number.isInteger(cellVal)) {
            rowHasNumericData = true;
          }
        } else if (typeof cellVal === "string") {
          const t = sanitizeText(cellVal, 160);
          if (t) {
            rowTexts.push(t);
            if (c <= 3 && matchTowerMetricKey(t) !== null) rowMatchesMetric = true;
            if (periodLabel === "Current Period") {
              const pm = /\b((?:FY|CY|LTM|NTM|Q[1-4]\s*)\s*(?:20\d{2}|'\d{2})|(?:20\d{2})E?)\b/i.exec(t);
              if (pm) periodLabel = pm[1]!.trim();
            }
          }
        }
      }
      if (!rowHasNumericData) {
        bannerText += " " + rowTexts.join(" ");
      }
    }
    allHeaderText += " " + bannerText;
    const sheetScale = detectSheetScale(bannerText);
    if (!detectedCurrency) {
      detectedCurrency = detectCurrency(bannerText);
    }

    // 3. Extract tenant schedule rows if present
    const sched = extractTenantsFromSheet(sheet, sheetScale, tableIdx, warnings);
    tenants.push(...sched.tenants);
    for (const idx of sched.carrierTableIndices) carrierTableIndices.add(idx);
    tableIdx = sched.nextTableIdx;

    // 4. Key-value metric extraction across rows (RT180-08: supports side-by-side KPI cards without right column overwriting left!)
    for (let r = 1; r <= maxR; r++) {
      for (let labelCol = 1; labelCol <= maxC; labelCol++) {
        const lVal = getCellEffectiveValue(sheet.cells.get(`${colToLetter(labelCol)}${r}`));
        if (typeof lVal !== "string") continue;
        const labelStr = sanitizeText(lVal, 180);
        if (!labelStr) continue;
        allHeaderText += " " + labelStr;

        const key = matchTowerMetricKey(labelStr);
        if (!key) continue;

        const isDim = DIMENSIONLESS_KEYS.has(key);
        const countScale = COUNT_KEYS.has(key) ? detectCountUnitScale(labelStr) : 1n;
        const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
        const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);

        // Scan rightward until hitting another string label (side-by-side KPI boundary!), picking latest period in the same block
        let chosen: MetricPoint | undefined;
        for (let vc = labelCol + 1; vc <= Math.min(labelCol + 8, maxC); vc++) {
          const vCell = sheet.cells.get(`${colToLetter(vc)}${r}`);
          if (!vCell) continue;
          const vEff = getCellEffectiveValue(vCell);
          if (vEff === null || vEff === undefined) continue;
          if (typeof vEff === "string") {
            const vTrim = sanitizeText(vEff, 120);
            if (!vTrim) continue;
            // Stop at a new metric label / non-numeric descriptive column (side-by-side KPI layout!)
            const pTest = parseCellNumeric(vCell, labelStr, sheetScale, isDim, countScale);
            if (!pTest) {
              if (/[A-Za-z]{3,}/.test(vTrim) && !/^(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|jpy|chf|bps|yrs?|years?|mos?|months?|mm|bn|n\/a|na|tbd)$/i.test(vTrim)) {
                break;
              }
              continue;
            }
            chosen = {
              value: pTest.num,
              ref: {
                sheet: sheet.name,
                address: `${colToLetter(vc)}${r}`,
                label: labelStr,
                sourceKind: "xlsx",
              },
              rawText: pTest.rawText,
              numFmt: vCell.numFmt,
              isPctFormatted: pTest.isPctFormatted,
              isBpsLabeled: isBps || pTest.isBpsFormatted,
              isMonthsLabeled: isMos,
              hasExplicitScale: pTest.hasExplicitScale,
            };
            continue;
          }
          const p = parseCellNumeric(vCell, labelStr, sheetScale, isDim, countScale);
          if (!p) continue;
          chosen = {
            value: p.num,
            ref: {
              sheet: sheet.name,
              address: `${colToLetter(vc)}${r}`,
              label: labelStr,
              sourceKind: "xlsx",
            },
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

  return {
    sourceName: wb.fileName || "tower_model.xlsx",
    periodLabel,
    currency: detectedCurrency || "USD",
    pureDecimalSheet: totalPctCandidates > 0 && decimalPctCandidates === totalPctCandidates,
    hasTowerDomainAnchor: hasExplicitTowerDomainSignal(allHeaderText),
    formulaErrors,
    metrics,
    tenants,
    carrierTableIndices,
    warnings,
  };
}

function parsePdfTower(pdf: PdfExtractionResult, explicitCurrency?: string): ParsedTowerData {
  const warnings: string[] = [];
  const metrics: ParsedTowerData["metrics"] = {};
  const tenants: TelecomTowerTenant[] = [];

  let allText = pdf.fileName ?? "";
  let bannerOnlyText = pdf.fileName ?? "";
  for (const tbl of pdf.tables) {
    const tHead = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    allText += " " + tHead;
    bannerOnlyText += " " + (tbl.title ?? "") + " " + (tbl.bannerText ?? "");
    for (const row of tbl.rows) allText += " " + row.label;
  }
  for (const nc of pdf.narrativeClaims) {
    allText += " " + nc.label + " " + nc.contextSnippet;
  }

  const currency = explicitCurrency || detectCurrency(bannerOnlyText) || detectCurrency(allText) || "USD";
  // RT180-11: Compute fallback docScale strictly from banner/title text, never global narrative claims!
  const docScale = detectSheetScale(bannerOnlyText);
  let periodLabel = "Current Period";
  const pm = /\b((?:FY|CY|LTM|NTM|Q[1-4]\s*)\s*(?:20\d{2}|'\d{2}))\b/i.exec(allText);
  if (pm) periodLabel = pm[1]!.trim();

  const DIMENSIONLESS_KEYS = new Set<keyof ParsedTowerData["metrics"]>([
    "totalTowerSites",
    "totalTenantLeases",
    "tenancyRatioX",
    "tcfMarginPct",
    "mlaWaltYears",
    "annualEscalatorPct",
    "ownedEasementSites",
    "groundControlPct",
    "maintCapexPct",
    "absLtvPct",
    "absDscrX",
  ]);
  const COUNT_KEYS = new Set<keyof ParsedTowerData["metrics"]>([
    "totalTowerSites",
    "totalTenantLeases",
    "ownedEasementSites",
  ]);

  // 1. Extract from PDF tables first
  for (const tbl of pdf.tables) {
    const tblHeaderText = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    const tblScale =
      tbl.bannerScale > 1n
        ? tbl.bannerScale
        : detectSheetScale(tblHeaderText) !== 1n
          ? detectSheetScale(tblHeaderText)
          : docScale;
    for (const row of tbl.rows) {
      const labelStr = sanitizeText(row.label, 180);
      if (!labelStr) continue;
      const key = matchTowerMetricKey(labelStr);
      if (!key || metrics[key]) continue;
      const isDim = DIMENSIONLESS_KEYS.has(key);
      const countScale = COUNT_KEYS.has(key) ? detectCountUnitScale(labelStr) : 1n;
      const isBps = /\bbps\b|basis\s+points?/i.test(labelStr);
      const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr);
      const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
      const effScale = isDim ? countScale : explicitScale ?? detectRowScaleOverride(labelStr) ?? tblScale;

      for (let i = row.cells.length - 1; i >= 0; i--) {
        const c = row.cells[i]!;
        const raw = sanitizeText(c.rawText, 64);
        if (!raw) continue;
        // RT180-11: Skip zero-dash placeholders ("—", "–", "-") on dimensionless/ratio/duration metrics!
        if (isDim && (c.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
        const isCellBps = isBps || c.parsed?.isBps || /\bbps\b/i.test(raw);
        const isCellMos = isMos || /\b(?:mos?|months?)\b/i.test(raw);
        let val: number | undefined;
        if (c.parsed != null) {
          const parsedVal = Number(c.parsed.valueMicro) / 1_000_000;
          if (isDim || /%|\bbps\b/i.test(raw)) {
            const reparsed = parseFinancialNumber(raw, { bannerScale: /%|\bbps\b/i.test(raw) ? 1n : countScale, allowYearLikeNumber: true });
            if (reparsed && isDim && reparsed.isZeroDash) continue;
            val = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : parsedVal;
          } else if (c.scaleSource === "suffix") {
            val = parsedVal;
          } else {
            const reparsed = parseFinancialNumber(raw, { bannerScale: effScale, allowYearLikeNumber: true });
            val = reparsed ? Number(reparsed.valueMicro) / 1_000_000 : parsedVal;
          }
        } else {
          const reparsed = parseFinancialNumber(raw, {
            bannerScale: /%|\bbps\b/i.test(raw) ? 1n : effScale,
            allowYearLikeNumber: true,
          });
          if (reparsed && isDim && reparsed.isZeroDash) continue;
          if (reparsed) val = Number(reparsed.valueMicro) / 1_000_000;
        }
        if (val !== undefined && Number.isFinite(val)) {
          metrics[key] = {
            value: val,
            ref: {
              sheet: `PDF p.${tbl.page}`,
              address: `p.${tbl.page} ${tbl.title || "Table"}`,
              label: labelStr,
              sourceKind: "pdf",
              page: tbl.page,
            },
            rawText: raw,
            isBpsLabeled: isCellBps,
            isMonthsLabeled: isCellMos,
            hasExplicitScale: explicitScale !== undefined || c.scaleSource === "suffix",
          };
          break;
        }
      }
    }
  }

  // 2. Fallback: narrative claims from PDF (RT180-11: match strictly nc.label, never full contextSnippet; respect row scale overrides & zero-dash!)
  for (const nc of pdf.narrativeClaims) {
    const labelStr = sanitizeText(nc.label, 180);
    if (!labelStr) continue;
    const key = matchTowerMetricKey(labelStr);
    if (!key || metrics[key]) continue;
    const isDim = DIMENSIONLESS_KEYS.has(key);
    const countScale = COUNT_KEYS.has(key) ? detectCountUnitScale(labelStr) : 1n;
    const raw = sanitizeText(nc.rawText, 64);
    if (isDim && (nc.parsed?.isZeroDash || /^[-–—]+$/.test(raw))) continue;
    const isBps = /\bbps\b|basis\s+points?/i.test(labelStr) || /\bbps\b/i.test(raw) || Boolean(nc.parsed?.isBps);
    const isMos = /\(\s*(?:mos?|months?)\s*\)|\bmonths?\b/i.test(labelStr) || /\b(?:mos?|months?)\b/i.test(raw);
    const explicitScale = !isDim ? detectRowExplicitMonetaryScale(labelStr) : undefined;
    const effScale = isDim ? countScale : explicitScale ?? detectRowScaleOverride(labelStr) ?? docScale;
    const reparsed = parseFinancialNumber(raw, {
      bannerScale: /%|\bbps\b/i.test(raw) ? 1n : effScale,
      allowYearLikeNumber: true,
    });
    if (reparsed && isDim && reparsed.isZeroDash) continue;
    const val = reparsed
      ? Number(reparsed.valueMicro) / 1_000_000
      : nc.parsed
        ? Number(nc.parsed.valueMicro) / 1_000_000
        : undefined;
    if (val !== undefined && Number.isFinite(val)) {
      metrics[key] = {
        value: val,
        ref: {
          sheet: `PDF p.${nc.page}`,
          address: `p.${nc.page}`,
          label: labelStr,
          sourceKind: "pdf",
          page: nc.page,
        },
        rawText: raw,
        isBpsLabeled: isBps,
        isMonthsLabeled: isMos,
      };
    }
  }

  return {
    sourceName: pdf.fileName || "tower_deck.pdf",
    periodLabel,
    currency,
    pureDecimalSheet: false,
    hasTowerDomainAnchor: hasExplicitTowerDomainSignal(allText),
    formulaErrors: [],
    metrics,
    tenants,
    warnings,
  };
}

function isWorkbook(x: XlsxWorkbookModel | PdfExtractionResult): x is XlsxWorkbookModel {
  return "sheets" in x && Array.isArray(x.sheets);
}

export function runTelecomTowerAudit(
  input: XlsxWorkbookModel | PdfExtractionResult,
  opts?: TelecomTowerAuditOptions,
): TelecomTowerReport {
  const mat = opts?.materialityDollars !== undefined && Number.isFinite(opts.materialityDollars) && opts.materialityDollars >= 0
    ? opts.materialityDollars
    : 1;
  const minTenancy = opts?.minTenancyRatio !== undefined && Number.isFinite(opts.minTenancyRatio)
    ? Math.min(5.0, Math.max(1.0, opts.minTenancyRatio))
    : 2.0;
  const minTcfMargin = opts?.minTcfMarginPct !== undefined && Number.isFinite(opts.minTcfMarginPct)
    ? Math.min(95, Math.max(40, opts.minTcfMarginPct))
    : 70.0;
  const minWalt = opts?.minMlaWaltYears !== undefined && Number.isFinite(opts.minMlaWaltYears)
    ? Math.min(25, Math.max(1, opts.minMlaWaltYears))
    : 7.0;
  const minGroundCtrl = opts?.minGroundControlPct !== undefined && Number.isFinite(opts.minGroundControlPct)
    ? Math.min(100, Math.max(10, opts.minGroundControlPct))
    : 60.0;
  const minDscr = opts?.minAbsDscrX !== undefined && Number.isFinite(opts.minAbsDscrX)
    ? Math.min(4.0, Math.max(1.1, opts.minAbsDscrX))
    : 1.8;
  const maxLtv = opts?.maxAbsLtvPct !== undefined && Number.isFinite(opts.maxAbsLtvPct)
    ? Math.min(90, Math.max(20, opts.maxAbsLtvPct))
    : 65.0;
  const maxMno = opts?.maxSingleMnoPct !== undefined && Number.isFinite(opts.maxSingleMnoPct)
    ? Math.min(95, Math.max(15, opts.maxSingleMnoPct))
    : 40.0;

  const parsed = isWorkbook(input)
    ? parseWorkbookTower(input, opts?.currency)
    : parsePdfTower(input, opts?.currency);

  const ccy = parsed.currency;
  const m = parsed.metrics;
  const checks: TelecomTowerCheck[] = [];
  const warnings = [...parsed.warnings];

  // Normalize key scalar metrics
  const totalTowerSites = m.totalTowerSites?.value;
  const totalTenantLeases = m.totalTenantLeases?.value;
  const reportedTenancy = m.tenancyRatioX?.value;
  const anchorTenantRevenue = m.anchorTenantRevenue?.value;
  const colocationRevenue = m.colocationRevenue?.value;
  const subseaFiberRevenue = m.subseaFiberRevenue?.value;
  const siteLeasingRevenue = m.siteLeasingRevenue?.value;
  const groundRentExpense = m.groundRentExpense !== undefined ? Math.abs(m.groundRentExpense.value) : undefined;
  const siteOpexExpense = m.siteOpexExpense !== undefined ? Math.abs(m.siteOpexExpense.value) : undefined;
  const towerCashFlow = m.towerCashFlow?.value;
  const reportedTcfMargin = normalizePct(m.tcfMarginPct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const mlaWaltYears = normalizeYears(m.mlaWaltYears);
  const annualEscalatorPct = normalizePct(m.annualEscalatorPct, { smallRate: true, pureDecimalSheet: parsed.pureDecimalSheet });
  const ownedEasementSites = m.ownedEasementSites?.value;
  const reportedGroundCtrl = normalizePct(m.groundControlPct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const maintenanceCapex = m.maintenanceCapex !== undefined ? Math.abs(m.maintenanceCapex.value) : undefined;
  const reportedMaintCapexPct = normalizePct(m.maintCapexPct, { smallRate: true, pureDecimalSheet: parsed.pureDecimalSheet });
  const absNotesBalance = m.absNotesBalance?.value;
  const appraisedPortfolioValue = m.appraisedPortfolioValue?.value;
  const reportedAbsLtv = normalizePct(m.absLtvPct, { pureDecimalSheet: parsed.pureDecimalSheet });
  const annualAbsDebtService = m.annualAbsDebtService?.value;
  const reportedAbsDscr = m.absDscrX?.value;

  const hasAnyMetric =
    totalTowerSites !== undefined ||
    totalTenantLeases !== undefined ||
    reportedTenancy !== undefined ||
    siteLeasingRevenue !== undefined ||
    towerCashFlow !== undefined ||
    reportedTcfMargin !== undefined ||
    mlaWaltYears !== undefined ||
    reportedGroundCtrl !== undefined ||
    absNotesBalance !== undefined ||
    reportedAbsLtv !== undefined ||
    reportedAbsDscr !== undefined ||
    parsed.tenants.length > 0;

  if (!parsed.hasTowerDomainAnchor || !hasAnyMetric) {
    warnings.push(
      "No Telecom-Tower, Subsea-Fiber, or Digital-Infra ABS anchors detected (expected Tower Sites, Tenancy Ratio, Site Leasing Revenue, Tower Cash Flow [TCF], MLA WALT, Ground-Lease Control, ABS DSCR/LTV, or MNO Tenant Schedule).",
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
        tenantCount: 0,
        towerScore: 0,
        towerGrade: "N/A",
      },
      tenants: [],
      checks: [],
      warnings,
    };
  }

  // ── 0. Fail-Closed Formula Error Gate & Negative Parameter Guard ──
  if (parsed.formulaErrors.length > 0) {
    checks.push({
      id: "TOWER-ERR",
      kind: "TOWER_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Zero Spreadsheet Formula Errors Across Digital-Infra ABS Model",
      status: "FAIL",
      expectedValue: 0,
      actualValue: parsed.formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${parsed.formulaErrors.length} formula error cell(s) (${parsed.formulaErrors.slice(0, 5).map((r) => r.label).join(", ")}). Fail-closed audit gate triggered.`,
      refs: parsed.formulaErrors.slice(0, 8),
    });
  }

  // RT180-10: Expand TOWER-NEG to catch negative revenue components, negative Maint CapEx %, and negative tenant rent/sites/shares!
  const negRefs: TelecomTowerCellRef[] = [];
  const negPairs: Array<[string, MetricPoint | undefined]> = [
    ["Total Tower Sites", m.totalTowerSites],
    ["Total Tenant Leases", m.totalTenantLeases],
    ["Anchor Tenant Revenue", m.anchorTenantRevenue],
    ["Co-Location Revenue", m.colocationRevenue],
    ["Subsea Fiber Revenue", m.subseaFiberRevenue],
    ["Site Leasing Revenue", m.siteLeasingRevenue],
    ["ABS Notes Balance", m.absNotesBalance],
    ["Appraised Portfolio Value", m.appraisedPortfolioValue],
    ["Annual ABS Debt Service", m.annualAbsDebtService],
    ["Owned/Easement Sites", m.ownedEasementSites],
  ];
  for (const [, pt] of negPairs) {
    if (pt && pt.value < 0) negRefs.push(pt.ref);
  }
  if (reportedMaintCapexPct !== undefined && reportedMaintCapexPct < 0 && m.maintCapexPct) {
    negRefs.push(m.maintCapexPct.ref);
  }
  for (const t of parsed.tenants) {
    if (
      (t.annualizedRent !== undefined && t.annualizedRent < 0) ||
      (t.sitesOccupied !== undefined && t.sitesOccupied < 0) ||
      (t.portfolioSharePct !== undefined && t.portfolioSharePct < 0)
    ) {
      if (t.refs[0]) negRefs.push(t.refs[0]);
    }
  }
  if (negRefs.length > 0) {
    checks.push({
      id: "TOWER-NEG",
      kind: "TOWER_FORMULA_INTEGRITY",
      category: "Workbook Formula Integrity",
      title: "Non-Negative Physical Tower, Revenue, Tenant & Securitization Balances",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negRefs.length,
      unit: "COUNT",
      detail: `Detected ${negRefs.length} impossible negative tower/tenant/ABS balance(s): ${negRefs.slice(0, 6).map((r) => r.label).join(", ")}.`,
      refs: negRefs.slice(0, 8),
    });
  }

  // ── 1. Tenancy Ratio Bridge & Institutional Co-Location Floor ──
  let effTenancy = reportedTenancy;
  if (totalTowerSites !== undefined && totalTenantLeases !== undefined) {
    if (totalTowerSites <= 0 || totalTenantLeases <= 0) {
      checks.push({
        id: "TOWER-01A",
        kind: "TOWER_TENANCY",
        category: "Tower Portfolio & Tenancy Density",
        title: "Tenancy Ratio = Total Tenant Leases / Total Tower Sites",
        status: "FAIL",
        expectedValue: 1,
        actualValue: 0,
        unit: "MULTIPLE",
        detail: `Invalid non-positive site or lease count (Sites=${totalTowerSites}, Leases=${totalTenantLeases}); cannot establish valid tower tenancy density.`,
        refs: [m.totalTenantLeases!.ref, m.totalTowerSites!.ref],
      });
    } else {
      const calcTenancy = totalTenantLeases / totalTowerSites;
      effTenancy = calcTenancy;
      if (reportedTenancy !== undefined) {
        const diff = Math.abs(reportedTenancy - calcTenancy);
        const pass = diff <= 0.025;
        checks.push({
          id: "TOWER-01A",
          kind: "TOWER_TENANCY",
          category: "Tower Portfolio & Tenancy Density",
          title: "Tenancy Ratio = Total Tenant Leases / Total Tower Sites",
          status: pass ? "PASS" : "FAIL",
          expectedValue: calcTenancy,
          actualValue: reportedTenancy,
          unit: "MULTIPLE",
          detail: pass
            ? `Reported Tenancy Ratio (${reportedTenancy.toFixed(2)}x) ties cleanly to ${Math.round(totalTenantLeases).toLocaleString("en-US")} leases / ${Math.round(totalTowerSites).toLocaleString("en-US")} sites = ${calcTenancy.toFixed(2)}x.`
            : `Tenancy Ratio mismatch: reported ${reportedTenancy.toFixed(2)}x vs calculated ${calcTenancy.toFixed(2)}x (Δ=${diff.toFixed(2)}x).`,
          refs: [m.tenancyRatioX!.ref, m.totalTenantLeases!.ref, m.totalTowerSites!.ref],
        });
      }
    }
  }

  if (effTenancy !== undefined) {
    const hardFloor = Math.min(1.35, minTenancy);
    const status: "PASS" | "WARN" | "FAIL" =
      effTenancy < hardFloor ? "FAIL" : effTenancy < minTenancy ? "WARN" : "PASS";
    const refs: TelecomTowerCellRef[] = [];
    if (m.tenancyRatioX) refs.push(m.tenancyRatioX.ref);
    if (m.totalTenantLeases) refs.push(m.totalTenantLeases.ref);
    if (m.totalTowerSites) refs.push(m.totalTowerSites.ref);
    checks.push({
      id: "TOWER-01",
      kind: "TOWER_TENANCY",
      category: "Tower Portfolio & Tenancy Density",
      title: `Portfolio Tenancy Ratio Benchmark (>= ${minTenancy.toFixed(2)}x / Single-Tenant Risk < ${hardFloor.toFixed(2)}x)`,
      status,
      expectedValue: minTenancy,
      actualValue: effTenancy,
      unit: "MULTIPLE",
      detail:
        status === "PASS"
          ? `Portfolio tenancy (${effTenancy.toFixed(2)}x) demonstrates strong multi-carrier colocation leverage (>= ${minTenancy.toFixed(2)}x).`
          : status === "WARN"
            ? `Portfolio tenancy (${effTenancy.toFixed(2)}x) is below institutional ${minTenancy.toFixed(2)}x multi-tenant target (hard floor ${hardFloor.toFixed(2)}x).`
            : `CRITICAL: Portfolio tenancy (${effTenancy.toFixed(2)}x) breaches single-tenant concentration floor (< ${hardFloor.toFixed(2)}x).`,
      refs,
    });
  }

  // ── 2. Site Leasing Revenue Stack & Tower Cash Flow (TCF) Bridge ──
  const revParts = [anchorTenantRevenue, colocationRevenue, subseaFiberRevenue].filter((x): x is number => x !== undefined);
  if (siteLeasingRevenue !== undefined && revParts.length >= 2) {
    const sumRev = revParts.reduce((a, b) => a + b, 0);
    const diff = Math.abs(siteLeasingRevenue - sumRev);
    const tol = Math.max(mat, Math.abs(siteLeasingRevenue) * 0.0005);
    const pass = diff <= tol;
    const refs: TelecomTowerCellRef[] = [m.siteLeasingRevenue!.ref];
    if (m.anchorTenantRevenue) refs.push(m.anchorTenantRevenue.ref);
    if (m.colocationRevenue) refs.push(m.colocationRevenue.ref);
    if (m.subseaFiberRevenue) refs.push(m.subseaFiberRevenue.ref);
    checks.push({
      id: "TOWER-02A",
      kind: "TOWER_TCF_BRIDGE",
      category: "Site Leasing Revenue & Tower Cash Flow Bridge",
      title: "Site Leasing Revenue = Anchor + Co-Location/Amendment + Subsea/Backhaul Fiber",
      status: pass ? "PASS" : "FAIL",
      expectedValue: sumRev,
      actualValue: siteLeasingRevenue,
      unit: "MONEY",
      detail: pass
        ? `Total Site Leasing Revenue (${formatMoney(siteLeasingRevenue, ccy)}) reconciles cleanly to component stack (${formatMoney(sumRev, ccy)}).`
        : `Revenue stack break: Reported Site Leasing Revenue ${formatMoney(siteLeasingRevenue, ccy)} vs sum of components ${formatMoney(sumRev, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
      refs,
    });
  }

  let effTcf = towerCashFlow;
  if (siteLeasingRevenue !== undefined && (groundRentExpense !== undefined || siteOpexExpense !== undefined)) {
    const calcTcf = siteLeasingRevenue - (groundRentExpense ?? 0) - (siteOpexExpense ?? 0);
    const hasBothExpenses = groundRentExpense !== undefined && siteOpexExpense !== undefined;
    if (towerCashFlow !== undefined) {
      const diff = Math.abs(towerCashFlow - calcTcf);
      const tol = Math.max(mat, Math.abs(siteLeasingRevenue) * 0.0005);
      // RT180-10: Only flag TCF bridge break when BOTH expenses are present OR reported TCF impossibly exceeds Rev - single known expense!
      if (hasBothExpenses || towerCashFlow > calcTcf + tol || diff <= tol) {
        const pass = diff <= tol;
        const refs: TelecomTowerCellRef[] = [m.towerCashFlow!.ref, m.siteLeasingRevenue!.ref];
        if (m.groundRentExpense) refs.push(m.groundRentExpense.ref);
        if (m.siteOpexExpense) refs.push(m.siteOpexExpense.ref);
        checks.push({
          id: "TOWER-02B",
          kind: "TOWER_TCF_BRIDGE",
          category: "Site Leasing Revenue & Tower Cash Flow Bridge",
          title: "Tower Cash Flow (TCF) = Site Leasing Revenue − Ground Rent − Site Operating Expenses",
          status: pass ? "PASS" : "FAIL",
          expectedValue: calcTcf,
          actualValue: towerCashFlow,
          unit: "MONEY",
          detail: pass
            ? `Tower Cash Flow (${formatMoney(towerCashFlow, ccy)}) ties cleanly to Revenue (${formatMoney(siteLeasingRevenue, ccy)}) minus Ground Rent (${formatMoney(groundRentExpense ?? 0, ccy)}) and Site OpEx (${formatMoney(siteOpexExpense ?? 0, ccy)}).`
            : `TCF bridge break: reported ${formatMoney(towerCashFlow, ccy)} vs calculated ${formatMoney(calcTcf, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
          refs,
        });
      }
    } else {
      effTcf = calcTcf;
    }
  }

  let effTcfMargin = reportedTcfMargin;
  if (effTcf !== undefined && siteLeasingRevenue !== undefined) {
    if (siteLeasingRevenue <= 0) {
      checks.push({
        id: "TOWER-02C",
        kind: "TOWER_TCF_BRIDGE",
        category: "Site Leasing Revenue & Tower Cash Flow Bridge",
        title: "Tower Cash Flow (TCF) Margin Reconciliation",
        status: "FAIL",
        expectedValue: minTcfMargin,
        actualValue: 0,
        unit: "PCT",
        detail: `Site Leasing Revenue is non-positive (${formatMoney(siteLeasingRevenue, ccy)}); TCF Margin cannot be computed.`,
        refs: [m.siteLeasingRevenue!.ref],
      });
    } else {
      const calcMargin = (effTcf / siteLeasingRevenue) * 100;
      effTcfMargin = calcMargin;
      if (reportedTcfMargin !== undefined) {
        const diff = Math.abs(reportedTcfMargin - calcMargin);
        const pass = diff <= 0.35;
        checks.push({
          id: "TOWER-02C",
          kind: "TOWER_TCF_BRIDGE",
          category: "Site Leasing Revenue & Tower Cash Flow Bridge",
          title: "TCF Margin (%) = Tower Cash Flow / Site Leasing Revenue",
          status: pass ? "PASS" : "FAIL",
          expectedValue: calcMargin,
          actualValue: reportedTcfMargin,
          unit: "PCT",
          detail: pass
            ? `Reported TCF Margin (${reportedTcfMargin.toFixed(2)}%) reconciles cleanly to TCF / Site Leasing Revenue (${calcMargin.toFixed(2)}%).`
            : `TCF Margin mismatch: reported ${reportedTcfMargin.toFixed(2)}% vs calculated ${calcMargin.toFixed(2)}% (Δ=${diff.toFixed(2)} pp).`,
          refs: [m.tcfMarginPct!.ref, ...(m.towerCashFlow ? [m.towerCashFlow.ref] : []), m.siteLeasingRevenue!.ref],
        });
      }
    }
  }

  if (effTcfMargin !== undefined) {
    const hardFloor = Math.min(55.0, minTcfMargin);
    const status: "PASS" | "WARN" | "FAIL" =
      effTcfMargin < hardFloor ? "FAIL" : effTcfMargin < minTcfMargin ? "WARN" : "PASS";
    const refs: TelecomTowerCellRef[] = [];
    if (m.tcfMarginPct) refs.push(m.tcfMarginPct.ref);
    if (m.towerCashFlow) refs.push(m.towerCashFlow.ref);
    if (m.siteLeasingRevenue) refs.push(m.siteLeasingRevenue.ref);
    checks.push({
      id: "TOWER-02",
      kind: "TOWER_TCF_BRIDGE",
      category: "Site Leasing Revenue & Tower Cash Flow Bridge",
      title: `Tower Cash Flow (TCF) Margin Benchmark (>= ${minTcfMargin.toFixed(1)}% / Margin Compression Breach < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minTcfMargin,
      actualValue: effTcfMargin,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `TCF Margin (${effTcfMargin.toFixed(2)}%) reflects institutional towerco operating leverage (>= ${minTcfMargin.toFixed(1)}%).`
          : status === "WARN"
            ? `TCF Margin (${effTcfMargin.toFixed(2)}%) trails institutional ${minTcfMargin.toFixed(1)}% floor (ground-rent / power drag).`
            : `CRITICAL: TCF Margin (${effTcfMargin.toFixed(2)}%) breaches hard digital-infra floor (< ${hardFloor.toFixed(1)}%).`,
      refs,
    });
  }

  // ── 3. Anchor-Carrier MLA WALT & Annual Escalator ──
  if (mlaWaltYears !== undefined) {
    const hardFloor = Math.min(4.0, minWalt);
    const status: "PASS" | "WARN" | "FAIL" =
      mlaWaltYears < hardFloor ? "FAIL" : mlaWaltYears < minWalt ? "WARN" : "PASS";
    checks.push({
      id: "TOWER-03",
      kind: "TOWER_MLA_WALT",
      category: "Anchor-Carrier MLA Tenor & Escalators",
      title: `Anchor-Carrier MLA Remaining Term / WALT (>= ${minWalt.toFixed(1)} yrs / Re-Leasing Cliff < ${hardFloor.toFixed(1)} yrs)`,
      status,
      expectedValue: minWalt,
      actualValue: mlaWaltYears,
      unit: "YEARS",
      detail:
        status === "PASS"
          ? `Anchor MLA WALT (${mlaWaltYears.toFixed(2)} yrs) locks long-dated contracted cash flows (>= ${minWalt.toFixed(1)} yrs).`
          : status === "WARN"
            ? `Anchor MLA WALT (${mlaWaltYears.toFixed(2)} yrs) is below ${minWalt.toFixed(1)}-yr institutional ABS refinancing horizon.`
            : `CRITICAL: MLA WALT (${mlaWaltYears.toFixed(2)} yrs) creates near-term carrier renewal cliff (< ${hardFloor.toFixed(1)} yrs).`,
      refs: [m.mlaWaltYears!.ref],
    });
  }

  if (annualEscalatorPct !== undefined) {
    const status: "PASS" | "WARN" | "FAIL" =
      annualEscalatorPct <= 0 ? "FAIL" : annualEscalatorPct < 2.0 ? "WARN" : "PASS";
    checks.push({
      id: "TOWER-03B",
      kind: "TOWER_MLA_WALT",
      category: "Anchor-Carrier MLA Tenor & Escalators",
      title: "Contractual Annual Rent Escalator (>= 2.0% Fixed / CPI-Linked)",
      status,
      expectedValue: 2.0,
      actualValue: annualEscalatorPct,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Contractual escalator (${annualEscalatorPct.toFixed(2)}%/yr) provides predictable organic TCF compounding (>= 2.00%).`
          : status === "WARN"
            ? `Contractual escalator (${annualEscalatorPct.toFixed(2)}%/yr) is below 2.00%/yr inflation protection benchmark.`
            : `CRITICAL: Non-positive annual escalator (${annualEscalatorPct.toFixed(2)}%/yr) exposes TCF to real-terms erosion.`,
      refs: [m.annualEscalatorPct!.ref],
    });
  }

  // ── 4. Ground-Lease Control & Maintenance CapEx Intensity ──
  let effGroundCtrl = reportedGroundCtrl;
  if (ownedEasementSites !== undefined && totalTowerSites !== undefined && totalTowerSites > 0) {
    const calcCtrl = (ownedEasementSites / totalTowerSites) * 100;
    effGroundCtrl = calcCtrl;
    if (reportedGroundCtrl !== undefined) {
      const diff = Math.abs(reportedGroundCtrl - calcCtrl);
      const pass = diff <= 0.5;
      checks.push({
        id: "TOWER-04A",
        kind: "TOWER_GROUND_LEASE",
        category: "Ground-Lease Control & Sustaining CapEx",
        title: "Fee-Owned / Perpetual Easement Share = Controlled Sites / Total Sites",
        status: pass ? "PASS" : "FAIL",
        expectedValue: calcCtrl,
        actualValue: reportedGroundCtrl,
        unit: "PCT",
        detail: pass
          ? `Reported ground control (${reportedGroundCtrl.toFixed(2)}%) ties to ${Math.round(ownedEasementSites).toLocaleString("en-US")} / ${Math.round(totalTowerSites).toLocaleString("en-US")} sites (${calcCtrl.toFixed(2)}%).`
          : `Ground-control share break: reported ${reportedGroundCtrl.toFixed(2)}% vs calculated ${calcCtrl.toFixed(2)}% (Δ=${diff.toFixed(2)} pp).`,
        refs: [m.groundControlPct!.ref, m.ownedEasementSites!.ref, m.totalTowerSites!.ref],
      });
    }
  }

  if (effGroundCtrl !== undefined) {
    const hardFloor = Math.min(35.0, minGroundCtrl);
    const status: "PASS" | "WARN" | "FAIL" =
      effGroundCtrl < hardFloor || effGroundCtrl > 100.5 ? "FAIL" : effGroundCtrl < minGroundCtrl ? "WARN" : "PASS";
    const refs: TelecomTowerCellRef[] = [];
    if (m.groundControlPct) refs.push(m.groundControlPct.ref);
    if (m.ownedEasementSites) refs.push(m.ownedEasementSites.ref);
    if (m.totalTowerSites && refs.length < 2) refs.push(m.totalTowerSites.ref);
    checks.push({
      id: "TOWER-04",
      kind: "TOWER_GROUND_LEASE",
      category: "Ground-Lease Control & Sustaining CapEx",
      title: `Fee-Owned & Perpetual-Easement Ground Control (>= ${minGroundCtrl.toFixed(1)}% / Aggregator Risk < ${hardFloor.toFixed(1)}%)`,
      status,
      expectedValue: minGroundCtrl,
      actualValue: effGroundCtrl,
      unit: "PCT",
      detail:
        effGroundCtrl > 100.5
          ? `CRITICAL: Reported ground-control share (${effGroundCtrl.toFixed(2)}%) exceeds 100% physical bound.`
          : status === "PASS"
            ? `Land control (${effGroundCtrl.toFixed(2)}% fee-owned/easement) insulates portfolio from third-party ground-lease buyouts (>= ${minGroundCtrl.toFixed(1)}%).`
            : status === "WARN"
              ? `Land control (${effGroundCtrl.toFixed(2)}%) is below ${minGroundCtrl.toFixed(1)}% institutional threshold; monitor ground-rent escalation.`
              : `CRITICAL: Low land control (${effGroundCtrl.toFixed(2)}%) exposes portfolio to landlord renewal hold-ups (< ${hardFloor.toFixed(1)}%).`,
      refs,
    });
  }

  let effMaintPct = reportedMaintCapexPct;
  if (maintenanceCapex !== undefined && siteLeasingRevenue !== undefined && siteLeasingRevenue > 0) {
    const calcMaintPct = (maintenanceCapex / siteLeasingRevenue) * 100;
    effMaintPct = calcMaintPct;
    // RT180-10: Reconcile reported Maint CapEx Intensity % against Maintenance CapEx / Site Leasing Revenue!
    if (reportedMaintCapexPct !== undefined) {
      const diff = Math.abs(reportedMaintCapexPct - calcMaintPct);
      const pass = diff <= 0.35;
      checks.push({
        id: "TOWER-04C",
        kind: "TOWER_GROUND_LEASE",
        category: "Ground-Lease Control & Sustaining CapEx",
        title: "Maintenance CapEx Intensity (%) = Maintenance CapEx / Site Leasing Revenue",
        status: pass ? "PASS" : "FAIL",
        expectedValue: calcMaintPct,
        actualValue: reportedMaintCapexPct,
        unit: "PCT",
        detail: pass
          ? `Reported Maint CapEx Intensity (${reportedMaintCapexPct.toFixed(2)}%) reconciles cleanly to Maintenance CapEx / Revenue (${calcMaintPct.toFixed(2)}%).`
          : `Maint CapEx Intensity mismatch: reported ${reportedMaintCapexPct.toFixed(2)}% vs calculated ${calcMaintPct.toFixed(2)}% (Δ=${diff.toFixed(2)} pp).`,
        refs: [m.maintCapexPct!.ref, m.maintenanceCapex!.ref, m.siteLeasingRevenue!.ref],
      });
    }
  }
  if (effMaintPct !== undefined) {
    const status: "PASS" | "WARN" | "FAIL" =
      effMaintPct < 0 || effMaintPct > 12.0 ? "FAIL" : effMaintPct > 8.0 ? "WARN" : "PASS";
    const refs: TelecomTowerCellRef[] = [];
    if (m.maintCapexPct) refs.push(m.maintCapexPct.ref);
    if (m.maintenanceCapex) refs.push(m.maintenanceCapex.ref);
    if (m.siteLeasingRevenue) refs.push(m.siteLeasingRevenue.ref);
    checks.push({
      id: "TOWER-04B",
      kind: "TOWER_GROUND_LEASE",
      category: "Ground-Lease Control & Sustaining CapEx",
      title: "Maintenance CapEx Intensity (<= 8.0% of Site Leasing Revenue / Structural Drag > 12.0%)",
      status,
      expectedValue: 8.0,
      actualValue: effMaintPct,
      unit: "PCT",
      detail:
        effMaintPct < 0
          ? `CRITICAL: Reported Maintenance CapEx intensity (${effMaintPct.toFixed(2)}%) is negative.`
          : status === "PASS"
            ? `Maintenance CapEx intensity (${effMaintPct.toFixed(2)}% of revenue) confirms capital-light tower cash conversion (<= 8.00%).`
            : status === "WARN"
              ? `Maintenance CapEx intensity (${effMaintPct.toFixed(2)}%) is elevated above 8.00% tower benchmark.`
              : `CRITICAL: Maintenance CapEx intensity (${effMaintPct.toFixed(2)}%) breaches 12.00% ceiling (heavy structural reinforcement / subsea repair drag).`,
      refs,
    });
  }

  // ── 5. ABS DSCR & ABS LTV Covenants ──
  let effDscr = reportedAbsDscr;
  let invalidDebtService = false;
  if (effTcf !== undefined && annualAbsDebtService !== undefined) {
    if (annualAbsDebtService <= 0) {
      invalidDebtService = true;
      effDscr = undefined;
      checks.push({
        id: "TOWER-05A",
        kind: "TOWER_ABS_DSCR_LTV",
        category: "ABS Debt Service Coverage & Leverage",
        title: "ABS DSCR = Tower Cash Flow / Annual ABS Debt Service",
        status: "FAIL",
        expectedValue: minDscr,
        actualValue: undefined,
        unit: "MULTIPLE",
        detail: `Annual ABS Debt Service is non-positive (${formatMoney(annualAbsDebtService, ccy)}); cannot validate ABS DSCR (fail-closed).`,
        refs: [m.annualAbsDebtService!.ref],
      });
    } else {
      const calcDscr = effTcf / annualAbsDebtService;
      effDscr = calcDscr;
      if (reportedAbsDscr !== undefined) {
        const diff = Math.abs(reportedAbsDscr - calcDscr);
        const pass = diff <= 0.03;
        checks.push({
          id: "TOWER-05A",
          kind: "TOWER_ABS_DSCR_LTV",
          category: "ABS Debt Service Coverage & Leverage",
          title: "ABS DSCR = Tower Cash Flow / Annual ABS Debt Service",
          status: pass ? "PASS" : "FAIL",
          expectedValue: calcDscr,
          actualValue: reportedAbsDscr,
          unit: "MULTIPLE",
          detail: pass
            ? `Reported ABS DSCR (${reportedAbsDscr.toFixed(2)}x) reconciles cleanly to TCF / Annual ABS Debt Service (${calcDscr.toFixed(2)}x).`
            : `ABS DSCR calculation break: reported ${reportedAbsDscr.toFixed(2)}x vs TCF/Debt Service ${calcDscr.toFixed(2)}x (Δ=${diff.toFixed(2)}x).`,
          refs: [m.absDscrX!.ref, ...(m.towerCashFlow ? [m.towerCashFlow.ref] : []), m.annualAbsDebtService!.ref],
        });
      }
    }
  }

  if (effDscr !== undefined && !invalidDebtService) {
    const hardFloor = Math.min(1.3, minDscr);
    const status: "PASS" | "WARN" | "FAIL" =
      effDscr < hardFloor ? "FAIL" : effDscr < minDscr ? "WARN" : "PASS";
    const refs: TelecomTowerCellRef[] = [];
    if (m.absDscrX) refs.push(m.absDscrX.ref);
    if (m.towerCashFlow) refs.push(m.towerCashFlow.ref);
    if (m.annualAbsDebtService) refs.push(m.annualAbsDebtService.ref);
    checks.push({
      id: "TOWER-05",
      kind: "TOWER_ABS_DSCR_LTV",
      category: "ABS Debt Service Coverage & Leverage",
      title: `Digital-Infra ABS DSCR Covenant (>= ${minDscr.toFixed(2)}x / Rapid Amortization < ${hardFloor.toFixed(2)}x)`,
      status,
      expectedValue: minDscr,
      actualValue: effDscr,
      unit: "MULTIPLE",
      detail:
        status === "PASS"
          ? `ABS DSCR (${effDscr.toFixed(2)}x) clears cash-trap covenant with strong headroom (>= ${minDscr.toFixed(2)}x).`
          : status === "WARN"
            ? `ABS DSCR (${effDscr.toFixed(2)}x) is below ${minDscr.toFixed(2)}x cash-trap threshold (rapid-amortization trigger ${hardFloor.toFixed(2)}x).`
            : `CRITICAL: ABS DSCR (${effDscr.toFixed(2)}x) triggers rapid amortization / event-of-default breach (< ${hardFloor.toFixed(2)}x).`,
      refs,
    });
  }

  let effLtv = reportedAbsLtv;
  let invalidPortfolioVal = false;
  if (absNotesBalance !== undefined && appraisedPortfolioValue !== undefined) {
    if (appraisedPortfolioValue <= 0) {
      // RT180-10: Never emit fake 999% sentinel or double-penalize TOWER-06 when denominator <= 0!
      invalidPortfolioVal = true;
      effLtv = undefined;
      checks.push({
        id: "TOWER-06A",
        kind: "TOWER_ABS_DSCR_LTV",
        category: "ABS Debt Service Coverage & Leverage",
        title: "ABS LTV (%) = Total ABS Notes Balance / Appraised Portfolio Value",
        status: "FAIL",
        expectedValue: maxLtv,
        actualValue: undefined,
        unit: "PCT",
        detail: `Appraised Portfolio Value is non-positive (${formatMoney(appraisedPortfolioValue, ccy)}); LTV fail-closed breach.`,
        refs: [m.appraisedPortfolioValue!.ref],
      });
    } else {
      const calcLtv = (absNotesBalance / appraisedPortfolioValue) * 100;
      effLtv = calcLtv;
      if (reportedAbsLtv !== undefined) {
        const diff = Math.abs(reportedAbsLtv - calcLtv);
        const pass = diff <= 0.35;
        checks.push({
          id: "TOWER-06A",
          kind: "TOWER_ABS_DSCR_LTV",
          category: "ABS Debt Service Coverage & Leverage",
          title: "ABS LTV (%) = Total ABS Notes Balance / Appraised Portfolio Value",
          status: pass ? "PASS" : "FAIL",
          expectedValue: calcLtv,
          actualValue: reportedAbsLtv,
          unit: "PCT",
          detail: pass
            ? `Reported ABS LTV (${reportedAbsLtv.toFixed(2)}%) reconciles cleanly to ABS Notes / Appraised Value (${calcLtv.toFixed(2)}%).`
            : `ABS LTV mismatch: reported ${reportedAbsLtv.toFixed(2)}% vs calculated ${calcLtv.toFixed(2)}% (Δ=${diff.toFixed(2)} pp).`,
          refs: [m.absLtvPct!.ref, m.absNotesBalance!.ref, m.appraisedPortfolioValue!.ref],
        });
      }
    }
  }

  if (effLtv !== undefined && !invalidPortfolioVal) {
    const hardCap = Math.max(75.0, maxLtv);
    const status: "PASS" | "WARN" | "FAIL" =
      effLtv > hardCap || effLtv < 0 ? "FAIL" : effLtv > maxLtv ? "WARN" : "PASS";
    const refs: TelecomTowerCellRef[] = [];
    if (m.absLtvPct) refs.push(m.absLtvPct.ref);
    if (m.absNotesBalance) refs.push(m.absNotesBalance.ref);
    if (m.appraisedPortfolioValue) refs.push(m.appraisedPortfolioValue.ref);
    checks.push({
      id: "TOWER-06",
      kind: "TOWER_ABS_DSCR_LTV",
      category: "ABS Debt Service Coverage & Leverage",
      title: `Digital-Infra ABS LTV Ceiling (<= ${maxLtv.toFixed(1)}% / Hard Breach > ${hardCap.toFixed(1)}%)`,
      status,
      expectedValue: maxLtv,
      actualValue: effLtv,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `ABS LTV (${effLtv.toFixed(2)}%) maintains institutional investment-grade collateral cushion (<= ${maxLtv.toFixed(1)}%).`
          : status === "WARN"
            ? `ABS LTV (${effLtv.toFixed(2)}%) exceeds ${maxLtv.toFixed(1)}% target advance rate (hard ceiling ${hardCap.toFixed(1)}%).`
            : `CRITICAL: ABS LTV (${effLtv.toFixed(2)}%) breaches hard securitization ceiling (> ${hardCap.toFixed(1)}%).`,
      refs,
    });
  }

  // ── 6. MNO / Carrier Schedule Tie, Single-MNO Concentration & Share Sum ──
  // RT180-09: Prefer explicit carrier/MNO table over arbitrary table 0!
  const preferredTblIdx =
    parsed.carrierTableIndices && parsed.carrierTableIndices.size > 0
      ? [...parsed.carrierTableIndices][0]!
      : parsed.tenants.length > 0
        ? (parsed.tenants[0]!.tableIdx ?? 0)
        : 0;
  const primaryTenants = parsed.tenants.filter((t) => (t.tableIdx ?? 0) === preferredTblIdx);

  // RT180-04: Disambiguate single-row bare `1` share against `annualizedRent / siteLeasingRevenue`!
  for (const t of primaryTenants) {
    if (t._singleBareOneShare) {
      if (t.annualizedRent !== undefined && siteLeasingRevenue !== undefined && siteLeasingRevenue > 0) {
        const ratio = t.annualizedRent / siteLeasingRevenue;
        if (ratio < 0.2) t.portfolioSharePct = 1.0;
      }
      delete t._singleBareOneShare;
    }
  }

  let scheduleSumRent: number | undefined;
  let maxMnoSharePct: number | undefined;

  if (primaryTenants.length > 0) {
    const rentVals = primaryTenants.map((t) => t.annualizedRent).filter((v): v is number => v !== undefined);
    if (rentVals.length > 0) {
      scheduleSumRent = rentVals.reduce((a, b) => a + b, 0);
      const tol = siteLeasingRevenue !== undefined ? Math.max(mat, Math.abs(siteLeasingRevenue) * 0.0025) : mat;
      // RT180-10: Run TOWER-07A for >= 2 tenants OR 1-tenant schedule exceeding revenue / claiming ~100% share!
      const singleFullSchedule =
        primaryTenants.length === 1 &&
        ((siteLeasingRevenue !== undefined && scheduleSumRent > siteLeasingRevenue + tol) ||
          (primaryTenants[0]!.portfolioSharePct !== undefined && primaryTenants[0]!.portfolioSharePct >= 95));
      if (siteLeasingRevenue !== undefined && (primaryTenants.length >= 2 || singleFullSchedule)) {
        const diff = Math.abs(siteLeasingRevenue - scheduleSumRent);
        const pass = diff <= tol;
        checks.push({
          id: "TOWER-07A",
          kind: "TOWER_MNO_CONCENTRATION",
          category: "MNO Carrier Schedule & Concentration",
          title: "MNO Tenant Schedule Rent Sum Reconciles to Site Leasing Revenue",
          status: pass ? "PASS" : "FAIL",
          expectedValue: siteLeasingRevenue,
          actualValue: scheduleSumRent,
          unit: "MONEY",
          detail: pass
            ? `Sum of ${primaryTenants.length} tenant annualized rent(s) (${formatMoney(scheduleSumRent, ccy)}) ties to Site Leasing Revenue (${formatMoney(siteLeasingRevenue, ccy)}).`
            : `Tenant schedule rent break: schedule sum ${formatMoney(scheduleSumRent, ccy)} vs Site Leasing Revenue ${formatMoney(siteLeasingRevenue, ccy)} (Δ=${formatMoney(diff, ccy)}).`,
          refs: [m.siteLeasingRevenue!.ref, ...primaryTenants.slice(0, 6).flatMap((t) => t.refs.slice(0, 1))],
        });
      }
    }

    const explicitShares = primaryTenants.map((t) => t.portfolioSharePct).filter((v): v is number => v !== undefined);
    if (explicitShares.length > 0) {
      // RT180-10: Sum positive shares too so a negative offset row cannot mask a >100% carrier share!
      const shareSum = explicitShares.reduce((a, b) => a + b, 0);
      const posShareSum = explicitShares.reduce((a, b) => a + Math.max(0, b), 0);
      if (shareSum > 100.5 || posShareSum > 100.5) {
        checks.push({
          id: "TOWER-07C",
          kind: "TOWER_MNO_CONCENTRATION",
          category: "MNO Carrier Schedule & Concentration",
          title: "MNO Revenue Share Sum <= 100.0%",
          status: "FAIL",
          expectedValue: 100,
          actualValue: Math.max(shareSum, posShareSum),
          unit: "PCT",
          detail: `Tenant revenue shares sum to ${Math.max(shareSum, posShareSum).toFixed(2)}% (> 100.5%), indicating double-counted carrier revenue.`,
          refs: primaryTenants.slice(0, 6).flatMap((t) => t.refs.slice(0, 1)),
        });
      }
    }

    // RT180-09: Case-insensitive carrier grouping, canonical hyperscaler names, per-row effective share fallback, and skip "Other"/"Various" aggregate buckets!
    const rentDenom =
      siteLeasingRevenue !== undefined && siteLeasingRevenue > 0
        ? Math.max(siteLeasingRevenue, scheduleSumRent ?? 0)
        : scheduleSumRent ?? 0;

    const byCarrier = new Map<string, { displayName: string; effShare: number; hasShare: boolean; refs: TelecomTowerCellRef[] }>();
    let missingCarrierCount = 0;
    for (const t of primaryTenants) {
      if (!t.carrierGroup || isPlaceholderCarrier(t.carrierGroup)) {
        missingCarrierCount++;
        continue;
      }
      if (isAggregateBucketCarrier(t.carrierGroup)) continue;
      const key = t.carrierGroup.toLowerCase();
      const entry = byCarrier.get(key) ?? { displayName: t.carrierGroup, effShare: 0, hasShare: false, refs: [] };
      const rowShare =
        t.portfolioSharePct !== undefined
          ? t.portfolioSharePct
          : rentDenom > 0 && t.annualizedRent !== undefined && t.annualizedRent > 0
            ? (t.annualizedRent / rentDenom) * 100
            : undefined;
      if (rowShare !== undefined) {
        entry.effShare += rowShare;
        entry.hasShare = true;
      }
      entry.refs.push(...t.refs.slice(0, 1));
      byCarrier.set(key, entry);
    }

    if (missingCarrierCount > 0) {
      warnings.push(`${missingCarrierCount} tenant schedule row(s) had blank/placeholder carrier names and were excluded from MNO concentration grouping.`);
    }

    let topCarrier = "";
    let topShare = -1;
    let topRefs: TelecomTowerCellRef[] = [];
    for (const [, agg] of byCarrier.entries()) {
      if (agg.hasShare && agg.effShare > topShare) {
        topShare = agg.effShare;
        topCarrier = agg.displayName;
        topRefs = agg.refs;
      }
    }

    if (topShare >= 0) {
      maxMnoSharePct = topShare;
      const hardCap = Math.max(55.0, maxMno);
      const status: "PASS" | "WARN" | "FAIL" =
        topShare > hardCap ? "FAIL" : topShare > maxMno ? "WARN" : "PASS";
      checks.push({
        id: "TOWER-07B",
        kind: "TOWER_MNO_CONCENTRATION",
        category: "MNO Carrier Schedule & Concentration",
        title: `Single-MNO Carrier Concentration (<= ${maxMno.toFixed(1)}% / Hard Breach > ${hardCap.toFixed(1)}%)`,
        status,
        expectedValue: maxMno,
        actualValue: topShare,
        unit: "PCT",
        detail:
          status === "PASS"
            ? `Top MNO carrier (${topCarrier}) represents ${topShare.toFixed(2)}% of revenue (<= ${maxMno.toFixed(1)}% limit).`
            : status === "WARN"
              ? `Top MNO carrier (${topCarrier}) concentration (${topShare.toFixed(2)}%) exceeds ${maxMno.toFixed(1)}% diversification target.`
              : `CRITICAL: Single-MNO concentration in ${topCarrier} (${topShare.toFixed(2)}%) breaches hard ${hardCap.toFixed(1)}% counterparty cap.`,
        refs: topRefs.slice(0, 6),
      });
    }
  }

  // ── 7. Compute Verdict & Integrity Score ──
  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: TelecomTowerReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let towerScore = 0;
  let towerGrade: TelecomTowerMetrics["towerGrade"] = "N/A";
  if (checks.length > 0) {
    let rawScore = Math.max(0, 100 - failCount * 22 - warningCount * 7);
    if (failCount > 0) rawScore = Math.min(rawScore, 69);
    if (parsed.formulaErrors.length > 0) rawScore = Math.min(rawScore, 40);
    towerScore = Math.round(rawScore);
    towerGrade =
      towerScore >= 95
        ? "A+"
        : towerScore >= 85
          ? "A"
          : towerScore >= 75
            ? "B"
            : towerScore >= 60
              ? "C"
              : towerScore >= 45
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
      totalTowerSites,
      totalTenantLeases,
      tenancyRatioX: effTenancy,
      anchorTenantRevenue,
      colocationRevenue,
      subseaFiberRevenue,
      siteLeasingRevenue,
      groundRentExpense,
      siteOpexExpense,
      towerCashFlow: effTcf,
      tcfMarginPct: effTcfMargin,
      mlaWaltYears,
      annualEscalatorPct,
      ownedEasementSites,
      groundControlPct: effGroundCtrl,
      maintenanceCapex,
      maintCapexPct: effMaintPct,
      absNotesBalance,
      appraisedPortfolioValue,
      absLtvPct: effLtv,
      annualAbsDebtService,
      absDscrX: effDscr,
      tenantCount: primaryTenants.length,
      scheduleSumRent,
      maxMnoSharePct,
      towerScore,
      towerGrade,
    },
    tenants: parsed.tenants,
    checks,
    warnings,
  };
}

export function renderTelecomTowerMarkdown(
  report: TelecomTowerReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    "# Crossfoot Institutional Telecom-Tower, Subsea-Fiber & Digital-Infra ABS Audit Memo",
    "",
    `- **Engine Version:** v${escapeMd(report.version)}`,
    `- **Portfolio / Issuer:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period / Currency:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} (${escapeMd(ccy)})`,
    `- **Overall Verdict:** **${report.overallStatus}** — Digital-Infra Integrity Score **${m.towerScore}/100 (${m.towerGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key TowerCo, Subsea-Fiber & ABS Metrics (${escapeMd(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Tower Sites / Tenant Leases / Tenancy Ratio | ${m.totalTowerSites !== undefined ? Math.round(m.totalTowerSites).toLocaleString("en-US") : "—"} / ${m.totalTenantLeases !== undefined ? Math.round(m.totalTenantLeases).toLocaleString("en-US") : "—"} / ${m.tenancyRatioX !== undefined ? `${m.tenancyRatioX.toFixed(2)}x` : "—"} |`,
    `| Site Leasing Revenue / Tower Cash Flow (TCF) / TCF Margin | ${m.siteLeasingRevenue !== undefined ? formatMoney(m.siteLeasingRevenue, ccy) : "—"} / ${m.towerCashFlow !== undefined ? formatMoney(m.towerCashFlow, ccy) : "—"} / ${m.tcfMarginPct !== undefined ? `${m.tcfMarginPct.toFixed(2)}%` : "—"} |`,
    `| Anchor MLA WALT / Contractual Escalator | ${m.mlaWaltYears !== undefined ? `${m.mlaWaltYears.toFixed(2)} yrs` : "—"} / ${m.annualEscalatorPct !== undefined ? `${m.annualEscalatorPct.toFixed(2)}%/yr` : "—"} |`,
    `| Ground-Lease Control (Fee/Easement) / Maint CapEx Intensity | ${m.groundControlPct !== undefined ? `${m.groundControlPct.toFixed(2)}%` : "—"} / ${m.maintCapexPct !== undefined ? `${m.maintCapexPct.toFixed(2)}%` : "—"} |`,
    `| ABS Notes / Appraised Value / ABS LTV | ${m.absNotesBalance !== undefined ? formatMoney(m.absNotesBalance, ccy) : "—"} / ${m.appraisedPortfolioValue !== undefined ? formatMoney(m.appraisedPortfolioValue, ccy) : "—"} / ${m.absLtvPct !== undefined ? `${m.absLtvPct.toFixed(2)}%` : "—"} |`,
    `| Annual ABS Debt Service / ABS DSCR / Max Single-MNO Share | ${m.annualAbsDebtService !== undefined ? formatMoney(m.annualAbsDebtService, ccy) : "—"} / ${m.absDscrX !== undefined ? `${m.absDscrX.toFixed(2)}x` : "—"} / ${m.maxMnoSharePct !== undefined ? `${m.maxMnoSharePct.toFixed(2)}%` : "—"} |`,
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

  if (report.tenants.length > 0) {
    lines.push(`## MNO / Anchor Carrier Schedule (${report.tenants.length} Rows)`, "");
    lines.push("| Tenant | Carrier Group | Rating | Annualized Rent | Sites | Share (%) | WALT (Yrs) |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- |");
    for (const t of report.tenants.slice(0, 30)) {
      lines.push(
        `| ${escapeMd(t.tenantName)} | ${escapeMd(t.carrierGroup ?? "—")} | ${escapeMd(t.creditRating ?? "—")} | ${t.annualizedRent !== undefined ? escapeMd(formatMoney(t.annualizedRent, ccy)) : "—"} | ${t.sitesOccupied !== undefined ? Math.round(t.sitesOccupied).toLocaleString("en-US") : "—"} | ${t.portfolioSharePct !== undefined ? `${t.portfolioSharePct.toFixed(2)}%` : "—"} | ${t.remainingTermYrs !== undefined ? `${t.remainingTermYrs.toFixed(1)}` : "—"} |`,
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

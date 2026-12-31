import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

/**
 * Crossfoot v11.9.0 — Commercial Engine #97:
 * Institutional Luxury Hotels, Vacation Ownership (Timeshare), Cruise Lines & Integrated Casino Resorts Audit Engine.
 *
 * Covers global hospitality chains, lodging REITs, cruise lines, casino resorts & timeshare platforms:
 *   - Luxury & Upper-Upscale Hotel Chains / Lodging REITs (Marriott International, Hilton Worldwide,
 *     Hyatt Hotels, InterContinental Hotels Group / IHG, Accor, Wyndham, Choice Hotels,
 *     Host Hotels & Resorts, Park Hotels, Ryman Hospitality, Four Seasons)
 *   - Global Cruise Lines (Carnival Corporation, Royal Caribbean Group, Norwegian Cruise Line Holdings / NCLH,
 *     Viking Holdings, MSC Cruises)
 *   - Integrated Casino Resorts & Vacation Ownership / Timeshare (Las Vegas Sands, Wynn Resorts,
 *     MGM Resorts, Caesars Entertainment, Melco Resorts, Boyd Gaming, Marriott Vacations Worldwide,
 *     Hilton Grand Vacations, Travel + Leisure Co.)
 *
 * 16 Institutional Mathematical Proofs + 5 Subsector-Tiered AMBER Watches:
 *   1. HOSP_REV_MIX_PROOF                   — Rooms/Ticket/Gaming + F&B/Onboard/Mgmt-Franchise + Other = Total Revenue + Core Mix %
 *   2. HOSP_REVPAR_PROOF                    — RevPAR = Occupancy % × ADR (Average Daily Rate) (+ Rooms Revenue = RevPAR × Available Room Nights)
 *   3. HOSP_CRUISE_YIELD_PROOF              — Cruise Occupancy % = PCD ÷ ALBD + Net Yield = Net Ticket/Onboard Rev ÷ ALBD (or PCD)
 *   4. HOSP_CASINO_HOLD_PROOF               — Table Drop × Table Hold % = Table Win; Slot Handle × Slot Hold % = Slot Win; GGR − Promos = Net Gaming Rev
 *   5. HOSP_TIMESHARE_VPG_PROOF             — VOI Contract Sales = Tours × VPG (or Tours × Close Rate % × Avg Transaction Price)
 *   6. HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF  — Beg System Rooms (or Berths) + Gross Additions − Deletions = Ending System Rooms (+ NUG %)
 *   7. HOSP_SYSTEM_ROOMS_CARRYFORWARD_PROOF — Strict FY/Q/H consecutive Prior Ending Rooms/Berths = Current Beginning Rooms/Berths
 *   8. HOSP_GROSS_MARGIN_PROOF              — Property NOI / Gross Profit (Rev − Property OpEx) + Property / Gross Margin %
 *   9. HOSP_EBITDA_BRIDGE_PROOF             — Operating Income (EBIT) + D&A + Pre-Opening/Adj = Adj. Property EBITDA / Adj. EBITDA + Margin %
 *  10. HOSP_CAPEX_SPLIT_PROOF               — Maintenance CapEx + Newbuild/Development CapEx = Total CapEx + CapEx Intensity %
 *  11. HOSP_FCF_CONV_PROOF                  — Free Cash Flow (CFO − CapEx) + FCF Conversion % of Adj. EBITDA
 *  12. HOSP_DEPOSIT_LIQUIDITY_PROOF         — Total Liquidity (Cash + Undrawn Revolver) & Customer Deposits % of Revenue
 *  13. HOSP_NET_DEBT_PROOF                  — Net Debt (Total Debt − Unrestricted Cash) + Net Debt / Annualized Adj. EBITDA
 *  14. HOSP_INTEREST_COVERAGE_PROOF         — Interest Coverage = Adj. EBITDA ÷ Cash Interest Expense
 *  15. HOSP_DOMAIN_PROOF                    — Non-negative guards, [0%, 100%] bounds (Hotel Occ, Hold %, Close Rate %, Core Mix %; Cruise Occ allowed >100%)
 *  16. HOSP_EVAL_ERROR                      — Formula / Mixed-Currency error halt
 *   + 5 Independent Subsector-Tiered AMBER Watches:
 *     - HOSP_WATCH_OCCUPANCY                — Occupancy < 65% (Hotels) / < 95% (Cruise) / < 75% (Casino Resorts)
 *     - HOSP_WATCH_NUG                      — Net Unit Growth (NUG) < 2.0% (Hotels)
 *     - HOSP_WATCH_EBITDA_MARGIN            — Adj. EBITDA Margin < 28% (Hotels/Casino/Timeshare) / < 22% (Cruise)
 *     - HOSP_WATCH_LEVERAGE                 — Net Debt / Adj. EBITDA > 4.5× (Hotels/Casino/Timeshare) / > 5.0× (Cruise)
 *     - HOSP_WATCH_INT_COVERAGE             — Adj. EBITDA / Interest Expense < 2.5×
 */

export type HospSubsector =
  | "LUXURY_HOTELS_LODGING"
  | "GLOBAL_CRUISE_LINES"
  | "CASINO_RESORTS_TIMESHARE"
  | "GENERAL_HOSPITALITY_LEISURE";

export type HospAuditCheckKind =
  | "HOSP_REV_MIX_PROOF"
  | "HOSP_REVPAR_PROOF"
  | "HOSP_CRUISE_YIELD_PROOF"
  | "HOSP_CASINO_HOLD_PROOF"
  | "HOSP_TIMESHARE_VPG_PROOF"
  | "HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF"
  | "HOSP_SYSTEM_ROOMS_CARRYFORWARD_PROOF"
  | "HOSP_GROSS_MARGIN_PROOF"
  | "HOSP_EBITDA_BRIDGE_PROOF"
  | "HOSP_CAPEX_SPLIT_PROOF"
  | "HOSP_FCF_CONV_PROOF"
  | "HOSP_DEPOSIT_LIQUIDITY_PROOF"
  | "HOSP_NET_DEBT_PROOF"
  | "HOSP_INTEREST_COVERAGE_PROOF"
  | "HOSP_DOMAIN_PROOF"
  | "HOSP_EVAL_ERROR"
  | "HOSP_WATCH_OCCUPANCY"
  | "HOSP_WATCH_NUG"
  | "HOSP_WATCH_EBITDA_MARGIN"
  | "HOSP_WATCH_LEVERAGE"
  | "HOSP_WATCH_INT_COVERAGE";

export interface HospAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface HospAuditCheck {
  id: string;
  kind: HospAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "COUNT" | "RATE";
  refs: HospAuditRef[];
}

export interface HospPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: HospSubsector;
  moneyScale: number;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  // Revenue Mix
  coreRoomsTicketGamingRev?: number;
  fbOnboardMgmtRev?: number;
  otherResortRev?: number;
  totalRevenue?: number;
  coreMixPct?: number;
  // Hotel RevPAR & Rooms
  occupancyPct?: number;
  adr?: number;
  revpar?: number;
  availRoomNights?: number;
  // Cruise Yield & ALBD/PCD
  albd?: number;
  pcd?: number;
  netYieldPerAlbd?: number;
  netCruiseCostExFuel?: number;
  // Casino Hold & GGR
  tableDrop?: number;
  tableHoldPct?: number;
  tableWin?: number;
  slotHandle?: number;
  slotHoldPct?: number;
  slotWin?: number;
  grossGamingRev?: number;
  promoAllowances?: number;
  netGamingRev?: number;
  // Timeshare VOI / VPG
  tours?: number;
  vpg?: number;
  closeRatePct?: number;
  avgTxPrice?: number;
  voiContractSales?: number;
  // System Rooms / Berths Rollforward
  begSystemRooms?: number;
  roomsAdded?: number;
  roomsDeleted?: number;
  endSystemRooms?: number;
  nugPct?: number;
  // Property NOI, EBITDA, CapEx, FCF, Deposits, Liquidity & Leverage
  propertyOpex?: number;
  grossProfitNoi?: number;
  grossMarginPct?: number;
  operatingIncome?: number;
  depreciationAmort?: number;
  ebitdaAdj?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  maintCapex?: number;
  devNewbuildCapex?: number;
  totalCapex?: number;
  capexIntensityPct?: number;
  operatingCashFlow?: number;
  freeCashFlow?: number;
  fcfConversionPct?: number;
  customerDeposits?: number;
  depositsPctRev?: number;
  undrawnRevolver?: number;
  totalLiquidity?: number;
  interestExpense?: number;
  interestCoverage?: number;
  totalDebt?: number;
  unrestrictedCash?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface HospAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: HospSubsector;
  subsectorLabel: string;
  primaryLatestPeriod?: string;
  latestTotalRevenue?: number;
  latestCoreMixPct?: number;
  latestOccupancyPct?: number;
  latestAdr?: number;
  latestRevpar?: number;
  latestNetYieldPerAlbd?: number;
  latestEndSystemRooms?: number;
  latestNugPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestFcfConversionPct?: number;
  latestCustomerDeposits?: number;
  latestTotalLiquidity?: number;
  latestInterestCoverage?: number;
  latestNetDebtToEbitda?: number;
}

export interface HospAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: HospAuditMetrics;
  schedule: HospPeriodSchedule[];
  checks: HospAuditCheck[];
  warnings: string[];
}

export interface HospAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface HospAuditOptions {
  materiality?: number;
  currency?: string;
}

type FieldKey =
  | "CORE_REV"
  | "FB_ONBOARD_REV"
  | "OTHER_REV"
  | "TOTAL_REV"
  | "CORE_MIX_PCT"
  | "OCC_PCT"
  | "ADR"
  | "REVPAR"
  | "AVAIL_ROOM_NIGHTS"
  | "ALBD"
  | "PCD"
  | "NET_YIELD"
  | "NCC_EX_FUEL"
  | "TABLE_DROP"
  | "TABLE_HOLD_PCT"
  | "TABLE_WIN"
  | "SLOT_HANDLE"
  | "SLOT_HOLD_PCT"
  | "SLOT_WIN"
  | "GGR"
  | "PROMO_ALLOW"
  | "NGR"
  | "TOURS"
  | "VPG"
  | "CLOSE_RATE_PCT"
  | "AVG_TX_PRICE"
  | "VOI_SALES"
  | "BEG_ROOMS"
  | "ROOMS_ADDED"
  | "ROOMS_DELETED"
  | "END_ROOMS"
  | "NUG_PCT"
  | "PROP_OPEX"
  | "GROSS_NOI"
  | "GROSS_MARGIN_PCT"
  | "OP_INCOME"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "MAINT_CAPEX"
  | "DEV_CAPEX"
  | "TOTAL_CAPEX"
  | "CAPEX_INTENSITY_PCT"
  | "CFO"
  | "FCF"
  | "FCF_CONV_PCT"
  | "CUST_DEPOSITS"
  | "DEPOSITS_PCT_REV"
  | "UNDRAWN_REV"
  | "TOTAL_LIQUIDITY"
  | "INT_EXP"
  | "INT_COV"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  hasInlineMult?: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex: number;
  rawText: string;
  ref: HospAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: HospAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: HospSubsector;
  rowPctUsesPoints: Map<number, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: HospAuditRef }>;
  }>;
}

const COUNT_KEYS = new Set<FieldKey>([
  "AVAIL_ROOM_NIGHTS",
  "ALBD",
  "PCD",
  "TOURS",
  "BEG_ROOMS",
  "ROOMS_ADDED",
  "ROOMS_DELETED",
  "END_ROOMS",
]);

const UNIT_RATE_KEYS = new Set<FieldKey>(["ADR", "REVPAR", "NET_YIELD", "NCC_EX_FUEL", "VPG", "AVG_TX_PRICE"]);

const NON_MONEY_KEYS = new Set<FieldKey>([
  "CORE_MIX_PCT",
  "OCC_PCT",
  "ADR",
  "REVPAR",
  "AVAIL_ROOM_NIGHTS",
  "ALBD",
  "PCD",
  "NET_YIELD",
  "NCC_EX_FUEL",
  "TABLE_HOLD_PCT",
  "SLOT_HOLD_PCT",
  "TOURS",
  "VPG",
  "CLOSE_RATE_PCT",
  "AVG_TX_PRICE",
  "BEG_ROOMS",
  "ROOMS_ADDED",
  "ROOMS_DELETED",
  "END_ROOMS",
  "NUG_PCT",
  "GROSS_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "CAPEX_INTENSITY_PCT",
  "FCF_CONV_PCT",
  "DEPOSITS_PCT_REV",
  "INT_COV",
  "NET_DEBT_EBITDA",
]);

export function formatHospSubsectorLabel(sub: HospSubsector): string {
  switch (sub) {
    case "LUXURY_HOTELS_LODGING":
      return "Luxury Hotels & Lodging Franchisors";
    case "GLOBAL_CRUISE_LINES":
      return "Global Cruise Lines";
    case "CASINO_RESORTS_TIMESHARE":
      return "Integrated Casino Resorts & Timeshare";
    default:
      return "Hospitality, Cruise & Casino Resorts";
  }
}

export function formatHospMoney(v: number, currency = "USD"): string {
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "CAD"
          ? "C$"
          : currency === "CHF"
            ? "CHF "
            : currency === "JPY"
              ? "¥"
              : "$";
  const sign = v < 0 ? "-" : "";
  const a = Math.abs(v);
  if (a >= 1e9) return `${sign}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${sign}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${sign}${sym}${(a / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${a.toFixed(2)}`;
}

function fmtNum(v: number, dec = 2): string {
  return v.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec });
}

function isErrorToken(raw: string): boolean {
  const s = raw.trim().toUpperCase();
  return (
    s === "#REF!" ||
    s === "#DIV/0!" ||
    s === "#VALUE!" ||
    s === "#NAME?" ||
    s === "#N/A" ||
    s === "#NUM!" ||
    s === "#NULL!" ||
    s === "#SPILL!" ||
    s === "#CALC!" ||
    s === "#GETTING_DATA" ||
    s === "#BLOCKED!" ||
    s === "#FIELD!" ||
    s === "#CONNECT!" ||
    s === "#UNKNOWN!" ||
    s === "#ERR!" ||
    s === "NAN" ||
    s === "INFINITY" ||
    s === "-INFINITY"
  );
}

function stripPeerBenchmarkText(text: string): string {
  return text
    .replace(/\(\s*(?:peer|peers|benchmark(?:ed)?|comp(?:arable)?s?|vs\.?|versus)\b[^)]*\)/gi, " ")
    .replace(/\b(?:note\s*:\s*)?(?:benchmarked\s+against|compared\s+(?:to|with|against)|peer(?:s|\s+group|\s+comp)?s?(?:\s*:)?|vs\.?\s+peer)[^|\n;]*/gi, " ");
}

function detectCurrencyFromText(text: string): string | undefined {
  const clean = stripPeerBenchmarkText(text);
  const m = /\b(CAD|CHF|EUR|GBP|JPY|USD)\b|(C\$|US\$|[$€£¥])/i.exec(clean);
  if (!m) return undefined;
  const tok = (m[1] ?? m[2] ?? "").toUpperCase();
  if (tok === "C$" || tok === "CAD") return "CAD";
  if (tok === "CHF") return "CHF";
  if (tok === "€" || tok === "EUR") return "EUR";
  if (tok === "£" || tok === "GBP") return "GBP";
  if (tok === "¥" || tok === "JPY") return "JPY";
  if (tok === "$" || tok === "US$" || tok === "USD") return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const low = stripPeerBenchmarkText(text).toLowerCase();
  if (/\b(?:in\s+)?billions?\b|\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)?\s*(?:in\s+)?(?:bn|b)(?:\s*[;,)]|$)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)\s*(?:bn|b)\b/i.test(low)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)?\s*(?:in\s+)?(?:mm|mn|m)(?:\s*[;,)]|$)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)\s*(?:mm|mn|m)\b/i.test(low)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)?\s*(?:in\s+)?(?:k|'000s?|000s?)(?:\s*[;,)]|$)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)\s*(?:k|'000s?|000s?)\b/i.test(low)) return 1e3;
  return undefined;
}

function detectCountScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (/\b(?:in\s+actual|exact\s+(?:rooms?|berths?|tours?))\b/i.test(low)) return 1;
  if (/\(\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)|\bin\s+millions?\b/i.test(low)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'000s?|000s?)\s*\)|\bin\s+thousands?\b/i.test(low)) return 1e3;
  return undefined;
}

function detectRowScaleOverride(label: string, key: FieldKey, sectionScale: number, countSectionScale = 1): number | undefined {
  const low = label.toLowerCase();
  if (COUNT_KEYS.has(key)) {
    const explicitCnt = detectCountScaleFromText(label);
    if (explicitCnt !== undefined) return explicitCnt;
    return countSectionScale !== 1 ? countSectionScale : undefined;
  }
  if (UNIT_RATE_KEYS.has(key)) {
    const explicit = detectMoneyScaleFromText(label);
    return explicit ?? 1;
  }
  if (NON_MONEY_KEYS.has(key)) return undefined;
  if (/\b(?:in\s+actual|exact\s+(?:dollars?|usd|eur|gbp|cad))\b/i.test(low)) return 1;
  const explicit = detectMoneyScaleFromText(label);
  if (explicit !== undefined) return explicit;
  if (sectionScale !== 1) return sectionScale;
  return undefined;
}

function parseNumericToken(
  raw: string,
  isEuLocale: boolean,
): { value: number; fromPctString: boolean; hasInlineMult?: boolean; ccy?: string } | null {
  const trimmed = raw.trim();
  if (!trimmed || trimmed === "-" || trimmed === "—" || trimmed === "–" || /^n\/?a$/i.test(trimmed)) return null;
  let s = trimmed;
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  const ccy = detectCurrencyFromText(s);
  const stripLeadingCcy = (x: string) => x.replace(/^(?:US\$|C\$|CAD|CHF|EUR|GBP|USD|JPY|[$€£¥])\s*/i, "").trim();
  s = stripLeadingCcy(s);
  if (s.startsWith("-")) {
    neg = !neg;
    s = stripLeadingCcy(s.slice(1).trim());
  } else if (s.startsWith("+")) {
    s = stripLeadingCcy(s.slice(1).trim());
  }
  let fromPctString = false;
  if (s.endsWith("%")) {
    fromPctString = true;
    s = s.slice(0, -1).trim();
  }
  s = s.replace(/[x×]$/i, "").trim();
  s = s.replace(/[\s\u00A0\u202F]+/g, "");
  if (s.startsWith("-")) {
    neg = !neg;
    s = stripLeadingCcy(s.slice(1).trim());
  }

  let mult = 1;
  let hasInlineMult = false;
  if (/\s*(?:bn|b)$/i.test(s)) {
    mult = 1e9;
    hasInlineMult = true;
    s = s.replace(/\s*(?:bn|b)$/i, "").trim();
  } else if (/\s*(?:mm|mn|m)$/i.test(s)) {
    mult = 1e6;
    hasInlineMult = true;
    s = s.replace(/\s*(?:mm|mn|m)$/i, "").trim();
  } else if (/\s*k$/i.test(s)) {
    mult = 1e3;
    hasInlineMult = true;
    s = s.replace(/\s*k$/i, "").trim();
  }

  if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) {
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (isEuLocale && /^\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(s)) {
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (isEuLocale && /^\d+,\d+$/.test(s)) {
    s = s.replace(",", ".");
  } else {
    s = s.replace(/,/g, "");
  }

  if (!/^\d+(?:\.\d+)?$/.test(s)) return null;
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const out = (neg ? -num : num) * mult;
  return { value: out === 0 ? 0 : out, fromPctString, hasInlineMult, ccy };
}

function detectPeriodLabel(
  raw: string,
): { label: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean } | null {
  const s = raw.trim();
  if (!s || s.length > 48) return null;

  let m = /^(?:FY|CY)\s*['’]?(\d{2,4})(?:[AEF])?$/i.exec(s);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]!) : Number(m[1]!);
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = /^(\d{4})(?:[AEF])?$/.exec(s);
  if (m) {
    const yr = Number(m[1]!);
    if (yr >= 1990 && yr <= 2099) {
      return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
    }
  }
  m =
    /^Q([1-4])\s*(?:(?:FY|CY)\s*)?['’]?(\d{2,4})(?:[AEF])?$/i.exec(s) ||
    /^([1-4])Q\s*(?:(?:FY|CY)\s*)?['’]?(\d{2,4})(?:[AEF])?$/i.exec(s) ||
    /^(\d{4})\s*Q([1-4])$/i.exec(s);
  if (m) {
    const isYrFirst = m[1]!.length === 4;
    const q = Number(isYrFirst ? m[2]! : m[1]!);
    const yrRaw = isYrFirst ? m[1]! : m[2]!;
    const yr = yrRaw.length === 2 ? 2000 + Number(yrRaw) : Number(yrRaw);
    return { label: `Q${q} ${yr}`, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m =
    /^([12])H\s*(?:(?:FY|CY)\s*)?['’]?(\d{2,4})$/i.exec(s) ||
    /^H([12])\s*(?:(?:FY|CY)\s*)?['’]?(\d{2,4})$/i.exec(s);
  if (m) {
    const h = Number(m[1]!);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]!) : Number(m[2]!);
    return { label: `${h}H ${yr}`, ann: 2, seq: yr * 100 + h * 25, seriesKey: "H", seqStep: yr * 2 + (h - 1), isYtdOrPartial: true };
  }
  m = /^(\d{1,2})M\s*['’]?(\d{2,4})$/i.exec(s);
  if (m) {
    const months = Number(m[1]!);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]!) : Number(m[2]!);
    if (months >= 1 && months <= 12) {
      return { label: `${months}M ${yr}`, ann: 12 / months, seq: yr * 100 + months * 4, seriesKey: "YTD", seqStep: yr * 12 + months, isYtdOrPartial: months < 12 };
    }
  }
  m = /^(?:LTM|TTM)(?:\s+['’]?(\d{2,4}))?$/i.exec(s);
  if (m) {
    const yr = m[1] ? (m[1].length === 2 ? 2000 + Number(m[1]) : Number(m[1])) : 2098;
    return { label: m[1] ? `LTM ${yr}` : "LTM", ann: 1, seq: yr * 100 + 80, seriesKey: "LTM", seqStep: yr, isYtdOrPartial: false };
  }
  m = /^YTD\s*['’]?(\d{2,4})$/i.exec(s);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]!) : Number(m[1]!);
    return { label: `YTD ${yr}`, ann: 0, seq: yr * 100 + 45, seriesKey: "YTD", seqStep: yr, isYtdOrPartial: true };
  }
  return null;
}

function colIndexToLetter(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || "A";
}

interface RowClassResult {
  key: FieldKey;
  priority: number;
  additive?: boolean;
  isStrongSignal?: boolean;
  isHospSpecific?: boolean;
  negateIfPositive?: boolean;
}

function classifyHospRow(label: string): RowClassResult | null {
  const low = label.toLowerCase().trim();
  if (!low) return null;

  const hasMoneyUnitTag =
    /\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)(?:\s*(?:in\s+)?(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\s*\)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)(?:\s*(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\b|\b(?:dollars?|usd|eur|gbp|cad|chf|jpy|amount|value)\b/i.test(
      low,
    );

  // 1. Hotel RevPAR, ADR, Occupancy, Room Nights & System Rooms / Berths Rollforward
  if (/\b(?:revpar|revenue\s+per\s+available\s+room)\b/i.test(low) && !/%|\b(?:growth|change|yoy|bps|constant)\b/i.test(low)) {
    return { key: "REVPAR", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:\badr\b|average\s+daily\s+rate)\b/i.test(low) && !/%|\b(?:growth|change|yoy|bps)\b/i.test(low)) {
    return { key: "ADR", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:(?:hotel|resort|room|berth|cruise|system|comparable)\s+)?occupancy(?:\s+rate|\s*%)?\b/i.test(low) && !/\b(?:change|yoy|bps|cost|expense)\b/i.test(low)) {
    return { key: "OCC_PCT", priority: 5, isStrongSignal: true, isHospSpecific: /\b(?:hotel|resort|room|berth|cruise)\b/i.test(low) };
  }
  if (/\b(?:available\s+room\s+nights?|room\s+nights?\s+available)\b/i.test(low) && !hasMoneyUnitTag && !/%/.test(low)) {
    return { key: "AVAIL_ROOM_NIGHTS", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:net\s+unit\s+growth|\bnug\b|net\s+rooms?\s+growth)\b/i.test(low) && !/\b(?:change|bps)\b/i.test(low)) {
    return { key: "NUG_PCT", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }

  // 2. Cruise Lines: ALBD, PCD, Net Yield / ALBD, Net Cruise Cost ex-Fuel (RT109-01: classify BEFORE rooms/berths so ALBD never collides with "lower berths"!)
  if (/\b(?:available\s+lower\s+berth\s+days?|\balbd\b|capacity\s+days?)\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:yield|cost|per\s+albd|change|growth|yoy)\b/i.test(low)) {
    return { key: "ALBD", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:passenger\s+cruise\s+days?|\bpcd\b)\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:yield|cost|per\s+pcd|change|growth|yoy)\b/i.test(low)) {
    return { key: "PCD", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:net\s+(?:cruise\s+)?yield|gross\s+(?:cruise\s+)?yield|yield\s+per\s+(?:albd|pcd))\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "NET_YIELD", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:net\s+cruise\s+cost(?:\s+ex(?:cluding)?\.?-?\s*fuel)?|\bncc\s+ex-?fuel\b)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "NCC_EX_FUEL", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }

  // RT109-01 & RT109-02: System Rooms / Lower Berths Rollforward (explicitly exclude ALBD/PCD/days & support "Gross Room Additions" / "Room Deletions")
  if (
    (/\b(?:system\s+rooms?|hotel\s+rooms?|total\s+rooms?|rooms?\s+in\s+system|lower\s+berths?|fleet\s+berths?)\b/i.test(low) ||
      /\b(?:gross\s+)?(?:room|berth)s?\s+(?:additions?|deletions?|openings?|exits?|retirements?|added|deleted|removed)\b/i.test(low) ||
      /\b(?:beginning|opening|ending|closing|gross\s+additions?|deletions?|retirements?)\s+(?:system\s+)?(?:rooms?|berths?|lower\s+berths?)\b/i.test(low)) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:revenue|sales|nights?|days?|albd|pcd|revpar|adr|occupancy|growth|change|yoy|cost|net\s+(?:room|berth)s?\s+additions?)\b/i.test(low)
  ) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_ROOMS", priority: 5, isStrongSignal: true, isHospSpecific: true };
    if (/\b(?:added|additions?|openings?|new\s+rooms?|delivered)\b/i.test(low)) return { key: "ROOMS_ADDED", priority: 5, isStrongSignal: true, isHospSpecific: true };
    if (/\b(?:deleted|deletions?|exits?|retired|retirements?|removed|attrition)\b/i.test(low)) return { key: "ROOMS_DELETED", priority: 5, isStrongSignal: true, isHospSpecific: true };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_ROOMS", priority: 5, isStrongSignal: true, isHospSpecific: true };
    return { key: "END_ROOMS", priority: 4, isStrongSignal: true, isHospSpecific: true };
  }

  // 3. Integrated Casino Resorts: Table Drop/Hold/Win, Slot Handle/Hold/Win, GGR, Promo Allowances, NGR
  if (/\btable\s+(?:games?\s+)?(?:hold|win)\s*%/i.test(low) || /\btable\s+hold\b/i.test(low)) {
    return { key: "TABLE_HOLD_PCT", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\btable\s+(?:games?\s+)?drop\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "TABLE_DROP", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\btable\s+(?:games?\s+)?win\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "TABLE_WIN", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\bslot\s+(?:hold|win)\s*%/i.test(low) || /\bslot\s+hold\b/i.test(low)) {
    return { key: "SLOT_HOLD_PCT", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\bslot\s+(?:machine\s+)?handle\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "SLOT_HANDLE", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\bslot\s+(?:machine\s+)?win\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "SLOT_WIN", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:gross\s+gaming\s+revenues?|\bggr\b)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "GGR", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:promotional\s+allowances?|casino\s+comps?|gaming\s+promos?)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "PROMO_ALLOW", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:net\s+gaming\s+revenues?|\bngr\b)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "NGR", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }

  // 4. Vacation Ownership / Timeshare: Tours, VPG, Close Rate %, Avg Tx Price, VOI Contract Sales
  if (/\b(?:volume\s+per\s+guest|\bvpg\b)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "VPG", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:voi\s+contract\s+sales|timeshare\s+contract\s+sales|contract\s+sales\s+-\s*voi)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "VOI_SALES", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:tour\s+flow|sales\s+tours?|timeshare\s+tours?|voi\s+tours?|qualified\s+tours?|guest\s+tours?)\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "TOURS", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:close\s+rate|tour\s+close\s+rate|closing\s+percentage)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "CLOSE_RATE_PCT", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }
  if (/\b(?:average|avg\.?)\s+(?:transaction|voi)\s+price\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "AVG_TX_PRICE", priority: 5, isStrongSignal: true, isHospSpecific: true };
  }

  // 5. Customer Deposits, Liquidity, Core Revenue Mix %, Property OpEx & Revenue Mix (RT109-03 & RT109-11: no dead \b after %; exclude cash-flow change in deposits)
  if (/\b(?:customer\s+deposits?|advance\s+ticket\s+sales)\s+(?:%|\b(?:of\s+rev|coverage)\b)/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "DEPOSITS_PCT_REV", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:customer\s+deposits?|advance\s+ticket\s+sales)\b/i.test(low) && !/%|\b(?:change|growth|yoy|increase|decrease)\b/i.test(low)) {
    return { key: "CUST_DEPOSITS", priority: 5, isStrongSignal: true, isHospSpecific: /\badvance\s+ticket\b/i.test(low) };
  }
  if (/\b(?:undrawn\s+(?:revolver|credit\s+facilit(?:y|ies))|available\s+credit\s+facilit(?:y|ies))\b/i.test(low) && !/%/.test(low)) {
    return { key: "UNDRAWN_REV", priority: 5 };
  }
  if (/\b(?:total\s+liquidity|available\s+liquidity)\b/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_LIQUIDITY", priority: 5 };
  }
  if (/\b(?:rooms?|passenger\s+ticket|casino|gaming|core\s+hospitality)\s+(?:revenue\s+)?(?:%|\b(?:mix|share)\b)/i.test(low) && !/\b(?:change|growth|yoy|bps|margin)\b/i.test(low)) {
    return { key: "CORE_MIX_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:property\s+operating\s+expenses?|cruise\s+operating\s+expenses?|cost\s+of\s+(?:rooms?|revenues?|sales|operations)|direct\s+operating\s+costs?|\bcogs\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy|per\s+albd)\b/i.test(low)) {
    const isParentOpex = /\b(?:total\s+|property\s+operating\s+expenses?|cruise\s+operating\s+expenses?|cost\s+of\s+(?:revenues?|sales)|\bcogs\b)\b/i.test(low);
    return { key: "PROP_OPEX", priority: isParentOpex ? 5 : 4, additive: !isParentOpex };
  }

  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|per\s+(?:room|albd|pcd|guest)|revpar|adr|yield|cost\s+of|deposits?)\b/i;
  if (
    (/\b(?:total\s+(?:net\s+|operating\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|net\s+revenues?)\b/i.test(low) ||
      /^\s*(?:revenues?|net\s+revenues?)\s*(?:\([^)]*\))?$/i.test(low)) &&
    !revExcl.test(low) &&
    !/\b(?:rooms?|passenger\s+ticket|casino|gaming|food\s*(?:&|and)\s*beverage|onboard|franchise|management\s+fees?)\b/i.test(low)
  ) {
    return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  const matchesCore = /\b(?:rooms?\s+(?:revenues?|sales)|passenger\s+ticket\s+(?:revenues?|sales)|casino\s+(?:revenues?|sales)|gaming\s+(?:revenues?|sales)|(?:base\s+|total\s+)?(?:management\s+and\s+franchise|franchise\s+and\s+management)\s+fees?)\b/i.test(low);
  const matchesFbOnb = /\b(?:food\s*(?:&|and)\s*beverage|f\s*&\s*b|onboard\s*(?:&|and)\s*other|onboard\s+(?:revenues?|sales)|incentive\s+management\s+fees?|resort\s+management\s+fees?|franchise\s+fees?)\b/i.test(low) && !/\b(?:management\s+and\s+franchise|franchise\s+and\s+management)\b/i.test(low);
  const matchesOther = /\b(?:other\s+(?:resort|hotel|hospitality|property|ancillary)?\s*(?:revenues?|sales)|owned,?\s+leased\s+and\s+other\s+(?:revenues?|sales)|mall\s*(?:&|and)\s*retail\s+(?:revenues?|sales)|cost\s+reimbursement\s+revenues?)\b/i.test(low) && !/\bonboard\b/i.test(low);
  const hitCnt = (matchesCore ? 1 : 0) + (matchesFbOnb ? 1 : 0) + (matchesOther ? 1 : 0);
  if (hitCnt === 1 && /\b(?:revenues?|sales|fees?)\b/i.test(low) && !revExcl.test(low)) {
    const isHospRev = /\b(?:rooms?|passenger\s+ticket|casino|gaming|onboard|franchise\s+fees?|resort)\b/i.test(low);
    const isStandaloneCore =
      isTotalSub ||
      /^\s*(?:rooms?\s+(?:revenues?|sales)|passenger\s+ticket\s+(?:revenues?|sales)|casino\s+(?:revenues?|sales)|gaming\s+(?:revenues?|sales))\s*(?:\([^)]*\))?$/i.test(low);
    if (matchesCore) return { key: "CORE_REV", priority: isStandaloneCore ? 5 : 4, additive: !isStandaloneCore, isStrongSignal: isHospRev, isHospSpecific: isHospRev };
    if (matchesFbOnb) return { key: "FB_ONBOARD_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: isHospRev, isHospSpecific: /\bonboard\b/i.test(low) };
    if (matchesOther) return { key: "OTHER_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub };
  }

  // 6. Gross Profit / Property NOI, Operating Income, D&A, Adj. EBITDA, CapEx, FCF, Interest & Leverage
  if (/\b(?:gross\s+profit|property\s+noi|gross\s+cruise\s+margin)\b/i.test(low) && !/%|\b(?:margin\s*%|ratio|change|growth|yoy)\b/i.test(low) && (!/\bmargin\b/i.test(low) || hasMoneyUnitTag)) {
    return { key: "GROSS_NOI", priority: 4 };
  }
  if (/\b(?:gross\s+(?:profit\s+)?margin|property\s+noi\s+margin)\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "GROSS_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?(?:property\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 5 };
  }
  if (/\b(?:pre-?opening\s*(?:&|and)\s*other|ebitda\s+adj(?:ustments?)?|stock-?based\s+comp(?:ensation)?\s*(?:&|and)\s*other)\b/i.test(low) && !/%/.test(low)) {
    const isTotalAdj = /\btotal\b/i.test(low);
    return { key: "EBITDA_ADJ", priority: isTotalAdj ? 5 : 4, additive: !isTotalAdj };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?(?:property\s+)?ebitda\b/i.test(low) && !/%|\/|\b(?:ev|multiple|margin|ratio|debt|leverage|coverage|conversion|adjustments?|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:operating\s+(?:income|profit|earnings?)|\bebit\b)\b/i.test(low) && !/%|\/|\b(?:ev|multiple|ebitda|margin|cash\s+flow|cfo|expenses?|change|growth|yoy)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:depreciation(?:\s*(?:&|and)\s*amort(?:ization|\.)?)?|amortization(?:\s+of\s+intangibles?)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy|accumulated)\b/i.test(low)) {
    const isCombinedDa = /\b(?:total|d\s*&\s*a)\b/i.test(low) || (/\bdepreciation\b/i.test(low) && /\bamort/i.test(low));
    return { key: "DA", priority: isCombinedDa ? 5 : 4, additive: !isCombinedDa };
  }
  if (/\b(?:capex|capital\s+expenditure)\s+(?:intensity|%\s+of\s+rev|ratio)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "CAPEX_INTENSITY_PCT", priority: 4 };
  }
  if (/\b(?:newbuild|ship\s+newbuild|development|growth|expansion)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|yoy)\b/i.test(low)) {
    return { key: "DEV_CAPEX", priority: 4, isStrongSignal: /\bnewbuild\b/i.test(low), isHospSpecific: /\bnewbuild\b/i.test(low) };
  }
  if (/\b(?:maintenance|sustaining|renovation|dry-?dock)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|yoy)\b/i.test(low)) {
    return { key: "MAINT_CAPEX", priority: 4, isStrongSignal: /\bdry-?dock\b/i.test(low), isHospSpecific: /\bdry-?dock\b/i.test(low) };
  }
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b)\b/i.test(low) && !/%|\b(?:newbuild|development|growth|expansion|maintenance|sustaining|renovation|dry-?dock|intensity|ratio|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_CAPEX", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy|unlevered)\b/i.test(low)) {
    return { key: "FCF", priority: 4 };
  }
  if (/\b(?:interest\s+coverage(?:\s+ratio)?|ebitda\s*\/\s*(?:cash\s+)?interest)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "INT_COV", priority: 5 };
  }
  if (/\b(?:(?:cash\s+)?interest\s+expense|net\s+interest\s+expense)\b/i.test(low) && !/%|\/|\b(?:coverage|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "INT_EXP", priority: 4 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:(?:ltm|annualized|pro\s+forma)\s+)?(?:adj(?:usted)?\.?\s+)?(?:property\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 5 };
  }
  if (/\b(?:unrestricted\s+cash|cash\s+(?:and|&)\s+cash\s+equivalents?|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|dividends?)\b/i.test(low) && !/\brestricted\b/i.test(low.replace(/\bunrestricted\b/gi, ""))) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_HOSP_ISSUER_OR_TERM_RE =
  /\b(?:marriott\s+(?:international|vacations)|hilton\s+(?:worldwide|grand\s+vacations)|hyatt\s+hotels|intercontinental\s+hotels|\bihg\b|accor\b|wyndham\s+hotels|choice\s+hotels|host\s+hotels|park\s+hotels|ryman\s+hospitality|four\s+seasons|carnival\s+(?:corp(?:oration)?|cruise)|royal\s+caribbean|norwegian\s+cruise|\bnclh\b|viking\s+holdings|msc\s+cruises|las\s+vegas\s+sands|wynn\s+resorts|mgm\s+resorts|caesars\s+entertainment|melco\s+resorts|boyd\s+gaming|travel\s*\+\s*leisure|\brevpar\b|\balbd\b|available\s+lower\s+berth\s+days?|passenger\s+cruise\s+days?|cruise\s+line|integrated\s+casino\s+resorts?|vacation\s+ownership|timeshare\s+resort|table\s+drop|slot\s+handle|volume\s+per\s+guest)\b/i;

const EXPLICIT_HOSP_ISSUER_ONLY_RE =
  /\b(?:marriott\s+(?:international|vacations)|hilton\s+(?:worldwide|grand\s+vacations)|hyatt\s+hotels|intercontinental\s+hotels|accor\b|wyndham\s+hotels|choice\s+hotels|host\s+hotels|park\s+hotels|ryman\s+hospitality|four\s+seasons|carnival\s+(?:corp(?:oration)?|cruise)|royal\s+caribbean|norwegian\s+cruise|\bnclh\b|viking\s+holdings|msc\s+cruises|las\s+vegas\s+sands|wynn\s+resorts|mgm\s+resorts|caesars\s+entertainment|melco\s+resorts|boyd\s+gaming|travel\s*\+\s*leisure)\b/i;

function detectHospSubsector(bannerText: string, corpus: string): HospSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[HospSubsector, number]> = [
    ["GLOBAL_CRUISE_LINES", scoreFor(/\b(?:carnival|royal\s+caribbean|norwegian\s+cruise|nclh|viking\s+holdings|msc\s+cruises|albd|pcd|passenger\s+ticket|onboard|lower\s+berths?|newbuild|cruise)\b/i)],
    ["CASINO_RESORTS_TIMESHARE", scoreFor(/\b(?:las\s+vegas\s+sands|wynn\s+resorts|mgm\s+resorts|caesars|melco|boyd\s+gaming|marriott\s+vacations|hilton\s+grand\s+vacations|travel\s*\+\s*leisure|table\s+drop|slot\s+handle|gross\s+gaming|voi\s+contract|vpg|timeshare|casino)\b/i)],
    ["LUXURY_HOTELS_LODGING", scoreFor(/\b(?:marriott\s+international|hilton\s+worldwide|hyatt|ihg|accor|wyndham|choice\s+hotels|host\s+hotels|park\s+hotels|ryman|four\s+seasons|revpar|net\s+unit\s+growth|system\s+rooms?|franchise\s+fees?)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_HOSPITALITY_LEISURE";
}

function isNonHospSheet(bannerText: string, corpus: string, titleText = ""): boolean {
  const stripPartnerClause = (s: string) =>
    stripPeerBenchmarkText(s)
      .replace(/\([^)]*(?:partner(?:ship)?|co-?brand(?:ed)?|loyalty\s+partner|lobby|kiosk|outlet|with\s+(?:marriott|hilton|hyatt|carnival|royal\s+caribbean|mgm))[^)]*\)/gi, " ")
      .replace(/\b(?:co-?brand(?:ed)?|loyalty\s+partner(?:ship)?|partner(?:ship)?)\s+(?:card|program|agreement)?\s*(?:with\s+)?(?:marriott|hilton|hyatt|carnival|royal\s+caribbean|mgm)\b/gi, " ")
      .toLowerCase();
  const cleanBanner = stripPartnerClause(bannerText);
  const cleanTitle = stripPartnerClause(titleText || bannerText);
  const cleanCorpus = stripPartnerClause(corpus);
  const combined = `${cleanBanner} ${cleanCorpus}`;
  const entityPrefix = cleanTitle.replace(/^(?:company|issuer|entity|target)\s*:\s*/i, "").split(/\s*[—–|(\[]\s*|\s+-\s+/)[0]?.trim() ?? cleanTitle;

  const NON_HOSP_HARD_PATTERNS = [
    // Commercial Airlines, OTAs / Marketplaces, Online Sportsbooks / iGaming, Theme Parks / Live Entertainment, Card Issuers
    /\b(?:delta\s+air|united\s+airlines|american\s+airlines|southwest\s+airlines|ryanair|lufthansa\b|available\s+seat\s+miles|load\s+factor|airbnb\b|booking\s+holdings|booking\.com|expedia\b|draftkings\b|flutter\s+entertainment|fanduel\b|sportsbook|igaming|six\s+flags|live\s+nation|seaworld\b|cedar\s+fair|american\s+express|capital\s+one|chase\s+card)\b/i,
    // Non-hotel Self-Storage / Office / Industrial / Multifamily REITs
    /\b(?:public\s+storage|extra\s+space|prologis\b|avalonbay|equity\s+residential|simon\s+property)\b/i,
    // Cybersecurity, Space, Water, Building Systems, TIC, Banks, Restaurants/QSR, Pharma
    /\b(?:crowdstrike\b|palo\s+alto\s+networks|datadog\b|iridium\b|rocket\s+lab|american\s+water|otis\s+worldwide|sgs\s+s\.?a\.?|mcdonald'?s|starbucks(?!\s+(?:lobby|cafe|kiosk|outlet))|chipotle|yum!?\s+brands|darden\s+restaurants|domino'?s|same-?store\s+sales|cet1\b|naic\s+rbc|clinical\s+trials?|wafer\s+starts)\b/i,
  ];
  const GENERIC_REIT_RE = /\b(?:same-?store\s+noi|ffo\s+per\s+share)\b/i;
  const PRIMARY_NON_HOSP_RE =
    /\b(?:delta\s+air|united\s+airlines|american\s+airlines|southwest\s+airlines|ryanair|lufthansa|airbnb|booking\s+holdings|booking\.com|expedia|draftkings|flutter\s+entertainment|fanduel|six\s+flags|live\s+nation|seaworld|american\s+express|capital\s+one|public\s+storage|extra\s+space|prologis|avalonbay|crowdstrike|palo\s+alto|datadog|iridium|rocket\s+lab|american\s+water|otis|sgs|mcdonald'?s|starbucks|chipotle|yum!?\s+brands|darden|domino'?s|jpmorgan|pfizer|salesforce|oracle)\b/i;

  const hasHotelReitOrLuxurySignal =
    /\b(?:hotel\s+trust|hotel\s+properties|hotel\s+reit|lodging\s+reit|mandarin\s+oriental|pebblebrook|apple\s+hospitality|sunstone\s+hotel|diamondrock|xenia\s+hotels|revpar|available\s+lower\s+berth)\b/i.test(
      combined,
    );
  const hasPrimaryHospIssuer = EXPLICIT_HOSP_ISSUER_ONLY_RE.test(entityPrefix) || /\b(?:hotel\s+trust|mandarin\s+oriental|pebblebrook|apple\s+hospitality|sunstone\s+hotel|diamondrock|xenia\s+hotels)\b/i.test(entityPrefix);
  const hasHospIssuer = EXPLICIT_HOSP_ISSUER_ONLY_RE.test(cleanBanner) || hasHotelReitOrLuxurySignal;
  const hasHospTerm = EXPLICIT_HOSP_ISSUER_OR_TERM_RE.test(cleanBanner);

  if (PRIMARY_NON_HOSP_RE.test(entityPrefix) && !hasPrimaryHospIssuer) return true;
  if (NON_HOSP_HARD_PATTERNS.some((re) => re.test(cleanBanner)) && !hasPrimaryHospIssuer) return true;
  if (GENERIC_REIT_RE.test(combined) && !hasHospIssuer && !hasHospTerm) return true;
  if (hasHospIssuer || hasHospTerm) return false;
  return NON_HOSP_HARD_PATTERNS.some((re) => re.test(combined));
}

function normalizePct(
  entry: RawCellEntry,
  rowUsesPoints: boolean,
  expectedPct?: number,
  rowHasUnambiguousScale = false,
  rowIsDecimalScale = false,
): number {
  if (entry.isPercentFmt) return entry.value * 100;
  if (entry.fromPctString) return entry.value;
  if (!rowHasUnambiguousScale && expectedPct !== undefined && Number.isFinite(expectedPct)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const errPts = Math.abs(asPoints - expectedPct);
    const errDec = Math.abs(asDecimal - expectedPct);
    if (errPts < errDec * 0.25 && errPts <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asPoints;
    if (errDec < errPts * 0.25 && errDec <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asDecimal;
  }
  if (rowIsDecimalScale && entry.value > 0 && entry.value <= 1.5) return entry.value * 100;
  if (rowUsesPoints) return entry.value;
  if (Math.abs(entry.value) > 0 && Math.abs(entry.value) < 1.0) return entry.value * 100;
  return entry.value;
}

function buildRowPctPointsMap(periods: ParsedSheetTable["periods"]): Map<number, boolean> {
  const rowEntries = new Map<number, RawCellEntry[]>();
  for (const pb of periods) {
    for (const entry of pb.fields.values()) {
      if (!rowEntries.has(entry.rowIndex)) rowEntries.set(entry.rowIndex, []);
      rowEntries.get(entry.rowIndex)!.push(entry);
    }
  }
  const out = new Map<number, boolean>();
  for (const [rIdx, list] of rowEntries.entries()) {
    // RT109-08: Require > 1.5 so unformatted cruise decimal occupancy rows like [0.98, 1.08] are NOT misclassified as pct points!
    const hasPointVal = list.some((e) => !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) > 1.5);
    out.set(rIdx, hasPointVal);
  }
  return out;
}

function buildRowDecimalPctMap(periods: ParsedSheetTable["periods"]): Map<number, boolean> {
  const rowEntries = new Map<number, RawCellEntry[]>();
  for (const pb of periods) {
    for (const entry of pb.fields.values()) {
      if (!rowEntries.has(entry.rowIndex)) rowEntries.set(entry.rowIndex, []);
      rowEntries.get(entry.rowIndex)!.push(entry);
    }
  }
  const out = new Map<number, boolean>();
  for (const [rIdx, list] of rowEntries.entries()) {
    const rawNums = list.filter((e) => !e.isPercentFmt && !e.fromPctString);
    const hasSubOne = rawNums.some((e) => e.value > 0 && e.value < 1.0);
    const allInDecRange = rawNums.length > 0 && rawNums.every((e) => e.value >= 0 && e.value <= 1.5);
    out.set(rIdx, hasSubOne && allInDecRange);
  }
  return out;
}

function parseXlsxSheets(wb: XlsxWorkbookModel, overrideCurrency?: string): ParsedSheetTable[] {
  const tables: ParsedSheetTable[] = [];

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<
      number,
      Map<number, { raw: string; num?: number; isPercentFmt: boolean; ccy?: string; addr: string; err: boolean }>
    >();
    let maxRow = 0;
    let maxCol = 0;
    const allTexts: string[] = [sheet.name];
    let euHits = 0;
    let usHits = 0;

    for (const [addr, cell] of sheet.cells.entries()) {
      const col = cell.col;
      const row = cell.row;
      maxRow = Math.max(maxRow, row);
      maxCol = Math.max(maxCol, col);
      const effVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      const rawStr = effVal !== undefined && effVal !== null ? String(effVal).trim() : "";
      if (rawStr) {
        allTexts.push(rawStr);
        if (typeof effVal === "string") {
          if (/^\(?[+-]?(?:[€£$]?\s*)?\d{1,3}(?:\.\d{3})+,\d+%?\)?$/.test(rawStr) || /^\(?[+-]?(?:[€£$]?\s*)?\d+,\d{1,2}%?\)?$/.test(rawStr)) euHits++;
          if (/^\(?[+-]?(?:[€£$]?\s*)?\d{1,3}(?:,\d{3})+\.\d+%?\)?$/.test(rawStr) || /^\(?[+-]?(?:[€£$]?\s*)?\d+\.\d{1,2}%?\)?$/.test(rawStr)) usHits++;
        }
      }
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, {
        raw: rawStr,
        num: typeof effVal === "number" && Number.isFinite(effVal) ? effVal : undefined,
        isPercentFmt: Boolean(cell.isPercentFmt) || (typeof cell.numFmt === "string" && cell.numFmt.includes("%")),
        ccy: detectCurrencyFromText(cell.numFmt || rawStr),
        addr,
        err:
          cell.rawType === "error" ||
          cell.staleCheckStatus === "EVAL_ERROR" ||
          (typeof effVal === "number" && !Number.isFinite(effVal)) ||
          isErrorToken(rawStr),
      });
    }

    if (maxRow === 0 || maxCol === 0) continue;

    let headerRow = -1;
    let periodCols: Array<{ col: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let r = 1; r <= Math.min(maxRow, 20); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const found: typeof periodCols = [];
      for (let c = 2; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (!cell?.raw) continue;
        const p = detectPeriodLabel(cell.raw);
        if (p) found.push({ col: c, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        headerRow = r;
      }
    }
    if (headerRow < 0 || periodCols.length === 0) continue;

    let titleText = "";
    for (let r = 1; r <= Math.min(maxRow, headerRow); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw) titleText += (titleText ? " " : "") + cell.raw;
      }
    }
    const bannerText = `${sheet.name.replace(/[_-]+/g, " ")} ${titleText}`.trim();
    const corpus = allTexts.join(" | ");
    if (isNonHospSheet(bannerText, corpus, titleText)) continue;

    const isEuLocale = euHits > usHits;
    const hasBannerMoneyCtx =
      Boolean(detectCurrencyFromText(bannerText)) ||
      /\b(?:revenues?|sales|income|ebitda|noi|capex|debt|liquidity|deposits?|financial)\b/i.test(bannerText);
    const isCountOnlyBanner = /\b(?:rooms?|berths?|albd|pcd|tours?)\b/i.test(bannerText) && !hasBannerMoneyCtx;
    const sheetScale = isCountOnlyBanner ? 1 : (detectMoneyScaleFromText(bannerText) ?? 1);
    const sheetCountInit = isCountOnlyBanner ? (detectCountScaleFromText(bannerText) ?? 1) : 1;
    const sheetCurrency = (overrideCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();

    const seenPeriodCounts = new Map<string, number>();
    for (const pc of periodCols) seenPeriodCounts.set(pc.period, (seenPeriodCounts.get(pc.period) ?? 0) + 1);

    const periodBuckets = periodCols.map((pc) => ({
      col: pc.col,
      period: (seenPeriodCounts.get(pc.period) ?? 0) > 1 ? `${pc.period} (Col ${colIndexToLetter(pc.col)})` : pc.period,
      ann: pc.ann,
      seq: pc.seq,
      seriesKey: pc.seriesKey,
      seqStep: pc.seqStep,
      isYtdOrPartial: pc.isYtdOrPartial,
      fields: new Map<FieldKey, RawCellEntry>(),
      formulaErrors: [] as Array<{ label: string; raw: string; ref: HospAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let currentCountScale = sheetCountInit;
    let strongSignals = 0;
    let hospSpecificSignals = 0;
    const firstPeriodCol = Math.min(...periodCols.map((pc) => pc.col));

    for (let r = headerRow + 1; r <= maxRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const c1 = rowMap.get(1);
      const c2 = firstPeriodCol > 2 ? rowMap.get(2) : undefined;
      let label = "";
      if (c1?.raw && !/^\d+$/.test(c1.raw)) label = c1.raw;
      else if (c2?.raw && !/^\d+$/.test(c2.raw)) label = c2.raw;
      else label = c1?.raw || c2?.raw || "";
      if (!label) continue;

      let hasAnyPeriodVal = false;
      for (const pb of periodBuckets) {
        const c = rowMap.get(pb.col);
        if (c && (c.num !== undefined || (c.raw && (parseNumericToken(c.raw, isEuLocale) !== null || c.err)))) {
          hasAnyPeriodVal = true;
          break;
        }
      }
      if (!hasAnyPeriodVal) {
        const isCntHeader = /\b(?:rooms?|berths?|capacity|albd|pcd|tours?|operational|operating\s+metrics|unit\s+metrics|kpis?|statistical)\b/i.test(label) && !detectCurrencyFromText(label);
        if (isCntHeader) {
          currentCountScale = detectCountScaleFromText(label) ?? 1;
        } else {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentCountScale = 1;
          } else if (
            label.length <= 48 &&
            !/^\s*note\b/i.test(label) &&
            /\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|capex|debt|liquidity|financial\s+summary)\b/i.test(label)
          ) {
            currentSectionScale = sheetScale;
            currentCountScale = sheetCountInit;
          }
        }
        continue;
      }

      const cls = classifyHospRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal, isHospSpecific, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;
      if (isHospSpecific) hospSpecificSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: HospAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val: number | undefined = cell.num;
        const isPercentFmt = Boolean(cell.isPercentFmt);
        let fromPctString = false;
        let hasInlineMult = false;
        let ccy = cell.ccy;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEuLocale);
          if (parsed) {
            val = parsed.value;
            fromPctString = parsed.fromPctString;
            hasInlineMult = Boolean(parsed.hasInlineMult);
            ccy = ccy || parsed.ccy;
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;
        if (negateIfPositive && val > 0) val = -val;
        ccy = ccy || detectCurrencyFromText(label);

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          hasInlineMult,
          ccy,
          rowScaleOverride,
          rowIndex: r,
          rawText: cell.raw || String(val),
          ref,
          priority,
          additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(key, nextEntry);
        else if (priority > existing.priority) pb.fields.set(key, nextEntry);
        else if (priority === existing.priority && additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? sheetScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? sheetScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            if (!existing.ccy && nextEntry.ccy) existing.ccy = nextEntry.ccy;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }

    const cleanBanner = stripPeerBenchmarkText(bannerText);
    const hasExplicitIssuer = EXPLICIT_HOSP_ISSUER_ONLY_RE.test(cleanBanner);
    const hasExplicitTitle = EXPLICIT_HOSP_ISSUER_OR_TERM_RE.test(cleanBanner);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (!hasExplicitIssuer && !hasExplicitTitle && hospSpecificSignals < 2) continue;
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectHospSubsector(bannerText, corpus),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    });
  }

  return tables;
}

function parsePdfFallback(pdfDoc: PdfExtractionResult, overrideCurrency?: string): ParsedSheetTable[] {
  const bannerParts: string[] = [];
  const allParts: string[] = [];
  for (const t of pdfDoc.tables) {
    if (t.title) { bannerParts.push(t.title); allParts.push(t.title); }
    if (t.bannerText) { bannerParts.push(t.bannerText); allParts.push(t.bannerText); }
    for (const h of t.headers) if (h) allParts.push(h);
    for (const r of t.rows) {
      allParts.push(r.label);
      for (const c of r.cells) if (c.rawText) allParts.push(c.rawText);
    }
  }
  const titleText = bannerParts.join("\n");
  const bannerText = `${(pdfDoc.fileName || "").replace(/[_-]+/g, " ")} ${titleText}`.trim();
  const fullText = allParts.join("\n");
  const cleanBanner = stripPeerBenchmarkText(bannerText);
  const cleanFull = stripPeerBenchmarkText(fullText);
  if (!fullText || isNonHospSheet(bannerText, fullText, titleText)) return [];
  const hasBannerHosp = EXPLICIT_HOSP_ISSUER_OR_TERM_RE.test(cleanBanner);
  if (!hasBannerHosp && !EXPLICIT_HOSP_ISSUER_OR_TERM_RE.test(cleanFull)) return [];

  let moneyScale = 1;
  for (const t of pdfDoc.tables) {
    const tb = `${t.title ?? ""} ${t.bannerText ?? ""}`;
    const hasMoneyCtx = Boolean(detectCurrencyFromText(tb)) || /\b(?:revenues?|sales|income|ebitda|noi|capex|debt|liquidity|deposits?|financial)\b/i.test(tb);
    const isCntOnly = /\b(?:rooms?|berths?|albd|pcd|tours?)\b/i.test(tb) && !hasMoneyCtx;
    if (!isCntOnly) {
      const sc = detectMoneyScaleFromText(tb);
      if (sc !== undefined) {
        moneyScale = sc;
        break;
      }
    }
  }
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: HospAuditRef }> }>();
  let strongSignals = 0;
  let hospSpecificSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const hasTblMoneyCtx = Boolean(detectCurrencyFromText(tblBanner)) || /\b(?:revenues?|sales|income|ebitda|noi|capex|debt|liquidity|deposits?|financial)\b/i.test(tblBanner);
    const isCountOnlyTbl = /\b(?:rooms?|berths?|albd|pcd|tours?)\b/i.test(tblBanner) && !hasTblMoneyCtx;
    const tblScale = isCountOnlyTbl ? moneyScale : (detectMoneyScaleFromText(tblBanner) ?? moneyScale);
    const tblCountInit = isCountOnlyTbl ? (detectCountScaleFromText(tblBanner) ?? 1) : 1;
    const tblCcy = detectCurrencyFromText(tblBanner);
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;
    let currentSectionScale = tblScale;
    let currentCountScale = tblCountInit;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const hasAnyNumericCell = row.cells.some(
        (c) => c.rawText && (parseNumericToken(c.rawText, pdfDoc.detectedLocale === "EU") !== null || isErrorToken(c.rawText)),
      );
      if (!hasAnyNumericCell) {
        const isCntHeader = /\b(?:rooms?|berths?|capacity|albd|pcd|tours?|operational|operating\s+metrics|unit\s+metrics|kpis?|statistical)\b/i.test(row.label) && !detectCurrencyFromText(row.label);
        if (isCntHeader) currentCountScale = detectCountScaleFromText(row.label) ?? 1;
        else {
          const secScale = detectMoneyScaleFromText(row.label);
          if (secScale !== undefined) { currentSectionScale = secScale; currentCountScale = 1; }
          else if (row.label.length <= 48 && !/^\s*note\b/i.test(row.label) && /\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|financial\s+summary)\b/i.test(row.label)) {
            currentSectionScale = tblScale;
            currentCountScale = tblCountInit;
          }
        }
        continue;
      }

      const cls = classifyHospRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      if (cls.isHospSpecific) hospSpecificSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(cls.key) && currentSectionScale !== moneyScale ? currentSectionScale : undefined);

      const targets =
        detectedCols.length > 0
          ? detectedCols.map((dc) => ({ dc, cellIdx: dc.idx - headerOffset })).filter((x) => x.cellIdx >= 0 && x.cellIdx < row.cells.length)
          : [{ dc: { idx: 0, period: "Reported Period", ann: 1, seq: 202550, seriesKey: "FY" as const, seqStep: 2025, isYtdOrPartial: false }, cellIdx: row.cells.length - 1 }];

      for (const { dc, cellIdx } of targets) {
        const cell = row.cells[cellIdx]!;
        const ref: HospAuditRef = { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${ri + 1}C${cellIdx + 1}`, label: row.label };
        if (!periodMap.has(dc.period)) {
          periodMap.set(dc.period, {
            period: dc.period,
            ann: dc.ann,
            seq: dc.seq,
            seriesKey: dc.seriesKey,
            seqStep: dc.seqStep,
            isYtdOrPartial: dc.isYtdOrPartial,
            fields: new Map(),
            formulaErrors: [],
          });
        }
        const pb = periodMap.get(dc.period)!;
        if (isErrorToken(cell.rawText)) {
          pb.formulaErrors.push({ label: row.label, raw: cell.rawText, ref });
          continue;
        }
        const parsed = parseNumericToken(cell.rawText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        let val = parsed.value;
        if (cls.negateIfPositive && val > 0) val = -val;
        const ccy = parsed.ccy || detectCurrencyFromText(row.label) || tblCcy;
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: parsed.hasInlineMult,
          ccy,
          rowScaleOverride,
          rowIndex: ri + 1,
          rawText: cell.rawText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        const existing = pb.fields.get(cls.key);
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label: row.label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            if (!existing.ccy && nextEntry.ccy) existing.ccy = nextEntry.ccy;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }
  }

  const periods = [...periodMap.values()].filter((p) => p.fields.size >= 2);
  const maxMatchedPdf = Math.max(0, ...periods.map((p) => p.fields.size));
  if (periods.length === 0 || (strongSignals < 2 && !(hasBannerHosp && maxMatchedPdf >= 2)) || (!hasBannerHosp && hospSpecificSignals < 2)) return [];

  return [
    {
      sheetName: pdfDoc.fileName || "PDF Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectHospSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runHospitalityCruiseResortsAudit(
  input: HospAuditInput,
  options: HospAuditOptions = {},
): HospAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "hospitality_cruise_schedule.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const safeMat =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : undefined;

  const tables = input.xlsxModel
    ? parseXlsxSheets(input.xlsxModel, options.currency)
    : input.pdfDoc
      ? parsePdfFallback(input.pdfDoc, options.currency)
      : [];

  if (tables.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        currency: (options.currency || "USD").toUpperCase(),
        subsector: "GENERAL_HOSPITALITY_LEISURE",
        subsectorLabel: formatHospSubsectorLabel("GENERAL_HOSPITALITY_LEISURE"),
      },
      schedule: [],
      checks: [],
      warnings: ["No Luxury Hotel, Cruise Line, Integrated Casino Resort or Timeshare/VOI schedule detected."],
    };
  }

  const checks: HospAuditCheck[] = [];
  const warnings: string[] = [];
  const schedule: HospPeriodSchedule[] = [];
  let checkSeq = 1;

  const moneyTol = (scale: number, mag: number) =>
    safeMat === 0 ? Math.max(1e-6, Math.abs(mag) * 1e-9) : Math.max(safeMat ?? 0, scale * 0.6, Math.abs(mag) * 0.002, 1.0);
  const rateTol = (mag: number) => (safeMat === 0 ? Math.max(1e-6, Math.abs(mag) * 1e-9) : Math.max(0.05, Math.abs(mag) * 0.003));
  const pctTol = () => (safeMat === 0 ? 1e-4 : 0.25);
  const ratioTol = () => (safeMat === 0 ? 1e-4 : 0.04);
  const cntTol = (mag: number) => (safeMat === 0 ? 1e-6 : Math.max(1.0, Math.abs(mag) * 0.002));

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const sub = tbl.subsector;
    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const carryList: Array<{ period: string; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; begRooms?: number; endRooms?: number; begRef?: HospAuditRef; endRef?: HospAuditRef }> = [];

    const rowDecimalPctMap = buildRowDecimalPctMap(tbl.periods);
    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const pushCheck = (c: Omit<HospAuditCheck, "id" | "currency">) => {
        checks.push({ id: `HSP-${checkSeq++}`, currency: ccy, ...c });
      };
      const refsOf = (...keys: FieldKey[]): HospAuditRef[] => {
        const out: HospAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (!e) continue;
          if (e.sourceRefs && e.sourceRefs.length > 0) out.push(...e.sourceRefs);
          else out.push(e.ref);
        }
        return out;
      };
      const getM = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const sc = e.hasInlineMult ? 1 : (e.rowScaleOverride ?? (UNIT_RATE_KEYS.has(k) ? 1 : tbl.moneyScale));
        return e.value * sc;
      };
      const getC = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const sc = e.hasInlineMult ? 1 : (e.rowScaleOverride ?? 1);
        return e.value * sc;
      };
      const getRaw = (k: FieldKey): number | undefined => f.get(k)?.value;
      const getP = (k: FieldKey, exp?: number): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const usesPts = tbl.rowPctUsesPoints.get(e.rowIndex) ?? false;
        const isDecScale = rowDecimalPctMap.get(e.rowIndex) ?? false;
        return normalizePct(e, usesPts, exp, e.isPercentFmt || e.fromPctString, isDecScale);
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "HOSP_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula / Currency Error in ${fe.label}`,
          detail: `Cell ${fe.ref.address} (${fe.label}) returned error ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      // RT109-12: Cross-field mixed-currency guard per period bucket
      const periodMoneyCcys = new Map<string, HospAuditRef>();
      for (const [fk, entry] of f.entries()) {
        if (!NON_MONEY_KEYS.has(fk) || UNIT_RATE_KEYS.has(fk)) {
          const ec = entry.ccy?.toUpperCase();
          if (ec && !periodMoneyCcys.has(ec)) periodMoneyCcys.set(ec, entry.ref);
        }
      }
      if (periodMoneyCcys.size > 1) {
        const ccyList = [...periodMoneyCcys.keys()].sort();
        pushCheck({
          kind: "HOSP_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Mixed Currencies Detected (${ccyList.join(" / ")})`,
          detail: `Period ${pb.period} mixes conflicting explicit currencies (${ccyList.join(", ")}) across monetary/rate lines (MIXED_CCY(${ccyList.join("+")})).`,
          refs: [...periodMoneyCcys.values()],
        });
      }

      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent Net Leverage proof.`);
      }

      const coreRoomsTicketGamingRev = getM("CORE_REV");
      const fbOnboardMgmtRev = getM("FB_ONBOARD_REV");
      const otherResortRev = getM("OTHER_REV");
      const totalRevenue = getM("TOTAL_REV");

      const adr = getM("ADR");
      const revpar = getM("REVPAR");
      const availRoomNights = getC("AVAIL_ROOM_NIGHTS");

      const albd = getC("ALBD");
      const pcd = getC("PCD");
      const netYieldPerAlbd = getM("NET_YIELD");
      const netCruiseCostExFuel = getM("NCC_EX_FUEL");

      const tableDrop = getM("TABLE_DROP");
      const tableWin = getM("TABLE_WIN");
      const slotHandle = getM("SLOT_HANDLE");
      const slotWin = getM("SLOT_WIN");
      const grossGamingRev = getM("GGR");
      const promoAllowances = getM("PROMO_ALLOW");
      const netGamingRev = getM("NGR");

      const tours = getC("TOURS");
      const vpg = getM("VPG");
      const avgTxPrice = getM("AVG_TX_PRICE");
      const voiContractSales = getM("VOI_SALES");

      const begSystemRooms = getC("BEG_ROOMS");
      const roomsAdded = getC("ROOMS_ADDED");
      const roomsDeleted = getC("ROOMS_DELETED");
      const endSystemRooms = getC("END_ROOMS");

      const propertyOpex = getM("PROP_OPEX");
      const grossProfitNoi = getM("GROSS_NOI");
      const operatingIncome = getM("OP_INCOME");
      const depreciationAmort = getM("DA");
      const ebitdaAdj = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const maintCapex = getM("MAINT_CAPEX");
      const devNewbuildCapex = getM("DEV_CAPEX");
      const totalCapex = getM("TOTAL_CAPEX");
      const operatingCashFlow = getM("CFO");
      const freeCashFlow = getM("FCF");

      const customerDeposits = getM("CUST_DEPOSITS");
      const undrawnRevolver = getM("UNDRAWN_REV");
      const totalLiquidity = getM("TOTAL_LIQUIDITY");
      const interestExpense = getM("INT_EXP");
      const interestCoverage = getRaw("INT_COV");
      const totalDebt = getM("TOTAL_DEBT");
      const unrestrictedCash = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getRaw("NET_DEBT_EBITDA");

      // Strict non-negative domain guards
      const nonNegPairs: Array<[FieldKey, string, number | undefined, HospAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Revenue", totalRevenue, "MONEY"],
        ["CORE_REV", "Core Rooms / Ticket / Gaming Revenue", coreRoomsTicketGamingRev, "MONEY"],
        ["FB_ONBOARD_REV", "F&B / Onboard / Management Revenue", fbOnboardMgmtRev, "MONEY"],
        ["ADR", "Average Daily Rate (ADR)", adr, "RATE"],
        ["REVPAR", "RevPAR", revpar, "RATE"],
        ["AVAIL_ROOM_NIGHTS", "Available Room Nights", availRoomNights, "COUNT"],
        ["ALBD", "Available Lower Berth Days (ALBD)", albd, "COUNT"],
        ["PCD", "Passenger Cruise Days (PCD)", pcd, "COUNT"],
        ["NET_YIELD", "Net Cruise Yield", netYieldPerAlbd, "RATE"],
        ["NCC_EX_FUEL", "Net Cruise Cost ex-Fuel", netCruiseCostExFuel, "RATE"],
        ["TABLE_DROP", "Table Games Drop", tableDrop, "MONEY"],
        ["SLOT_HANDLE", "Slot Handle", slotHandle, "MONEY"],
        ["TOURS", "Timeshare Tours", tours, "COUNT"],
        ["VPG", "Volume Per Guest (VPG)", vpg, "RATE"],
        ["AVG_TX_PRICE", "Average VOI Transaction Price", avgTxPrice, "RATE"],
        ["VOI_SALES", "VOI Contract Sales", voiContractSales, "MONEY"],
        ["BEG_ROOMS", "Beginning System Rooms / Berths", begSystemRooms, "COUNT"],
        ["ROOMS_ADDED", "Gross Room / Berth Additions", roomsAdded, "COUNT"],
        ["END_ROOMS", "Ending System Rooms / Berths", endSystemRooms, "COUNT"],
        ["CUST_DEPOSITS", "Customer Deposits / Advance Ticket Sales", customerDeposits, "MONEY"],
        ["UNDRAWN_REV", "Undrawn Credit Facility", undrawnRevolver, "MONEY"],
        ["TOTAL_LIQUIDITY", "Total Liquidity", totalLiquidity, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
        ["CASH", "Unrestricted Cash", unrestrictedCash, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "HOSP_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Negative ${nm}`,
            detail: `${nm} cannot be negative (reported ${fmtNum(v, 2)}).`,
            expectedValue: 0,
            actualValue: v,
            variance: v,
            unit,
            refs: refsOf(k),
          });
        }
      }

      // Disambiguate percentages
      const expCoreMix = coreRoomsTicketGamingRev !== undefined && totalRevenue && totalRevenue > 0 ? (coreRoomsTicketGamingRev / totalRevenue) * 100 : undefined;
      const coreMixPct = getP("CORE_MIX_PCT", expCoreMix);
      const expCruiseOcc = albd && albd > 0 && pcd !== undefined ? (pcd / albd) * 100 : undefined;
      const expHotelOcc = adr && adr > 0 && revpar !== undefined ? (revpar / adr) * 100 : undefined;
      const occupancyPct = getP("OCC_PCT", expCruiseOcc ?? expHotelOcc);
      const expTableHold = tableDrop && tableDrop > 0 && tableWin !== undefined ? (tableWin / tableDrop) * 100 : undefined;
      const tableHoldPct = getP("TABLE_HOLD_PCT", expTableHold);
      const expSlotHold = slotHandle && slotHandle > 0 && slotWin !== undefined ? (slotWin / slotHandle) * 100 : undefined;
      const slotHoldPct = getP("SLOT_HOLD_PCT", expSlotHold);
      const closeRatePct = getP("CLOSE_RATE_PCT");
      const expNug = pb.ann === 1 && begSystemRooms && begSystemRooms > 0 && endSystemRooms !== undefined
        ? ((endSystemRooms - begSystemRooms) / begSystemRooms) * 100
        : undefined;
      const nugPct = getP("NUG_PCT", expNug);
      const expGm = grossProfitNoi !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfitNoi / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGm);
      const expEbMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbMargin);
      const expCapexInt = totalCapex !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(totalCapex) / totalRevenue) * 100 : undefined;
      const capexIntensityPct = getP("CAPEX_INTENSITY_PCT", expCapexInt);
      const expFcfConv = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfConv);
      const expDepPct = customerDeposits !== undefined && totalRevenue && totalRevenue > 0 ? (customerDeposits / totalRevenue) * 100 : undefined;
      const depositsPctRev = getP("DEPOSITS_PCT_REV", expDepPct);

      // Percentage domain guards (NOTE: Cruise Occupancy legitimately exceeds 100% due to 3rd/4th berth guests -> allow up to 140% for cruise, strictly [0%, 100%] for hotels/casino! RT109-15: also guard derived effOcc!)
      const maxOcc = sub === "GLOBAL_CRUISE_LINES" ? 140 : 100;
      const domOcc = occupancyPct ?? expCruiseOcc ?? expHotelOcc;
      if (domOcc !== undefined && (domOcc < 0 || domOcc > maxOcc)) {
        const bound = domOcc < 0 ? 0 : maxOcc;
        pushCheck({
          kind: "HOSP_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Out-of-Range Occupancy %`,
          detail: `Occupancy % must lie in [0%, ${maxOcc}%] for ${formatHospSubsectorLabel(sub)} (${occupancyPct !== undefined ? "reported" : "derived"} ${fmtNum(domOcc, 2)}%).`,
          expectedValue: bound,
          actualValue: domOcc,
          variance: domOcc - bound,
          unit: "PCT",
          refs: occupancyPct !== undefined ? refsOf("OCC_PCT") : refsOf("PCD", "ALBD", "REVPAR", "ADR"),
        });
      }
      for (const [k, nm, v] of [
        ["CORE_MIX_PCT", "Core Revenue Mix %", coreMixPct],
        ["TABLE_HOLD_PCT", "Table Games Hold %", tableHoldPct],
        ["SLOT_HOLD_PCT", "Slot Hold %", slotHoldPct],
        ["CLOSE_RATE_PCT", "Timeshare Close Rate %", closeRatePct],
      ] as Array<[FieldKey, string, number | undefined]>) {
        if (v !== undefined && (v < 0 || v > 100)) {
          const bound = v < 0 ? 0 : 100;
          pushCheck({
            kind: "HOSP_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Out-of-Range ${nm}`,
            detail: `${nm} must lie in [0%, 100%] (reported ${fmtNum(v, 2)}%).`,
            expectedValue: bound,
            actualValue: v,
            variance: v - bound,
            unit: "PCT",
            refs: refsOf(k),
          });
        }
      }
      if (capexIntensityPct !== undefined && capexIntensityPct < 0) {
        pushCheck({
          kind: "HOSP_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Negative CapEx Intensity %`,
          detail: `CapEx Intensity % cannot be negative (reported ${fmtNum(capexIntensityPct, 2)}%).`,
          expectedValue: 0,
          actualValue: capexIntensityPct,
          variance: capexIntensityPct,
          unit: "PCT",
          refs: refsOf("CAPEX_INTENSITY_PCT"),
        });
      }

      // 1. HOSP_REV_MIX_PROOF (RT109-10: include NGR/GGR for integrated casino resorts when CORE_REV is Rooms rather than Gaming!)
      const coreLabel = f.get("CORE_REV")?.ref.label ?? "";
      const coreIsGaming = /\b(?:casino|gaming)\b/i.test(coreLabel);
      const gamingRevKey: FieldKey | undefined = !coreIsGaming ? (netGamingRev !== undefined ? "NGR" : grossGamingRev !== undefined ? "GGR" : undefined) : undefined;
      const gamingRevVal = gamingRevKey === "NGR" ? netGamingRev : gamingRevKey === "GGR" ? grossGamingRev : undefined;
      const revKeys: FieldKey[] = gamingRevKey
        ? [gamingRevKey, "CORE_REV", "FB_ONBOARD_REV", "OTHER_REV"]
        : ["CORE_REV", "FB_ONBOARD_REV", "OTHER_REV"];
      if (totalRevenue !== undefined && revKeys.filter((k) => f.has(k)).length >= 2) {
        const expRev = (gamingRevVal ?? 0) + (coreRoomsTicketGamingRev ?? 0) + (fbOnboardMgmtRev ?? 0) + (otherResortRev ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        const gLabel = gamingRevVal !== undefined ? `${gamingRevKey} (${formatHospMoney(gamingRevVal, ccy)}) + ` : "";
        pushCheck({
          kind: "HOSP_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Hospitality & Resort Revenue Mix Cross-Foot`,
          detail: ok
            ? `${gLabel}Core (${formatHospMoney(coreRoomsTicketGamingRev ?? 0, ccy)}) + F&B/Onboard/Mgmt (${formatHospMoney(fbOnboardMgmtRev ?? 0, ccy)}) + Other (${formatHospMoney(otherResortRev ?? 0, ccy)}) = Total Revenue (${formatHospMoney(totalRevenue, ccy)}).`
            : `Segment sum (${formatHospMoney(expRev, ccy)}) differs from Total Revenue (${formatHospMoney(totalRevenue, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf(...revKeys, "TOTAL_REV"),
        });
      }
      if (coreMixPct !== undefined && expCoreMix !== undefined) {
        const diff = coreMixPct - expCoreMix;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HOSP_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Core Revenue Mix % Proof`,
          detail: ok
            ? `Core Mix ${fmtNum(coreMixPct, 2)}% matches Core ÷ Total Revenue (${fmtNum(expCoreMix, 2)}%).`
            : `Reported Core Mix ${fmtNum(coreMixPct, 2)}% differs from implied ${fmtNum(expCoreMix, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCoreMix,
          actualValue: coreMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("CORE_REV", "TOTAL_REV", "CORE_MIX_PCT"),
        });
      }

      // 2. HOSP_REVPAR_PROOF
      if (occupancyPct !== undefined && adr !== undefined && revpar !== undefined) {
        const expRevpar = (occupancyPct / 100) * adr;
        const diff = revpar - expRevpar;
        const ok = Math.abs(diff) <= rateTol(Math.max(Math.abs(revpar), Math.abs(expRevpar)));
        pushCheck({
          kind: "HOSP_REVPAR_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: RevPAR = Occupancy % × ADR Proof`,
          detail: ok
            ? `Occupancy (${fmtNum(occupancyPct, 2)}%) × ADR (${formatHospMoney(adr, ccy)}) = RevPAR (${formatHospMoney(revpar, ccy)}).`
            : `Implied RevPAR (${formatHospMoney(expRevpar, ccy)}) differs from reported (${formatHospMoney(revpar, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expRevpar,
          actualValue: revpar,
          variance: diff,
          unit: "RATE",
          refs: refsOf("OCC_PCT", "ADR", "REVPAR"),
        });
      }
      if (revpar !== undefined && availRoomNights !== undefined && coreRoomsTicketGamingRev !== undefined && sub !== "GLOBAL_CRUISE_LINES") {
        const expRoomRev = revpar * availRoomNights;
        const diff = coreRoomsTicketGamingRev - expRoomRev;
        const tol = safeMat === 0 ? moneyTol(tbl.moneyScale, Math.max(Math.abs(coreRoomsTicketGamingRev), Math.abs(expRoomRev))) : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(coreRoomsTicketGamingRev), Math.abs(expRoomRev))), Math.abs(coreRoomsTicketGamingRev) * 0.005);
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_REVPAR_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: RevPAR × Available Room Nights = Rooms Revenue`,
          detail: ok
            ? `RevPAR (${formatHospMoney(revpar, ccy)}) × Available Room Nights (${fmtNum(availRoomNights, 0)}) = ${formatHospMoney(expRoomRev, ccy)}, tying Rooms Revenue ${formatHospMoney(coreRoomsTicketGamingRev, ccy)}.`
            : `RevPAR × Available Room Nights (${formatHospMoney(expRoomRev, ccy)}) differs from Rooms Revenue ${formatHospMoney(coreRoomsTicketGamingRev, ccy)} (variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expRoomRev,
          actualValue: coreRoomsTicketGamingRev,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("REVPAR", "AVAIL_ROOM_NIGHTS", "CORE_REV"),
        });
      }

      // 3. HOSP_CRUISE_YIELD_PROOF
      if (occupancyPct !== undefined && expCruiseOcc !== undefined) {
        const diff = occupancyPct - expCruiseOcc;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HOSP_CRUISE_YIELD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Cruise Occupancy % = PCD ÷ ALBD Proof`,
          detail: ok
            ? `Cruise Occupancy ${fmtNum(occupancyPct, 2)}% matches PCD (${fmtNum(pcd!, 0)}) ÷ ALBD (${fmtNum(albd!, 0)}) = ${fmtNum(expCruiseOcc, 2)}%.`
            : `Reported Cruise Occupancy ${fmtNum(occupancyPct, 2)}% differs from PCD ÷ ALBD (${fmtNum(expCruiseOcc, 2)}%, variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCruiseOcc,
          actualValue: occupancyPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("PCD", "ALBD", "OCC_PCT"),
        });
      }
      if (netYieldPerAlbd !== undefined && totalRevenue !== undefined) {
        // RT109-04: NEVER substitute Gross Profit/NOI for Net Cruise Revenue; tie explicit Gross Yield (or non-"net" Yield) to Total Revenue ÷ (PCD if "per PCD" else ALBD)!
        const yieldLbl = f.get("NET_YIELD")?.ref.label ?? "";
        const isPerPcd = /\bper\s+pcd\b/i.test(yieldLbl);
        const denom = isPerPcd ? pcd : albd;
        const denomKey: FieldKey = isPerPcd ? "PCD" : "ALBD";
        const isGrossOrUnspecifiedYield = /\bgross\b/i.test(yieldLbl) || !/\bnet\b/i.test(yieldLbl);
        if (isGrossOrUnspecifiedYield && denom && denom > 0) {
          const expYield = totalRevenue / denom;
          const diff = netYieldPerAlbd - expYield;
          const ok = Math.abs(diff) <= rateTol(Math.max(Math.abs(netYieldPerAlbd), Math.abs(expYield)));
          pushCheck({
            kind: "HOSP_CRUISE_YIELD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Cruise Yield per ${denomKey} Proof`,
            detail: ok
              ? `Cruise Yield ${formatHospMoney(netYieldPerAlbd, ccy)}/${denomKey} matches Gross Revenue ÷ ${denomKey} (${formatHospMoney(expYield, ccy)}).`
              : `Reported Cruise Yield ${formatHospMoney(netYieldPerAlbd, ccy)}/${denomKey} differs from implied ${formatHospMoney(expYield, ccy)} (variance ${formatHospMoney(diff, ccy)}).`,
            expectedValue: expYield,
            actualValue: netYieldPerAlbd,
            variance: diff,
            unit: "RATE",
            refs: refsOf("TOTAL_REV", denomKey, "NET_YIELD"),
          });
        }
      }

      // 4. HOSP_CASINO_HOLD_PROOF
      if (tableDrop !== undefined && tableHoldPct !== undefined && tableWin !== undefined) {
        const expTw = tableDrop * (tableHoldPct / 100);
        const diff = tableWin - expTw;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(tableWin), Math.abs(expTw)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_CASINO_HOLD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Table Drop × Hold % = Table Win Proof`,
          detail: ok
            ? `Table Drop (${formatHospMoney(tableDrop, ccy)}) × Hold (${fmtNum(tableHoldPct, 2)}%) = Table Win (${formatHospMoney(tableWin, ccy)}).`
            : `Implied Table Win (${formatHospMoney(expTw, ccy)}) differs from reported (${formatHospMoney(tableWin, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expTw,
          actualValue: tableWin,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TABLE_DROP", "TABLE_HOLD_PCT", "TABLE_WIN"),
        });
      }
      if (slotHandle !== undefined && slotHoldPct !== undefined && slotWin !== undefined) {
        const expSw = slotHandle * (slotHoldPct / 100);
        const diff = slotWin - expSw;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(slotWin), Math.abs(expSw)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_CASINO_HOLD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Slot Handle × Hold % = Slot Win Proof`,
          detail: ok
            ? `Slot Handle (${formatHospMoney(slotHandle, ccy)}) × Hold (${fmtNum(slotHoldPct, 2)}%) = Slot Win (${formatHospMoney(slotWin, ccy)}).`
            : `Implied Slot Win (${formatHospMoney(expSw, ccy)}) differs from reported (${formatHospMoney(slotWin, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expSw,
          actualValue: slotWin,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("SLOT_HANDLE", "SLOT_HOLD_PCT", "SLOT_WIN"),
        });
      }
      if (tableWin !== undefined && slotWin !== undefined && grossGamingRev !== undefined) {
        const expGgr = tableWin + slotWin;
        const diff = grossGamingRev - expGgr;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossGamingRev), Math.abs(expGgr)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_CASINO_HOLD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Table Win + Slot Win = Gross Gaming Revenue (GGR)`,
          detail: ok
            ? `Table Win (${formatHospMoney(tableWin, ccy)}) + Slot Win (${formatHospMoney(slotWin, ccy)}) = GGR (${formatHospMoney(grossGamingRev, ccy)}).`
            : `Implied GGR (${formatHospMoney(expGgr, ccy)}) differs from reported (${formatHospMoney(grossGamingRev, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expGgr,
          actualValue: grossGamingRev,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TABLE_WIN", "SLOT_WIN", "GGR"),
        });
      }
      if (grossGamingRev !== undefined && promoAllowances !== undefined && netGamingRev !== undefined) {
        const expNgr = grossGamingRev - Math.abs(promoAllowances);
        const diff = netGamingRev - expNgr;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netGamingRev), Math.abs(expNgr)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_CASINO_HOLD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: GGR − Promotional Allowances = Net Gaming Revenue`,
          detail: ok
            ? `GGR (${formatHospMoney(grossGamingRev, ccy)}) − Promos (${formatHospMoney(Math.abs(promoAllowances), ccy)}) = NGR (${formatHospMoney(netGamingRev, ccy)}).`
            : `Implied NGR (${formatHospMoney(expNgr, ccy)}) differs from reported (${formatHospMoney(netGamingRev, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expNgr,
          actualValue: netGamingRev,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("GGR", "PROMO_ALLOW", "NGR"),
        });
      }

      // 5. HOSP_TIMESHARE_VPG_PROOF
      if (tours !== undefined && vpg !== undefined && voiContractSales !== undefined) {
        const expVoi = tours * vpg;
        const diff = voiContractSales - expVoi;
        const tol = safeMat === 0 ? moneyTol(tbl.moneyScale, Math.max(Math.abs(voiContractSales), Math.abs(expVoi))) : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(voiContractSales), Math.abs(expVoi))), Math.abs(voiContractSales) * 0.005);
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_TIMESHARE_VPG_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Timeshare VOI Contract Sales = Tours × VPG`,
          detail: ok
            ? `Tours (${fmtNum(tours, 0)}) × VPG (${formatHospMoney(vpg, ccy)}) = VOI Contract Sales (${formatHospMoney(voiContractSales, ccy)}).`
            : `Implied VOI Sales (${formatHospMoney(expVoi, ccy)}) differs from reported (${formatHospMoney(voiContractSales, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expVoi,
          actualValue: voiContractSales,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOURS", "VPG", "VOI_SALES"),
        });
      }
      if (closeRatePct !== undefined && avgTxPrice !== undefined && vpg !== undefined) {
        const expVpg = (closeRatePct / 100) * avgTxPrice;
        const diff = vpg - expVpg;
        const ok = Math.abs(diff) <= rateTol(Math.max(Math.abs(vpg), Math.abs(expVpg)));
        pushCheck({
          kind: "HOSP_TIMESHARE_VPG_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: VPG = Close Rate % × Avg Transaction Price`,
          detail: ok
            ? `Close Rate (${fmtNum(closeRatePct, 2)}%) × Avg Price (${formatHospMoney(avgTxPrice, ccy)}) = VPG (${formatHospMoney(vpg, ccy)}).`
            : `Implied VPG (${formatHospMoney(expVpg, ccy)}) differs from reported (${formatHospMoney(vpg, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expVpg,
          actualValue: vpg,
          variance: diff,
          unit: "RATE",
          refs: refsOf("CLOSE_RATE_PCT", "AVG_TX_PRICE", "VPG"),
        });
      }

      // 6. HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF
      if (begSystemRooms !== undefined && endSystemRooms !== undefined && (roomsAdded !== undefined || roomsDeleted !== undefined)) {
        const expEnd = begSystemRooms + (roomsAdded ?? 0) - Math.abs(roomsDeleted ?? 0);
        const diff = endSystemRooms - expEnd;
        const ok = Math.abs(diff) <= cntTol(Math.max(endSystemRooms, expEnd));
        pushCheck({
          kind: "HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: System Rooms / Berths Rollforward`,
          detail: ok
            ? `Beg (${fmtNum(begSystemRooms, 0)}) + Additions (${fmtNum(roomsAdded ?? 0, 0)}) − Deletions (${fmtNum(Math.abs(roomsDeleted ?? 0), 0)}) = Ending (${fmtNum(endSystemRooms, 0)}).`
            : `Implied Ending Rooms/Berths (${fmtNum(expEnd, 0)}) differs from reported (${fmtNum(endSystemRooms, 0)}, variance ${fmtNum(diff, 0)}).`,
          expectedValue: expEnd,
          actualValue: endSystemRooms,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_ROOMS", "ROOMS_ADDED", "ROOMS_DELETED", "END_ROOMS"),
        });
      }
      if (nugPct !== undefined && expNug !== undefined) {
        const diff = nugPct - expNug;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HOSP_SYSTEM_ROOMS_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Unit Growth (NUG) % Proof`,
          detail: ok
            ? `NUG ${fmtNum(nugPct, 2)}% matches (Ending − Beginning) ÷ Beginning Rooms (${fmtNum(expNug, 2)}%).`
            : `Reported NUG ${fmtNum(nugPct, 2)}% differs from implied ${fmtNum(expNug, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expNug,
          actualValue: nugPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("BEG_ROOMS", "END_ROOMS", "NUG_PCT"),
        });
      }

      // 8. HOSP_GROSS_MARGIN_PROOF
      if (totalRevenue !== undefined && propertyOpex !== undefined && grossProfitNoi !== undefined) {
        const expGp = totalRevenue - Math.abs(propertyOpex);
        const diff = grossProfitNoi - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfitNoi), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit / Property NOI Cross-Foot`,
          detail: ok
            ? `Revenue (${formatHospMoney(totalRevenue, ccy)}) − Property OpEx (${formatHospMoney(Math.abs(propertyOpex), ccy)}) = Gross Profit / NOI (${formatHospMoney(grossProfitNoi, ccy)}).`
            : `Implied Gross Profit / NOI (${formatHospMoney(expGp, ccy)}) differs from reported (${formatHospMoney(grossProfitNoi, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfitNoi,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "PROP_OPEX", "GROSS_NOI"),
        });
      }
      if (grossMarginPct !== undefined && expGm !== undefined) {
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HOSP_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross / Property Margin % Proof`,
          detail: ok
            ? `Margin ${fmtNum(grossMarginPct, 2)}% matches Gross Profit / NOI ÷ Revenue (${fmtNum(expGm, 2)}%).`
            : `Reported Margin ${fmtNum(grossMarginPct, 2)}% differs from implied ${fmtNum(expGm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGm,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_NOI", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }

      // 9. HOSP_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && depreciationAmort !== undefined && adjEbitda !== undefined) {
        const expEb = operatingIncome + Math.abs(depreciationAmort) + (ebitdaAdj ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted Property EBITDA Bridge (EBIT + D&A + Adj)`,
          detail: ok
            ? `EBIT (${formatHospMoney(operatingIncome, ccy)}) + D&A (${formatHospMoney(Math.abs(depreciationAmort), ccy)})${ebitdaAdj ? ` + Adj (${formatHospMoney(ebitdaAdj, ccy)})` : ""} = Adj. EBITDA (${formatHospMoney(adjEbitda, ccy)}).`
            : `Implied Adj. EBITDA (${formatHospMoney(expEb, ccy)}) differs from reported (${formatHospMoney(adjEbitda, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expEb,
          actualValue: adjEbitda,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "DA", "EBITDA_ADJ", "ADJ_EBITDA"),
        });
      }
      if (adjEbitdaMarginPct !== undefined && expEbMargin !== undefined) {
        const diff = adjEbitdaMarginPct - expEbMargin;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HOSP_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Margin % Proof`,
          detail: ok
            ? `Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% matches Adj. EBITDA ÷ Revenue (${fmtNum(expEbMargin, 2)}%).`
            : `Reported Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% differs from implied ${fmtNum(expEbMargin, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEbMargin,
          actualValue: adjEbitdaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_REV", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 10. HOSP_CAPEX_SPLIT_PROOF
      if (maintCapex !== undefined && devNewbuildCapex !== undefined && totalCapex !== undefined) {
        const expCap = Math.abs(maintCapex) + Math.abs(devNewbuildCapex);
        const actCap = Math.abs(totalCapex);
        const diff = actCap - expCap;
        const tol = moneyTol(tbl.moneyScale, Math.max(actCap, expCap));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_CAPEX_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Maintenance + Newbuild/Development CapEx Cross-Foot`,
          detail: ok
            ? `Maintenance (${formatHospMoney(Math.abs(maintCapex), ccy)}) + Newbuild/Dev (${formatHospMoney(Math.abs(devNewbuildCapex), ccy)}) = Total CapEx (${formatHospMoney(actCap, ccy)}).`
            : `CapEx split (${formatHospMoney(expCap, ccy)}) differs from Total CapEx (${formatHospMoney(actCap, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expCap,
          actualValue: actCap,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("MAINT_CAPEX", "DEV_CAPEX", "TOTAL_CAPEX"),
        });
      }
      if (capexIntensityPct !== undefined && expCapexInt !== undefined) {
        const diff = capexIntensityPct - expCapexInt;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HOSP_CAPEX_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: CapEx Intensity % of Revenue Proof`,
          detail: ok
            ? `CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% matches Total CapEx ÷ Revenue (${fmtNum(expCapexInt, 2)}%).`
            : `Reported CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% differs from implied ${fmtNum(expCapexInt, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCapexInt,
          actualValue: capexIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("TOTAL_CAPEX", "TOTAL_REV", "CAPEX_INTENSITY_PCT"),
        });
      }

      // 11. HOSP_FCF_CONV_PROOF
      if (operatingCashFlow !== undefined && totalCapex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(totalCapex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − CapEx) Bridge`,
          detail: ok
            ? `CFO (${formatHospMoney(operatingCashFlow, ccy)}) − CapEx (${formatHospMoney(Math.abs(totalCapex), ccy)}) = FCF (${formatHospMoney(freeCashFlow, ccy)}).`
            : `Implied FCF (${formatHospMoney(expFcf, ccy)}) differs from reported (${formatHospMoney(freeCashFlow, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "TOTAL_CAPEX", "FCF"),
        });
      }
      if (fcfConversionPct !== undefined && expFcfConv !== undefined) {
        const diff = fcfConversionPct - expFcfConv;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HOSP_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FCF Conversion % of Adj. EBITDA Proof`,
          detail: ok
            ? `FCF Conversion ${fmtNum(fcfConversionPct, 2)}% matches FCF ÷ Adj. EBITDA (${fmtNum(expFcfConv, 2)}%).`
            : `Reported FCF Conversion ${fmtNum(fcfConversionPct, 2)}% differs from implied ${fmtNum(expFcfConv, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expFcfConv,
          actualValue: fcfConversionPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("FCF", "ADJ_EBITDA", "FCF_CONV_PCT"),
        });
      }

      // 12. HOSP_DEPOSIT_LIQUIDITY_PROOF
      if (unrestrictedCash !== undefined && undrawnRevolver !== undefined && totalLiquidity !== undefined) {
        const expLiq = unrestrictedCash + undrawnRevolver;
        const diff = totalLiquidity - expLiq;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalLiquidity), Math.abs(expLiq)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_DEPOSIT_LIQUIDITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Total Liquidity (Cash + Undrawn Revolver) Cross-Foot`,
          detail: ok
            ? `Unrestricted Cash (${formatHospMoney(unrestrictedCash, ccy)}) + Undrawn Revolver (${formatHospMoney(undrawnRevolver, ccy)}) = Total Liquidity (${formatHospMoney(totalLiquidity, ccy)}).`
            : `Implied Liquidity (${formatHospMoney(expLiq, ccy)}) differs from reported (${formatHospMoney(totalLiquidity, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expLiq,
          actualValue: totalLiquidity,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CASH", "UNDRAWN_REV", "TOTAL_LIQUIDITY"),
        });
      }
      if (depositsPctRev !== undefined && expDepPct !== undefined) {
        const diff = depositsPctRev - expDepPct;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HOSP_DEPOSIT_LIQUIDITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Customer Deposits % of Revenue Proof`,
          detail: ok
            ? `Customer Deposits % ${fmtNum(depositsPctRev, 2)}% matches Customer Deposits ÷ Revenue (${fmtNum(expDepPct, 2)}%).`
            : `Reported Customer Deposits % ${fmtNum(depositsPctRev, 2)}% differs from implied ${fmtNum(expDepPct, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expDepPct,
          actualValue: depositsPctRev,
          variance: diff,
          unit: "PCT",
          refs: refsOf("CUST_DEPOSITS", "TOTAL_REV", "DEPOSITS_PCT_REV"),
        });
      }

      // 13 & 14. HOSP_NET_DEBT_PROOF & HOSP_INTEREST_COVERAGE_PROOF
      const effNetDebt = netDebt ?? (totalDebt !== undefined && unrestrictedCash !== undefined ? totalDebt - unrestrictedCash : undefined);
      if (totalDebt !== undefined && unrestrictedCash !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - unrestrictedCash;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HOSP_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt (Total Debt − Unrestricted Cash)`,
          detail: ok
            ? `Total Debt (${formatHospMoney(totalDebt, ccy)}) − Unrestricted Cash (${formatHospMoney(unrestrictedCash, ccy)}) = Net Debt (${formatHospMoney(netDebt, ccy)}).`
            : `Implied Net Debt (${formatHospMoney(expNd, ccy)}) differs from reported (${formatHospMoney(netDebt, ccy)}, variance ${formatHospMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }
      const expLev = effNetDebt !== undefined && adjEbitda && adjEbitda > 0 && pb.ann > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined;
      if (netDebtToEbitda !== undefined && expLev !== undefined) {
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "HOSP_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt / Annualized Adj. EBITDA Proof`,
          detail: ok
            ? `Net Leverage ${fmtNum(netDebtToEbitda, 2)}× matches Net Debt ÷ Annualized Adj. EBITDA (${fmtNum(expLev, 2)}×).`
            : `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× differs from implied ${fmtNum(expLev, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expLev,
          actualValue: netDebtToEbitda,
          variance: diff,
          unit: "RATIO",
          refs: netDebt !== undefined ? refsOf("NET_DEBT", "ADJ_EBITDA", "NET_DEBT_EBITDA") : refsOf("TOTAL_DEBT", "CASH", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }
      const expIntCov = adjEbitda !== undefined && interestExpense && Math.abs(interestExpense) > 0 ? adjEbitda / Math.abs(interestExpense) : undefined;
      if (interestCoverage !== undefined && expIntCov !== undefined) {
        const diff = interestCoverage - expIntCov;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "HOSP_INTEREST_COVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Interest Coverage (Adj. EBITDA ÷ Interest Expense) Proof`,
          detail: ok
            ? `Interest Coverage ${fmtNum(interestCoverage, 2)}× matches Adj. EBITDA ÷ Interest Expense (${fmtNum(expIntCov, 2)}×).`
            : `Reported Interest Coverage ${fmtNum(interestCoverage, 2)}× differs from implied ${fmtNum(expIntCov, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expIntCov,
          actualValue: interestCoverage,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("ADJ_EBITDA", "INT_EXP", "INT_COV"),
        });
      }

      // 5 Subsector-Tiered AMBER Watches
      const occFloor = sub === "GLOBAL_CRUISE_LINES" ? 95.0 : sub === "CASINO_RESORTS_TIMESHARE" ? 75.0 : 65.0;
      const effOcc = occupancyPct ?? expCruiseOcc ?? expHotelOcc;
      if (effOcc !== undefined && effOcc >= 0 && effOcc < occFloor) {
        pushCheck({
          kind: "HOSP_WATCH_OCCUPANCY",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Soft Occupancy (< ${occFloor.toFixed(0)}%)`,
          detail: `Occupancy (${fmtNum(effOcc, 2)}%) is below the ${occFloor.toFixed(0)}% institutional ${formatHospSubsectorLabel(sub)} utilization floor.`,
          expectedValue: occFloor,
          actualValue: effOcc,
          variance: effOcc - occFloor,
          unit: "PCT",
          refs: refsOf("OCC_PCT", "PCD", "ALBD"),
        });
      }
      const effNugVal = nugPct ?? expNug;
      if (sub === "LUXURY_HOTELS_LODGING" && pb.ann === 1 && effNugVal !== undefined && effNugVal < 2.0) {
        pushCheck({
          kind: "HOSP_WATCH_NUG",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Sluggish Net Unit Growth (< 2.0%)`,
          detail: `Net Unit Growth (${fmtNum(effNugVal, 2)}%) trails the 2.0% institutional lodging franchisor pipeline expansion floor.`,
          expectedValue: 2.0,
          actualValue: effNugVal,
          variance: effNugVal - 2.0,
          unit: "PCT",
          refs: refsOf("NUG_PCT", "BEG_ROOMS", "END_ROOMS"),
        });
      }
      const ebFloor = sub === "GLOBAL_CRUISE_LINES" ? 22.0 : 28.0;
      const effEbM = adjEbitdaMarginPct ?? expEbMargin;
      if (effEbM !== undefined && effEbM < ebFloor) {
        pushCheck({
          kind: "HOSP_WATCH_EBITDA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Compressed Adj. EBITDA Margin (< ${ebFloor.toFixed(0)}%)`,
          detail: `Adj. EBITDA Margin (${fmtNum(effEbM, 2)}%) is below the ${ebFloor.toFixed(0)}% institutional ${formatHospSubsectorLabel(sub)} profitability floor.`,
          expectedValue: ebFloor,
          actualValue: effEbM,
          variance: effEbM - ebFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA_MARGIN_PCT", "ADJ_EBITDA", "TOTAL_REV"),
        });
      }
      const levCeiling = sub === "GLOBAL_CRUISE_LINES" ? 5.0 : 4.5;
      const effLevVal = netDebtToEbitda ?? expLev;
      if (effLevVal !== undefined && effLevVal > levCeiling) {
        pushCheck({
          kind: "HOSP_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Leverage (> ${levCeiling.toFixed(1)}×)`,
          detail: `Net Debt / Adj. EBITDA (${fmtNum(effLevVal, 2)}×) exceeds the ${levCeiling.toFixed(1)}× institutional ${formatHospSubsectorLabel(sub)} leverage guardrail.`,
          expectedValue: levCeiling,
          actualValue: effLevVal,
          variance: effLevVal - levCeiling,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }
      const effIntCovVal = interestCoverage ?? expIntCov;
      if (effIntCovVal !== undefined && effIntCovVal < 2.5) {
        pushCheck({
          kind: "HOSP_WATCH_INT_COVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Tight Interest Coverage (< 2.50×)`,
          detail: `Adj. EBITDA / Interest Expense (${fmtNum(effIntCovVal, 2)}×) is below the 2.50× credit coverage floor.`,
          expectedValue: 2.5,
          actualValue: effIntCovVal,
          variance: effIntCovVal - 2.5,
          unit: "RATIO",
          refs: refsOf("INT_COV", "ADJ_EBITDA", "INT_EXP"),
        });
      }

      carryList.push({
        period: pb.period,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        begRooms: begSystemRooms,
        endRooms: endSystemRooms,
        begRef: f.get("BEG_ROOMS")?.ref,
        endRef: f.get("END_ROOMS")?.ref,
      });

      schedule.push({
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: sub,
        moneyScale: tbl.moneyScale,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        coreRoomsTicketGamingRev,
        fbOnboardMgmtRev,
        otherResortRev,
        totalRevenue,
        coreMixPct: coreMixPct ?? expCoreMix,
        occupancyPct: effOcc,
        adr,
        revpar,
        availRoomNights,
        albd,
        pcd,
        netYieldPerAlbd,
        netCruiseCostExFuel,
        tableDrop,
        tableHoldPct: tableHoldPct ?? expTableHold,
        tableWin,
        slotHandle,
        slotHoldPct: slotHoldPct ?? expSlotHold,
        slotWin,
        grossGamingRev,
        promoAllowances,
        netGamingRev,
        tours,
        vpg,
        closeRatePct,
        avgTxPrice,
        voiContractSales,
        begSystemRooms,
        roomsAdded,
        roomsDeleted,
        endSystemRooms,
        nugPct: effNugVal,
        propertyOpex,
        grossProfitNoi,
        grossMarginPct: grossMarginPct ?? expGm,
        operatingIncome,
        depreciationAmort,
        ebitdaAdj,
        adjEbitda,
        adjEbitdaMarginPct: effEbM,
        maintCapex,
        devNewbuildCapex,
        totalCapex,
        capexIntensityPct: capexIntensityPct ?? expCapexInt,
        operatingCashFlow,
        freeCashFlow,
        fcfConversionPct: fcfConversionPct ?? expFcfConv,
        customerDeposits,
        depositsPctRev: depositsPctRev ?? expDepPct,
        undrawnRevolver,
        totalLiquidity,
        interestExpense,
        interestCoverage: effIntCovVal,
        totalDebt,
        unrestrictedCash,
        netDebt: effNetDebt,
        netDebtToEbitda: effLevVal,
      });
    }

    // 7. HOSP_SYSTEM_ROOMS_CARRYFORWARD_PROOF
    for (const sk of ["FY", "Q", "H"] as const) {
      const series = carryList.filter((x) => x.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < series.length; i++) {
        const prev = series[i - 1]!;
        const curr = series[i]!;
        if (curr.seqStep !== prev.seqStep + 1) continue;
        if (prev.endRooms !== undefined && curr.begRooms !== undefined) {
          const diff = curr.begRooms - prev.endRooms;
          const ok = Math.abs(diff) <= cntTol(Math.max(prev.endRooms, curr.begRooms));
          checks.push({
            id: `HSP-${checkSeq++}`,
            kind: "HOSP_SYSTEM_ROOMS_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.period,
            currency: ccy,
            title: `${curr.period}: System Rooms / Berths Carryforward (${prev.period} End → ${curr.period} Beg)`,
            detail: ok
              ? `${curr.period} Beginning Rooms/Berths (${fmtNum(curr.begRooms, 0)}) matches ${prev.period} Ending (${fmtNum(prev.endRooms, 0)}).`
              : `${curr.period} Beginning Rooms/Berths (${fmtNum(curr.begRooms, 0)}) differs from ${prev.period} Ending (${fmtNum(prev.endRooms, 0)}, variance ${fmtNum(diff, 0)}).`,
            expectedValue: prev.endRooms,
            actualValue: curr.begRooms,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endRef, curr.begRef].filter((r): r is HospAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: HospAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  if (checks.length === 0) {
    warnings.push("Hospitality, cruise or casino resort schedule detected, but insufficient paired lines were present to run quantitative reconciliation proofs.");
  }

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  let primarySheet = latestEntry?.sheetName;
  if (tables.length > 1 && primarySheet) {
    const countPopulated = (sh: string) => {
      let n = 0;
      for (const s of schedule) {
        if (s.sheetName !== sh) continue;
        for (const [k, v] of Object.entries(s)) {
          if (v !== undefined && !["sheetName", "period", "currency", "subsector", "moneyScale", "annualizationFactor", "seriesKey", "seqStep", "seq", "isYtdOrPartial"].includes(k)) n++;
        }
      }
      return n;
    };
    const primaryPop = countPopulated(primarySheet);
    const fullest = [...tables].sort((a, b) => countPopulated(b.sheetName) - countPopulated(a.sheetName))[0]!;
    const fullestPop = countPopulated(fullest.sheetName);
    if (fullest.sheetName !== primarySheet && fullestPop > primaryPop) {
      if (primaryPop * 2 < fullestPop) {
        warnings.push(
          `Multi-sheet workbook: Latest-period sheet '${primarySheet}' (${primaryPop} metrics) is sparse vs '${fullest.sheetName}' (${fullestPop} metrics); anchoring primary subsector & KPIs on '${fullest.sheetName}'.`,
        );
        primarySheet = fullest.sheetName;
      } else {
        warnings.push(
          `Multi-sheet workbook: KPI summary anchored on latest-period sheet '${primarySheet}' (${primaryPop} metrics), sparser than '${fullest.sheetName}' (${fullestPop} metrics).`,
        );
      }
    }
  }
  const primaryLatest = [...globalSorted].reverse().find((s) => s.sheetName === primarySheet) ?? latestEntry;
  const primarySub = primaryLatest?.subsector ?? tables[0]!.subsector;
  const primaryCcy = primaryLatest?.currency ?? tables[0]!.currency;
  const latestVal = <K extends keyof HospPeriodSchedule>(k: K): HospPeriodSchedule[K] | undefined => {
    if (!primarySheet) return undefined;
    for (let i = globalSorted.length - 1; i >= 0; i--) {
      const s = globalSorted[i]!;
      if (s.sheetName !== primarySheet) continue;
      if (s[k] !== undefined) return s[k];
    }
    return undefined;
  };

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      periodCount: schedule.length,
      currency: primaryCcy,
      subsector: primarySub,
      subsectorLabel: formatHospSubsectorLabel(primarySub),
      primaryLatestPeriod: primaryLatest?.period,
      latestTotalRevenue: latestVal("totalRevenue"),
      latestCoreMixPct: latestVal("coreMixPct"),
      latestOccupancyPct: latestVal("occupancyPct"),
      latestAdr: latestVal("adr"),
      latestRevpar: latestVal("revpar"),
      latestNetYieldPerAlbd: latestVal("netYieldPerAlbd"),
      latestEndSystemRooms: latestVal("endSystemRooms"),
      latestNugPct: latestVal("nugPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestFcfConversionPct: latestVal("fcfConversionPct"),
      latestCustomerDeposits: latestVal("customerDeposits"),
      latestTotalLiquidity: latestVal("totalLiquidity"),
      latestInterestCoverage: latestVal("interestCoverage"),
      latestNetDebtToEbitda: latestVal("netDebtToEbitda"),
    },
    schedule,
    checks,
    warnings,
  };
}

function mdCell(text: string): string {
  return text
    .replace(/\r\n?|\n/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?")
    .replace(/\|/g, "\\|");
}

export function renderHospitalityCruiseResortsAuditMarkdown(
  report: HospAuditReport,
  meta?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Luxury Hotels, Cruise Lines & Casino Resorts Audit Memo`,
    ``,
    `- **Source:** \`${mdCell(report.sourceName).replace(/`/g, "'")}\``,
    `- **Subsector:** ${mdCell(m.subsectorLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${m.periodCount} periods)`,
  ];
  if (meta?.clientName) lines.push(`- **Client / Entity:** ${mdCell(meta.clientName)}`);
  if (meta?.engagementPeriod) lines.push(`- **Period:** ${mdCell(meta.engagementPeriod)}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(meta.preparedBy)}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${mdCell(meta.reviewer)}`);
  lines.push(``);
  lines.push(`## Key Hospitality, Cruise & Resort Metrics (${ccy})`);
  lines.push(
    `- **Total Revenue:** ${m.latestTotalRevenue !== undefined ? formatHospMoney(m.latestTotalRevenue, ccy) : "—"} · **Core Mix:** ${m.latestCoreMixPct !== undefined ? `${m.latestCoreMixPct.toFixed(1)}%` : "—"} · **Adj. EBITDA Margin:** ${m.latestAdjEbitdaMarginPct !== undefined ? `${m.latestAdjEbitdaMarginPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Occupancy / ADR / RevPAR:** ${m.latestOccupancyPct !== undefined ? `${m.latestOccupancyPct.toFixed(1)}%` : "—"} / ${m.latestAdr !== undefined ? formatHospMoney(m.latestAdr, ccy) : "—"} / ${m.latestRevpar !== undefined ? formatHospMoney(m.latestRevpar, ccy) : "—"} · **Net Yield / ALBD:** ${m.latestNetYieldPerAlbd !== undefined ? formatHospMoney(m.latestNetYieldPerAlbd, ccy) : "—"} · **System Rooms / NUG:** ${m.latestEndSystemRooms !== undefined ? Math.round(m.latestEndSystemRooms).toLocaleString("en-US") : "—"} / ${m.latestNugPct !== undefined ? `${m.latestNugPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Customer Deposits / Total Liquidity:** ${m.latestCustomerDeposits !== undefined ? formatHospMoney(m.latestCustomerDeposits, ccy) : "—"} / ${m.latestTotalLiquidity !== undefined ? formatHospMoney(m.latestTotalLiquidity, ccy) : "—"} · **Interest Coverage / Net Leverage:** ${m.latestInterestCoverage !== undefined ? `${m.latestInterestCoverage.toFixed(2)}×` : "—"} / ${m.latestNetDebtToEbitda !== undefined ? `${m.latestNetDebtToEbitda.toFixed(2)}×` : "—"}`,
  );
  lines.push(``);
  lines.push(`## Verification Checks`);
  lines.push(`| ID | Period | Status | Proof | Detail |`);
  lines.push(`| --- | --- | --- | --- | --- |`);
  for (const c of report.checks) {
    lines.push(`| ${mdCell(c.id)} | ${mdCell(c.period)} | **${c.status}** | ${mdCell(c.title)} | ${mdCell(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``);
    lines.push(`## Warnings`);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  return lines.join("\n");
}

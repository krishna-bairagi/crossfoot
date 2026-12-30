import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

/**
 * Crossfoot v11.7.0 — Commercial Engine #95:
 * Institutional Space, Satellites, Launch Services & Geospatial Communications Infrastructure Audit Engine.
 *
 * Covers global satellite operators, launch providers, space-systems OEMs, and Earth Observation / Geospatial platforms:
 *   - Satellite Communications & Connectivity (Iridium, Viasat, Inmarsat, SES, Eutelsat, OneWeb,
 *     AST SpaceMobile, Globalstar, Telesat, EchoStar, Hughes, Intelsat, Starlink)
 *   - Launch Services & Space Systems OEMs (Rocket Lab, MDA Space, Redwire, Intuitive Machines,
 *     Firefly Aerospace, Relativity Space, ULA, Arianespace, OHB, Lockheed Martin Space,
 *     Northrop Grumman Space, L3Harris Space)
 *   - Earth Observation & Geospatial Analytics (Planet Labs, Maxar, BlackSky, Spire Global,
 *     Satellogic, ICEYE, Capella Space, HawkEye 360)
 *
 * 16 Institutional Mathematical Proofs + 5 Subsector-Tiered AMBER Watches:
 *   1. SPACE_REV_MIX_PROOF                   — Satellite Services + Launch/Systems + Geospatial/Data = Total Revenue + Service Mix %
 *   2. SPACE_SUBS_ARPU_PROOF                 — Active Subscribers × ARPU (Monthly×12/ann or Annual) = Satellite Services Revenue
 *   3. SPACE_CONSTELLATION_ROLLFORWARD_PROOF — Beg Active Satellites + Deployed/Launched − Deorbited/Retired = Ending Active Satellites
 *   4. SPACE_CONSTELLATION_CARRYFORWARD_PROOF— Strict FY/Q/H consecutive Prior Ending Satellites = Current Beginning Satellites
 *   5. SPACE_LAUNCH_CADENCE_PROOF            — Successful Launches ÷ Total Launches = Success Rate % (+ Launches × Avg Launch Price = Launch Rev)
 *   6. SPACE_BACKLOG_SPLIT_PROOF             — Funded Backlog + Unfunded Backlog = Total Backlog
 *   7. SPACE_ORDERS_BTB_PROOF                — New Orders / Awards ÷ Matching Revenue Scope = Book-to-Bill Ratio
 *   8. SPACE_BACKLOG_ROLLFORWARD_PROOF       — Beg Backlog + Orders − Rev Recognized + FX/Adj = Ending Backlog
 *   9. SPACE_BACKLOG_CARRYFORWARD_PROOF      — Strict FY/Q/H consecutive Prior Ending Backlog = Current Beginning Backlog
 *  10. SPACE_GROSS_MARGIN_PROOF              — Gross Profit (Rev − COGS) + Gross Margin %
 *  11. SPACE_RD_INTENSITY_PROOF              — R&D Intensity % = R&D Expense ÷ Total Revenue
 *  12. SPACE_EBITDA_BRIDGE_PROOF             — Operating Margin % + Adj. EBITDA (EBIT + D&A + Adj) + Adj. EBITDA Margin %
 *  13. SPACE_CAPEX_SPLIT_PROOF               — Constellation/Growth + Maintenance CapEx = Total CapEx + CapEx Intensity %
 *  14. SPACE_FCF_CONV_PROOF                  — Free Cash Flow (CFO − CapEx) + FCF Conversion % (explicit basis!)
 *  15. SPACE_NET_DEBT_PROOF & SPACE_LEVERAGE_PROOF — Net Debt (Total Debt − Cash) + Net Debt / Annualized Adj. EBITDA
 *  16. SPACE_DOMAIN_PROOF & SPACE_EVAL_ERROR — Non-negative guards, [0%, 100%] pct bounds & formula error halt
 *   + 5 Independent Subsector-Tiered AMBER Watches:
 *     - SPACE_WATCH_LAUNCH_SUCCESS           — Launch Mission Success Rate < 95.0%
 *     - SPACE_WATCH_BOOK_TO_BILL             — Book-to-Bill Ratio < 0.95×
 *     - SPACE_WATCH_EBITDA_MARGIN            — Adj. EBITDA Margin < 40% (SatCom) / < 12% (Launch & Earth Obs)
 *     - SPACE_WATCH_CAPEX_INTENSITY          — CapEx Intensity > 35.0%
 *     - SPACE_WATCH_LEVERAGE                 — Net Debt / Adj. EBITDA > 4.0× (SatCom) / > 3.0× (Launch & Earth Obs)
 */

export type SpaceSubsector =
  | "SATELLITE_COMMS_CONNECTIVITY"
  | "LAUNCH_SPACE_SYSTEMS_OEM"
  | "EARTH_OBSERVATION_GEOSPATIAL"
  | "GENERAL_SPACE_INFRA";

export type SpaceAuditCheckKind =
  | "SPACE_REV_MIX_PROOF"
  | "SPACE_SUBS_ARPU_PROOF"
  | "SPACE_CONSTELLATION_ROLLFORWARD_PROOF"
  | "SPACE_CONSTELLATION_CARRYFORWARD_PROOF"
  | "SPACE_LAUNCH_CADENCE_PROOF"
  | "SPACE_BACKLOG_SPLIT_PROOF"
  | "SPACE_ORDERS_BTB_PROOF"
  | "SPACE_BACKLOG_ROLLFORWARD_PROOF"
  | "SPACE_BACKLOG_CARRYFORWARD_PROOF"
  | "SPACE_GROSS_MARGIN_PROOF"
  | "SPACE_RD_INTENSITY_PROOF"
  | "SPACE_EBITDA_BRIDGE_PROOF"
  | "SPACE_CAPEX_SPLIT_PROOF"
  | "SPACE_FCF_CONV_PROOF"
  | "SPACE_NET_DEBT_PROOF"
  | "SPACE_LEVERAGE_PROOF"
  | "SPACE_DOMAIN_PROOF"
  | "SPACE_EVAL_ERROR"
  | "SPACE_WATCH_LAUNCH_SUCCESS"
  | "SPACE_WATCH_BOOK_TO_BILL"
  | "SPACE_WATCH_EBITDA_MARGIN"
  | "SPACE_WATCH_CAPEX_INTENSITY"
  | "SPACE_WATCH_LEVERAGE";

export interface SpaceAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface SpaceAuditCheck {
  id: string;
  kind: SpaceAuditCheckKind;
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
  refs: SpaceAuditRef[];
}

export interface SpacePeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: SpaceSubsector;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  // Revenue Mix
  satServiceRevenue?: number;
  launchSystemsRevenue?: number;
  geospatialDataRevenue?: number;
  totalRevenue?: number;
  serviceMixPct?: number;
  // Subscribers & ARPU
  activeSubscribers?: number;
  arpu?: number; // Monthly or Annual ARPU (see arpuBasis)
  arpuIsMonthly?: boolean;
  // Constellation Fleet Rollforward
  begSatellites?: number;
  satellitesDeployed?: number;
  satellitesDeorbited?: number;
  endSatellites?: number;
  transponderFillPct?: number;
  // Launch Cadence
  totalLaunches?: number;
  successfulLaunches?: number;
  launchSuccessRatePct?: number;
  avgLaunchPrice?: number;
  // Backlog & Book-to-Bill
  fundedBacklog?: number;
  unfundedBacklog?: number;
  begBacklog?: number;
  newOrders?: number;
  backlogRevRecognized?: number;
  backlogFxAdj?: number;
  endBacklog?: number;
  bookToBill?: number;
  // Margins, R&D & EBITDA
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  rdExpense?: number;
  rdIntensityPct?: number;
  operatingIncome?: number;
  operatingMarginPct?: number;
  depreciationAmort?: number;
  ebitdaAdjustments?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  // CapEx, Cash Flow & Leverage
  constellationCapex?: number;
  maintenanceCapex?: number;
  totalCapex?: number;
  capexIntensityPct?: number;
  operatingCashFlow?: number;
  freeCashFlow?: number;
  adjNetIncome?: number;
  fcfConversionPct?: number;
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface SpaceAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: SpaceSubsector;
  subsectorLabel: string;
  primaryLatestPeriod?: string;
  latestTotalRevenue?: number;
  latestServiceMixPct?: number;
  latestActiveSubscribers?: number;
  latestEndSatellites?: number;
  latestTotalLaunches?: number;
  latestLaunchSuccessRatePct?: number;
  latestBookToBill?: number;
  latestEndBacklog?: number;
  latestGrossMarginPct?: number;
  latestRdIntensityPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestCapexIntensityPct?: number;
  latestFreeCashFlow?: number;
  latestNetDebtToEbitda?: number;
}

export interface SpaceAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: SpaceAuditMetrics;
  schedule: SpacePeriodSchedule[];
  checks: SpaceAuditCheck[];
  warnings: string[];
}

export interface SpaceAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface SpaceAuditOptions {
  materiality?: number;
  currency?: string;
}

type FieldKey =
  | "SAT_SVC_REV"
  | "LAUNCH_SVC_ONLY_REV"
  | "LAUNCH_SYS_REV"
  | "GEO_DATA_REV"
  | "TOTAL_REV"
  | "SVC_MIX_PCT"
  | "ACTIVE_SUBS"
  | "ARPU"
  | "BEG_SATS"
  | "SATS_DEPLOYED"
  | "SATS_DEORBITED"
  | "END_SATS"
  | "FILL_FACTOR_PCT"
  | "TOTAL_LAUNCHES"
  | "SUCC_LAUNCHES"
  | "LAUNCH_SUCC_PCT"
  | "AVG_LAUNCH_PRICE"
  | "FUNDED_BACKLOG"
  | "UNFUNDED_BACKLOG"
  | "BEG_BACKLOG"
  | "NEW_ORDERS"
  | "BACKLOG_REV_REC"
  | "BACKLOG_FX_ADJ"
  | "END_BACKLOG"
  | "BOOK_TO_BILL"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "RD_EXPENSE"
  | "RD_INTENSITY_PCT"
  | "OP_INCOME"
  | "OP_MARGIN_PCT"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "CONST_CAPEX"
  | "MAINT_CAPEX"
  | "TOTAL_CAPEX"
  | "CAPEX_INTENSITY_PCT"
  | "CFO"
  | "FCF"
  | "ADJ_NI"
  | "FCF_CONV_PCT"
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
  ref: SpaceAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: SpaceAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: SpaceSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: SpaceAuditRef }>;
  }>;
}

const COUNT_KEYS = new Set<FieldKey>([
  "ACTIVE_SUBS",
  "BEG_SATS",
  "SATS_DEPLOYED",
  "SATS_DEORBITED",
  "END_SATS",
  "TOTAL_LAUNCHES",
  "SUCC_LAUNCHES",
]);

const NON_MONEY_KEYS = new Set<FieldKey>([
  "SVC_MIX_PCT",
  "ACTIVE_SUBS",
  "ARPU",
  "BEG_SATS",
  "SATS_DEPLOYED",
  "SATS_DEORBITED",
  "END_SATS",
  "FILL_FACTOR_PCT",
  "TOTAL_LAUNCHES",
  "SUCC_LAUNCHES",
  "LAUNCH_SUCC_PCT",
  "BOOK_TO_BILL",
  "GROSS_MARGIN_PCT",
  "RD_INTENSITY_PCT",
  "OP_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "CAPEX_INTENSITY_PCT",
  "FCF_CONV_PCT",
  "NET_DEBT_EBITDA",
]);

export function formatSpaceSubsectorLabel(sub: SpaceSubsector): string {
  switch (sub) {
    case "SATELLITE_COMMS_CONNECTIVITY":
      return "Satellite Communications & Connectivity";
    case "LAUNCH_SPACE_SYSTEMS_OEM":
      return "Launch Services & Space Systems OEM";
    case "EARTH_OBSERVATION_GEOSPATIAL":
      return "Earth Observation & Geospatial Analytics";
    default:
      return "Space & Satellite Infrastructure";
  }
}

export function formatSpaceMoney(v: number, currency = "USD"): string {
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
    s === "#ERR!" ||
    s === "NAN" ||
    s === "INFINITY" ||
    s === "-INFINITY"
  );
}

function detectCurrencyFromText(text: string): string | undefined {
  if (/\bCAD\b|C\$/i.test(text)) return "CAD";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bUSD\b|\bUS\$|\$/i.test(text)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (/\b(?:in\s+)?billions?\b|\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)?\s*(?:bn|b)\s*\)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)\s*(?:bn|b)\b/i.test(low)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)?\s*(?:mm|mn|m)\s*\)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)\s*(?:mm|mn|m)\b/i.test(low)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)?\s*(?:k|'000s?|000s?)\s*\)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)\s*(?:k|'000s?|000s?)\b/i.test(low)) return 1e3;
  return undefined;
}

function detectCountScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (/\b(?:in\s+actual|exact\s+(?:subscribers?|satellites?|launches?))\b/i.test(low)) return 1;
  if (/\(\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)|\bin\s+millions?\b/i.test(low)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'000s?|000s?)\s*\)|\bin\s+thousands?\b/i.test(low)) return 1e3;
  return undefined;
}

function detectRowScaleOverride(label: string, key: FieldKey, sectionScale: number, countSectionScale = 1): number | undefined {
  const low = label.toLowerCase();
  if (COUNT_KEYS.has(key)) {
    // RT107-09: Only ACTIVE_SUBS inherits countSectionScale ("in thousands"); orbital launches & satellite fleet counts require explicit row-level scale!
    const explicitCnt = detectCountScaleFromText(label);
    if (explicitCnt !== undefined) return explicitCnt;
    return key === "ACTIVE_SUBS" && countSectionScale !== 1 ? countSectionScale : undefined;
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
  if (!trimmed || trimmed === "—" || trimmed === "–" || trimmed === "-" || trimmed === "N/A" || trimmed === "n/a") return null;
  if (isErrorToken(trimmed)) return null;
  const ccy = detectCurrencyFromText(trimmed);
  const fromPctString = /%$/.test(trimmed);
  const stripLeadingCcy = (txt: string) => txt.replace(/^(?:US\$|C\$|CAD|CHF|EUR|GBP|USD|JPY|\$|€|£|¥)\s*/i, "").trim();
  let s = trimmed
    .replace(/^[\u2212\u2013](?=\s*(?:US\$|C\$|CAD|CHF|EUR|GBP|USD|JPY|\$|€|£|¥|\d))/i, "-")
    .replace(/\s*(?:USD|EUR|GBP|CAD|CHF|JPY)$/i, "")
    .replace(/[×xX]$/i, "")
    .replace(/\s*(?:per\s+|\/)\s*(?:mo|month|yr|year|sub|subscriber|launch|mission|sat|satellite)$/i, "")
    .replace(/\s*(?:satellites?|sats?|launches?|missions?|subscribers?|subs?)$/i, "")
    .replace(/%$/, "")
    .trim();

  s = stripLeadingCcy(s);

  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    neg = true;
    s = stripLeadingCcy(s.slice(1, -1).trim());
  } else if (s.startsWith("-") || s.startsWith("\u2212")) {
    neg = true;
    s = stripLeadingCcy(s.slice(1).trim());
  } else if (s.startsWith("+")) {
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

  // RT107-07: Unambiguous EU thousands+decimal (e.g. "1.200,50") always parsed as EU regardless of sheet-level vote!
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
  m = /^(\d{4})\s*(?:FY|Full\s*Year|Annual)?(?:[AEF])?$/i.exec(s);
  if (m && Number(m[1]!) >= 1995 && Number(m[1]!) <= 2099) {
    const yr = Number(m[1]!);
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = /^Q([1-4])\s*['’]?(?:FY)?(\d{2,4})(?:[AEF])?$/i.exec(s) || /^(\d{4})\s*Q([1-4])(?:[AEF])?$/i.exec(s);
  if (m) {
    const isYrFirst = m[1]!.length === 4;
    const q = Number(isYrFirst ? m[2]! : m[1]!);
    const yrRaw = isYrFirst ? m[1]! : m[2]!;
    const yr = yrRaw.length === 2 ? 2000 + Number(yrRaw) : Number(yrRaw);
    return { label: `Q${q} ${yr}`, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = /^(?:([12])H|H([12]))\s*['’]?(?:FY)?(\d{2,4})(?:[AEF])?$/i.exec(s) || /^(\d{4})\s*(?:([12])H|H([12]))$/i.exec(s);
  if (m) {
    const isYrFirst = m[1]!.length === 4;
    const h = Number(isYrFirst ? m[2] || m[3] : m[1] || m[2]);
    const yrRaw = isYrFirst ? m[1]! : m[3]!;
    const yr = yrRaw.length === 2 ? 2000 + Number(yrRaw) : Number(yrRaw);
    return { label: `H${h} ${yr}`, ann: 2, seq: yr * 100 + (h === 1 ? 25 : 45), seriesKey: "H", seqStep: yr * 2 + (h - 1), isYtdOrPartial: true };
  }
  m = /^(9M|6M|3M)\s*['’]?(?:FY)?(\d{2,4})$/i.exec(s);
  if (m) {
    const tag = m[1]!.toUpperCase();
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]!) : Number(m[2]!);
    const ann = tag === "9M" ? 12 / 9 : tag === "6M" ? 2 : 4;
    const seqOff = tag === "9M" ? 35 : tag === "6M" ? 25 : 10;
    return {
      label: `${tag} ${yr}`,
      ann,
      seq: yr * 100 + seqOff,
      seriesKey: tag === "6M" ? "H" : tag === "3M" ? "Q" : "YTD",
      seqStep: tag === "6M" ? yr * 2 : tag === "3M" ? yr * 4 : yr * 12 + 9,
      isYtdOrPartial: true,
    };
  }
  m = /^(?:LTM|TTM)(?:\s+(?:Q([1-4])\s*)?['’]?(\d{2,4}))?$/i.exec(s);
  if (m) {
    const yr = m[2] ? (m[2].length === 2 ? 2000 + Number(m[2]) : Number(m[2])) : 2026;
    const q = m[1] ? Number(m[1]) : 4;
    return { label: s, ann: 1, seq: yr * 100 + q * 10 + 5, seriesKey: "LTM", seqStep: yr * 4 + q, isYtdOrPartial: false };
  }
  m = /^YTD\s*['’]?(\d{2,4})$/i.exec(s);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]!) : Number(m[1]!);
    return { label: `YTD ${yr}`, ann: 0, seq: yr * 100 + 48, seriesKey: "YTD", seqStep: yr * 100, isYtdOrPartial: true };
  }
  m = /^(?:(?:Year|Twelve\s+Months|Nine\s+Months|Six\s+Months|Three\s+Months)\s+Ended\s+)?(?:(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+)?(\d{4})$/i.exec(
    s,
  );
  if (m && Number(m[2]!) >= 1995 && Number(m[2]!) <= 2099) {
    const yr = Number(m[2]!);
    const low = s.toLowerCase();
    const moMap: Record<string, number> = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
    const moNum = m[1] ? (moMap[m[1].slice(0, 3).toLowerCase()] ?? 12) : 12;
    if (/three\s+months/.test(low)) {
      const q = Math.max(1, Math.min(4, Math.ceil(moNum / 3)));
      return { label: s, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
    }
    if (/six\s+months/.test(low)) {
      const halfIdx = moNum > 6 ? 1 : 0;
      return { label: s, ann: 2, seq: yr * 100 + (halfIdx === 0 ? 25 : 45), seriesKey: "H", seqStep: yr * 2 + halfIdx, isYtdOrPartial: true };
    }
    if (/nine\s+months/.test(low)) {
      return { label: s, ann: 12 / 9, seq: yr * 100 + 35, seriesKey: "YTD", seqStep: yr * 12 + 9, isYtdOrPartial: true };
    }
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  return null;
}

interface RowClass {
  key: FieldKey;
  priority: number;
  additive?: boolean;
  isStrongSignal?: boolean;
  isSpaceSpecific?: boolean;
  negateIfPositive?: boolean;
}

function classifySpaceRow(label: string): RowClass | null {
  const low = label.trim().toLowerCase();
  if (!low) return null;
  if (/\b(?:per\s+share|\beps\b|diluted\s+shares|share\s+count|dividend\s+per\s+share|stock\s+price)\b/i.test(low)) return null;

  const hasMoneyUnitTag =
    /\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)(?:\s*(?:in\s+)?(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\s*\)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)(?:\s*(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\b|\b(?:dollars?|usd|eur|gbp|cad|chf|jpy|amount|value)\b/i.test(
      low,
    );

  // 1. Constellation Satellites in Orbit Rollforward & Fill Factor (RT107-05, RT107-16)
  if (/\b(?:transponder|satellite|constellation|capacity)\s+(?:fill\s+factor|utilization(?:\s+rate)?)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    const isSpaceFill = /\b(?:transponder|satellite|constellation)\b/i.test(low);
    return { key: "FILL_FACTOR_PCT", priority: 5, isStrongSignal: isSpaceFill, isSpaceSpecific: isSpaceFill };
  }
  if (
    (/\b(?:active\s+satellites?|satellites?\s+in\s+orbit|constellation\s+satellites?|operational\s+satellites?|satellites?\s+(?:deployed|launched|deorbited|retired|lost|added|additions?|decommissioned))\b/i.test(
      low,
    ) ||
      /\b(?:deployed|launched|deorbited|retired|decommissioned|added)\s+satellites?\b/i.test(low)) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:revenue|sales|capex|cost|change|growth|yoy)\b/i.test(low)
  ) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_SATS", priority: 5, isStrongSignal: true, isSpaceSpecific: true };
    if (/\b(?:deployed|launched|added|additions?)\b/i.test(low)) return { key: "SATS_DEPLOYED", priority: 5, isStrongSignal: true, isSpaceSpecific: true };
    if (/\b(?:deorbited|retired|lost|decommissioned)\b/i.test(low)) return { key: "SATS_DEORBITED", priority: 5, isStrongSignal: true, isSpaceSpecific: true };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_SATS", priority: 5, isStrongSignal: true, isSpaceSpecific: true };
    return { key: "END_SATS", priority: 4, isStrongSignal: true, isSpaceSpecific: true };
  }

  // 2. Launch Cadence, Mission Success Rate & Avg Launch Price (RT107-10)
  if (/\b(?:launch|mission)\s+success\s+rate\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "LAUNCH_SUCC_PCT", priority: 5, isStrongSignal: true, isSpaceSpecific: true };
  }
  if (/\b(?:average|avg\.?|realized)\s+(?:revenue\s+per\s+launch|launch\s+price|price\s+per\s+launch)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "AVG_LAUNCH_PRICE", priority: 5, isStrongSignal: true, isSpaceSpecific: true };
  }
  if (/\bsuccessful\s+(?:orbital\s+)?(?:launches?|missions?)\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:rate|revenue|sales|price)\b/i.test(low)) {
    return { key: "SUCC_LAUNCHES", priority: 5, isStrongSignal: true, isSpaceSpecific: true };
  }
  if (
    /\b(?:total\s+)?(?:orbital\s+)?(?:launches?|missions?\s+flown|electron\s+launches?|falcon\s+launches?)\b/i.test(low) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:successful|failed|aborted|scrubbed|cancell?ed|planned|scheduled|rideshare|dedicated|rate|revenue|sales|price|backlog)\b/i.test(low)
  ) {
    return { key: "TOTAL_LAUNCHES", priority: /\btotal\b/i.test(low) ? 5 : 4, isStrongSignal: true, isSpaceSpecific: true };
  }

  // 3. Satellite Subscribers & ARPU (RT107-10)
  if (/\b(?:satellite\s+|billable\s+|commercial\s+|iot\s+|active\s+)?(?:arpu|average\s+revenue\s+per\s+(?:user|subscriber))\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "ARPU", priority: 5, isStrongSignal: /\b(?:satellite|iot|billable)\b/i.test(low), isSpaceSpecific: /\bsatellite\b/i.test(low) };
  }
  if (
    /\b(?:(?:total\s+|ending\s+|closing\s+|billable\s+|active\s+)?(?:satellite\s+|commercial\s+|iot\s+)?subscribers?|billable\s+iot\s+subscribers?)\b/i.test(low) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:arpu|revenue|sales|churn(?:ed)?|retention|beginning|opening|beg\.?|gross|net|additions?|lost|average|avg\.?|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "ACTIVE_SUBS", priority: /\b(?:ending|closing|active|billable|total)\b/i.test(low) ? 5 : 4, isStrongSignal: /\b(?:satellite|billable\s+iot)\b/i.test(low), isSpaceSpecific: /\bsatellite\b/i.test(low) };
  }

  // 4. Funded/Unfunded Backlog, Orders & Book-to-Bill (RT107-05, RT107-10)
  if (/\bbook-?to-?bill(?:\s+ratio)?\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "BOOK_TO_BILL", priority: 5, isStrongSignal: false };
  }
  // RT107-10: Combined "Total Funded and Unfunded Backlog" maps explicitly to END_BACKLOG (NOT UNFUNDED_BACKLOG!)
  if (/\bfunded\s+(?:&|and)\s+unfunded\s+backlog\b/i.test(low) && !/%|\b(?:beginning|opening|beg\.?|change|growth|yoy)\b/i.test(low)) {
    return { key: "END_BACKLOG", priority: 5, isStrongSignal: /\b(?:launch|satellite|space)\b/i.test(low), isSpaceSpecific: /\b(?:launch|satellite|space)\b/i.test(low) };
  }
  if (/\bfunded\s+backlog\b/i.test(low) && !/%|\b(?:unfunded|beginning|opening|beg\.?|change|growth|yoy)\b/i.test(low)) {
    const isSpaceBl = /\b(?:launch|satellite|space)\b/i.test(low);
    return { key: "FUNDED_BACKLOG", priority: 5, isStrongSignal: isSpaceBl, isSpaceSpecific: isSpaceBl };
  }
  if (/\bunfunded\s+backlog\b/i.test(low) && !/%|\b(?:funded\s+(?:&|and)\s+unfunded|beginning|opening|beg\.?|change|growth|yoy)\b/i.test(low)) {
    const isSpaceBl = /\b(?:launch|satellite|space)\b/i.test(low);
    return { key: "UNFUNDED_BACKLOG", priority: 5, isStrongSignal: isSpaceBl, isSpaceSpecific: isSpaceBl };
  }
  if (
    /\b(?:new\s+orders?|total\s+orders?|contract\s+awards?|order\s+intake|launch\s+bookings?|space\s+systems?\s+orders?|orders?\s+booked)\b/i.test(low) &&
    !/%|\/|\b(?:ratio|book-?to-?bill|backlog|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "NEW_ORDERS", priority: /\btotal\b/i.test(low) ? 5 : 4, isStrongSignal: /\b(?:launch\s+bookings?|space\s+systems?\s+orders?)\b/i.test(low), isSpaceSpecific: /\b(?:launch\s+bookings?|space\s+systems?\s+orders?)\b/i.test(low) };
  }
  if (/\b(?:backlog\s+revenue\s+recognized|revenue\s+recognized\s+from\s+backlog|backlog\s+burn)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "BACKLOG_REV_REC", priority: 4, isStrongSignal: false };
  }
  if (/\bbacklog\b/i.test(low) && /\b(?:fx|foreign\s+exchange|adjustments?|revaluations?|cancellations?|de-?bookings?)\b/i.test(low) && !/%/.test(low)) {
    const isCancelOnly = /\b(?:cancellations?|de-?bookings?)\b/i.test(low) && !/\b(?:fx|foreign\s+exchange|adjustments?|revaluations?)\b/i.test(low);
    return { key: "BACKLOG_FX_ADJ", priority: 4, additive: true, isStrongSignal: false, negateIfPositive: isCancelOnly };
  }
  if (
    (/\b(?:launch|satellite|space\s+systems?|contract|order|total)\s+backlog\b/i.test(low) ||
      /^\s*(?:beginning|opening|beg\.?|ending|closing|end\.?|total)\s+backlog\b/i.test(low)) &&
    !/%|\b(?:funded|unfunded|capex|additions?|bookings?|burn|recognized|fx|cancellations?|change|growth|yoy)\b/i.test(low)
  ) {
    const isSpaceBl = /\b(?:launch|satellite|space\s+systems?)\b/i.test(low);
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_BACKLOG", priority: 4, isStrongSignal: isSpaceBl, isSpaceSpecific: isSpaceBl };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_BACKLOG", priority: 5, isStrongSignal: isSpaceBl, isSpaceSpecific: isSpaceBl };
    return { key: "END_BACKLOG", priority: 3, isStrongSignal: isSpaceBl, isSpaceSpecific: isSpaceBl };
  }

  // 5. Service Mix % (before Revenue!)
  if (
    /\b(?:satellite\s+service|recurring\s+service|service\s+(?:revenue|sales)?)\s+(?:(?:as\s+(?:a\s+)?)?%|mix|share)\b/i.test(low) &&
    !/\b(?:change|growth|yoy|bps|margin)\b/i.test(low)
  ) {
    return { key: "SVC_MIX_PCT", priority: 5, isStrongSignal: /\bsatellite\b/i.test(low), isSpaceSpecific: /\bsatellite\b/i.test(low) };
  }

  // 6. Cost of Sales (before Revenue! — RT107-16 broadened)
  if (
    /\b(?:cost\s+of\s+(?:services?\s+and\s+equipment|satellite\s+services?|launch\s+services?|space\s+systems?|equipment|products?|sales|goods\s+sold|revenues?|services?)|\bcogs\b)\b/i.test(low) &&
    !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "COGS", priority: 4, additive: !/\btotal\b/i.test(low) };
  }

  // 7. Revenue Mix (Total first, then Satellite Services / Launch & Space Systems / Geospatial & Earth Obs! — RT107-05, RT107-06)
  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|backlog|capex|per\s+(?:user|subscriber|launch)|arpu|cost\s+of|orders?|bookings?)\b/i;
  if (
    (/\b(?:total\s+(?:net\s+|operating\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|net\s+sales)\b/i.test(low) ||
      /^\s*(?:revenues?|net\s+sales)\s*(?:\([^)]*\))?$/i.test(low)) &&
    !revExcl.test(low) &&
    !/\b(?:satellite\s+services?|launch\s+services?|space\s+systems?|geospatial|earth\s+observation)\b/i.test(low)
  ) {
    return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  const matchesSatSvc = /\b(?:satellite\s+(?:services?|communications?|connectivity)|commercial\s+service|iot\s+service|airtime|broadband\s+satellite|mobility\s+connectivity|networks?\s+(?:revenues?|sales)|video\s+broadcast\s+satellite)\b/i.test(low);
  const matchesLaunchSys = /\b(?:launch\s+(?:services?|revenues?|sales)|space\s+systems?|satellite\s+manufacturing|spacecraft|subscriber\s+equipment|ground\s+equipment|engineering\s*(?:&|and)\s*support)\b/i.test(low);
  const matchesGeo = /\b(?:geospatial|earth\s+observation|satellite\s+imagery|imagery\s*(?:&|and)\s*analytics|remote\s+sensing|rf\s+analytics|data\s+subscriptions?)\b/i.test(low);
  const segHitCount = (matchesSatSvc ? 1 : 0) + (matchesLaunchSys ? 1 : 0) + (matchesGeo ? 1 : 0);
  if (segHitCount === 1 && /\b(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    const isSpecificSub = /\b(?:iot\s+service|airtime|spacecraft|subscriber\s+equipment|ground\s+equipment|satellite\s+imagery|rf\s+analytics)\b/i.test(low) && !isTotalSub;
    if (matchesSatSvc) {
      const prio = isTotalSub ? 5 : isSpecificSub ? 3 : 4;
      return { key: "SAT_SVC_REV", priority: prio, additive: isSpecificSub, isStrongSignal: /\bsatellite|airtime|iot\b/i.test(low), isSpaceSpecific: /\bsatellite\b/i.test(low) };
    }
    if (matchesLaunchSys) {
      // RT107-06: Separate Launch Services + Space Systems (Rocket Lab 10-K) and Subscriber Equipment + Engineering & Support (Iridium 10-K) MUST sum additively!
      const isCombinedLaunchSys = isTotalSub || (/\blaunch\b/i.test(low) && /\bspace\s+systems?\b/i.test(low));
      const prio = isCombinedLaunchSys ? 5 : 4;
      return {
        key: "LAUNCH_SYS_REV",
        priority: prio,
        additive: !isCombinedLaunchSys,
        isStrongSignal: /\b(?:launch|space\s+systems?|spacecraft|satellite)\b/i.test(low),
        isSpaceSpecific: /\b(?:launch|space\s+systems?|spacecraft|satellite)\b/i.test(low),
      };
    }
    if (matchesGeo) {
      // RT107-05: Generic "Data Subscriptions" or bare "Geospatial" without space/satellite/earth-obs/imagery is NOT standalone isSpaceSpecific!
      const isSpaceGeo = /\b(?:earth\s+observation|satellite\s+imagery|remote\s+sensing|rf\s+analytics|geospatial\s+(?:imagery|analytics)|space)\b/i.test(low);
      const isStrongGeo = isSpaceGeo || /\bgeospatial\b/i.test(low);
      const prio = isTotalSub ? 5 : isSpecificSub ? 3 : 4;
      return { key: "GEO_DATA_REV", priority: prio, additive: isSpecificSub, isStrongSignal: isStrongGeo, isSpaceSpecific: isSpaceGeo };
    }
  }

  // 8. Gross Profit, R&D, Operating Income, D&A, Adj. EBITDA
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/%/.test(low) && hasMoneyUnitTag) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "GROSS_MARGIN_PCT", priority: 4 };
  if (/\bgross\s+profit\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development)\b/i.test(low) && /%|\(\s*%|\bintensity\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "RD_INTENSITY_PCT", priority: 4 };
  }
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:intensity|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "RD_EXPENSE", priority: 4 };
  }
  if (/\b(?:(?:adj(?:usted)?\.?\s+)?operating\s+(?:income\s+|profit\s+)?margin|ebit\s+margin)\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "OP_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:ebitda\s+adj(?:ustments?)?|non-?gaap\s+adj(?:ustments?)?|stock-?based\s+comp(?:ensation)?\s*(?:&|and)\s*other)\b/i.test(low) && !/%/.test(low)) {
    return { key: "EBITDA_ADJ", priority: 3 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\/|\b(?:ev|multiple|margin|ratio|debt|leverage|adjustments?|conversion|capex|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:(?:adj(?:usted)?\.?\s+)?operating\s+(?:income|earnings?|profit)|\bebit\b)\b/i.test(low) && !/%|\/|\b(?:ev|multiple|ebitda|margin|cash\s+flow|cfo|change|growth|yoy)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  // RT107-16: Standalone Depreciation + Amortization of Intangibles sum additively unless combined D&A / Total D&A row exists!
  if (
    /\b(?:total\s+)?(?:depreciation(?:\s*(?:&|and)\s*amort(?:ization|\.)?)?|amortization(?:\s+of\s+(?:intangibles?|acquired\s+intangibles?|software))?|d\s*&\s*a)\b/i.test(low) &&
    !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)
  ) {
    const isCombinedDa = /\b(?:total|d\s*&\s*a)\b/i.test(low) || (/\bdepreciation\b/i.test(low) && /\bamort/i.test(low));
    return { key: "DA", priority: isCombinedDa ? 5 : 4, additive: !isCombinedDa };
  }

  // 9. CapEx Split, Cash Flow, Adj. NI & Leverage (RT107-10, RT107-16)
  if (/\b(?:capex|capital\s+expenditure)\s+(?:intensity|%\s+of\s+rev|ratio)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "CAPEX_INTENSITY_PCT", priority: 4 };
  }
  if (/\b(?:constellation|growth|satellite(?:\s+build)?|expansion|launch\s+pad)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|growth\s+rate|yoy)\b/i.test(low)) {
    return { key: "CONST_CAPEX", priority: 4, isStrongSignal: /\b(?:constellation|satellite|launch\s+pad)\b/i.test(low), isSpaceSpecific: /\b(?:constellation|satellite|launch\s+pad)\b/i.test(low) };
  }
  if (/\b(?:maintenance|sustaining|ground\s+maintenance)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|growth|yoy)\b/i.test(low)) {
    return { key: "MAINT_CAPEX", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b|additions?\s+to\s+(?:property|satellites?))\b/i.test(low) && !/%|\b(?:constellation|growth|satellite\s+(?:capex|capital\s+expenditures?)|maintenance|sustaining|intensity|ratio|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_CAPEX", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy)\b/i.test(low)) {
    return { key: "FCF", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?net\s+(?:income|earnings?)\b/i.test(low) && !/%|\b(?:margin|per\s+share|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_NI", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:(?:ltm|annualized|pro\s+forma)\s+)?(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4 };
  }
  if (/\b(?:cash\s+(?:and|&)\s+cash\s+equivalents?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|dividends?)\b/i.test(low)) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_SPACE_ISSUER_OR_TERM_RE =
  /\b(?:iridium(?:\s+communications)?|viasat\b|inmarsat\b|ses\s+s\.?a\.?|eutelsat\b|oneweb\b|ast\s+spacemobile|globalstar\b|telesat\b|echostar\b|hughes\s+network|intelsat\b|starlink\b|spacex\b|rocket\s+lab|mda\s+space|redwire\b|intuitive\s+machines|firefly\s+aerospace|relativity\s+space|arianespace\b|ohb\s+se|planet\s+labs|maxar\b|blacksky\b|spire\s+global|satellogic\b|iceye\b|capella\s+space|hawkeye\s+360|satellite\s+constellation|orbital\s+launch|earth\s+observation|geospatial\s+imagery|space\s+systems)\b/i;

const EXPLICIT_SPACE_ISSUER_ONLY_RE =
  /\b(?:iridium(?:\s+communications)?|viasat\b|inmarsat\b|ses\s+s\.?a\.?|eutelsat\b|oneweb\b|ast\s+spacemobile|globalstar\b|telesat\b|echostar\b|hughes\s+network|intelsat\b|starlink\b|spacex\b|rocket\s+lab|mda\s+space|redwire\b|intuitive\s+machines|firefly\s+aerospace|relativity\s+space|arianespace\b|ohb\s+se|planet\s+labs|maxar\b|blacksky\b|spire\s+global|satellogic\b|iceye\b|capella\s+space|hawkeye\s+360)\b/i;

function stripPeerBenchmarkText(text: string): string {
  return text
    .replace(/\(\s*(?:peer|peers|benchmark(?:ed)?|comp(?:arable)?s?|vs\.?|versus)\b[^)]*\)/gi, " ")
    .replace(/\b(?:note\s*:\s*)?(?:benchmarked\s+against|compared\s+(?:to|with|against)|peer(?:s|\s+group|\s+comp)?s?(?:\s*:)?|vs\.?\s+peer)[^|\n;]*/gi, " ");
}

function detectSpaceSubsector(bannerText: string, corpus: string): SpaceSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[SpaceSubsector, number]> = [
    ["SATELLITE_COMMS_CONNECTIVITY", scoreFor(/\b(?:iridium|viasat|inmarsat|ses\s+s\.?a\.?|eutelsat|oneweb|ast\s+spacemobile|globalstar|telesat|echostar|intelsat|starlink|transponder|arpu|billable\s+iot|satellite\s+services?)\b/i)],
    ["LAUNCH_SPACE_SYSTEMS_OEM", scoreFor(/\b(?:rocket\s+lab|mda\s+space|redwire|intuitive\s+machines|firefly|relativity\s+space|spacex|arianespace|ohb|orbital\s+launch|electron\s+launch|space\s+systems?|launch\s+success)\b/i)],
    ["EARTH_OBSERVATION_GEOSPATIAL", scoreFor(/\b(?:planet\s+labs|maxar|blacksky|spire\s+global|satellogic|iceye|capella\s+space|hawkeye\s+360|earth\s+observation|geospatial|satellite\s+imagery|remote\s+sensing)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_SPACE_INFRA";
}

function isNonSpaceSheet(bannerText: string, corpus: string, titleText = ""): boolean {
  // RT107-05: Strip parenthetical partnership mentions (e.g. "AT&T — Terrestrial Wireless (with Starlink Direct-to-Cell Partnership)") before issuer checks!
  const stripPartnerClause = (s: string) =>
    stripPeerBenchmarkText(s)
      .replace(/\([^)]*(?:partner(?:ship)?|direct-?to-?cell|with\s+starlink|via\s+starlink|powered\s+by|alliance)[^)]*\)/gi, " ")
      .toLowerCase();
  const cleanBanner = stripPartnerClause(bannerText);
  const cleanTitle = stripPartnerClause(titleText || bannerText);
  const cleanCorpus = stripPartnerClause(corpus);
  const combined = `${cleanBanner} ${cleanCorpus}`;
  const entityPrefix = cleanTitle.split(/\s*[—–|(\[]\s*|\s+-\s+/)[0]?.trim() ?? cleanTitle;

  const NON_SPACE_HARD_PATTERNS = [
    // Terrestrial Wireless / Cable / Tower Telecom (Pillar 36 Telecom!)
    /\b(?:verizon\b|at&t\b|t-?mobile|comcast\b|charter\s+communications|vodafone\b|orange\s+s\.?a\.?|deutsche\s+telekom|american\s+tower|crown\s+castle|sba\s+communications|cell\s+towers?|tenancy\s+ratio|postpaid\s+phone\s+churn|terrestrial\s+wireless)\b/i,
    // Commercial Airlines & Jet Engine MRO & Non-Space Defense Primes (Pillars 35, 62 & 83!)
    /\b(?:delta\s+air|united\s+airlines|american\s+airlines|southwest\s+airlines|lufthansa\b|jetblue\b|ryanair|passenger\s+carrier|ge\s+aerospace|safran|rolls-?royce|available\s+seat\s+miles|engine\s+flying\s+hours?|shop\s+visits?|general\s+dynamics|raytheon\b|\brtx\b|bae\s+systems|huntington\s+ingalls|boeing\b|airbus\b)\b/i,
    // Data Centers, GIS Software, Maritime Shipping (non-space!)
    /\b(?:equinix\b|digital\s+realty|qts\s+data|global\s+data\s+centers?|esri\b|mapbox\b|trimble\b|hexagon\b|gis\s+mapping\s+software|maersk\b|hapag-?lloyd|cma\s+cgm)\b/i,
    // Water Utilities / Building Systems / TIC / Industrial Gases / REITs / Banks / SaaS
    /\b(?:american\s+water|severn\s+trent|non-?revenue\s+water|otis\s+worldwide|carrier\s+global|units?\s+under\s+maintenance|sgs\s+s\.?a\.?|samples?\s+tested|linde\b|same-?store\s+noi|ffo\s+per\s+share|cet1\b|naic\s+rbc|clinical\s+trials?|wafer\s+starts)\b/i,
  ];
  const PRIMARY_NON_SPACE_RE =
    /^\s*(?:verizon|at&t|t-?mobile|comcast|charter|vodafone|deutsche\s+telekom|american\s+tower|crown\s+castle|delta\s+air|united\s+airlines|american\s+airlines|southwest\s+airlines|lufthansa|jetblue|ge\s+aerospace|safran|general\s+dynamics|raytheon|rtx|bae\s+systems|huntington\s+ingalls|boeing|airbus|equinix|digital\s+realty|esri|mapbox|trimble|hexagon|maersk|hapag-?lloyd|american\s+water|otis|carrier|sgs|linde|prologis|netflix|spotify)\b/i;

  const hasPrimarySpaceIssuer = EXPLICIT_SPACE_ISSUER_ONLY_RE.test(entityPrefix);
  const hasSpaceIssuer = EXPLICIT_SPACE_ISSUER_ONLY_RE.test(cleanBanner);
  const hasSpaceTerm = EXPLICIT_SPACE_ISSUER_OR_TERM_RE.test(cleanBanner);

  // If the primary entity itself is a known non-space company (e.g. AT&T, General Dynamics, Equinix, Esri, Southwest), reject immediately!
  if ((PRIMARY_NON_SPACE_RE.test(cleanTitle) || PRIMARY_NON_SPACE_RE.test(cleanBanner)) && !hasPrimarySpaceIssuer) {
    return true;
  }
  if (NON_SPACE_HARD_PATTERNS.some((re) => re.test(cleanBanner)) && !hasSpaceIssuer) {
    return true;
  }
  if (hasSpaceIssuer || hasSpaceTerm) return false;
  return NON_SPACE_HARD_PATTERNS.some((re) => re.test(combined));
}

function normalizePct(
  entry: RawCellEntry,
  rowUsesPoints: boolean,
  expectedPct?: number,
  rowHasUnambiguousScale = false,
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
  if (rowUsesPoints) return entry.value;
  if (Math.abs(entry.value) <= 1.0) return entry.value * 100;
  return entry.value;
}

function normalizeMoney(entry: RawCellEntry, sheetScale: number): number {
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? sheetScale;
  return entry.value * sc;
}

function normalizeCount(entry: RawCellEntry): number {
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? 1;
  return entry.value * sc;
}

function colIndexToLetter(col: number): string {
  let s = "";
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function buildRowPctPointsMap(periods: Array<{ fields: Map<FieldKey, RawCellEntry> }>): Map<FieldKey, boolean> {
  const map = new Map<FieldKey, boolean>();
  const pctKeys: FieldKey[] = [
    "SVC_MIX_PCT",
    "FILL_FACTOR_PCT",
    "LAUNCH_SUCC_PCT",
    "GROSS_MARGIN_PCT",
    "RD_INTENSITY_PCT",
    "OP_MARGIN_PCT",
    "ADJ_EBITDA_MARGIN_PCT",
    "CAPEX_INTENSITY_PCT",
    "FCF_CONV_PCT",
  ];
  for (const pk of pctKeys) {
    let hasPoints = false;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) > 1.0) {
        hasPoints = true;
        break;
      }
    }
    map.set(pk, hasPoints);
  }
  return map;
}

function parseXlsxSheets(wb: XlsxWorkbookModel, overrideCurrency?: string): ParsedSheetTable[] {
  const tables: ParsedSheetTable[] = [];

  for (const sheet of wb.sheets) {
    const grid = new Map<number, Map<number, { raw: string; num?: number; isPercentFmt?: boolean; ccy?: string; addr: string; err?: boolean }>>();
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
        // RT107-07: Only vote on EU vs US locale from raw string cells (never native Excel JS floats!)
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
    if (isNonSpaceSheet(bannerText, corpus, titleText)) continue;

    const isEuLocale = euHits > usHits;
    const hasBannerMoneyCtx =
      Boolean(detectCurrencyFromText(bannerText)) ||
      /\b(?:revenues?|sales|income|ebitda|capex|debt|backlog|profit|cash|financial)\b/i.test(bannerText);
    const isCountOnlyBanner = /\b(?:subscribers?|satellites?|launches?|constellation)\b/i.test(bannerText) && !hasBannerMoneyCtx;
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
      formulaErrors: [] as Array<{ label: string; raw: string; ref: SpaceAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let currentCountScale = sheetCountInit;
    let strongSignals = 0;
    let spaceSpecificSignals = 0;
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
        const isCntHeader = /\b(?:subscribers?|satellites?|constellation|launches?|operational)\b/i.test(label) && !detectCurrencyFromText(label);
        if (isCntHeader) {
          currentCountScale = detectCountScaleFromText(label) ?? 1;
        } else {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentCountScale = 1;
          } else if (
            /\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|backlog|capex|debt|leverage|financial\s+summary)\b/i.test(label)
          ) {
            currentSectionScale = sheetScale;
            currentCountScale = sheetCountInit;
          }
        }
        continue;
      }

      const cls = classifySpaceRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal, isSpaceSpecific, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;
      if (isSpaceSpecific) spaceSpecificSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: SpaceAuditRef = { sheet: sheet.name, address: cell.addr, label };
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
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
        // RT107-06: Preserve standalone Launch Services Revenue for Total Launches × Avg Launch Price proof!
        if (key === "LAUNCH_SYS_REV" && /\blaunch\s+(?:services?|revenues?|sales)\b/i.test(label) && !/\bspace\s+systems?\b/i.test(label)) {
          if (!pb.fields.has("LAUNCH_SVC_ONLY_REV")) {
            pb.fields.set("LAUNCH_SVC_ONLY_REV", { ...nextEntry, sourceRefs: [ref] });
          }
        }
      }
    }

    const cleanBanner = stripPeerBenchmarkText(bannerText);
    const hasExplicitIssuer = EXPLICIT_SPACE_ISSUER_ONLY_RE.test(cleanBanner);
    const hasExplicitTitle = EXPLICIT_SPACE_ISSUER_OR_TERM_RE.test(cleanBanner);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (spaceSpecificSignals < 1 && !hasExplicitIssuer) continue;
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectSpaceSubsector(bannerText, corpus),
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
  if (!fullText || isNonSpaceSheet(bannerText, fullText, titleText)) return [];
  if (!EXPLICIT_SPACE_ISSUER_OR_TERM_RE.test(cleanBanner) && !EXPLICIT_SPACE_ISSUER_OR_TERM_RE.test(cleanFull)) return [];

  // RT107-08: Compute PDF document-level moneyScale ONLY from tables with money context (skip count-only Subscriber/Satellite tables!)
  let moneyScale = 1;
  for (const t of pdfDoc.tables) {
    const tb = `${t.title ?? ""} ${t.bannerText ?? ""}`;
    const hasMoneyCtx = Boolean(detectCurrencyFromText(tb)) || /\b(?:revenues?|sales|income|ebitda|capex|debt|backlog|financial)\b/i.test(tb);
    const isCntOnly = /\b(?:subscribers?|satellites?|launches?|constellation)\b/i.test(tb) && !hasMoneyCtx;
    if (!isCntOnly) {
      const sc = detectMoneyScaleFromText(tb);
      if (sc !== undefined) {
        moneyScale = sc;
        break;
      }
    }
  }
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: SpaceAuditRef }> }>();
  let strongSignals = 0;
  let spaceSpecificSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const hasTblMoneyCtx = Boolean(detectCurrencyFromText(tblBanner)) || /\b(?:revenues?|sales|income|ebitda|capex|debt|backlog|financial)\b/i.test(tblBanner);
    const isCountOnlyTbl = /\b(?:subscribers?|satellites?|launches?|constellation)\b/i.test(tblBanner) && !hasTblMoneyCtx;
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
        const isCntHeader = /\b(?:subscribers?|satellites?|constellation|launches?|operational)\b/i.test(row.label) && !detectCurrencyFromText(row.label);
        if (isCntHeader) {
          currentCountScale = detectCountScaleFromText(row.label) ?? 1;
        } else {
          const secScale = detectMoneyScaleFromText(row.label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentCountScale = 1;
          } else if (/\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|backlog|capex|debt|leverage|financial\s+summary)\b/i.test(row.label)) {
            currentSectionScale = tblScale;
            currentCountScale = tblCountInit;
          }
        }
        continue;
      }

      const cls = classifySpaceRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      if (cls.isSpaceSpecific) spaceSpecificSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(cls.key) && currentSectionScale !== moneyScale ? currentSectionScale : undefined);

      const targets =
        detectedCols.length > 0
          ? detectedCols
              .map((dc) => ({ dc, cellIdx: dc.idx - headerOffset }))
              .filter((x) => x.cellIdx >= 0 && x.cellIdx < row.cells.length)
          : [{ dc: { idx: 0, period: "Reported Period", ann: 1, seq: 202550, seriesKey: "FY" as const, seqStep: 2025, isYtdOrPartial: false }, cellIdx: row.cells.length - 1 }];

      for (const { dc, cellIdx } of targets) {
        const cell = row.cells[cellIdx]!;
        const cellText = cell.rawText ?? "";
        if (!cellText) continue;
        const ref: SpaceAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
        if (!periodMap.has(dc.period)) {
          periodMap.set(dc.period, { period: dc.period, ann: dc.ann, seq: dc.seq, seriesKey: dc.seriesKey, seqStep: dc.seqStep, isYtdOrPartial: dc.isYtdOrPartial, fields: new Map(), formulaErrors: [] });
        }
        const pb = periodMap.get(dc.period)!;
        if (isErrorToken(cellText)) {
          pb.formulaErrors.push({ label: row.label, raw: cellText, ref });
          continue;
        }
        const parsed = parseNumericToken(cellText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        const rawVal = cls.negateIfPositive && parsed.value > 0 ? -parsed.value : parsed.value;
        const existing = pb.fields.get(cls.key);
        const nextEntry: RawCellEntry = {
          value: rawVal,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: Boolean(parsed.hasInlineMult),
          ccy: parsed.ccy || detectCurrencyFromText(row.label) || tblCcy,
          rowScaleOverride,
          rowIndex: ri + 1,
          rawText: cellText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label: row.label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }
  }

  const periods = [...periodMap.values()].sort((a, b) => a.seq - b.seq);
  const hasExplicitIssuer = EXPLICIT_SPACE_ISSUER_ONLY_RE.test(cleanBanner);
  const hasExplicitTitle = EXPLICIT_SPACE_ISSUER_OR_TERM_RE.test(cleanBanner);
  const maxMatched = periods.length > 0 ? Math.max(...periods.map((pb) => pb.fields.size)) : 0;
  if (periods.length === 0 || (spaceSpecificSignals < 1 && !hasExplicitIssuer) || (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3))) return [];

  return [
    {
      sheetName: "PDF_SpaceInfra_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectSpaceSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runSpaceSatellitesAudit(input: SpaceAuditInput, opts?: SpaceAuditOptions): SpaceAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "space_satellites_schedule.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];

  let tables: ParsedSheetTable[] = [];
  if (input.xlsxModel) tables = parseXlsxSheets(input.xlsxModel, opts?.currency);
  if (tables.length === 0 && input.pdfDoc) tables = parsePdfFallback(input.pdfDoc, opts?.currency);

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
        currency: (opts?.currency || "USD").toUpperCase(),
        subsector: "GENERAL_SPACE_INFRA",
        subsectorLabel: formatSpaceSubsectorLabel("GENERAL_SPACE_INFRA"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: SpaceAuditCheck[] = [];
  const schedule: SpacePeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `SPACE-${checkIdx++}`;

  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(Math.min(scale * 0.5, Math.abs(mag) * 0.005), 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const cntTol = (mag: number): number => (explicitMat === 0 ? 1e-6 : Math.max(0.5, Math.abs(mag) * 0.0005));

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const pushCheck = (chk: Omit<SpaceAuditCheck, "id" | "currency">) => {
      checks.push({ id: nextId(), currency: ccy, ...chk });
    };

    const distinctCcys = new Set<string>([ccy]);
    for (const pb of tbl.periods) {
      for (const e of pb.fields.values()) if (e.ccy) distinctCcys.add(e.ccy.toUpperCase());
    }
    if (distinctCcys.size > 1) {
      warnings.push(`${tbl.sheetName}: Mixed currency tokens detected (${[...distinctCcys].join(", ")}); verify FX translation consistency.`);
    }

    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const periodSchedulesForTable: Array<{
      ann: number;
      seq: number;
      seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
      seqStep: number;
      sched: SpacePeriodSchedule;
      begSatsRef?: SpaceAuditRef;
      endSatsRef?: SpaceAuditRef;
      begBlRef?: SpaceAuditRef;
      endBlRef?: SpaceAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): SpaceAuditRef[] => {
        const out: SpaceAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (e) out.push(...(e.sourceRefs ?? [e.ref]));
        }
        return out;
      };
      const getM = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeMoney(e, tbl.moneyScale) : undefined;
      };
      const getC = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeCount(e) : undefined;
      };
      const getRaw = (k: FieldKey): number | undefined => f.get(k)?.value;
      const getP = (k: FieldKey, expPct?: number): number | undefined => {
        const e = f.get(k);
        const usesPts = tbl.rowPctUsesPoints.get(k) ?? false;
        return e ? normalizePct(e, usesPts, expPct, usesPts) : undefined;
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "SPACE_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula Error in ${fe.label}`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluated to ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent ARPU & Leverage proofs.`);
      }

      const satServiceRevenue = getM("SAT_SVC_REV");
      const launchSvcOnlyRevenue = getM("LAUNCH_SVC_ONLY_REV");
      const launchSystemsRevenue = getM("LAUNCH_SYS_REV");
      const geospatialDataRevenue = getM("GEO_DATA_REV");
      const totalRevenue = getM("TOTAL_REV");

      const activeSubscribers = getC("ACTIVE_SUBS");
      const arpu = getRaw("ARPU");
      const arpuLbl = `${f.get("ARPU")?.ref.label ?? ""} ${f.get("ARPU")?.rawText ?? ""}`;
      // RT107-04: Never put \b before "/" (non-word char!) so "ARPU ($/yr)" and "$300/yr" always detect annual basis!
      const arpuIsAnnual = /(?:\bannual(?:ized)?\b|\bper\s+year\b|\/\s*(?:yr|year)\b)/i.test(arpuLbl);
      const arpuIsMonthly = !arpuIsAnnual;

      const begSatellites = getC("BEG_SATS");
      const satellitesDeployed = getC("SATS_DEPLOYED");
      const satellitesDeorbited = getC("SATS_DEORBITED");
      const endSatellites = getC("END_SATS");

      const totalLaunches = getC("TOTAL_LAUNCHES");
      const successfulLaunches = getC("SUCC_LAUNCHES");
      const avgLaunchPrice = getM("AVG_LAUNCH_PRICE");

      const fundedBacklog = getM("FUNDED_BACKLOG");
      const unfundedBacklog = getM("UNFUNDED_BACKLOG");
      const begBacklog = getM("BEG_BACKLOG");
      const newOrders = getM("NEW_ORDERS");
      const backlogRevRecognized = getM("BACKLOG_REV_REC");
      const backlogFxAdj = getM("BACKLOG_FX_ADJ");
      const endBacklog = getM("END_BACKLOG");
      const bookToBill = getRaw("BOOK_TO_BILL");

      const cogs = getM("COGS");
      const grossProfit = getM("GROSS_PROFIT");
      const rdExpense = getM("RD_EXPENSE");
      const operatingIncome = getM("OP_INCOME");
      const depreciationAmort = getM("DA");
      const ebitdaAdjustments = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const constellationCapex = getM("CONST_CAPEX");
      const maintenanceCapex = getM("MAINT_CAPEX");
      const totalCapex = getM("TOTAL_CAPEX");
      const operatingCashFlow = getM("CFO");
      const freeCashFlow = getM("FCF");
      const adjNetIncome = getM("ADJ_NI");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getRaw("NET_DEBT_EBITDA");

      // Strict non-negative domain guards
      const nonNegPairs: Array<[FieldKey, string, number | undefined, SpaceAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Revenue", totalRevenue, "MONEY"],
        ["SAT_SVC_REV", "Satellite Services Revenue", satServiceRevenue, "MONEY"],
        ["LAUNCH_SYS_REV", "Launch & Space Systems Revenue", launchSystemsRevenue, "MONEY"],
        ["GEO_DATA_REV", "Geospatial & Earth Observation Revenue", geospatialDataRevenue, "MONEY"],
        ["ACTIVE_SUBS", "Active Subscribers", activeSubscribers, "COUNT"],
        ["ARPU", "ARPU", arpu, "RATE"],
        ["BEG_SATS", "Beginning Satellites in Orbit", begSatellites, "COUNT"],
        ["SATS_DEPLOYED", "Satellites Deployed", satellitesDeployed, "COUNT"],
        ["END_SATS", "Ending Satellites in Orbit", endSatellites, "COUNT"],
        ["TOTAL_LAUNCHES", "Total Launches", totalLaunches, "COUNT"],
        ["SUCC_LAUNCHES", "Successful Launches", successfulLaunches, "COUNT"],
        ["AVG_LAUNCH_PRICE", "Average Launch Price", avgLaunchPrice, "MONEY"],
        ["FUNDED_BACKLOG", "Funded Backlog", fundedBacklog, "MONEY"],
        ["UNFUNDED_BACKLOG", "Unfunded Backlog", unfundedBacklog, "MONEY"],
        ["BEG_BACKLOG", "Beginning Backlog", begBacklog, "MONEY"],
        ["NEW_ORDERS", "New Orders / Awards", newOrders, "MONEY"],
        ["END_BACKLOG", "Ending Backlog", endBacklog, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
        ["CASH", "Cash & Cash Equivalents", cashAndEquivalents, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "SPACE_DOMAIN_PROOF",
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
      if (totalLaunches !== undefined && successfulLaunches !== undefined && successfulLaunches > totalLaunches) {
        pushCheck({
          kind: "SPACE_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Successful Launches Exceeding Total Launches`,
          detail: `Successful Launches (${fmtNum(successfulLaunches, 0)}) exceeds Total Launches (${fmtNum(totalLaunches, 0)}).`,
          expectedValue: totalLaunches,
          actualValue: successfulLaunches,
          variance: successfulLaunches - totalLaunches,
          unit: "COUNT",
          refs: refsOf("SUCC_LAUNCHES", "TOTAL_LAUNCHES"),
        });
      }

      // Disambiguate percentages
      const expSvcMix = satServiceRevenue !== undefined && totalRevenue && totalRevenue > 0 ? (satServiceRevenue / totalRevenue) * 100 : undefined;
      const serviceMixPct = getP("SVC_MIX_PCT", expSvcMix);
      const transponderFillPct = getP("FILL_FACTOR_PCT");
      const expLaunchSucc = totalLaunches && totalLaunches > 0 && successfulLaunches !== undefined ? (successfulLaunches / totalLaunches) * 100 : undefined;
      const launchSuccessRatePct = getP("LAUNCH_SUCC_PCT", expLaunchSucc);
      const expGm = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGm);
      const expRdPct = rdExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(rdExpense) / totalRevenue) * 100 : undefined;
      const rdIntensityPct = getP("RD_INTENSITY_PCT", expRdPct);
      const expOpMargin = operatingIncome !== undefined && totalRevenue && totalRevenue > 0 ? (operatingIncome / totalRevenue) * 100 : undefined;
      const operatingMarginPct = getP("OP_MARGIN_PCT", expOpMargin);
      const expEbMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbMargin);
      const expCapexInt = totalCapex !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(totalCapex) / totalRevenue) * 100 : undefined;
      const capexIntensityPct = getP("CAPEX_INTENSITY_PCT", expCapexInt);
      const expFcfEb = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const expFcfNi = freeCashFlow !== undefined && adjNetIncome && adjNetIncome > 0 ? (freeCashFlow / adjNetIncome) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfEb ?? expFcfNi);

      for (const [k, nm, v] of [
        ["SVC_MIX_PCT", "Satellite Service Mix %", serviceMixPct],
        ["FILL_FACTOR_PCT", "Transponder / Capacity Fill Factor %", transponderFillPct],
        ["LAUNCH_SUCC_PCT", "Launch Success Rate %", launchSuccessRatePct],
        ["RD_INTENSITY_PCT", "R&D Intensity %", rdIntensityPct],
      ] as Array<[FieldKey, string, number | undefined]>) {
        if (v !== undefined && (v < 0 || v > 100)) {
          const bound = v < 0 ? 0 : 100;
          pushCheck({
            kind: "SPACE_DOMAIN_PROOF",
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
      if (grossMarginPct !== undefined && grossMarginPct > 100) {
        pushCheck({
          kind: "SPACE_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Gross Margin > 100%`,
          detail: `Gross Margin cannot exceed 100% (reported ${fmtNum(grossMarginPct, 2)}%).`,
          expectedValue: 100,
          actualValue: grossMarginPct,
          variance: grossMarginPct - 100,
          unit: "PCT",
          refs: refsOf("GROSS_MARGIN_PCT"),
        });
      }
      // RT107-18: Reject negative CapEx Intensity % (early-stage constellation builds may exceed 100%, so only < 0 is forbidden!)
      if (capexIntensityPct !== undefined && capexIntensityPct < 0) {
        pushCheck({
          kind: "SPACE_DOMAIN_PROOF",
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

      // 1. SPACE_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["SAT_SVC_REV", "LAUNCH_SYS_REV", "GEO_DATA_REV"];
      if (totalRevenue !== undefined && revKeys.filter((k) => f.has(k)).length >= 2) {
        const expRev = (satServiceRevenue ?? 0) + (launchSystemsRevenue ?? 0) + (geospatialDataRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Space & Satellite Revenue Mix Cross-Foot`,
          detail: ok
            ? `Satellite Services + Launch/Space Systems + Geospatial revenues sum to ${formatSpaceMoney(expRev, ccy)}, tying Total Revenue ${formatSpaceMoney(totalRevenue, ccy)}.`
            : `Segment revenues sum to ${formatSpaceMoney(expRev, ccy)} vs Total Revenue ${formatSpaceMoney(totalRevenue, ccy)} (variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("SAT_SVC_REV", "LAUNCH_SYS_REV", "GEO_DATA_REV", "TOTAL_REV"),
        });
      }
      if (serviceMixPct !== undefined && expSvcMix !== undefined) {
        const diff = serviceMixPct - expSvcMix;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "SPACE_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Satellite Service Revenue Mix % Proof`,
          detail: ok
            ? `Service Mix ${fmtNum(serviceMixPct, 1)}% matches Satellite Services ÷ Total Revenue (${fmtNum(expSvcMix, 1)}%).`
            : `Reported Service Mix ${fmtNum(serviceMixPct, 1)}% differs from implied ${fmtNum(expSvcMix, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expSvcMix,
          actualValue: serviceMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SAT_SVC_REV", "TOTAL_REV", "SVC_MIX_PCT"),
        });
      }

      // 2. SPACE_SUBS_ARPU_PROOF (Active Subscribers × ARPU × monthsInPeriod = Satellite Services Revenue; skip YTD ann===0)
      if (pb.ann > 0 && activeSubscribers !== undefined && arpu !== undefined && satServiceRevenue !== undefined) {
        const mult = arpuIsAnnual ? 1 / pb.ann : 12 / pb.ann;
        const expSvc = activeSubscribers * arpu * mult;
        const diff = satServiceRevenue - expSvc;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(satServiceRevenue), Math.abs(expSvc)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_SUBS_ARPU_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Satellite Subscribers × ARPU = Service Revenue`,
          detail: ok
            ? `${fmtNum(activeSubscribers, 0)} Subs × ${formatSpaceMoney(arpu, ccy)} × ${fmtNum(mult, 2)} = ${formatSpaceMoney(expSvc, ccy)}, tying Service Revenue ${formatSpaceMoney(satServiceRevenue, ccy)}.`
            : `Subs × ARPU (${formatSpaceMoney(expSvc, ccy)}) differs from Satellite Services Revenue ${formatSpaceMoney(satServiceRevenue, ccy)} (variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expSvc,
          actualValue: satServiceRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("ACTIVE_SUBS", "ARPU", "SAT_SVC_REV"),
        });
      }

      // 3. SPACE_CONSTELLATION_ROLLFORWARD_PROOF
      if (begSatellites !== undefined && endSatellites !== undefined && (satellitesDeployed !== undefined || satellitesDeorbited !== undefined)) {
        const expEndSats = begSatellites + (satellitesDeployed ?? 0) - Math.abs(satellitesDeorbited ?? 0);
        const diff = endSatellites - expEndSats;
        const ok = Math.abs(diff) <= cntTol(Math.max(endSatellites, expEndSats));
        pushCheck({
          kind: "SPACE_CONSTELLATION_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Constellation Satellites in Orbit Rollforward`,
          detail: ok
            ? `Beg Satellites (${fmtNum(begSatellites, 0)}) + Deployed (${fmtNum(satellitesDeployed ?? 0, 0)}) − Deorbited (${fmtNum(Math.abs(satellitesDeorbited ?? 0), 0)}) = Ending (${fmtNum(endSatellites, 0)}).`
            : `Implied Ending Satellites (${fmtNum(expEndSats, 0)}) differs from reported (${fmtNum(endSatellites, 0)}, variance ${fmtNum(diff, 0)}).`,
          expectedValue: expEndSats,
          actualValue: endSatellites,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_SATS", "SATS_DEPLOYED", "SATS_DEORBITED", "END_SATS"),
        });
      }

      // 5. SPACE_LAUNCH_CADENCE_PROOF
      if (launchSuccessRatePct !== undefined && expLaunchSucc !== undefined) {
        const diff = launchSuccessRatePct - expLaunchSucc;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "SPACE_LAUNCH_CADENCE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Orbital Launch Success Rate % Proof`,
          detail: ok
            ? `Launch Success Rate ${fmtNum(launchSuccessRatePct, 2)}% matches ${fmtNum(successfulLaunches!, 0)} ÷ ${fmtNum(totalLaunches!, 0)} (${fmtNum(expLaunchSucc, 2)}%).`
            : `Reported Launch Success Rate ${fmtNum(launchSuccessRatePct, 2)}% differs from implied ${fmtNum(expLaunchSucc, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expLaunchSucc,
          actualValue: launchSuccessRatePct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SUCC_LAUNCHES", "TOTAL_LAUNCHES", "LAUNCH_SUCC_PCT"),
        });
      }
      const launchRevForCadence = launchSvcOnlyRevenue ?? launchSystemsRevenue;
      const launchRevKeyForCadence: FieldKey = launchSvcOnlyRevenue !== undefined ? "LAUNCH_SVC_ONLY_REV" : "LAUNCH_SYS_REV";
      if (totalLaunches !== undefined && avgLaunchPrice !== undefined && launchRevForCadence !== undefined) {
        const expLaunchRev = totalLaunches * avgLaunchPrice;
        const diff = launchRevForCadence - expLaunchRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(launchRevForCadence), Math.abs(expLaunchRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_LAUNCH_CADENCE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Launches × Avg Launch Price = Launch Revenue`,
          detail: ok
            ? `${fmtNum(totalLaunches, 0)} Launches × ${formatSpaceMoney(avgLaunchPrice, ccy)} = ${formatSpaceMoney(expLaunchRev, ccy)}, tying Launch Revenue ${formatSpaceMoney(launchRevForCadence, ccy)}.`
            : `Launches × Avg Launch Price (${formatSpaceMoney(expLaunchRev, ccy)}) differs from Launch Revenue ${formatSpaceMoney(launchRevForCadence, ccy)} (variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expLaunchRev,
          actualValue: launchRevForCadence,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_LAUNCHES", "AVG_LAUNCH_PRICE", launchRevKeyForCadence),
        });
      }

      // 6. SPACE_BACKLOG_SPLIT_PROOF (Funded + Unfunded = Total Backlog)
      if (fundedBacklog !== undefined && unfundedBacklog !== undefined && endBacklog !== undefined) {
        const expBl = fundedBacklog + unfundedBacklog;
        const diff = endBacklog - expBl;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endBacklog), Math.abs(expBl)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_BACKLOG_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Funded + Unfunded Backlog Cross-Foot`,
          detail: ok
            ? `Funded (${formatSpaceMoney(fundedBacklog, ccy)}) + Unfunded (${formatSpaceMoney(unfundedBacklog, ccy)}) = Total Backlog (${formatSpaceMoney(endBacklog, ccy)}).`
            : `Funded + Unfunded (${formatSpaceMoney(expBl, ccy)}) differs from Total Backlog (${formatSpaceMoney(endBacklog, ccy)}, variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expBl,
          actualValue: endBacklog,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("FUNDED_BACKLOG", "UNFUNDED_BACKLOG", "END_BACKLOG"),
        });
      }

      // 7 & 8. SPACE_ORDERS_BTB_PROOF & SPACE_BACKLOG_ROLLFORWARD_PROOF (RT107-16: Check TOTAL before LAUNCH_SYS!)
      const ordLbl = f.get("NEW_ORDERS")?.ref.label ?? "";
      const ordersScope: "LAUNCH_SYS" | "TOTAL" | "UNSPEC" = /\b(?:total\s+orders?|consolidated\s+orders?)\b/i.test(ordLbl)
        ? "TOTAL"
        : /\b(?:launch|space\s+systems?)\b/i.test(ordLbl)
          ? "LAUNCH_SYS"
          : /\b(?:contract\s+awards?|order\s+intake|orders?\s+booked)\b/i.test(ordLbl)
            ? "TOTAL"
            : "UNSPEC";

      if (newOrders !== undefined && bookToBill !== undefined && ((totalRevenue && totalRevenue > 0) || (launchSystemsRevenue && launchSystemsRevenue > 0))) {
        const btbTotal = totalRevenue && totalRevenue > 0 ? newOrders / totalRevenue : undefined;
        const btbSys = launchSystemsRevenue && launchSystemsRevenue > 0 ? newOrders / launchSystemsRevenue : undefined;
        const btbLbl = f.get("BOOK_TO_BILL")?.ref.label ?? "";
        const wantsSys = /\b(?:launch|space\s+systems?)\b/i.test(btbLbl) || (ordersScope === "LAUNCH_SYS" && !/\btotal\b/i.test(btbLbl));
        const wantsTot = /\b(?:total|consolidated)\b/i.test(btbLbl) || (ordersScope === "TOTAL" && !/\b(?:launch|space\s+systems?)\b/i.test(btbLbl));
        const chosenBtb =
          wantsSys && btbSys !== undefined
            ? btbSys
            : wantsTot && btbTotal !== undefined
              ? btbTotal
              : btbTotal !== undefined && btbSys !== undefined
                ? Math.abs(bookToBill - btbTotal) <= Math.abs(bookToBill - btbSys)
                  ? btbTotal
                  : btbSys
                : (btbTotal ?? btbSys)!;
        const basisLbl = chosenBtb === btbSys ? "Launch/Systems Rev" : "Total Rev";
        const diff = bookToBill - chosenBtb;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "SPACE_ORDERS_BTB_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Book-to-Bill Ratio (Orders ÷ ${basisLbl}) Proof`,
          detail: ok
            ? `Book-to-Bill ${fmtNum(bookToBill, 2)}× matches Orders ÷ ${basisLbl} (${fmtNum(chosenBtb, 2)}×).`
            : `Reported Book-to-Bill ${fmtNum(bookToBill, 2)}× differs from implied ${fmtNum(chosenBtb, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: chosenBtb,
          actualValue: bookToBill,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NEW_ORDERS", chosenBtb === btbSys ? "LAUNCH_SYS_REV" : "TOTAL_REV", "BOOK_TO_BILL"),
        });
      }

      const effBlRevRec =
        backlogRevRecognized ??
        (ordersScope === "LAUNCH_SYS" && launchSystemsRevenue !== undefined ? launchSystemsRevenue : (totalRevenue ?? launchSystemsRevenue));
      const effBlRevKey: FieldKey =
        backlogRevRecognized !== undefined
          ? "BACKLOG_REV_REC"
          : ordersScope === "LAUNCH_SYS" && launchSystemsRevenue !== undefined
            ? "LAUNCH_SYS_REV"
            : totalRevenue !== undefined
              ? "TOTAL_REV"
              : "LAUNCH_SYS_REV";
      if (begBacklog !== undefined && endBacklog !== undefined && newOrders !== undefined && effBlRevRec !== undefined) {
        const expEndBl = begBacklog + newOrders - Math.abs(effBlRevRec) + (backlogFxAdj ?? 0);
        const diff = endBacklog - expEndBl;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endBacklog), Math.abs(expEndBl)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_BACKLOG_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Launch & Contract Backlog Rollforward`,
          detail: ok
            ? `Ending Backlog ${formatSpaceMoney(endBacklog, ccy)} ties to Beg + Orders − Rev Recognized${backlogFxAdj ? " + FX/Adj" : ""} (${formatSpaceMoney(expEndBl, ccy)}).`
            : `Reported Ending Backlog ${formatSpaceMoney(endBacklog, ccy)} differs from rollforward ${formatSpaceMoney(expEndBl, ccy)} (variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expEndBl,
          actualValue: endBacklog,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_BACKLOG", "NEW_ORDERS", effBlRevKey, "BACKLOG_FX_ADJ", "END_BACKLOG"),
        });
      }

      // 10. SPACE_GROSS_MARGIN_PROOF
      if (totalRevenue !== undefined && cogs !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(cogs);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit Cross-Foot (Revenue − COGS)`,
          detail: ok
            ? `Gross Profit ${formatSpaceMoney(grossProfit, ccy)} ties to Revenue − Cost of Sales (${formatSpaceMoney(expGp, ccy)}).`
            : `Reported Gross Profit ${formatSpaceMoney(grossProfit, ccy)} differs from implied ${formatSpaceMoney(expGp, ccy)} (variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COGS", "GROSS_PROFIT"),
        });
      }
      if (grossProfit !== undefined && totalRevenue && totalRevenue > 0 && grossMarginPct !== undefined) {
        const expG = (grossProfit / totalRevenue) * 100;
        const diff = grossMarginPct - expG;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "SPACE_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Margin % Proof`,
          detail: ok
            ? `Gross Margin ${fmtNum(grossMarginPct, 2)}% matches Gross Profit ÷ Revenue (${fmtNum(expG, 2)}%).`
            : `Reported Gross Margin ${fmtNum(grossMarginPct, 2)}% differs from implied ${fmtNum(expG, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expG,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }

      // 11. SPACE_RD_INTENSITY_PROOF
      if (rdExpense !== undefined && totalRevenue && totalRevenue > 0 && rdIntensityPct !== undefined) {
        const expRd = (Math.abs(rdExpense) / totalRevenue) * 100;
        const diff = rdIntensityPct - expRd;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "SPACE_RD_INTENSITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: R&D Intensity % of Revenue Proof`,
          detail: ok
            ? `R&D Intensity ${fmtNum(rdIntensityPct, 2)}% matches R&D ÷ Revenue (${fmtNum(expRd, 2)}%).`
            : `Reported R&D Intensity ${fmtNum(rdIntensityPct, 2)}% differs from implied ${fmtNum(expRd, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expRd,
          actualValue: rdIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("RD_EXPENSE", "TOTAL_REV", "RD_INTENSITY_PCT"),
        });
      }

      // 12. SPACE_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && totalRevenue && totalRevenue > 0 && operatingMarginPct !== undefined) {
        const expOm = (operatingIncome / totalRevenue) * 100;
        const diff = operatingMarginPct - expOm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "SPACE_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating (EBIT) Margin % Proof`,
          detail: ok
            ? `Operating Margin ${fmtNum(operatingMarginPct, 2)}% matches EBIT ÷ Revenue (${fmtNum(expOm, 2)}%).`
            : `Reported Operating Margin ${fmtNum(operatingMarginPct, 2)}% differs from implied ${fmtNum(expOm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOm,
          actualValue: operatingMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OP_INCOME", "TOTAL_REV", "OP_MARGIN_PCT"),
        });
      }
      if (operatingIncome !== undefined && adjEbitda !== undefined && (depreciationAmort !== undefined || ebitdaAdjustments !== undefined)) {
        const expEb = operatingIncome + Math.abs(depreciationAmort ?? 0) + (ebitdaAdjustments ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (EBIT + D&A + Adj)`,
          detail: ok
            ? `Adjusted EBITDA ${formatSpaceMoney(adjEbitda, ccy)} ties to EBIT + D&A${ebitdaAdjustments ? " + Adj" : ""} (${formatSpaceMoney(expEb, ccy)}).`
            : `Reported Adjusted EBITDA ${formatSpaceMoney(adjEbitda, ccy)} differs from bridge ${formatSpaceMoney(expEb, ccy)} (variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expEb,
          actualValue: adjEbitda,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "DA", "EBITDA_ADJ", "ADJ_EBITDA"),
        });
      }
      if (adjEbitda !== undefined && totalRevenue && totalRevenue > 0 && adjEbitdaMarginPct !== undefined) {
        const expEm = (adjEbitda / totalRevenue) * 100;
        const diff = adjEbitdaMarginPct - expEm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "SPACE_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Margin % Proof`,
          detail: ok
            ? `Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% matches Adj. EBITDA ÷ Revenue (${fmtNum(expEm, 2)}%).`
            : `Reported Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% differs from implied ${fmtNum(expEm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEm,
          actualValue: adjEbitdaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_REV", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 13. SPACE_CAPEX_SPLIT_PROOF
      if (totalCapex !== undefined && constellationCapex !== undefined && maintenanceCapex !== undefined) {
        const mixedSign = constellationCapex !== 0 && maintenanceCapex !== 0 && Math.sign(constellationCapex) !== Math.sign(maintenanceCapex);
        const expTot = Math.abs(constellationCapex) + Math.abs(maintenanceCapex);
        const diff = Math.abs(totalCapex) - expTot;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalCapex), expTot));
        const ok = !mixedSign && Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_CAPEX_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: mixedSign ? `${pb.period}: Conflicting Sign Convention in Constellation vs Maintenance CapEx` : `${pb.period}: Constellation + Maintenance CapEx Cross-Foot`,
          detail: mixedSign
            ? `Constellation CapEx (${formatSpaceMoney(constellationCapex, ccy)}) and Maintenance CapEx (${formatSpaceMoney(maintenanceCapex, ccy)}) carry opposite signs.`
            : ok
              ? `Constellation + Maintenance CapEx (${formatSpaceMoney(expTot, ccy)}) ties to Total CapEx (${formatSpaceMoney(Math.abs(totalCapex), ccy)}).`
              : `Total CapEx (${formatSpaceMoney(Math.abs(totalCapex), ccy)}) differs from Constellation + Maintenance (${formatSpaceMoney(expTot, ccy)}, variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expTot,
          actualValue: Math.abs(totalCapex),
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CONST_CAPEX", "MAINT_CAPEX", "TOTAL_CAPEX"),
        });
      }
      if (totalCapex !== undefined && totalRevenue && totalRevenue > 0 && capexIntensityPct !== undefined) {
        const expCi = (Math.abs(totalCapex) / totalRevenue) * 100;
        const diff = capexIntensityPct - expCi;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "SPACE_CAPEX_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: CapEx Intensity % of Revenue Proof`,
          detail: ok
            ? `CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% matches Total CapEx ÷ Revenue (${fmtNum(expCi, 2)}%).`
            : `Reported CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% differs from implied ${fmtNum(expCi, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCi,
          actualValue: capexIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("TOTAL_CAPEX", "TOTAL_REV", "CAPEX_INTENSITY_PCT"),
        });
      }

      // 14. SPACE_FCF_CONV_PROOF
      if (operatingCashFlow !== undefined && totalCapex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(totalCapex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − CapEx) Cross-Foot`,
          detail: ok
            ? `Free Cash Flow ${formatSpaceMoney(freeCashFlow, ccy)} ties to CFO − CapEx (${formatSpaceMoney(expFcf, ccy)}).`
            : `Reported FCF ${formatSpaceMoney(freeCashFlow, ccy)} differs from CFO − CapEx (${formatSpaceMoney(expFcf, ccy)}, variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "TOTAL_CAPEX", "FCF"),
        });
      }
      if (freeCashFlow !== undefined && fcfConversionPct !== undefined && (expFcfEb !== undefined || expFcfNi !== undefined)) {
        const fcfLbl = f.get("FCF_CONV_PCT")?.ref.label ?? "";
        const wantsEb = /\bebitda\b/i.test(fcfLbl);
        const wantsNi = /\b(?:net\s+income|earnings?|\bni\b)\b/i.test(fcfLbl);
        let chosenFcfExp: number | undefined;
        if (wantsEb) {
          if (expFcfEb !== undefined) chosenFcfExp = expFcfEb;
          else warnings.push(`${tbl.sheetName} (${pb.period}): '${fcfLbl}' requires Adj. EBITDA; skipping FCF Conversion check.`);
        } else if (wantsNi) {
          if (expFcfNi !== undefined) chosenFcfExp = expFcfNi;
          else warnings.push(`${tbl.sheetName} (${pb.period}): '${fcfLbl}' requires Adj. Net Income; skipping FCF Conversion check.`);
        } else if (expFcfEb !== undefined && expFcfNi !== undefined) {
          chosenFcfExp = Math.abs(fcfConversionPct - expFcfEb) <= Math.abs(fcfConversionPct - expFcfNi) ? expFcfEb : expFcfNi;
        } else {
          chosenFcfExp = expFcfEb ?? expFcfNi;
        }
        if (chosenFcfExp !== undefined) {
          const basisLbl = chosenFcfExp === expFcfEb ? "Adj. EBITDA" : "Adj. Net Income";
          const diff = fcfConversionPct - chosenFcfExp;
          const ok = Math.abs(diff) <= pctTol();
          pushCheck({
            kind: "SPACE_FCF_CONV_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: FCF Conversion % (FCF ÷ ${basisLbl}) Proof`,
            detail: ok
              ? `FCF Conversion ${fmtNum(fcfConversionPct, 1)}% matches FCF ÷ ${basisLbl} (${fmtNum(chosenFcfExp, 1)}%).`
              : `Reported FCF Conversion ${fmtNum(fcfConversionPct, 1)}% differs from implied ${fmtNum(chosenFcfExp, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
            expectedValue: chosenFcfExp,
            actualValue: fcfConversionPct,
            variance: diff,
            unit: "PCT",
            refs: refsOf("FCF", chosenFcfExp === expFcfEb ? "ADJ_EBITDA" : "ADJ_NI", "FCF_CONV_PCT"),
          });
        }
      }

      // 15. SPACE_NET_DEBT_PROOF & SPACE_LEVERAGE_PROOF
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "SPACE_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot (Total Debt − Cash)`,
          detail: ok
            ? `Net Debt ${formatSpaceMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatSpaceMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatSpaceMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatSpaceMoney(expNd, ccy)}, variance ${formatSpaceMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndEquivalents !== undefined ? totalDebt - cashAndEquivalents : undefined);
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt > 0 && netDebtToEbitda !== undefined && netDebtToEbitda >= 0) {
        pushCheck({
          kind: "SPACE_LEVERAGE_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Positive Net Leverage with Non-Positive Adj. EBITDA`,
          detail: `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× is invalid when Net Debt is positive (${formatSpaceMoney(effNetDebt, ccy)}) and Adj. EBITDA is non-positive.`,
          actualValue: netDebtToEbitda,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 && netDebtToEbitda !== undefined) {
        const expLev = effNetDebt / (adjEbitda * pb.ann);
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "SPACE_LEVERAGE_PROOF",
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
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "CASH", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }

      // ── 5 Independent Subsector-Tiered AMBER Watches ──
      const effLaunchSucc = launchSuccessRatePct ?? expLaunchSucc;
      if (effLaunchSucc !== undefined && effLaunchSucc < 95.0) {
        pushCheck({
          kind: "SPACE_WATCH_LAUNCH_SUCCESS",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Launch Mission Reliability Watch (< 95.0%)`,
          detail: `Launch Success Rate ${fmtNum(effLaunchSucc, 2)}% fell below the 95.0% commercial orbital launch reliability threshold.`,
          expectedValue: 95.0,
          actualValue: effLaunchSucc,
          variance: effLaunchSucc - 95.0,
          unit: "PCT",
          refs: refsOf("LAUNCH_SUCC_PCT", "SUCC_LAUNCHES", "TOTAL_LAUNCHES"),
        });
      }

      const btbDenom =
        ordersScope === "LAUNCH_SYS" && launchSystemsRevenue && launchSystemsRevenue > 0
          ? launchSystemsRevenue
          : totalRevenue && totalRevenue > 0
            ? totalRevenue
            : launchSystemsRevenue && launchSystemsRevenue > 0
              ? launchSystemsRevenue
              : undefined;
      const btbDenomKey: FieldKey =
        ordersScope === "LAUNCH_SYS" && launchSystemsRevenue && launchSystemsRevenue > 0
          ? "LAUNCH_SYS_REV"
          : totalRevenue && totalRevenue > 0
            ? "TOTAL_REV"
            : "LAUNCH_SYS_REV";
      const effBtb = bookToBill ?? (newOrders !== undefined && btbDenom ? newOrders / btbDenom : undefined);
      if (effBtb !== undefined && effBtb < 0.95) {
        pushCheck({
          kind: "SPACE_WATCH_BOOK_TO_BILL",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Book-to-Bill Below Replacement (< 0.95×)`,
          detail: `Book-to-Bill ${fmtNum(effBtb, 2)}× is below 0.95× — space/launch backlog is contracting.`,
          expectedValue: 0.95,
          actualValue: effBtb,
          variance: effBtb - 0.95,
          unit: "RATIO",
          refs: refsOf("BOOK_TO_BILL", "NEW_ORDERS", btbDenomKey),
        });
      }

      const effEbMargin = adjEbitdaMarginPct ?? expEbMargin;
      const ebFloor = tbl.subsector === "SATELLITE_COMMS_CONNECTIVITY" ? 40.0 : 12.0;
      if (effEbMargin !== undefined && effEbMargin < ebFloor) {
        pushCheck({
          kind: "SPACE_WATCH_EBITDA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adj. EBITDA Margin Compression (< ${ebFloor.toFixed(0)}%)`,
          detail: `Adj. EBITDA Margin ${fmtNum(effEbMargin, 1)}% trails the ${ebFloor.toFixed(0)}% ${formatSpaceSubsectorLabel(tbl.subsector)} benchmark.`,
          expectedValue: ebFloor,
          actualValue: effEbMargin,
          variance: effEbMargin - ebFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA_MARGIN_PCT", "ADJ_EBITDA", "TOTAL_REV"),
        });
      }

      const effCapexInt = capexIntensityPct ?? expCapexInt;
      if (effCapexInt !== undefined && effCapexInt > 35.0) {
        pushCheck({
          kind: "SPACE_WATCH_CAPEX_INTENSITY",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Heavy Constellation CapEx Cycle (> 35.0% of Revenue)`,
          detail: `CapEx Intensity ${fmtNum(effCapexInt, 1)}% exceeds the 35.0% sustained space infrastructure capex watch ceiling.`,
          expectedValue: 35.0,
          actualValue: effCapexInt,
          variance: effCapexInt - 35.0,
          unit: "PCT",
          refs: refsOf("CAPEX_INTENSITY_PCT", "TOTAL_CAPEX", "TOTAL_REV"),
        });
      }

      const effLev =
        netDebtToEbitda ??
        (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined);
      const levCeil = tbl.subsector === "SATELLITE_COMMS_CONNECTIVITY" ? 4.0 : 3.0;
      if ((effLev !== undefined && effLev > levCeil) || (adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt !== undefined && effNetDebt > 0)) {
        pushCheck({
          kind: "SPACE_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Leverage (> ${levCeil.toFixed(1)}×)`,
          detail:
            effLev !== undefined
              ? `Net Debt / Adj. EBITDA ${fmtNum(effLev, 2)}× exceeds the ${levCeil.toFixed(1)}× ${formatSpaceSubsectorLabel(tbl.subsector)} credit ceiling.`
              : `Positive Net Debt (${formatSpaceMoney(effNetDebt!, ccy)}) with non-positive Adj. EBITDA.`,
          expectedValue: levCeil,
          actualValue: effLev,
          variance: effLev !== undefined ? effLev - levCeil : undefined,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }

      const sched: SpacePeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        satServiceRevenue,
        launchSystemsRevenue,
        geospatialDataRevenue,
        totalRevenue,
        serviceMixPct: serviceMixPct ?? expSvcMix,
        activeSubscribers,
        arpu,
        arpuIsMonthly,
        begSatellites,
        satellitesDeployed,
        satellitesDeorbited,
        endSatellites,
        transponderFillPct,
        totalLaunches,
        successfulLaunches,
        launchSuccessRatePct: effLaunchSucc,
        avgLaunchPrice,
        fundedBacklog,
        unfundedBacklog,
        begBacklog,
        newOrders,
        backlogRevRecognized,
        backlogFxAdj,
        endBacklog,
        bookToBill: effBtb,
        cogs,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGm,
        rdExpense,
        rdIntensityPct: rdIntensityPct ?? expRdPct,
        operatingIncome,
        operatingMarginPct: operatingMarginPct ?? expOpMargin,
        depreciationAmort,
        ebitdaAdjustments,
        adjEbitda,
        adjEbitdaMarginPct: effEbMargin,
        constellationCapex,
        maintenanceCapex,
        totalCapex,
        capexIntensityPct: effCapexInt,
        operatingCashFlow,
        freeCashFlow,
        adjNetIncome,
        fcfConversionPct: fcfConversionPct ?? expFcfEb ?? expFcfNi,
        totalDebt,
        cashAndEquivalents,
        netDebt: effNetDebt,
        netDebtToEbitda: effLev,
      };
      schedule.push(sched);
      periodSchedulesForTable.push({
        ann: pb.ann,
        seq: pb.seq,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        sched,
        begSatsRef: f.get("BEG_SATS")?.ref,
        endSatsRef: f.get("END_SATS")?.ref,
        begBlRef: f.get("BEG_BACKLOG")?.ref,
        endBlRef: f.get("END_BACKLOG")?.ref,
      });
    }

    // 4 & 9: Strict consecutive series-grouped Carryforwards (FY/Q/H only)
    for (const sk of ["FY", "Q", "H"] as const) {
      const group = periodSchedulesForTable.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        if (prev.sched.endSatellites !== undefined && curr.sched.begSatellites !== undefined) {
          const diff = curr.sched.begSatellites - prev.sched.endSatellites;
          const ok = Math.abs(diff) <= cntTol(Math.max(curr.sched.begSatellites, prev.sched.endSatellites));
          pushCheck({
            kind: "SPACE_CONSTELLATION_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Satellites in Orbit Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Satellites (${fmtNum(curr.sched.begSatellites, 0)}) matches ${prev.sched.period} Ending (${fmtNum(prev.sched.endSatellites, 0)}).`
              : `${curr.sched.period} Beginning Satellites (${fmtNum(curr.sched.begSatellites, 0)}) breaks from ${prev.sched.period} Ending (${fmtNum(prev.sched.endSatellites, 0)}, variance ${fmtNum(diff, 0)}).`,
            expectedValue: prev.sched.endSatellites,
            actualValue: curr.sched.begSatellites,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endSatsRef, curr.begSatsRef].filter((r): r is SpaceAuditRef => Boolean(r)),
          });
        }
        if (prev.sched.endBacklog !== undefined && curr.sched.begBacklog !== undefined) {
          const diff = curr.sched.begBacklog - prev.sched.endBacklog;
          const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(curr.sched.begBacklog), Math.abs(prev.sched.endBacklog)));
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "SPACE_BACKLOG_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Backlog Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Backlog (${formatSpaceMoney(curr.sched.begBacklog, ccy)}) matches ${prev.sched.period} Ending (${formatSpaceMoney(prev.sched.endBacklog, ccy)}).`
              : `${curr.sched.period} Beginning Backlog (${formatSpaceMoney(curr.sched.begBacklog, ccy)}) breaks from ${prev.sched.period} Ending (${formatSpaceMoney(prev.sched.endBacklog, ccy)}, variance ${formatSpaceMoney(diff, ccy)}).`,
            expectedValue: prev.sched.endBacklog,
            actualValue: curr.sched.begBacklog,
            variance: diff,
            unit: "MONEY",
            refs: [prev.endBlRef, curr.begBlRef].filter((r): r is SpaceAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SpaceAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  let primarySheet = latestEntry?.sheetName;
  if (tables.length > 1 && primarySheet) {
    const countPopulated = (sh: string) => {
      let n = 0;
      for (const s of schedule) {
        if (s.sheetName !== sh) continue;
        for (const [k, v] of Object.entries(s)) {
          if (v !== undefined && !["sheetName", "period", "currency", "subsector", "annualizationFactor", "seriesKey", "seqStep", "seq", "isYtdOrPartial", "arpuIsMonthly"].includes(k)) n++;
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
  const latestVal = <K extends keyof SpacePeriodSchedule>(k: K): SpacePeriodSchedule[K] | undefined => {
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
      subsectorLabel: formatSpaceSubsectorLabel(primarySub),
      primaryLatestPeriod: primaryLatest?.period,
      latestTotalRevenue: latestVal("totalRevenue"),
      latestServiceMixPct: latestVal("serviceMixPct"),
      latestActiveSubscribers: latestVal("activeSubscribers"),
      latestEndSatellites: latestVal("endSatellites"),
      latestTotalLaunches: latestVal("totalLaunches"),
      latestLaunchSuccessRatePct: latestVal("launchSuccessRatePct"),
      latestBookToBill: latestVal("bookToBill"),
      latestEndBacklog: latestVal("endBacklog"),
      latestGrossMarginPct: latestVal("grossMarginPct"),
      latestRdIntensityPct: latestVal("rdIntensityPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestCapexIntensityPct: latestVal("capexIntensityPct"),
      latestFreeCashFlow: latestVal("freeCashFlow"),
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

export function renderSpaceSatellitesAuditMarkdown(
  report: SpaceAuditReport,
  meta?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Space, Satellites & Geospatial Infrastructure Audit Memo`,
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
  lines.push(`## Key Space & Satellite Metrics (${ccy})`);
  lines.push(
    `- **Total Revenue:** ${m.latestTotalRevenue !== undefined ? formatSpaceMoney(m.latestTotalRevenue, ccy) : "—"} · **Service Mix:** ${m.latestServiceMixPct !== undefined ? `${m.latestServiceMixPct.toFixed(1)}%` : "—"} · **Gross Margin:** ${m.latestGrossMarginPct !== undefined ? `${m.latestGrossMarginPct.toFixed(1)}%` : "—"} · **R&D Intensity:** ${m.latestRdIntensityPct !== undefined ? `${m.latestRdIntensityPct.toFixed(1)}%` : "—"} · **Adj. EBITDA Margin:** ${m.latestAdjEbitdaMarginPct !== undefined ? `${m.latestAdjEbitdaMarginPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Satellites in Orbit:** ${m.latestEndSatellites !== undefined ? Math.round(m.latestEndSatellites).toLocaleString("en-US") : "—"} · **Active Subscribers:** ${m.latestActiveSubscribers !== undefined ? Math.round(m.latestActiveSubscribers).toLocaleString("en-US") : "—"} · **Launches / Success:** ${m.latestTotalLaunches !== undefined ? Math.round(m.latestTotalLaunches).toLocaleString("en-US") : "—"} / ${m.latestLaunchSuccessRatePct !== undefined ? `${m.latestLaunchSuccessRatePct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Book-to-Bill / Backlog:** ${m.latestBookToBill !== undefined ? `${m.latestBookToBill.toFixed(2)}×` : "—"} / ${m.latestEndBacklog !== undefined ? formatSpaceMoney(m.latestEndBacklog, ccy) : "—"} · **CapEx Intensity:** ${m.latestCapexIntensityPct !== undefined ? `${m.latestCapexIntensityPct.toFixed(1)}%` : "—"} · **Free Cash Flow:** ${m.latestFreeCashFlow !== undefined ? formatSpaceMoney(m.latestFreeCashFlow, ccy) : "—"} · **Net Leverage:** ${m.latestNetDebtToEbitda !== undefined ? `${m.latestNetDebtToEbitda.toFixed(2)}×` : "—"}`,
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

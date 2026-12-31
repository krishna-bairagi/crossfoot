/**
 * Crossfoot v12.0.0 (MEGA MILESTONE — 98-Pillar IC Deal-Room · 1,330 Canonical Functions!)
 * Commercial Engine #98: Institutional Railcar, Intermodal Container Leasing & Marine Port Terminals Infrastructure Audit Engine
 *
 * Covers global institutional railcar lessors/OEMs, marine/intermodal container lessors & port terminal operators:
 *  - Railcar Leasing & Manufacturing: GATX Corporation, Trinity Industries, Greenbrier Companies, FreightCar America, Wabtec, VTG Rail, Ermewa, Touax, UTLX
 *  - Intermodal & Container Leasing: Triton International, Textainer Group, CAI International, Seaco, Beacon Intermodal, Florens Container Leasing, J.B. Hunt Intermodal, Hub Group
 *  - Marine Port & Container Terminals: DP World, PSA International, ICTSI, APM Terminals, Hutchison Port Holdings, COSCO Shipping Ports, China Merchants Port, Adani Ports (APSEZ), Eurogate, HHLA, Port of Tauranga, Westshore Terminals
 *
 * 15 Deterministic Institutional Reconciliation Proofs + 5 Subsector-Tiered AMBER Watches + Formula/Mixed-Currency & Domain Guards:
 *  1. RAIL_REV_MIX_PROOF: Core Lease/Terminal + Maintenance/Mfg/Ancillary + Other = Total Revenue; Core Revenue Mix %
 *  2. RAIL_FLEET_UTIL_PROOF: On-Hire Units ÷ Total Fleet = Fleet Utilization %; On-Hire Units × Monthly Lease Rate × 12 (or Per-Diem × 365) = Lease Revenue
 *  3. RAIL_FLEET_ROLLFORWARD_PROOF: Beginning Fleet + Deliveries/Additions − Disposals/Scrappage = Ending Fleet; Net Fleet Growth %
 *  4. RAIL_FLEET_CARRYFORWARD_PROOF: Series-grouped (FY/Q/H) Consecutive Period Ending Fleet → Next Period Beginning Fleet
 *  5. RAIL_TERMINAL_TEU_PROOF: TEU Throughput × Revenue/TEU = Terminal Revenue; TEU Throughput ÷ Rated Capacity = Terminal Utilization %
 *  6. RAIL_INTERMODAL_LOADS_PROOF: Intermodal Loads × Revenue/Load = Intermodal Revenue
 *  7. RAIL_LPI_RENEWAL_PROOF: Lease Renewal Rate Change % (GATX LPI / Trinity FLRD) = (Renewal Rate − Expiring Rate) ÷ Expiring Rate
 *  8. RAIL_BACKLOG_BOOK_TO_BILL_PROOF: Beg Backlog + New Orders − Deliveries/Mfg Rev = End Backlog; Book-to-Bill = Orders ÷ Deliveries
 *  9. RAIL_MAINT_MARGIN_PROOF: Total Revenue − Direct Fleet/Terminal Operating Expenses = Gross Profit; Gross Margin % & Maintenance Cost Ratio %
 * 10. RAIL_EBITDA_BRIDGE_PROOF: EBIT + D&A + EBITDA Adjustments = Adj. EBITDA; Adj. EBITDA Margin %
 * 11. RAIL_CAPEX_DISPOSITIONS_PROOF: Fleet/Newbuild CapEx + Maint/Terminal CapEx = Gross CapEx; Gross CapEx − Asset Disposition Proceeds = Net CapEx
 * 12. RAIL_FCF_CONV_PROOF: Operating Cash Flow − Total CapEx = Free Cash Flow; FCF Conversion % = FCF ÷ Adj. EBITDA
 * 13. RAIL_FLEET_LTV_PROOF: Fleet LTV % = Total Debt ÷ Fleet Net Book Value (NBV); Recourse/Total Debt-to-Equity Ratio
 * 14. RAIL_NET_DEBT_PROOF: Total Debt − Unrestricted Cash = Net Debt; Net Debt / Annualized Adj. EBITDA
 * 15. RAIL_INTEREST_COVERAGE_PROOF: Adj. EBITDA ÷ Interest Expense = Interest Coverage Ratio
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type RailSubsector =
  | "RAILCAR_LEASING_MFG"
  | "INTERMODAL_CONTAINER_LEASING"
  | "MARINE_PORT_TERMINALS"
  | "GENERAL_RAIL_INTERMODAL_INFRA";

export type RailAuditCheckKind =
  | "RAIL_REV_MIX_PROOF"
  | "RAIL_FLEET_UTIL_PROOF"
  | "RAIL_FLEET_ROLLFORWARD_PROOF"
  | "RAIL_FLEET_CARRYFORWARD_PROOF"
  | "RAIL_TERMINAL_TEU_PROOF"
  | "RAIL_INTERMODAL_LOADS_PROOF"
  | "RAIL_LPI_RENEWAL_PROOF"
  | "RAIL_BACKLOG_BOOK_TO_BILL_PROOF"
  | "RAIL_MAINT_MARGIN_PROOF"
  | "RAIL_EBITDA_BRIDGE_PROOF"
  | "RAIL_CAPEX_DISPOSITIONS_PROOF"
  | "RAIL_FCF_CONV_PROOF"
  | "RAIL_FLEET_LTV_PROOF"
  | "RAIL_NET_DEBT_PROOF"
  | "RAIL_INTEREST_COVERAGE_PROOF"
  | "RAIL_WATCH_UTILIZATION"
  | "RAIL_WATCH_RENEWAL_LPI"
  | "RAIL_WATCH_EBITDA_MARGIN"
  | "RAIL_WATCH_FLEET_LTV"
  | "RAIL_WATCH_LEVERAGE"
  | "RAIL_DOMAIN_PROOF"
  | "RAIL_EVAL_ERROR";

export interface RailAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface RailAuditCheck {
  id: string;
  kind: RailAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "RATE" | "COUNT";
  refs: RailAuditRef[];
}

export interface RailPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: RailSubsector;
  moneyScale: number;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  coreLeaseTerminalRev?: number;
  maintMfgAncillaryRev?: number;
  otherRev?: number;
  totalRevenue?: number;
  coreMixPct?: number;
  begFleetUnits?: number;
  fleetAdded?: number;
  fleetDisposed?: number;
  endFleetUnits?: number;
  netFleetGrowthPct?: number;
  onHireUnits?: number;
  fleetUtilPct?: number;
  avgMonthlyLeaseRate?: number;
  avgPerDiemRate?: number;
  expiringLeaseRate?: number;
  renewalLeaseRate?: number;
  renewalRateChangePct?: number;
  teuThroughput?: number;
  terminalCapacityTeu?: number;
  terminalUtilPct?: number;
  revPerTeu?: number;
  intermodalLoads?: number;
  revPerLoad?: number;
  begBacklog?: number;
  newOrders?: number;
  mfgDeliveriesRev?: number;
  endBacklog?: number;
  bookToBill?: number;
  directFleetTerminalOpex?: number;
  maintExpense?: number;
  maintCostRatioPct?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  operatingIncome?: number;
  depreciationAmort?: number;
  ebitdaAdj?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  fleetNewbuildCapex?: number;
  maintTerminalCapex?: number;
  totalGrossCapex?: number;
  dispositionProceeds?: number;
  netCapex?: number;
  operatingCashFlow?: number;
  freeCashFlow?: number;
  fcfConversionPct?: number;
  fleetNbv?: number;
  fleetLtvPct?: number;
  totalEquity?: number;
  debtToEquity?: number;
  interestExpense?: number;
  interestCoverage?: number;
  totalDebt?: number;
  unrestrictedCash?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface RailAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: RailSubsector;
  subsectorLabel: string;
  primaryLatestPeriod?: string;
  latestTotalRevenue?: number;
  latestCoreMixPct?: number;
  latestEndFleetUnits?: number;
  latestFleetUtilPct?: number;
  latestRenewalRateChangePct?: number;
  latestTeuThroughput?: number;
  latestRevPerTeu?: number;
  latestTerminalUtilPct?: number;
  latestBookToBill?: number;
  latestAdjEbitdaMarginPct?: number;
  latestFcfConversionPct?: number;
  latestFleetLtvPct?: number;
  latestInterestCoverage?: number;
  latestNetDebtToEbitda?: number;
}

export interface RailAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: RailAuditMetrics;
  schedule: RailPeriodSchedule[];
  checks: RailAuditCheck[];
  warnings: string[];
}

export interface RailAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface RailAuditOptions {
  materiality?: number;
  currency?: string;
}

type FieldKey =
  | "CORE_REV"
  | "MAINT_MFG_REV"
  | "OTHER_REV"
  | "TOTAL_REV"
  | "CORE_MIX_PCT"
  | "BEG_FLEET"
  | "FLEET_ADDED"
  | "FLEET_DISPOSED"
  | "END_FLEET"
  | "NET_FLEET_GROWTH_PCT"
  | "ON_HIRE_UNITS"
  | "FLEET_UTIL_PCT"
  | "MONTHLY_LEASE_RATE"
  | "PER_DIEM_RATE"
  | "EXPIRING_RATE"
  | "RENEWAL_RATE"
  | "RENEWAL_CHANGE_PCT"
  | "TEU_THROUGHPUT"
  | "TERMINAL_CAP_TEU"
  | "TERMINAL_UTIL_PCT"
  | "REV_PER_TEU"
  | "INTERMODAL_LOADS"
  | "REV_PER_LOAD"
  | "BEG_BACKLOG"
  | "NEW_ORDERS"
  | "MFG_DELIVERIES_REV"
  | "END_BACKLOG"
  | "BOOK_TO_BILL"
  | "DIRECT_OPEX"
  | "MAINT_EXP"
  | "MAINT_RATIO_PCT"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "OP_INCOME"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "FLEET_CAPEX"
  | "MAINT_CAPEX"
  | "TOTAL_CAPEX"
  | "DISP_PROCEEDS"
  | "NET_CAPEX"
  | "CFO"
  | "FCF"
  | "FCF_CONV_PCT"
  | "FLEET_NBV"
  | "FLEET_LTV_PCT"
  | "TOTAL_EQUITY"
  | "DEBT_TO_EQUITY"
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
  hasInlineMult: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex: number;
  rawText: string;
  ref: RailAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: RailAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: RailSubsector;
  rowPctUsesPoints: Map<number, boolean>;
  rowDecimalPctMap: Map<number, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: RailAuditRef }>;
  }>;
}

const COUNT_KEYS = new Set<FieldKey>([
  "BEG_FLEET",
  "FLEET_ADDED",
  "FLEET_DISPOSED",
  "END_FLEET",
  "ON_HIRE_UNITS",
  "TEU_THROUGHPUT",
  "TERMINAL_CAP_TEU",
  "INTERMODAL_LOADS",
]);

const UNIT_RATE_KEYS = new Set<FieldKey>([
  "MONTHLY_LEASE_RATE",
  "PER_DIEM_RATE",
  "EXPIRING_RATE",
  "RENEWAL_RATE",
  "REV_PER_TEU",
  "REV_PER_LOAD",
]);

const PCT_KEYS = new Set<FieldKey>([
  "CORE_MIX_PCT",
  "NET_FLEET_GROWTH_PCT",
  "FLEET_UTIL_PCT",
  "RENEWAL_CHANGE_PCT",
  "TERMINAL_UTIL_PCT",
  "MAINT_RATIO_PCT",
  "GROSS_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "FCF_CONV_PCT",
  "FLEET_LTV_PCT",
]);

const RATIO_KEYS = new Set<FieldKey>(["BOOK_TO_BILL", "DEBT_TO_EQUITY", "INT_COV", "NET_DEBT_EBITDA"]);

const NON_MONEY_KEYS = new Set<FieldKey>([...COUNT_KEYS, ...UNIT_RATE_KEYS, ...PCT_KEYS, ...RATIO_KEYS]);

export function formatRailSubsectorLabel(sub: RailSubsector): string {
  switch (sub) {
    case "RAILCAR_LEASING_MFG":
      return "Railcar Leasing & OEM";
    case "INTERMODAL_CONTAINER_LEASING":
      return "Intermodal & Container Leasing";
    case "MARINE_PORT_TERMINALS":
      return "Marine Port & Container Terminals";
    default:
      return "Railcar, Intermodal & Terminals";
  }
}

export function formatRailCurrencySymbol(ccy: string): string {
  const c = (ccy || "USD").toUpperCase();
  if (c === "USD") return "$";
  if (c === "EUR") return "€";
  if (c === "GBP") return "£";
  if (c === "JPY") return "¥";
  if (c === "CAD") return "C$";
  if (c === "CHF") return "CHF ";
  if (c === "AUD") return "A$";
  if (c === "NZD") return "NZ$";
  if (c === "MXN") return "MX$";
  if (c === "BRL") return "R$";
  if (c === "INR") return "₹";
  if (c === "SGD") return "S$";
  if (c === "HKD") return "HK$";
  return `${c} `;
}

export function formatRailMoney(val: number, ccy = "USD"): string {
  const sym = formatRailCurrencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtNum(v: number, digits = 2): string {
  return Number.isFinite(v)
    ? v.toLocaleString("en-US", { minimumFractionDigits: digits, maximumFractionDigits: digits })
    : "—";
}

function stripPeerBenchmarkText(s: string): string {
  return s
    .replace(/\b(?:vs\.?|versus|peers?:|benchmark(?:ed|s)?\s+(?:against|to)|compared\s+(?:with|to)|ex(?:cluding)?\.?)\s+[^)\n;]*/gi, " ")
    .replace(/\(\s*(?:vs\.?|versus|peers?|benchmark)[^)]*\)/gi, " ");
}

function detectCurrencyFromText(text: string): string | undefined {
  const s = stripPeerBenchmarkText(text);
  const parenClauses = [...s.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const cl of parenClauses) {
    if (/\bus\$|\busd\b/i.test(cl)) return "USD";
    if (/\bc\$|\bcad\b/i.test(cl)) return "CAD";
    if (/\ba\$|\baud\b/i.test(cl)) return "AUD";
    if (/\bnz\$|\bnzd\b/i.test(cl)) return "NZD";
    if (/\bmx\$|\bmxn\b/i.test(cl)) return "MXN";
    if (/\br\$|\bbrl\b/i.test(cl)) return "BRL";
    if (/\bs\$|\bsgd\b/i.test(cl)) return "SGD";
    if (/\bhk\$|\bhkd\b/i.test(cl)) return "HKD";
    if (/\beur\b|€/i.test(cl)) return "EUR";
    if (/\bgbp\b|£/i.test(cl)) return "GBP";
    if (/\bchf\b/i.test(cl)) return "CHF";
    if (/\binr\b|₹/i.test(cl)) return "INR";
    if (/\bjpy\b|¥/i.test(cl)) return "JPY";
    if (/\$/.test(cl)) return "USD";
  }
  if (/\bus\$|\busd\b/i.test(s)) return "USD";
  if (/\bc\$|\bcad\b/i.test(s)) return "CAD";
  if (/\ba\$|\baud\b/i.test(s)) return "AUD";
  if (/\bnz\$|\bnzd\b/i.test(s)) return "NZD";
  if (/\bmx\$|\bmxn\b/i.test(s)) return "MXN";
  if (/\br\$|\bbrl\b/i.test(s)) return "BRL";
  if (/\bs\$|\bsgd\b/i.test(s)) return "SGD";
  if (/\bhk\$|\bhkd\b/i.test(s)) return "HKD";
  if (/\beur\b|€/i.test(s)) return "EUR";
  if (/\bgbp\b|£/i.test(s)) return "GBP";
  if (/\bchf\b/i.test(s)) return "CHF";
  if (/\binr\b|₹/i.test(s)) return "INR";
  if (/\bjpy\b|¥/i.test(s)) return "JPY";
  if (/(?:^|[\s(])\$(?=\s*(?:in\b|millions?|billions?|thousands?|mm\b|mn\b|bn\b|m\b|b\b|k\b|\d|\/|\)))/i.test(s)) return "USD";
  return undefined;
}

function detectCurrencyFromNumFmt(fmt?: string): string | undefined {
  if (!fmt) return undefined;
  const f = fmt.replace(/"[^"]*"/g, "");
  // RT110-07: Match multi-char $-prefixed currencies BEFORE bare $ -> USD!
  if (/\[\$€|\u20AC/.test(f)) return "EUR";
  if (/\[\$£|\u00A3/.test(f)) return "GBP";
  if (/\[\$¥|\u00A5/.test(f)) return "JPY";
  if (/\[\$₹|\u20B9/.test(f)) return "INR";
  if (/\[\$HK\$|\[\$HKD/i.test(f)) return "HKD";
  if (/\[\$NZ\$|\[\$NZD/i.test(f)) return "NZD";
  if (/\[\$MX\$|\[\$MXN/i.test(f)) return "MXN";
  if (/\[\$R\$|\[\$BRL/i.test(f)) return "BRL";
  if (/\[\$A\$|\[\$AUD/i.test(f)) return "AUD";
  if (/\[\$C\$|\[\$CAD/i.test(f)) return "CAD";
  if (/\[\$CHF/i.test(f)) return "CHF";
  if (/\[\$S\$|\[\$SGD/i.test(f)) return "SGD";
  if (/\[\$\$|\$/.test(f)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const s = stripPeerBenchmarkText(text);
  const parenClauses = [...s.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const rawCl of parenClauses) {
    for (const part of rawCl.split(/[;,]/)) {
      const cl = part.trim();
      if (/\b(?:per\s+(?:unit|car|railcar|teu|ceu|load|day|month)|except\s+per)\b/i.test(cl)) continue;
      if (/\b(?:billions?|bn)\b|(?:us\$|c\$|a\$|s\$|hk\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)\s*b\b/i.test(cl)) return 1e9;
      if (/\b(?:millions?|mm|mn)\b|(?:us\$|c\$|a\$|s\$|hk\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)\s*m\b/i.test(cl)) return 1e6;
      if (/\b(?:thousands?|'000s?|000s)\b|(?:us\$|c\$|a\$|s\$|hk\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)\s*k\b/i.test(cl)) return 1e3;
    }
  }
  if (/\bin\s+(?:us\$|c\$|a\$|s\$|hk\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)?\s*(?:billions?|bn)\b/i.test(s)) return 1e9;
  if (/\bin\s+(?:us\$|c\$|a\$|s\$|hk\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)?\s*(?:millions?|mm|mn)\b/i.test(s)) return 1e6;
  if (/\bin\s+(?:us\$|c\$|a\$|s\$|hk\$|eur|gbp|usd|cad|chf|inr|jpy|\$|€|£|¥|₹)?\s*(?:thousands?|'000s?|000s)\b/i.test(s)) return 1e3;
  return undefined;
}

function detectCountScaleFromText(text: string): number | undefined {
  const s = stripPeerBenchmarkText(text);
  const parenClauses = [...s.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const rawCl of parenClauses) {
    for (const part of rawCl.split(/[;,]/)) {
      const cl = part.trim();
      if (/\b(?:billions?|bn)\b/i.test(cl)) return 1e9;
      if (/\b(?:millions?|mm|mn|m\s*(?:teus?|ceus?|units?|loads?|cars?))\b/i.test(cl)) return 1e6;
      if (/\b(?:thousands?|'000s?|000s|k\s*(?:teus?|ceus?|units?|loads?|cars?))\b/i.test(cl)) return 1e3;
    }
  }
  if (/\b(?:in\s+)?(?:millions?|mm|mn)\s*(?:of\s+)?(?:teus?|ceus?|units?|loads?|railcars?|containers?)\b/i.test(s)) return 1e6;
  if (/\b(?:in\s+)?(?:thousands?|000s?)\s*(?:of\s+)?(?:teus?|ceus?|units?|loads?|railcars?|containers?)\b/i.test(s)) return 1e3;
  return undefined;
}

function detectRowScaleOverride(
  label: string,
  key: FieldKey,
  currentSectionScale: number,
  currentCountScale: number,
): number | undefined {
  if (PCT_KEYS.has(key) || RATIO_KEYS.has(key)) return 1;
  if (UNIT_RATE_KEYS.has(key)) return 1;
  if (COUNT_KEYS.has(key)) {
    const rowCnt = detectCountScaleFromText(label);
    if (rowCnt !== undefined) return rowCnt;
    return currentCountScale !== 1 ? currentCountScale : undefined;
  }
  const rowMoney = detectMoneyScaleFromText(label);
  if (rowMoney !== undefined) return rowMoney;
  return currentSectionScale !== 1 ? currentSectionScale : undefined;
}

function isErrorToken(raw: string): boolean {
  const t = raw.trim().toUpperCase();
  return /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)$/.test(t);
}

function parseNumericToken(
  raw: string,
  isEuLocale: boolean,
): { value: number; fromPctString: boolean; hasInlineMult: boolean; ccy?: string } | null {
  let s = raw.trim();
  if (!s || /^[-–—]+$/.test(s) || /^n\/?a$/i.test(s) || isErrorToken(s)) return null;
  let neg = false;
  if (/^\(.*\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  let ccy: string | undefined;
  if (/^US\$/i.test(s)) { ccy = "USD"; s = s.slice(3).trim(); }
  else if (/^C\$/i.test(s)) { ccy = "CAD"; s = s.slice(2).trim(); }
  else if (/^A\$/i.test(s)) { ccy = "AUD"; s = s.slice(2).trim(); }
  else if (/^NZ\$/i.test(s)) { ccy = "NZD"; s = s.slice(3).trim(); }
  else if (/^MX\$/i.test(s)) { ccy = "MXN"; s = s.slice(3).trim(); }
  else if (/^R\$/i.test(s)) { ccy = "BRL"; s = s.slice(2).trim(); }
  else if (/^S\$/i.test(s)) { ccy = "SGD"; s = s.slice(2).trim(); }
  else if (/^HK\$/i.test(s)) { ccy = "HKD"; s = s.slice(3).trim(); }
  else if (s.startsWith("$")) { ccy = "USD"; s = s.slice(1).trim(); }
  else if (s.startsWith("€")) { ccy = "EUR"; s = s.slice(1).trim(); }
  else if (s.startsWith("£")) { ccy = "GBP"; s = s.slice(1).trim(); }
  else if (s.startsWith("¥")) { ccy = "JPY"; s = s.slice(1).trim(); }
  else if (s.startsWith("₹")) { ccy = "INR"; s = s.slice(1).trim(); }
  else if (/^(?:USD|EUR|GBP|CAD|CHF|JPY|AUD|NZD|MXN|BRL|INR|SGD|HKD)\s+/i.test(s)) {
    ccy = s.slice(0, 3).toUpperCase();
    s = s.slice(3).trim();
  }
  if (s.startsWith("-")) { neg = !neg; s = s.slice(1).trim(); }
  else if (s.startsWith("+")) { s = s.slice(1).trim(); }

  let fromPctString = false;
  let hasInlineMult = false;
  let mult = 1;
  if (s.endsWith("%")) {
    fromPctString = true;
    s = s.slice(0, -1).trim();
  } else if (/[x×]$/i.test(s)) {
    s = s.slice(0, -1).trim();
  } else if (/(?:bn|b)$/i.test(s) && /\d/.test(s)) {
    mult = 1e9;
    hasInlineMult = true;
    s = s.replace(/(?:bn|b)$/i, "").trim();
  } else if (/(?:mm|mn|m)$/i.test(s) && /\d/.test(s)) {
    mult = 1e6;
    hasInlineMult = true;
    s = s.replace(/(?:mm|mn|m)$/i, "").trim();
  } else if (/k$/i.test(s) && /\d/.test(s)) {
    mult = 1e3;
    hasInlineMult = true;
    s = s.replace(/k$/i, "").trim();
  }

  s = s.replace(/\s+/g, "");
  if (!s) return null;
  if (isEuLocale) {
    if (/^\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(s)) s = s.replace(/\./g, "").replace(",", ".");
    else if (/^\d+,\d+$/.test(s)) s = s.replace(",", ".");
    else s = s.replace(/,/g, "");
  } else {
    if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) s = s.replace(/,/g, "");
    else if (/^\d+,\d{1,2}$/.test(s)) s = s.replace(",", ".");
    else s = s.replace(/,/g, "");
  }
  if (!/^\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) return null;
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const val = (neg ? -num : num) * mult;
  return { value: val, fromPctString, hasInlineMult, ccy };
}

function detectPeriodLabel(raw: string): {
  label: string;
  ann: number;
  seq: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  isYtdOrPartial: boolean;
} | null {
  const s = raw.trim();
  if (!s || s.length > 48) return null;
  const qm =
    s.match(/^(?:Q([1-4])\s*['’]?(?:FY\s*)?(20\d{2}|\d{2})|(?:FY\s*)?(20\d{2})\s*Q([1-4]))(?:\s*[AEPE])?$/i) ??
    s.match(/^([1-4])Q\s*['’]?(20\d{2}|\d{2})(?:\s*[AEPE])?$/i);
  if (qm) {
    const q = Number(qm[1] ?? qm[4]);
    let yr = Number(qm[2] ?? qm[3]);
    if (yr < 100) yr += 2000;
    return { label: `Q${q} ${yr}`, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: false };
  }
  const hm = s.match(/^(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(20\d{2}|\d{2})$/i) ?? s.match(/^(?:FY\s*)?(20\d{2})\s*H([12])$/i);
  if (hm) {
    const h = Number(hm[1] ?? hm[2]);
    let yr = Number(hm[3] ?? hm[1]);
    if (hm.length === 3 && Number(hm[1]) > 100) { yr = Number(hm[1]); }
    if (yr < 100) yr += 2000;
    const half = h === 1 || h === 2 ? h : Number(hm[2]);
    return { label: `H${half} ${yr}`, ann: 2, seq: yr * 100 + half * 25, seriesKey: "H", seqStep: yr * 2 + (half - 1), isYtdOrPartial: false };
  }
  const mm = s.match(/^(\d{1,2})M\s*['’]?(20\d{2}|\d{2})$/i);
  if (mm) {
    const m = Number(mm[1]);
    let yr = Number(mm[2]);
    if (yr < 100) yr += 2000;
    if (m >= 1 && m <= 12) {
      return { label: `${m}M ${yr}`, ann: 12 / m, seq: yr * 100 + m * 3, seriesKey: m === 12 ? "FY" : "YTD", seqStep: yr, isYtdOrPartial: m < 12 };
    }
  }
  const ytdm = s.match(/^YTD\s*['’]?(20\d{2}|\d{2})$/i);
  if (ytdm) {
    let yr = Number(ytdm[1]);
    if (yr < 100) yr += 2000;
    return { label: `YTD ${yr}`, ann: 0, seq: yr * 100 + 45, seriesKey: "YTD", seqStep: yr, isYtdOrPartial: true };
  }
  const ltmm = s.match(/^(?:LTM|TTM)(?:\s*['’]?(20\d{2}|\d{2}))?$/i);
  if (ltmm) {
    let yr = ltmm[1] ? Number(ltmm[1]) : 2026;
    if (yr < 100) yr += 2000;
    return { label: ltmm[1] ? `LTM ${yr}` : "LTM", ann: 1, seq: yr * 100 + 60, seriesKey: "LTM", seqStep: yr, isYtdOrPartial: false };
  }
  // RT110-11: Support 2-digit years when prefixed with FY/CY (e.g., FY25, FY25A, FY'25, CY25) as well as 4-digit years!
  const fym =
    s.match(/^(?:FY|CY)\s*['’]?(20\d{2}|\d{2})(?:\s*[AEPE])?$/i) ??
    s.match(/^(?:Year\s+Ended\s+(?:Dec(?:ember)?\.?\s+31,?\s+)?)?(20\d{2})(?:\s*[AEPE])?$/i);
  if (fym) {
    let yr = Number(fym[1]);
    if (yr < 100) yr += 2000;
    return { label: `FY ${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  return null;
}

interface RowClass {
  key: FieldKey;
  priority: number;
  additive?: boolean;
  isStrongSignal?: boolean;
  isRailSpecific?: boolean;
  negateIfPositive?: boolean;
}

function classifyRailRow(label: string): RowClass | null {
  const low = label.toLowerCase().trim();
  if (!low) return null;

  const hasMoneyUnitTag =
    /\(\s*(?:in\s+)?(?:us\$|c\$|a\$|s\$|hk\$|cad|chf|eur|gbp|usd|inr|jpy|\$|€|£|¥|₹)(?:\s*(?:in\s+)?(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\s*\)|\bin\s+(?:us\$|c\$|a\$|s\$|hk\$|cad|chf|eur|gbp|usd|inr|jpy|\$|€|£|¥|₹)(?:\s*(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\b|\b(?:dollars?|usd|eur|gbp|cad|chf|inr|jpy|amount|value)\b/i.test(
      low,
    );

  // 1. Marine Port & Container Terminals: TEU Throughput, Terminal Capacity, Terminal Utilization %, Revenue per TEU
  if (/\b(?:revenue|yield|tariff)\s+per\s+(?:teu|ceu|container\s+move)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "REV_PER_TEU", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:terminal|port|berth|container\s+terminal)\s+utilization(?:\s+rate|\s*%)?\b/i.test(low) && !/\b(?:change|yoy|bps|cost|expense)\b/i.test(low)) {
    return { key: "TERMINAL_UTIL_PCT", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:rated\s+)?(?:terminal|port|berth)\s+capacity(?:\s*\(?teus?\)?)?\b|\bcapacity\s*\(?teus?\)?\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:utilization|change|growth|yoy)\b/i.test(low)) {
    return { key: "TERMINAL_CAP_TEU", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:(?:container|terminal|port|gross|consolidated)\s+)?(?:teu\s+(?:throughput|volume|handled)|throughput\s*\(?teus?\)?|teus?\s+handled|container\s+throughput)\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:capacity|per\s+teu|utilization|change|growth|yoy)\b/i.test(low)) {
    return { key: "TEU_THROUGHPUT", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }

  // 2. Intermodal Loads & Revenue per Load
  if (/\b(?:revenue|rate)\s+per\s+(?:intermodal\s+)?load\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "REV_PER_LOAD", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:intermodal\s+(?:loads?|volume|shipments?)|container\s+loads?)\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:revenue|per\s+load|change|growth|yoy)\b/i.test(low)) {
    return { key: "INTERMODAL_LOADS", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }

  // 3. Lease Renewal Rate Change % (GATX LPI / Trinity FLRD), Renewal Rate, Expiring Rate, Monthly Lease Rate, Per-Diem Rate
  if (/\b(?:lease\s+(?:price\s+index|renewal\s+rate\s+change)|gatx\s+lpi|\blpi\b|\bflrd\b|future\s+lease\s+rate\s+differential|renewal\s+rate\s+(?:change|spread|increase))\b/i.test(low) && !/\b(?:bps)\b/i.test(low)) {
    return { key: "RENEWAL_CHANGE_PCT", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:renewal|new\s+lease)\s+(?:monthly\s+|daily\s+)?(?:lease\s+)?rate\b/i.test(low) && !/%|\b(?:change|growth|yoy|differential|index|spread)\b/i.test(low)) {
    return { key: "RENEWAL_RATE", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:expiring|prior|old)\s+(?:monthly\s+|daily\s+)?(?:lease\s+)?rate\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "EXPIRING_RATE", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:(?:avg\.?|average)\s+)?(?:daily\s+)?per-?diem(?:\s+lease)?\s+rate\b|\baverage\s+daily\s+lease\s+rate\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "PER_DIEM_RATE", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:(?:avg\.?|average)\s+)?(?:monthly\s+)?(?:railcar|container|fleet)?\s*lease\s+rate(?:\s+per\s+(?:car|unit|month))?\b/i.test(low) && !/%|\b(?:change|growth|yoy|per-?diem|daily|expiring|renewal|differential|index)\b/i.test(low)) {
    return { key: "MONTHLY_LEASE_RATE", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }

  // 4. Fleet Utilization %, On-Hire Units & Fleet Rollforward (Railcars / CEU Containers)
  // RT110-06 & RT110-08: Require railcar/container/rail/intermodal/ceu context for isRailSpecific; exclude "Net Fleet Additions" from gross FLEET_ADDED!
  if (/\b(?:(?:railcar|container|box|fleet|equipment|north\s+american\s+rail)\s+)?utilization(?:\s+rate|\s*%)?\b/i.test(low) && !/\b(?:terminal|port|berth|change|yoy|bps|cost|expense)\b/i.test(low)) {
    return { key: "FLEET_UTIL_PCT", priority: 5, isStrongSignal: true, isRailSpecific: /\b(?:railcar|container|rail|intermodal|ceu)\b/i.test(low) };
  }
  if (/\b(?:on-?hire|active\s+leased|utilized|leased)\s+(?:fleet|railcars?|cars?|containers?|ceus?|units?)\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:rate|revenue|utilization|change|growth|yoy)\b/i.test(low)) {
    return { key: "ON_HIRE_UNITS", priority: 5, isStrongSignal: true, isRailSpecific: /\b(?:railcar|container|ceu|on-?hire)\b/i.test(low) };
  }
  if (/\b(?:net\s+fleet\s+growth|fleet\s+unit\s+growth)\b/i.test(low) && !/\b(?:change|bps)\b/i.test(low)) {
    return { key: "NET_FLEET_GROWTH_PCT", priority: 5, isStrongSignal: true, isRailSpecific: /\b(?:railcar|container|ceu)\b/i.test(low) };
  }
  if (
    (/\b(?:(?:railcar|container|owned|leased|total)\s+fleet(?:\s+(?:units?|size|ceus?|cars?))?|railcars?\s+in\s+fleet|fleet\s+ceus?)\b/i.test(low) ||
      /\b(?:fleet|railcar|container)\s+(?:additions?|deliveries|acquisitions?|disposals?|scrappage|retirements?|sales|units?\s+(?:added|disposed|retired|scrapped))\b/i.test(low) ||
      /\b(?:beginning|opening|ending|closing|gross\s+(?:fleet\s+)?additions?|deliveries|disposals?|scrappage|retirements?)\s+(?:fleet|railcars?|containers?|ceus?|units?)\b/i.test(low)) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:revenue|sales?\s+proceeds|proceeds|capex|nbv|net\s+book\s+value|ltv|utilization|rate|growth|change|yoy|cost|expense|backlog|orders?|value|on-?hire|net\s+(?:fleet\s+|railcar\s+|container\s+)?additions?)\b/i.test(low)
  ) {
    const isRailFleetSpec = /\b(?:railcar|container|ceu|tank\s+car)\b/i.test(low);
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_FLEET", priority: 5, isStrongSignal: true, isRailSpecific: isRailFleetSpec };
    if (/\b(?:added|additions?|deliveries|acquisitions?|newbuilds?|purchased)\b/i.test(low)) {
      return { key: "FLEET_ADDED", priority: /\bgross\b/i.test(low) ? 5 : 4, isStrongSignal: true, isRailSpecific: isRailFleetSpec };
    }
    if (/\b(?:disposed|disposals?|scrapped|scrappage|retired|retirements?|sold|exits?)\b/i.test(low)) return { key: "FLEET_DISPOSED", priority: 5, isStrongSignal: true, isRailSpecific: isRailFleetSpec };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_FLEET", priority: 5, isStrongSignal: true, isRailSpecific: isRailFleetSpec };
    return { key: "END_FLEET", priority: 4, isStrongSignal: true, isRailSpecific: isRailFleetSpec };
  }

  // 5. Manufacturing / Railcar OEM Backlog & Book-to-Bill (RT110-02: reject unit-count backlog lines unless explicit money tag!)
  const isUnitCountBacklog = /\b(?:units?|cars?|railcars?|containers?|qty|quantity|count)\b/i.test(low.replace(/\brailcar\s+(?:backlog|orders?|deliveries)\b/gi, "backlog")) && !hasMoneyUnitTag && !/\b(?:value|dollars?|\$)\b/i.test(low);
  if (/\bbook-?to-?bill(?:\s+ratio)?\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "BOOK_TO_BILL", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:backlog\s+deliveries|railcar\s+deliveries\s+value|deliveries\s*\(?\$|manufacturing\s+deliveries(?:\s+revenue)?)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "MFG_DELIVERIES_REV", priority: 5, isStrongSignal: true };
  }
  if (!isUnitCountBacklog && /\b(?:beginning|opening|beg\.?)\s+(?:railcar\s+|manufacturing\s+)?backlog\b/i.test(low) && !/%/.test(low)) {
    return { key: "BEG_BACKLOG", priority: 5, isStrongSignal: true };
  }
  if (!isUnitCountBacklog && (/\bbacklog\s+(?:value|dollars?|\$)\b/i.test(low) || /\b(?:ending|closing|end\.?|total)?\s*(?:railcar\s+|manufacturing\s+)?backlog\b/i.test(low)) && !/%|\b(?:beginning|opening|beg\.?|deliveries|change|growth|yoy|ratio)\b/i.test(low)) {
    return { key: "END_BACKLOG", priority: /\b(?:ending|closing|total|value|dollars?|\$)\b/i.test(low) ? 5 : 4, isStrongSignal: true };
  }
  if (!isUnitCountBacklog && /\b(?:new\s+(?:railcar\s+)?orders?|railcar\s+orders?\s+received|order\s+intake)\b/i.test(low) && !/%|\b(?:backlog|change|growth|yoy)\b/i.test(low)) {
    return { key: "NEW_ORDERS", priority: 5, isStrongSignal: true };
  }

  // 6. Revenue Mix, Core Mix %, Direct OpEx, Maintenance Cost Ratio (RT110-10: real-world 10-K/20-F labels)
  if (/\b(?:lease|leasing|terminal|port|intermodal|core)\s+(?:revenue\s+)?(?:%|\b(?:mix|share)\b)/i.test(low) && !/\b(?:change|growth|yoy|bps|margin)\b/i.test(low)) {
    return { key: "CORE_MIX_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:fleet\s+|railcar\s+)?maintenance\s+(?:cost\s+ratio|%\s+of\s+(?:lease\s+|total\s+)?rev|expense\s*%)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "MAINT_RATIO_PCT", priority: 5, isStrongSignal: true, isRailSpecific: /\b(?:railcar|fleet)\b/i.test(low) };
  }
  if (/\b(?:fleet\s+|railcar\s+|container\s+|equipment\s+)?maintenance\s+(?:expense|costs?)\b/i.test(low) && !/%|\b(?:ratio|capex|capital|change|growth|yoy)\b/i.test(low)) {
    return { key: "MAINT_EXP", priority: 5, isStrongSignal: true, isRailSpecific: /\b(?:railcar|container)\b/i.test(low) };
  }
  if (/\b(?:direct\s+(?:fleet|terminal|port|operating)\s+(?:expenses?|costs?)|terminal\s+operating\s+expenses?|(?:rail|railcar)\s+operating\s+expenses?|cost\s+of\s+(?:revenues?|sales|leasing|operations)|\bcogs\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    const isParentOpex = /\b(?:total\s+|direct\s+|terminal\s+operating|(?:rail|railcar)\s+operating|cost\s+of\s+(?:revenues?|sales)|\bcogs\b)\b/i.test(low);
    return { key: "DIRECT_OPEX", priority: isParentOpex ? 5 : 4, additive: !isParentOpex };
  }

  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|per\s+(?:teu|ceu|load|car|unit)|rate|yield|cost\s+of|backlog|orders?)\b/i;
  if (
    (/\b(?:total\s+(?:net\s+|operating\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|net\s+revenues?)\b/i.test(low) ||
      /^\s*(?:revenues?|net\s+revenues?)\s*(?:\([^)]*\))?$/i.test(low)) &&
    !revExcl.test(low) &&
    !/\b(?:lease|leasing|terminal|port|intermodal|maintenance|manufacturing|ancillary|marine)\b/i.test(low)
  ) {
    return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  const matchesCore = /\b(?:(?:railcar|container|equipment|operating)?\s*(?:lease|leasing)\s+(?:revenues?|income)|(?:port|marine|container)?\s*terminal\s+(?:revenues?|fees?)|intermodal\s+(?:revenues?|sales)|stevedoring\s+revenues?)\b/i.test(low);
  const matchesMaintMfg = /\b(?:maintenance\s+(?:(?:and|&)\s+repair\s+|services?\s+)?revenues?|manufacturing\s+(?:revenues?|sales)|railcar\s+(?:sales|manufacturing)|ancillary\s+(?:terminal\s+|marine\s+|port\s+)?revenues?|marine\s+(?:services|operating)\s+revenues?|repair\s+services\s+revenues?)\b/i.test(low);
  const matchesOther = /\b(?:other\s+(?:rail|terminal|port|leasing|operating)?\s*(?:revenues?|income|sales)|remarketing\s+(?:fees?|revenues?)|management\s+fees?)\b/i.test(low);
  const hitCnt = (matchesCore ? 1 : 0) + (matchesMaintMfg ? 1 : 0) + (matchesOther ? 1 : 0);
  if (hitCnt === 1 && /\b(?:revenues?|sales|income|fees?)\b/i.test(low) && !revExcl.test(low)) {
    const isRailRev = /\b(?:railcar|container|terminal|stevedoring|intermodal|marine)\b/i.test(low);
    const isStandaloneCore =
      isTotalSub ||
      /^\s*(?:(?:railcar|container)?\s*lease\s+revenues?|terminal\s+revenues?|intermodal\s+revenues?)\s*(?:\([^)]*\))?$/i.test(low);
    if (matchesCore) return { key: "CORE_REV", priority: isStandaloneCore ? 5 : 4, additive: !isStandaloneCore, isStrongSignal: isRailRev || /\bleas(?:e|ing)\b/i.test(low), isRailSpecific: isRailRev };
    if (matchesMaintMfg) return { key: "MAINT_MFG_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: isRailRev };
    if (matchesOther) return { key: "OTHER_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub };
  }

  // 7. Profitability, CapEx & Dispositions, FCF, Fleet NBV / LTV, Leverage & Interest Coverage
  if (/\b(?:gross\s+profit|net\s+lease\s+margin|terminal\s+gross\s+profit)\b/i.test(low) && !/%|\b(?:margin\s*%|ratio|change|growth|yoy)\b/i.test(low) && (!/\bmargin\b/i.test(low) || hasMoneyUnitTag)) {
    return { key: "GROSS_PROFIT", priority: 4 };
  }
  if (/\b(?:gross\s+(?:profit\s+)?margin|net\s+lease\s+margin\s*%)\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "GROSS_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 5 };
  }
  // RT110-09: Summary "EBITDA Adjustments" (even without "Total") is non-additive priority 5 so it never double-counts component adjustment lines!
  if (/\b(?:pre-?opening\s*(?:&|and)\s*other|ebitda\s+adj(?:ustments?)?|stock-?based\s+comp(?:ensation)?\s*(?:&|and)\s*other|gain\s+on\s+(?:asset\s+)?dispositions?\s+adj)\b/i.test(low) && !/%/.test(low)) {
    const isTotalAdj = /\b(?:total\s+|ebitda\s+adj(?:ustments?)?)\b/i.test(low);
    return { key: "EBITDA_ADJ", priority: isTotalAdj ? 5 : 4, additive: !isTotalAdj };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\/|\b(?:ev|multiple|margin|ratio|debt|leverage|coverage|conversion|adjustments?|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:operating\s+(?:income|profit|earnings?)|\bebit\b)\b/i.test(low) && !/%|\/|\b(?:ev|multiple|ebitda|margin|cash\s+flow|cfo|expenses?|change|growth|yoy)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:depreciation(?:\s*(?:&|and)\s*amort(?:ization|\.)?)?|amortization(?:\s+of\s+intangibles?)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy|accumulated)\b/i.test(low)) {
    const isCombinedDa = /\b(?:total|d\s*&\s*a)\b/i.test(low) || (/\bdepreciation\b/i.test(low) && /\bamort/i.test(low));
    return { key: "DA", priority: isCombinedDa ? 5 : 4, additive: !isCombinedDa };
  }
  if (/\b(?:proceeds\s+from\s+(?:the\s+)?(?:asset\s+|fleet\s+|railcar\s+|container\s+|owned\s+assets?\s+)?(?:dispositions?|sales?(?:\s+of\s+(?:owned\s+assets?|revenue[- ]earning\s+equipment))?)|(?:asset|fleet)\s+(?:disposition|sales?)\s+proceeds|remarketing\s+proceeds|sales?\s+of\s+revenue[- ]earning\s+equipment)\b/i.test(low) && !/%|\b(?:gain|loss|change|yoy)\b/i.test(low)) {
    return { key: "DISP_PROCEEDS", priority: 5, isStrongSignal: true };
  }
  if (/\bnet\s+(?:fleet\s+)?(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|yoy)\b/i.test(low)) {
    return { key: "NET_CAPEX", priority: 5 };
  }
  if (/\b(?:fleet\s+additions?|newbuild|growth|expansion|railcar\s+additions?|container\s+additions?)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|yoy)\b/i.test(low)) {
    return { key: "FLEET_CAPEX", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:maintenance|sustaining|terminal\s+maintenance|shop)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|yoy)\b/i.test(low)) {
    return { key: "MAINT_CAPEX", priority: 4 };
  }
  if (/\b(?:total\s+|gross\s+)?(?:capital\s+expenditures?|\bcapex\b)\b/i.test(low) && !/%|\b(?:net|fleet\s+additions?|newbuild|growth|expansion|maintenance|sustaining|intensity|ratio|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_CAPEX", priority: /\b(?:total|gross)\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy|unlevered)\b/i.test(low)) {
    return { key: "FCF", priority: 4 };
  }
  if (/\b(?:fleet\s+|asset\s+|equipment\s+)?(?:ltv|loan-?to-?value|debt\s+to\s+(?:fleet\s+)?nbv)(?:\s*%)?\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "FLEET_LTV_PCT", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:fleet|railcar|container|leasing\s+equipment|terminal\s+assets?)\s+(?:net\s+book\s+value|\bnbv\b)\b|\bnet\s+book\s+value\s+of\s+(?:fleet|railcars?|containers?|equipment)\b/i.test(low) && !/%|\b(?:ltv|ratio|change|yoy)\b/i.test(low)) {
    return { key: "FLEET_NBV", priority: 5, isStrongSignal: true, isRailSpecific: true };
  }
  if (/\b(?:(?:total|recourse)\s+)?debt\s*(?:\/|\bto\b)\s*(?:total\s+|stockholders'?\s+|shareholders'?\s+)?equity\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "DEBT_TO_EQUITY", priority: 5 };
  }
  if (/\b(?:total\s+(?:stockholders'?|shareholders'?)\s+equity|total\s+equity|book\s+equity)\b/i.test(low) && !/%|\/|\b(?:debt|return|roe|ratio|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_EQUITY", priority: 5 };
  }
  if (/\b(?:interest\s+coverage(?:\s+ratio)?|ebitda\s*\/\s*(?:cash\s+)?interest)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "INT_COV", priority: 5 };
  }
  if (/\b(?:(?:cash\s+)?interest\s+expense|net\s+interest\s+expense)\b/i.test(low) && !/%|\/|\b(?:coverage|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "INT_EXP", priority: 4 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:(?:ltm|annualized|pro\s+forma)\s+)?(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+|recourse\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|equity|nbv|ltv|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 5 };
  }
  if (/\b(?:unrestricted\s+cash|cash\s+(?:and|&)\s+cash\s+equivalents?|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|dividends?)\b/i.test(low) && !/\brestricted\b/i.test(low.replace(/\bunrestricted\b/gi, ""))) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_RAIL_ISSUER_OR_TERM_RE =
  /\b(?:gatx\b|trinity\s+industries|greenbrier\s+companies|freightcar\s+america|wabtec\b|vtg\s+rail|ermewa\b|touax\b|union\s+tank\s+car|\butlx\b|triton\s+international|textainer\b|cai\s+international|\bseaco\b|beacon\s+intermodal|florens\s+container|j\.?b\.?\s+hunt\s+intermodal|hub\s+group|dp\s+world|psa\s+international|\bictsi\b|apm\s+terminals|hutchison\s+port|cosco\s+shipping\s+ports|china\s+merchants\s+port|adani\s+ports|\bapsez\b|eurogate\b|hhla\b|port\s+of\s+tauranga|westshore\s+terminals|railcar\s+leas(?:ing|or)|container\s+leas(?:ing|or)|marine\s+(?:port\s+)?terminal|container\s+terminal|teu\s+throughput|lease\s+price\s+index|future\s+lease\s+rate\s+differential|per-?diem\s+lease\s+rate)\b/i;

const EXPLICIT_RAIL_ISSUER_ONLY_RE =
  /\b(?:gatx\b|trinity\s+industries|greenbrier\s+companies|freightcar\s+america|wabtec\b|vtg\s+rail|ermewa\b|touax\b|union\s+tank\s+car|\butlx\b|triton\s+international|textainer\b|cai\s+international|\bseaco\b|beacon\s+intermodal|florens\s+container|j\.?b\.?\s+hunt\s+intermodal|hub\s+group|dp\s+world|psa\s+international|\bictsi\b|apm\s+terminals|hutchison\s+port|cosco\s+shipping\s+ports|china\s+merchants\s+port|adani\s+ports|\bapsez\b|eurogate\b|hhla\b|port\s+of\s+tauranga|westshore\s+terminals)\b/i;

function detectRailSubsector(bannerText: string, corpus: string): RailSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[RailSubsector, number]> = [
    ["MARINE_PORT_TERMINALS", scoreFor(/\b(?:dp\s+world|psa\s+international|ictsi|apm\s+terminals|hutchison\s+port|cosco\s+shipping\s+ports|china\s+merchants\s+port|adani\s+ports|apsez|eurogate|hhla|port\s+of\s+tauranga|westshore\s+terminals|teu\s+throughput|terminal\s+capacity|terminal\s+utilization|stevedoring|berth|port\s+terminal)\b/i)],
    ["INTERMODAL_CONTAINER_LEASING", scoreFor(/\b(?:triton\s+international|textainer|cai\s+international|seaco|beacon\s+intermodal|florens\s+container|j\.?b\.?\s+hunt\s+intermodal|hub\s+group|per-?diem|ceus?|intermodal\s+loads?|container\s+leas(?:ing|or))\b/i)],
    ["RAILCAR_LEASING_MFG", scoreFor(/\b(?:gatx|trinity\s+industries|greenbrier|freightcar\s+america|wabtec|vtg\s+rail|ermewa|touax|union\s+tank\s+car|utlx|railcar|lease\s+price\s+index|\blpi\b|\bflrd\b|tank\s+cars?)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_RAIL_INTERMODAL_INFRA";
}

function isNonRailSheet(bannerText: string, corpus: string, titleText = ""): boolean {
  const stripPartnerClause = (s: string) =>
    stripPeerBenchmarkText(s)
      .replace(/\([^)]*(?:partner(?:ship)?|customer|served\s+by|shipper|with\s+(?:gatx|triton|dp\s+world|trinity|greenbrier))[^)]*\)/gi, " ")
      .toLowerCase();
  const cleanBanner = stripPartnerClause(bannerText);
  const cleanTitle = stripPartnerClause(titleText || bannerText);
  const cleanCorpus = stripPartnerClause(corpus);
  const combined = `${cleanBanner} ${cleanCorpus}`;
  const entityPrefix = cleanTitle.replace(/^(?:company|issuer|entity|target)\s*:\s*/i, "").split(/\s*[—–|(\[]\s*|\s+-\s+/)[0]?.trim() ?? cleanTitle;

  const NON_RAIL_HARD_PATTERNS = [
    // Class I Freight Railroads (covered by Pillar 44 Shipping/Rail Logistics unless explicitly Intermodal/Terminal leasing)
    /\b(?:union\s+pacific|csx\s+corp|norfolk\s+southern|canadian\s+national|cpkc\b|bnsf\s+railway|operating\s+ratio\s*\(?or\)?|revenue\s+ton-?miles?|\brtm\b)\b/i,
    // Ocean Container Liners, Dry Bulk, Tankers, Airlines, Aircraft Lessors, Truck/Car/Equipment Rental, Parcel/LTL (RT110-06)
    /\b(?:maersk\s+line|hapag-?lloyd|zim\s+integrated|cma\s+cgm|cosco\s+shipping\s+holdings|evergreen\s+marine|oocl\b|yang\s+ming|wan\s+hai|\bhmm\b|matson\b|star\s+bulk|frontline\b|aercap\b|air\s+lease\s+corp|united\s+rentals|ashtead\b|sunbelt\s+rentals|ryder\s+system|penske\s+truck|hertz\b|avis\s+budget|willscot\b|paccar\b|ups\b|fedex\b|old\s+dominion|knight-?swift|delta\s+air|united\s+airlines)\b/i,
    // Hotels/Cruises/Casinos, Cyber, Space, Water, Banks, Pharma, SaaS
    /\b(?:marriott\b|hilton\b|carnival\b|royal\s+caribbean|wynn\s+resorts|revpar\b|albd\b|crowdstrike\b|datadog\b|iridium\b|american\s+water|otis\s+worldwide|jpmorgan|pfizer|salesforce|cet1\b|naic\s+rbc)\b/i,
  ];
  const PRIMARY_NON_RAIL_RE =
    /\b(?:union\s+pacific|csx\s+corp|norfolk\s+southern|canadian\s+national|cpkc|bnsf|maersk\s+line|hapag-?lloyd|zim\s+integrated|cosco\s+shipping\s+holdings|evergreen\s+marine|oocl|yang\s+ming|wan\s+hai|matson|aercap|air\s+lease|united\s+rentals|ashtead|ryder\b|penske\b|hertz\b|avis\s+budget|willscot|paccar|ups|fedex|old\s+dominion|knight-?swift|delta\s+air|marriott|hilton|carnival|royal\s+caribbean|crowdstrike|datadog|iridium|jpmorgan|pfizer|salesforce)\b/i;

  const hasPrimaryRailIssuer = EXPLICIT_RAIL_ISSUER_ONLY_RE.test(entityPrefix);
  const hasRailIssuer = EXPLICIT_RAIL_ISSUER_ONLY_RE.test(cleanBanner);
  const hasRailTerm = EXPLICIT_RAIL_ISSUER_OR_TERM_RE.test(cleanBanner);

  if (PRIMARY_NON_RAIL_RE.test(entityPrefix) && !hasPrimaryRailIssuer) return true;
  if (NON_RAIL_HARD_PATTERNS.some((re) => re.test(cleanBanner)) && !hasPrimaryRailIssuer) return true;
  if (hasRailIssuer || hasRailTerm) return false;
  return NON_RAIL_HARD_PATTERNS.some((re) => re.test(combined));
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
  if (rowIsDecimalScale && Math.abs(entry.value) > 0 && Math.abs(entry.value) <= 1.2) return entry.value * 100;
  if (rowUsesPoints) return entry.value;
  if (Math.abs(entry.value) > 0 && Math.abs(entry.value) < 1.0) return entry.value * 100;
  return entry.value;
}

function buildRowPctMaps(periods: ParsedSheetTable["periods"]): {
  pointsMap: Map<number, boolean>;
  decimalMap: Map<number, boolean>;
} {
  const rowEntries = new Map<number, RawCellEntry[]>();
  for (const pb of periods) {
    for (const entry of pb.fields.values()) {
      if (!rowEntries.has(entry.rowIndex)) rowEntries.set(entry.rowIndex, []);
      rowEntries.get(entry.rowIndex)!.push(entry);
    }
  }
  const pointsMap = new Map<number, boolean>();
  const decimalMap = new Map<number, boolean>();
  for (const [rIdx, list] of rowEntries.entries()) {
    const rawNums = list.filter((e) => !e.isPercentFmt && !e.fromPctString);
    pointsMap.set(rIdx, rawNums.some((e) => Math.abs(e.value) > 1.2));
    const hasSubOne = rawNums.some((e) => Math.abs(e.value) > 0 && Math.abs(e.value) < 1.0);
    const allInDecRange = rawNums.length > 0 && rawNums.every((e) => Math.abs(e.value) <= 1.2);
    decimalMap.set(rIdx, hasSubOne && allInDecRange);
  }
  return { pointsMap, decimalMap };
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
      if (row > maxRow) maxRow = row;
      if (col > maxCol) maxCol = col;
      const rawVal = cell.evaluatedValue ?? cell.cachedValue;
      const raw = rawVal === null || rawVal === undefined ? "" : String(rawVal);
      if (raw) {
        allTexts.push(raw);
        if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(raw.trim())) euHits++;
        if (/^\d{1,3}(?:,\d{3})+\.\d+$/.test(raw.trim())) usHits++;
      }
      const isPercentFmt = Boolean(cell.isPercentFmt) || Boolean(cell.numFmt && /%/.test(cell.numFmt.replace(/"[^"]*"/g, "")));
      const fmtCcy = detectCurrencyFromNumFmt(cell.numFmt);
      const err =
        cell.rawType === "error" ||
        cell.staleCheckStatus === "EVAL_ERROR" ||
        (typeof rawVal === "number" && !Number.isFinite(rawVal)) ||
        (typeof rawVal === "string" && isErrorToken(rawVal));
      const num = typeof rawVal === "number" && Number.isFinite(rawVal) ? rawVal : undefined;
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, { raw, num, isPercentFmt, ccy: fmtCcy, addr, err });
    }
    if (maxRow === 0 || maxCol === 0) continue;

    const isEuLocale = euHits > usHits && euHits >= 2;
    const bannerLines: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(maxRow, 8); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const rowStr = [...rowMap.values()].map((c) => c.raw).filter(Boolean).join(" ");
      if (rowStr) bannerLines.push(rowStr);
    }
    const bannerText = bannerLines.join("\n");
    const corpus = allTexts.join("\n");
    const titleRowStr = [...(grid.get(1)?.values() ?? [])].map((c) => c.raw).filter(Boolean).join(" ");
    if (isNonRailSheet(bannerText, corpus, titleRowStr)) continue;

    // Detect period header row
    let periodRow = -1;
    let periodBuckets: Array<{
      col: number;
      period: string;
      ann: number;
      seq: number;
      seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
      seqStep: number;
      isYtdOrPartial: boolean;
      fields: Map<FieldKey, RawCellEntry>;
      formulaErrors: Array<{ label: string; raw: string; ref: RailAuditRef }>;
    }> = [];

    for (let r = 1; r <= Math.min(maxRow, 12); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const found: typeof periodBuckets = [];
      for (let c = 2; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (!cell?.raw) continue;
        const p = detectPeriodLabel(cell.raw);
        if (p) {
          found.push({
            col: c,
            period: p.label,
            ann: p.ann,
            seq: p.seq,
            seriesKey: p.seriesKey,
            seqStep: p.seqStep,
            isYtdOrPartial: p.isYtdOrPartial,
            fields: new Map(),
            formulaErrors: [],
          });
        }
      }
      if (found.length > periodBuckets.length) {
        // RT110-11: Deduplicate colliding normalized period labels (e.g., 1H25 and 2025H1 -> keep first column only!)
        const deduped: typeof periodBuckets = [];
        const seenLabels = new Set<string>();
        for (const item of found) {
          if (seenLabels.has(item.period)) continue;
          seenLabels.add(item.period);
          deduped.push(item);
        }
        periodBuckets = deduped;
        periodRow = r;
      }
    }
    if (periodBuckets.length === 0) continue;

    // RT110-03: Evaluate count-only banner scale strictly from pre-period-header rows (never let data rows below periodRow hijack isCountOnlyBanner!)
    const preHeaderLines: string[] = [sheet.name];
    for (let r = 1; r < periodRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const rowStr = [...rowMap.values()].map((c) => c.raw).filter(Boolean).join(" ");
      if (rowStr) preHeaderLines.push(rowStr);
    }
    const preHeaderBanner = preHeaderLines.join("\n");
    const hasMoneyBannerCtx =
      Boolean(detectCurrencyFromText(preHeaderBanner)) ||
      /\b(?:revenues?|sales|income|ebitda|capex|debt|nbv|financial|results)\b/i.test(preHeaderBanner);
    const isCountOnlyBanner = /\b(?:railcars?|containers?|fleet|teus?|ceus?|loads?|throughput)\b/i.test(preHeaderBanner) && !hasMoneyBannerCtx;
    const sheetScale = isCountOnlyBanner ? 1 : (detectMoneyScaleFromText(preHeaderBanner) ?? 1);
    const sheetCountInit = isCountOnlyBanner ? (detectCountScaleFromText(preHeaderBanner) ?? 1) : 1;
    const sheetCurrency = (
      overrideCurrency ||
      detectCurrencyFromText(bannerText) ||
      [...grid.values()].flatMap((m) => [...m.values()]).find((c) => c.ccy)?.ccy ||
      detectCurrencyFromText(corpus) ||
      "USD"
    ).toUpperCase();

    let currentSectionScale = sheetScale;
    let currentCountScale = sheetCountInit;
    let strongSignals = 0;
    let railSpecificSignals = 0;

    for (let r = periodRow + 1; r <= maxRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const c1 = rowMap.get(1);
      const c2 = periodBuckets[0]!.col > 2 ? rowMap.get(2) : undefined;
      let label = "";
      if (c1?.raw && c2?.raw && !parseNumericToken(c2.raw, isEuLocale)) label = `${c1.raw} ${c2.raw}`.trim();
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
        const isCntHeader =
          /\b(?:fleet|railcars?|containers?|teus?|ceus?|loads?|capacity|throughput|operational|operating\s+metrics|unit\s+metrics|kpis?|statistical)\b/i.test(
            label,
          ) && !detectCurrencyFromText(label);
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
            /\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|capex|debt|backlog|financial\s+summary)\b/i.test(label)
          ) {
            currentSectionScale = sheetScale;
            currentCountScale = sheetCountInit;
          }
        }
        continue;
      }

      const cls = classifyRailRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal, isRailSpecific, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;
      if (isRailSpecific) railSpecificSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: RailAuditRef = { sheet: sheet.name, address: cell.addr, label };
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
    const hasExplicitIssuer = EXPLICIT_RAIL_ISSUER_ONLY_RE.test(cleanBanner);
    const hasExplicitTitle = EXPLICIT_RAIL_ISSUER_OR_TERM_RE.test(cleanBanner);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (!hasExplicitIssuer && !hasExplicitTitle && railSpecificSignals < 2) continue;
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    const { pointsMap, decimalMap } = buildRowPctMaps(periods);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectRailSubsector(bannerText, corpus),
      rowPctUsesPoints: pointsMap,
      rowDecimalPctMap: decimalMap,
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
  if (!fullText || isNonRailSheet(bannerText, fullText, titleText)) return [];
  const hasBannerRail = EXPLICIT_RAIL_ISSUER_OR_TERM_RE.test(cleanBanner);
  if (!hasBannerRail && !EXPLICIT_RAIL_ISSUER_OR_TERM_RE.test(cleanFull)) return [];

  let moneyScale = 1;
  for (const t of pdfDoc.tables) {
    const tb = `${t.title ?? ""} ${t.bannerText ?? ""}`;
    const hasMoneyCtx = Boolean(detectCurrencyFromText(tb)) || /\b(?:revenues?|sales|income|ebitda|capex|debt|nbv|financial)\b/i.test(tb);
    const isCntOnly = /\b(?:railcars?|containers?|fleet|teus?|ceus?|loads?)\b/i.test(tb) && !hasMoneyCtx;
    if (!isCntOnly) {
      const sc = detectMoneyScaleFromText(tb);
      if (sc !== undefined) { moneyScale = sc; break; }
    }
  }
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, ParsedSheetTable["periods"][number]>();
  let strongSignals = 0;
  let railSpecificSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const hasTblMoneyCtx = Boolean(detectCurrencyFromText(tblBanner)) || /\b(?:revenues?|sales|income|ebitda|capex|debt|nbv|financial)\b/i.test(tblBanner);
    const isCountOnlyTbl = /\b(?:railcars?|containers?|fleet|teus?|ceus?|loads?)\b/i.test(tblBanner) && !hasTblMoneyCtx;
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
        const isCntHeader =
          /\b(?:fleet|railcars?|containers?|teus?|ceus?|loads?|capacity|throughput|operational|operating\s+metrics|unit\s+metrics|kpis?|statistical)\b/i.test(
            row.label,
          ) && !detectCurrencyFromText(row.label);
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

      const cls = classifyRailRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      if (cls.isRailSpecific) railSpecificSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(cls.key) && currentSectionScale !== moneyScale ? currentSectionScale : undefined);

      const targets =
        detectedCols.length > 0
          ? detectedCols.map((dc) => ({ dc, cellIdx: dc.idx - headerOffset })).filter((x) => x.cellIdx >= 0 && x.cellIdx < row.cells.length)
          : [{ dc: { idx: 0, period: "Reported Period", ann: 1, seq: 202550, seriesKey: "FY" as const, seqStep: 2025, isYtdOrPartial: false }, cellIdx: row.cells.length - 1 }];

      for (const { dc, cellIdx } of targets) {
        const cell = row.cells[cellIdx]!;
        const ref: RailAuditRef = { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${ri + 1}C${cellIdx + 1}`, label: row.label };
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
  if (periods.length === 0 || (strongSignals < 2 && !(hasBannerRail && maxMatchedPdf >= 2)) || (!hasBannerRail && railSpecificSignals < 2)) return [];

  const { pointsMap, decimalMap } = buildRowPctMaps(periods);
  return [
    {
      sheetName: pdfDoc.fileName || "PDF Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectRailSubsector(bannerText, fullText),
      rowPctUsesPoints: pointsMap,
      rowDecimalPctMap: decimalMap,
      periods,
    },
  ];
}

export function runRailcarIntermodalTerminalsAudit(
  input: RailAuditInput,
  options: RailAuditOptions = {},
): RailAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "railcar_intermodal_terminals.xlsx";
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
        subsector: "GENERAL_RAIL_INTERMODAL_INFRA",
        subsectorLabel: formatRailSubsectorLabel("GENERAL_RAIL_INTERMODAL_INFRA"),
      },
      schedule: [],
      checks: [],
      warnings: ["No Railcar Leasing/OEM, Intermodal Container Leasing or Marine Port Terminal schedule detected."],
    };
  }

  const checks: RailAuditCheck[] = [];
  const warnings: string[] = [];
  const schedule: RailPeriodSchedule[] = [];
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
    const carryList: Array<{ period: string; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; begFleet?: number; endFleet?: number; begRef?: RailAuditRef; endRef?: RailAuditRef }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const pushCheck = (c: Omit<RailAuditCheck, "id" | "currency">) => {
        checks.push({ id: `RAIL-${checkSeq++}`, currency: ccy, ...c });
      };
      const refsOf = (...keys: FieldKey[]): RailAuditRef[] => {
        const out: RailAuditRef[] = [];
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
        const isDecScale = tbl.rowDecimalPctMap.get(e.rowIndex) ?? false;
        return normalizePct(e, usesPts, exp, e.isPercentFmt || e.fromPctString, isDecScale);
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "RAIL_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula / Currency Error in ${fe.label}`,
          detail: `Cell ${fe.ref.address} (${fe.label}) returned error ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      // Cross-field mixed-currency guard per period bucket
      const periodMoneyCcys = new Map<string, RailAuditRef>();
      for (const [fk, entry] of f.entries()) {
        if (!NON_MONEY_KEYS.has(fk) || UNIT_RATE_KEYS.has(fk)) {
          const ec = entry.ccy?.toUpperCase();
          if (ec && !periodMoneyCcys.has(ec)) periodMoneyCcys.set(ec, entry.ref);
        }
      }
      if (periodMoneyCcys.size > 1) {
        const ccyList = [...periodMoneyCcys.keys()].sort();
        pushCheck({
          kind: "RAIL_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Mixed Currencies Detected (${ccyList.join(" / ")})`,
          detail: `Period ${pb.period} mixes conflicting explicit currencies (${ccyList.join(", ")}) across monetary/rate lines (MIXED_CCY(${ccyList.join("+")})).`,
          refs: [...periodMoneyCcys.values()],
        });
      }

      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent Lease Rate & Net Leverage proofs.`);
      }

      const coreLeaseTerminalRev = getM("CORE_REV");
      const maintMfgAncillaryRev = getM("MAINT_MFG_REV");
      const otherRev = getM("OTHER_REV");
      const totalRevenue = getM("TOTAL_REV");

      const begFleetUnits = getC("BEG_FLEET");
      const fleetAdded = getC("FLEET_ADDED");
      const fleetDisposed = getC("FLEET_DISPOSED");
      const endFleetUnits = getC("END_FLEET");
      const onHireUnits = getC("ON_HIRE_UNITS");

      const avgMonthlyLeaseRate = getM("MONTHLY_LEASE_RATE");
      const avgPerDiemRate = getM("PER_DIEM_RATE");
      const expiringLeaseRate = getM("EXPIRING_RATE");
      const renewalLeaseRate = getM("RENEWAL_RATE");

      const teuThroughput = getC("TEU_THROUGHPUT");
      const terminalCapacityTeu = getC("TERMINAL_CAP_TEU");
      const revPerTeu = getM("REV_PER_TEU");
      const intermodalLoads = getC("INTERMODAL_LOADS");
      const revPerLoad = getM("REV_PER_LOAD");

      const begBacklog = getM("BEG_BACKLOG");
      const newOrders = getM("NEW_ORDERS");
      const mfgDeliveriesRev = getM("MFG_DELIVERIES_REV");
      const endBacklog = getM("END_BACKLOG");
      const bookToBill = getRaw("BOOK_TO_BILL");

      const directFleetTerminalOpex = getM("DIRECT_OPEX");
      const maintExpense = getM("MAINT_EXP");
      const grossProfit = getM("GROSS_PROFIT");
      const operatingIncome = getM("OP_INCOME");
      const depreciationAmort = getM("DA");
      const ebitdaAdj = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const fleetNewbuildCapex = getM("FLEET_CAPEX");
      const maintTerminalCapex = getM("MAINT_CAPEX");
      const totalGrossCapex = getM("TOTAL_CAPEX");
      const dispositionProceeds = getM("DISP_PROCEEDS");
      const netCapex = getM("NET_CAPEX");
      const operatingCashFlow = getM("CFO");
      const freeCashFlow = getM("FCF");

      const fleetNbv = getM("FLEET_NBV");
      const totalEquity = getM("TOTAL_EQUITY");
      const debtToEquity = getRaw("DEBT_TO_EQUITY");
      const interestExpense = getM("INT_EXP");
      const interestCoverage = getRaw("INT_COV");
      const totalDebt = getM("TOTAL_DEBT");
      const unrestrictedCash = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getRaw("NET_DEBT_EBITDA");

      // Strict non-negative domain guards
      const nonNegPairs: Array<[FieldKey, string, number | undefined, RailAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Revenue", totalRevenue, "MONEY"],
        ["CORE_REV", "Core Lease / Terminal Revenue", coreLeaseTerminalRev, "MONEY"],
        ["BEG_FLEET", "Beginning Fleet Units", begFleetUnits, "COUNT"],
        ["FLEET_ADDED", "Fleet Additions / Deliveries", fleetAdded, "COUNT"],
        ["END_FLEET", "Ending Fleet Units", endFleetUnits, "COUNT"],
        ["ON_HIRE_UNITS", "On-Hire Fleet Units", onHireUnits, "COUNT"],
        ["MONTHLY_LEASE_RATE", "Avg Monthly Lease Rate", avgMonthlyLeaseRate, "RATE"],
        ["PER_DIEM_RATE", "Avg Daily Per-Diem Rate", avgPerDiemRate, "RATE"],
        ["EXPIRING_RATE", "Expiring Lease Rate", expiringLeaseRate, "RATE"],
        ["RENEWAL_RATE", "Renewal Lease Rate", renewalLeaseRate, "RATE"],
        ["TEU_THROUGHPUT", "TEU Throughput", teuThroughput, "COUNT"],
        ["TERMINAL_CAP_TEU", "Rated Terminal Capacity (TEUs)", terminalCapacityTeu, "COUNT"],
        ["REV_PER_TEU", "Revenue per TEU", revPerTeu, "RATE"],
        ["INTERMODAL_LOADS", "Intermodal Loads", intermodalLoads, "COUNT"],
        ["REV_PER_LOAD", "Revenue per Load", revPerLoad, "RATE"],
        ["BEG_BACKLOG", "Beginning Backlog", begBacklog, "MONEY"],
        ["NEW_ORDERS", "New Orders", newOrders, "MONEY"],
        ["END_BACKLOG", "Ending Backlog", endBacklog, "MONEY"],
        ["DISP_PROCEEDS", "Asset Disposition Proceeds", dispositionProceeds, "MONEY"],
        ["FLEET_NBV", "Fleet Net Book Value (NBV)", fleetNbv, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
        ["CASH", "Unrestricted Cash", unrestrictedCash, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "RAIL_DOMAIN_PROOF",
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
      const expCoreMix = coreLeaseTerminalRev !== undefined && totalRevenue && totalRevenue > 0 ? (coreLeaseTerminalRev / totalRevenue) * 100 : undefined;
      const coreMixPct = getP("CORE_MIX_PCT", expCoreMix);
      const expFleetUtil = endFleetUnits && endFleetUnits > 0 && onHireUnits !== undefined ? (onHireUnits / endFleetUnits) * 100 : undefined;
      const fleetUtilPct = getP("FLEET_UTIL_PCT", expFleetUtil);
      const expTermUtil = terminalCapacityTeu && terminalCapacityTeu > 0 && teuThroughput !== undefined ? (teuThroughput / terminalCapacityTeu) * 100 : undefined;
      const terminalUtilPct = getP("TERMINAL_UTIL_PCT", expTermUtil);
      const expNetFleetGrowth =
        pb.ann === 1 && begFleetUnits && begFleetUnits > 0 && endFleetUnits !== undefined
          ? ((endFleetUnits - begFleetUnits) / begFleetUnits) * 100
          : undefined;
      const netFleetGrowthPct = getP("NET_FLEET_GROWTH_PCT", expNetFleetGrowth);
      const expLpi =
        expiringLeaseRate && expiringLeaseRate > 0 && renewalLeaseRate !== undefined
          ? ((renewalLeaseRate - expiringLeaseRate) / expiringLeaseRate) * 100
          : undefined;
      const renewalRateChangePct = getP("RENEWAL_CHANGE_PCT", expLpi);
      // RT110-12: Maintenance Cost Ratio % — respect explicit label basis; otherwise match Core Lease Rev first and allow Total Revenue fallback when unambiguous!
      const maintRatioLbl = f.get("MAINT_RATIO_PCT")?.ref.label ?? "";
      const expMaintCore = maintExpense !== undefined && coreLeaseTerminalRev && coreLeaseTerminalRev > 0 ? (Math.abs(maintExpense) / coreLeaseTerminalRev) * 100 : undefined;
      const expMaintTotal = maintExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(maintExpense) / totalRevenue) * 100 : undefined;
      const wantsTotalMaint = /\btotal\s+rev/i.test(maintRatioLbl);
      const wantsLeaseMaint = /\blease\s+rev/i.test(maintRatioLbl);
      let maintDenomBasis: "Core Lease Revenue" | "Total Revenue" = wantsTotalMaint || expMaintCore === undefined ? "Total Revenue" : "Core Lease Revenue";
      let expMaintRatio = maintDenomBasis === "Total Revenue" ? expMaintTotal : expMaintCore;
      const maintCostRatioPct = getP("MAINT_RATIO_PCT", expMaintRatio);
      if (
        !wantsLeaseMaint &&
        !wantsTotalMaint &&
        maintCostRatioPct !== undefined &&
        expMaintCore !== undefined &&
        expMaintTotal !== undefined &&
        Math.abs(maintCostRatioPct - expMaintCore) > pctTol() &&
        Math.abs(maintCostRatioPct - expMaintTotal) <= pctTol()
      ) {
        maintDenomBasis = "Total Revenue";
        expMaintRatio = expMaintTotal;
      }
      const expGm = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGm);
      const expEbMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbMargin);
      const expFcfConv = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfConv);
      const expLtv = totalDebt !== undefined && fleetNbv && fleetNbv > 0 ? (totalDebt / fleetNbv) * 100 : undefined;
      const fleetLtvPct = getP("FLEET_LTV_PCT", expLtv);

      // Percentage domain guards
      for (const [k, nm, v, maxB] of [
        ["CORE_MIX_PCT", "Core Revenue Mix %", coreMixPct, 100],
        ["FLEET_UTIL_PCT", "Fleet Utilization %", fleetUtilPct ?? expFleetUtil, 100],
        ["TERMINAL_UTIL_PCT", "Terminal Utilization %", terminalUtilPct ?? expTermUtil, 125],
      ] as Array<[FieldKey, string, number | undefined, number]>) {
        if (v !== undefined && (v < 0 || v > maxB)) {
          const bound = v < 0 ? 0 : maxB;
          pushCheck({
            kind: "RAIL_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Out-of-Range ${nm}`,
            detail: `${nm} must lie in [0%, ${maxB}%] (value ${fmtNum(v, 2)}%).`,
            expectedValue: bound,
            actualValue: v,
            variance: v - bound,
            unit: "PCT",
            refs: refsOf(k, "ON_HIRE_UNITS", "END_FLEET", "TEU_THROUGHPUT", "TERMINAL_CAP_TEU"),
          });
        }
      }
      if (fleetLtvPct !== undefined && fleetLtvPct < 0) {
        pushCheck({
          kind: "RAIL_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Negative Fleet LTV %`,
          detail: `Fleet LTV % cannot be negative (reported ${fmtNum(fleetLtvPct, 2)}%).`,
          expectedValue: 0,
          actualValue: fleetLtvPct,
          variance: fleetLtvPct,
          unit: "PCT",
          refs: refsOf("FLEET_LTV_PCT"),
        });
      }

      // 1. RAIL_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["CORE_REV", "MAINT_MFG_REV", "OTHER_REV"];
      if (totalRevenue !== undefined && revKeys.filter((k) => f.has(k)).length >= 2) {
        const expRev = (coreLeaseTerminalRev ?? 0) + (maintMfgAncillaryRev ?? 0) + (otherRev ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Railcar / Intermodal / Terminal Revenue Mix Cross-Foot`,
          detail: ok
            ? `Core Lease/Terminal (${formatRailMoney(coreLeaseTerminalRev ?? 0, ccy)}) + Maint/Mfg/Ancillary (${formatRailMoney(maintMfgAncillaryRev ?? 0, ccy)}) + Other (${formatRailMoney(otherRev ?? 0, ccy)}) = Total Revenue (${formatRailMoney(totalRevenue, ccy)}).`
            : `Segment sum (${formatRailMoney(expRev, ccy)}) differs from Total Revenue (${formatRailMoney(totalRevenue, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CORE_REV", "MAINT_MFG_REV", "OTHER_REV", "TOTAL_REV"),
        });
      }
      if (coreMixPct !== undefined && expCoreMix !== undefined) {
        const diff = coreMixPct - expCoreMix;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "RAIL_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Core Lease / Terminal Revenue Mix % Proof`,
          detail: ok
            ? `Core Revenue Mix ${fmtNum(coreMixPct, 2)}% matches Core ÷ Total Revenue (${fmtNum(expCoreMix, 2)}%).`
            : `Reported Core Revenue Mix ${fmtNum(coreMixPct, 2)}% differs from implied ${fmtNum(expCoreMix, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCoreMix,
          actualValue: coreMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("CORE_REV", "TOTAL_REV", "CORE_MIX_PCT"),
        });
      }

      // 2. RAIL_FLEET_UTIL_PROOF
      if (fleetUtilPct !== undefined && expFleetUtil !== undefined) {
        const diff = fleetUtilPct - expFleetUtil;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "RAIL_FLEET_UTIL_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Fleet Utilization % = On-Hire ÷ Total Fleet Proof`,
          detail: ok
            ? `Fleet Utilization ${fmtNum(fleetUtilPct, 2)}% matches On-Hire (${fmtNum(onHireUnits!, 0)}) ÷ Ending Fleet (${fmtNum(endFleetUnits!, 0)}) = ${fmtNum(expFleetUtil, 2)}%.`
            : `Reported Fleet Utilization ${fmtNum(fleetUtilPct, 2)}% differs from On-Hire ÷ Fleet (${fmtNum(expFleetUtil, 2)}%, variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expFleetUtil,
          actualValue: fleetUtilPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ON_HIRE_UNITS", "END_FLEET", "FLEET_UTIL_PCT"),
        });
      }
      const activeUnitsForRate =
        onHireUnits ?? (endFleetUnits !== undefined && fleetUtilPct !== undefined ? endFleetUnits * (fleetUtilPct / 100) : undefined);
      if (pb.ann > 0 && activeUnitsForRate !== undefined && coreLeaseTerminalRev !== undefined) {
        if (avgMonthlyLeaseRate !== undefined) {
          const monthsInPeriod = 12 / pb.ann;
          const expLeaseRev = activeUnitsForRate * avgMonthlyLeaseRate * monthsInPeriod;
          const diff = coreLeaseTerminalRev - expLeaseRev;
          const tol =
            safeMat === 0
              ? moneyTol(tbl.moneyScale, Math.max(Math.abs(coreLeaseTerminalRev), Math.abs(expLeaseRev)))
              : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(coreLeaseTerminalRev), Math.abs(expLeaseRev))), Math.abs(coreLeaseTerminalRev) * 0.01);
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "RAIL_FLEET_UTIL_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: On-Hire Fleet × Monthly Lease Rate = Lease Revenue`,
            detail: ok
              ? `On-Hire (${fmtNum(activeUnitsForRate, 0)}) × ${formatRailMoney(avgMonthlyLeaseRate, ccy)}/mo × ${monthsInPeriod}m = ${formatRailMoney(expLeaseRev, ccy)}, tying Lease Revenue (${formatRailMoney(coreLeaseTerminalRev, ccy)}).`
              : `Implied Lease Revenue (${formatRailMoney(expLeaseRev, ccy)}) differs from reported (${formatRailMoney(coreLeaseTerminalRev, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
            expectedValue: expLeaseRev,
            actualValue: coreLeaseTerminalRev,
            variance: diff,
            unit: "MONEY",
            refs: refsOf("ON_HIRE_UNITS", "END_FLEET", "FLEET_UTIL_PCT", "MONTHLY_LEASE_RATE", "CORE_REV"),
          });
        } else if (avgPerDiemRate !== undefined) {
          const daysInPeriod = 365 / pb.ann;
          const expLeaseRev = activeUnitsForRate * avgPerDiemRate * daysInPeriod;
          const diff = coreLeaseTerminalRev - expLeaseRev;
          const tol =
            safeMat === 0
              ? moneyTol(tbl.moneyScale, Math.max(Math.abs(coreLeaseTerminalRev), Math.abs(expLeaseRev)))
              : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(coreLeaseTerminalRev), Math.abs(expLeaseRev))), Math.abs(coreLeaseTerminalRev) * 0.01);
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "RAIL_FLEET_UTIL_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: On-Hire Fleet × Daily Per-Diem Rate = Lease Revenue`,
            detail: ok
              ? `On-Hire (${fmtNum(activeUnitsForRate, 0)}) × ${formatRailMoney(avgPerDiemRate, ccy)}/day × ${fmtNum(daysInPeriod, 1)}d = ${formatRailMoney(expLeaseRev, ccy)}, tying Lease Revenue (${formatRailMoney(coreLeaseTerminalRev, ccy)}).`
              : `Implied Per-Diem Lease Revenue (${formatRailMoney(expLeaseRev, ccy)}) differs from reported (${formatRailMoney(coreLeaseTerminalRev, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
            expectedValue: expLeaseRev,
            actualValue: coreLeaseTerminalRev,
            variance: diff,
            unit: "MONEY",
            refs: refsOf("ON_HIRE_UNITS", "END_FLEET", "FLEET_UTIL_PCT", "PER_DIEM_RATE", "CORE_REV"),
          });
        }
      }

      // 3. RAIL_FLEET_ROLLFORWARD_PROOF
      if (begFleetUnits !== undefined && endFleetUnits !== undefined && (fleetAdded !== undefined || fleetDisposed !== undefined)) {
        const expEnd = begFleetUnits + (fleetAdded ?? 0) - Math.abs(fleetDisposed ?? 0);
        const diff = endFleetUnits - expEnd;
        const ok = Math.abs(diff) <= cntTol(Math.max(Math.abs(endFleetUnits), Math.abs(expEnd)));
        pushCheck({
          kind: "RAIL_FLEET_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Fleet Units Rollforward Proof`,
          detail: ok
            ? `Beg Fleet (${fmtNum(begFleetUnits, 0)}) + Additions (${fmtNum(fleetAdded ?? 0, 0)}) − Disposals (${fmtNum(Math.abs(fleetDisposed ?? 0), 0)}) = End Fleet (${fmtNum(endFleetUnits, 0)}).`
            : `Implied End Fleet (${fmtNum(expEnd, 0)}) differs from reported (${fmtNum(endFleetUnits, 0)}, variance ${fmtNum(diff, 0)}).`,
          expectedValue: expEnd,
          actualValue: endFleetUnits,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_FLEET", "FLEET_ADDED", "FLEET_DISPOSED", "END_FLEET"),
        });
      }
      if (netFleetGrowthPct !== undefined && expNetFleetGrowth !== undefined) {
        const diff = netFleetGrowthPct - expNetFleetGrowth;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "RAIL_FLEET_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Fleet Growth % Proof`,
          detail: ok
            ? `Net Fleet Growth ${fmtNum(netFleetGrowthPct, 2)}% matches (End − Beg) ÷ Beg (${fmtNum(expNetFleetGrowth, 2)}%).`
            : `Reported Net Fleet Growth ${fmtNum(netFleetGrowthPct, 2)}% differs from implied ${fmtNum(expNetFleetGrowth, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expNetFleetGrowth,
          actualValue: netFleetGrowthPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("BEG_FLEET", "END_FLEET", "NET_FLEET_GROWTH_PCT"),
        });
      }

      // 5. RAIL_TERMINAL_TEU_PROOF
      const termRevActual = coreLeaseTerminalRev ?? totalRevenue;
      if (teuThroughput !== undefined && revPerTeu !== undefined && termRevActual !== undefined) {
        const expTermRev = teuThroughput * revPerTeu;
        const diff = termRevActual - expTermRev;
        const tol =
          safeMat === 0
            ? moneyTol(tbl.moneyScale, Math.max(Math.abs(termRevActual), Math.abs(expTermRev)))
            : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(termRevActual), Math.abs(expTermRev))), Math.abs(termRevActual) * 0.005);
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_TERMINAL_TEU_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: TEU Throughput × Revenue/TEU = Terminal Revenue`,
          detail: ok
            ? `TEU Throughput (${fmtNum(teuThroughput, 0)}) × Rev/TEU (${formatRailMoney(revPerTeu, ccy)}) = ${formatRailMoney(expTermRev, ccy)}, tying Terminal Revenue (${formatRailMoney(termRevActual, ccy)}).`
            : `Implied Terminal Revenue (${formatRailMoney(expTermRev, ccy)}) differs from reported (${formatRailMoney(termRevActual, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
          expectedValue: expTermRev,
          actualValue: termRevActual,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TEU_THROUGHPUT", "REV_PER_TEU", coreLeaseTerminalRev !== undefined ? "CORE_REV" : "TOTAL_REV"),
        });
      }
      if (terminalUtilPct !== undefined && expTermUtil !== undefined) {
        const diff = terminalUtilPct - expTermUtil;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "RAIL_TERMINAL_TEU_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Terminal Utilization % = TEU Throughput ÷ Rated Capacity`,
          detail: ok
            ? `Terminal Utilization ${fmtNum(terminalUtilPct, 2)}% matches TEUs (${fmtNum(teuThroughput!, 0)}) ÷ Capacity (${fmtNum(terminalCapacityTeu!, 0)}) = ${fmtNum(expTermUtil, 2)}%.`
            : `Reported Terminal Utilization ${fmtNum(terminalUtilPct, 2)}% differs from TEU ÷ Capacity (${fmtNum(expTermUtil, 2)}%, variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expTermUtil,
          actualValue: terminalUtilPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("TEU_THROUGHPUT", "TERMINAL_CAP_TEU", "TERMINAL_UTIL_PCT"),
        });
      }

      // 6. RAIL_INTERMODAL_LOADS_PROOF
      const intermodalRevActual = coreLeaseTerminalRev ?? totalRevenue;
      if (intermodalLoads !== undefined && revPerLoad !== undefined && intermodalRevActual !== undefined) {
        const expIntRev = intermodalLoads * revPerLoad;
        const diff = intermodalRevActual - expIntRev;
        const tol =
          safeMat === 0
            ? moneyTol(tbl.moneyScale, Math.max(Math.abs(intermodalRevActual), Math.abs(expIntRev)))
            : Math.max(moneyTol(tbl.moneyScale, Math.max(Math.abs(intermodalRevActual), Math.abs(expIntRev))), Math.abs(intermodalRevActual) * 0.005);
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_INTERMODAL_LOADS_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Intermodal Loads × Revenue/Load = Intermodal Revenue`,
          detail: ok
            ? `Intermodal Loads (${fmtNum(intermodalLoads, 0)}) × Rev/Load (${formatRailMoney(revPerLoad, ccy)}) = ${formatRailMoney(expIntRev, ccy)}, tying Intermodal Revenue (${formatRailMoney(intermodalRevActual, ccy)}).`
            : `Implied Intermodal Revenue (${formatRailMoney(expIntRev, ccy)}) differs from reported (${formatRailMoney(intermodalRevActual, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
          expectedValue: expIntRev,
          actualValue: intermodalRevActual,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("INTERMODAL_LOADS", "REV_PER_LOAD", coreLeaseTerminalRev !== undefined ? "CORE_REV" : "TOTAL_REV"),
        });
      }

      // 7. RAIL_LPI_RENEWAL_PROOF
      if (renewalRateChangePct !== undefined && expLpi !== undefined) {
        const diff = renewalRateChangePct - expLpi;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "RAIL_LPI_RENEWAL_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Lease Renewal Rate Change % (LPI / FLRD) Proof`,
          detail: ok
            ? `Renewal Rate Change ${fmtNum(renewalRateChangePct, 2)}% matches (Renewal ${formatRailMoney(renewalLeaseRate!, ccy)} − Expiring ${formatRailMoney(expiringLeaseRate!, ccy)}) ÷ Expiring = ${fmtNum(expLpi, 2)}%.`
            : `Reported Renewal Rate Change ${fmtNum(renewalRateChangePct, 2)}% differs from implied ${fmtNum(expLpi, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expLpi,
          actualValue: renewalRateChangePct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("EXPIRING_RATE", "RENEWAL_RATE", "RENEWAL_CHANGE_PCT"),
        });
      }

      // 8. RAIL_BACKLOG_BOOK_TO_BILL_PROOF
      const delivVal = mfgDeliveriesRev ?? maintMfgAncillaryRev;
      const delivKey: FieldKey = mfgDeliveriesRev !== undefined ? "MFG_DELIVERIES_REV" : "MAINT_MFG_REV";
      if (begBacklog !== undefined && newOrders !== undefined && delivVal !== undefined && endBacklog !== undefined) {
        const expEndBl = begBacklog + newOrders - Math.abs(delivVal);
        const diff = endBacklog - expEndBl;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endBacklog), Math.abs(expEndBl)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_BACKLOG_BOOK_TO_BILL_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Manufacturing Backlog Rollforward Proof`,
          detail: ok
            ? `Beg Backlog (${formatRailMoney(begBacklog, ccy)}) + New Orders (${formatRailMoney(newOrders, ccy)}) − Deliveries (${formatRailMoney(Math.abs(delivVal), ccy)}) = End Backlog (${formatRailMoney(endBacklog, ccy)}).`
            : `Implied End Backlog (${formatRailMoney(expEndBl, ccy)}) differs from reported (${formatRailMoney(endBacklog, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
          expectedValue: expEndBl,
          actualValue: endBacklog,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_BACKLOG", "NEW_ORDERS", delivKey, "END_BACKLOG"),
        });
      }
      const expB2b = newOrders !== undefined && delivVal && Math.abs(delivVal) > 0 ? newOrders / Math.abs(delivVal) : undefined;
      if (bookToBill !== undefined && expB2b !== undefined) {
        const diff = bookToBill - expB2b;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "RAIL_BACKLOG_BOOK_TO_BILL_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Book-to-Bill Ratio (New Orders ÷ Deliveries) Proof`,
          detail: ok
            ? `Book-to-Bill ${fmtNum(bookToBill, 2)}× matches New Orders ÷ Deliveries (${fmtNum(expB2b, 2)}×).`
            : `Reported Book-to-Bill ${fmtNum(bookToBill, 2)}× differs from implied ${fmtNum(expB2b, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expB2b,
          actualValue: bookToBill,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NEW_ORDERS", delivKey, "BOOK_TO_BILL"),
        });
      }

      // 9. RAIL_MAINT_MARGIN_PROOF
      if (totalRevenue !== undefined && directFleetTerminalOpex !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(directFleetTerminalOpex);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_MAINT_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit = Total Revenue − Direct Fleet/Terminal OpEx`,
          detail: ok
            ? `Revenue (${formatRailMoney(totalRevenue, ccy)}) − Direct OpEx (${formatRailMoney(Math.abs(directFleetTerminalOpex), ccy)}) = Gross Profit (${formatRailMoney(grossProfit, ccy)}).`
            : `Implied Gross Profit (${formatRailMoney(expGp, ccy)}) differs from reported (${formatRailMoney(grossProfit, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "DIRECT_OPEX", "GROSS_PROFIT"),
        });
      }
      if (grossMarginPct !== undefined && expGm !== undefined) {
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "RAIL_MAINT_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Margin % Proof`,
          detail: ok
            ? `Gross Margin ${fmtNum(grossMarginPct, 2)}% matches Gross Profit ÷ Total Revenue (${fmtNum(expGm, 2)}%).`
            : `Reported Gross Margin ${fmtNum(grossMarginPct, 2)}% differs from implied ${fmtNum(expGm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGm,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }
      if (maintCostRatioPct !== undefined && expMaintRatio !== undefined) {
        const diff = maintCostRatioPct - expMaintRatio;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "RAIL_MAINT_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Fleet Maintenance Cost Ratio % Proof`,
          detail: ok
            ? `Maintenance Cost Ratio ${fmtNum(maintCostRatioPct, 2)}% matches Maintenance Expense ÷ ${maintDenomBasis} (${fmtNum(expMaintRatio, 2)}%).`
            : `Reported Maintenance Cost Ratio ${fmtNum(maintCostRatioPct, 2)}% differs from Maintenance Expense ÷ ${maintDenomBasis} (${fmtNum(expMaintRatio, 2)}%, variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expMaintRatio,
          actualValue: maintCostRatioPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("MAINT_EXP", maintDenomBasis === "Total Revenue" ? "TOTAL_REV" : "CORE_REV", "MAINT_RATIO_PCT"),
        });
      }

      // 10. RAIL_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && depreciationAmort !== undefined && adjEbitda !== undefined) {
        const expEb = operatingIncome + Math.abs(depreciationAmort) + (ebitdaAdj ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adj. EBITDA = EBIT + D&A + Adjustments Proof`,
          detail: ok
            ? `EBIT (${formatRailMoney(operatingIncome, ccy)}) + D&A (${formatRailMoney(Math.abs(depreciationAmort), ccy)})${ebitdaAdj !== undefined ? ` + Adj (${formatRailMoney(ebitdaAdj, ccy)})` : ""} = Adj. EBITDA (${formatRailMoney(adjEbitda, ccy)}).`
            : `Implied Adj. EBITDA (${formatRailMoney(expEb, ccy)}) differs from reported (${formatRailMoney(adjEbitda, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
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
          kind: "RAIL_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adj. EBITDA Margin % Proof`,
          detail: ok
            ? `Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% matches Adj. EBITDA ÷ Total Revenue (${fmtNum(expEbMargin, 2)}%).`
            : `Reported Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% differs from implied ${fmtNum(expEbMargin, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEbMargin,
          actualValue: adjEbitdaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_REV", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 11. RAIL_CAPEX_DISPOSITIONS_PROOF
      if (fleetNewbuildCapex !== undefined && maintTerminalCapex !== undefined && totalGrossCapex !== undefined) {
        const expCap = Math.abs(fleetNewbuildCapex) + Math.abs(maintTerminalCapex);
        const actualCap = Math.abs(totalGrossCapex);
        const diff = actualCap - expCap;
        const tol = moneyTol(tbl.moneyScale, Math.max(actualCap, expCap));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_CAPEX_DISPOSITIONS_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Fleet/Newbuild + Maintenance CapEx = Gross CapEx`,
          detail: ok
            ? `Fleet/Newbuild (${formatRailMoney(Math.abs(fleetNewbuildCapex), ccy)}) + Maintenance (${formatRailMoney(Math.abs(maintTerminalCapex), ccy)}) = Gross CapEx (${formatRailMoney(actualCap, ccy)}).`
            : `CapEx split (${formatRailMoney(expCap, ccy)}) differs from Gross CapEx (${formatRailMoney(actualCap, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
          expectedValue: expCap,
          actualValue: actualCap,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("FLEET_CAPEX", "MAINT_CAPEX", "TOTAL_CAPEX"),
        });
      }
      if (totalGrossCapex !== undefined && dispositionProceeds !== undefined && netCapex !== undefined) {
        const expNetCap = Math.abs(totalGrossCapex) - Math.abs(dispositionProceeds);
        const diff = netCapex - expNetCap;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netCapex), Math.abs(expNetCap)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_CAPEX_DISPOSITIONS_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross CapEx − Disposition Proceeds = Net CapEx`,
          detail: ok
            ? `Gross CapEx (${formatRailMoney(Math.abs(totalGrossCapex), ccy)}) − Disposition Proceeds (${formatRailMoney(Math.abs(dispositionProceeds), ccy)}) = Net CapEx (${formatRailMoney(netCapex, ccy)}).`
            : `Implied Net CapEx (${formatRailMoney(expNetCap, ccy)}) differs from reported (${formatRailMoney(netCapex, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
          expectedValue: expNetCap,
          actualValue: netCapex,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_CAPEX", "DISP_PROCEEDS", "NET_CAPEX"),
        });
      }

      // 12. RAIL_FCF_CONV_PROOF (RT110-04: Never silently flip Gross -> Net CapEx purely on proximity to a mistyped FCF! Anchor on FCF Conversion % implied FCF or exact Net CapEx match!)
      const capexForFcf = netCapex !== undefined && totalGrossCapex === undefined ? netCapex : totalGrossCapex;
      const capexForFcfKey: FieldKey = netCapex !== undefined && totalGrossCapex === undefined ? "NET_CAPEX" : "TOTAL_CAPEX";
      if (operatingCashFlow !== undefined && capexForFcf !== undefined && freeCashFlow !== undefined) {
        const expFcfGross = operatingCashFlow - Math.abs(capexForFcf);
        const expFcfNet = netCapex !== undefined && totalGrossCapex !== undefined ? operatingCashFlow - netCapex : undefined;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcfGross)));
        let useNet = false;
        if (expFcfNet !== undefined) {
          if (fcfConversionPct !== undefined && adjEbitda && adjEbitda > 0) {
            const impliedFcfFromConv = adjEbitda * (fcfConversionPct / 100);
            const convMatchesNet = Math.abs(impliedFcfFromConv - expFcfNet) <= Math.max(tol, Math.abs(expFcfNet) * 0.005);
            const convMatchesGross = Math.abs(impliedFcfFromConv - expFcfGross) <= Math.max(tol, Math.abs(expFcfGross) * 0.005);
            if (convMatchesNet && !convMatchesGross) useNet = true;
            else if (convMatchesGross && !convMatchesNet) useNet = false;
            else useNet = Math.abs(freeCashFlow - expFcfNet) <= tol && Math.abs(freeCashFlow - expFcfGross) > tol;
          } else {
            useNet = Math.abs(freeCashFlow - expFcfNet) <= tol && Math.abs(freeCashFlow - expFcfGross) > tol;
          }
        }
        const expFcf = useNet ? expFcfNet! : expFcfGross;
        const diff = freeCashFlow - expFcf;
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow = CFO − ${useNet ? "Net CapEx" : "CapEx"} Proof`,
          detail: ok
            ? `CFO (${formatRailMoney(operatingCashFlow, ccy)}) − ${useNet ? "Net CapEx" : "CapEx"} (${formatRailMoney(useNet ? netCapex! : Math.abs(capexForFcf), ccy)}) = FCF (${formatRailMoney(freeCashFlow, ccy)}).`
            : `Implied FCF (${formatRailMoney(expFcf, ccy)}) differs from reported (${formatRailMoney(freeCashFlow, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", useNet ? "NET_CAPEX" : capexForFcfKey, "FCF"),
        });
      }
      if (fcfConversionPct !== undefined && expFcfConv !== undefined) {
        const diff = fcfConversionPct - expFcfConv;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "RAIL_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FCF Conversion % (FCF ÷ Adj. EBITDA) Proof`,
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

      // 13. RAIL_FLEET_LTV_PROOF
      if (fleetLtvPct !== undefined && expLtv !== undefined) {
        const diff = fleetLtvPct - expLtv;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "RAIL_FLEET_LTV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Fleet LTV % (Total Debt ÷ Fleet NBV) Proof`,
          detail: ok
            ? `Fleet LTV ${fmtNum(fleetLtvPct, 2)}% matches Total Debt (${formatRailMoney(totalDebt!, ccy)}) ÷ Fleet NBV (${formatRailMoney(fleetNbv!, ccy)}) = ${fmtNum(expLtv, 2)}%.`
            : `Reported Fleet LTV ${fmtNum(fleetLtvPct, 2)}% differs from implied ${fmtNum(expLtv, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expLtv,
          actualValue: fleetLtvPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("TOTAL_DEBT", "FLEET_NBV", "FLEET_LTV_PCT"),
        });
      }
      const expDte = totalDebt !== undefined && totalEquity && totalEquity > 0 ? totalDebt / totalEquity : undefined;
      if (debtToEquity !== undefined && expDte !== undefined) {
        const diff = debtToEquity - expDte;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "RAIL_FLEET_LTV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Total Debt / Equity Ratio Proof`,
          detail: ok
            ? `Debt / Equity ${fmtNum(debtToEquity, 2)}× matches Total Debt ÷ Total Equity (${fmtNum(expDte, 2)}×).`
            : `Reported Debt / Equity ${fmtNum(debtToEquity, 2)}× differs from implied ${fmtNum(expDte, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expDte,
          actualValue: debtToEquity,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("TOTAL_DEBT", "TOTAL_EQUITY", "DEBT_TO_EQUITY"),
        });
      }

      // 14. RAIL_NET_DEBT_PROOF & 15. RAIL_INTEREST_COVERAGE_PROOF
      const effNetDebt = netDebt ?? (totalDebt !== undefined && unrestrictedCash !== undefined ? totalDebt - unrestrictedCash : undefined);
      if (totalDebt !== undefined && unrestrictedCash !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - unrestrictedCash;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "RAIL_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt = Total Debt − Unrestricted Cash`,
          detail: ok
            ? `Total Debt (${formatRailMoney(totalDebt, ccy)}) − Cash (${formatRailMoney(unrestrictedCash, ccy)}) = Net Debt (${formatRailMoney(netDebt, ccy)}).`
            : `Implied Net Debt (${formatRailMoney(expNd, ccy)}) differs from reported (${formatRailMoney(netDebt, ccy)}, variance ${formatRailMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }
      const annEbitda = adjEbitda !== undefined && pb.ann > 0 ? adjEbitda * pb.ann : undefined;
      const expLev = effNetDebt !== undefined && annEbitda && annEbitda > 0 ? effNetDebt / annEbitda : undefined;
      if (netDebtToEbitda !== undefined && expLev !== undefined) {
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "RAIL_NET_DEBT_PROOF",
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
          kind: "RAIL_INTEREST_COVERAGE_PROOF",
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
      const effFleetUtil = fleetUtilPct ?? expFleetUtil;
      const effTermUtil = terminalUtilPct ?? expTermUtil;
      const utilFloor = sub === "MARINE_PORT_TERMINALS" ? 70.0 : 92.0;
      const activeUtil = sub === "MARINE_PORT_TERMINALS" ? (effTermUtil ?? effFleetUtil) : (effFleetUtil ?? effTermUtil);
      if (activeUtil !== undefined && activeUtil >= 0 && activeUtil < utilFloor) {
        pushCheck({
          kind: "RAIL_WATCH_UTILIZATION",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Soft ${sub === "MARINE_PORT_TERMINALS" ? "Terminal" : "Fleet"} Utilization (< ${utilFloor.toFixed(0)}%)`,
          detail: `Utilization (${fmtNum(activeUtil, 2)}%) is below the ${utilFloor.toFixed(0)}% institutional ${formatRailSubsectorLabel(sub)} floor.`,
          expectedValue: utilFloor,
          actualValue: activeUtil,
          variance: activeUtil - utilFloor,
          unit: "PCT",
          refs: refsOf("FLEET_UTIL_PCT", "TERMINAL_UTIL_PCT", "ON_HIRE_UNITS", "END_FLEET", "TEU_THROUGHPUT"),
        });
      }
      const effLpiVal = renewalRateChangePct ?? expLpi;
      if (effLpiVal !== undefined && effLpiVal < 0) {
        pushCheck({
          kind: "RAIL_WATCH_RENEWAL_LPI",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Negative Lease Renewal Rate Spread (< 0.0%)`,
          detail: `Lease Renewal Rate Change / LPI (${fmtNum(effLpiVal, 2)}%) is negative, signaling re-leasing pricing headwinds.`,
          expectedValue: 0,
          actualValue: effLpiVal,
          variance: effLpiVal,
          unit: "PCT",
          refs: refsOf("RENEWAL_CHANGE_PCT", "RENEWAL_RATE", "EXPIRING_RATE"),
        });
      }
      const ebFloor = sub === "RAILCAR_LEASING_MFG" ? 35.0 : 45.0;
      const effEbM = adjEbitdaMarginPct ?? expEbMargin;
      if (effEbM !== undefined && effEbM < ebFloor) {
        pushCheck({
          kind: "RAIL_WATCH_EBITDA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Compressed Adj. EBITDA Margin (< ${ebFloor.toFixed(0)}%)`,
          detail: `Adj. EBITDA Margin (${fmtNum(effEbM, 2)}%) trails the ${ebFloor.toFixed(0)}% institutional ${formatRailSubsectorLabel(sub)} margin floor.`,
          expectedValue: ebFloor,
          actualValue: effEbM,
          variance: effEbM - ebFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA_MARGIN_PCT", "ADJ_EBITDA", "TOTAL_REV"),
        });
      }
      const ltvCeiling = sub === "MARINE_PORT_TERMINALS" ? 60.0 : 75.0;
      const effLtvVal = fleetLtvPct ?? expLtv;
      if (effLtvVal !== undefined && effLtvVal > ltvCeiling) {
        pushCheck({
          kind: "RAIL_WATCH_FLEET_LTV",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Asset / Fleet LTV (> ${ltvCeiling.toFixed(0)}%)`,
          detail: `Total Debt / Fleet NBV (${fmtNum(effLtvVal, 2)}%) exceeds the ${ltvCeiling.toFixed(0)}% ABS/equipment covenant guardrail.`,
          expectedValue: ltvCeiling,
          actualValue: effLtvVal,
          variance: effLtvVal - ltvCeiling,
          unit: "PCT",
          refs: refsOf("FLEET_LTV_PCT", "TOTAL_DEBT", "FLEET_NBV"),
        });
      }
      const levCeiling = sub === "MARINE_PORT_TERMINALS" ? 4.5 : 5.5;
      const effLevVal = netDebtToEbitda ?? expLev;
      if (effLevVal !== undefined && effLevVal > levCeiling) {
        pushCheck({
          kind: "RAIL_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Leverage (> ${levCeiling.toFixed(1)}×)`,
          detail: `Net Debt / Adj. EBITDA (${fmtNum(effLevVal, 2)}×) exceeds the ${levCeiling.toFixed(1)}× institutional ${formatRailSubsectorLabel(sub)} ceiling.`,
          expectedValue: levCeiling,
          actualValue: effLevVal,
          variance: effLevVal - levCeiling,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }

      carryList.push({
        period: pb.period,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        begFleet: begFleetUnits,
        endFleet: endFleetUnits,
        begRef: f.get("BEG_FLEET")?.ref,
        endRef: f.get("END_FLEET")?.ref,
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
        coreLeaseTerminalRev,
        maintMfgAncillaryRev,
        otherRev,
        totalRevenue,
        coreMixPct: coreMixPct ?? expCoreMix,
        begFleetUnits,
        fleetAdded,
        fleetDisposed,
        endFleetUnits,
        netFleetGrowthPct: netFleetGrowthPct ?? expNetFleetGrowth,
        onHireUnits,
        fleetUtilPct: effFleetUtil,
        avgMonthlyLeaseRate,
        avgPerDiemRate,
        expiringLeaseRate,
        renewalLeaseRate,
        renewalRateChangePct: effLpiVal,
        teuThroughput,
        terminalCapacityTeu,
        terminalUtilPct: effTermUtil,
        revPerTeu,
        intermodalLoads,
        revPerLoad,
        begBacklog,
        newOrders,
        mfgDeliveriesRev,
        endBacklog,
        bookToBill: bookToBill ?? expB2b,
        directFleetTerminalOpex,
        maintExpense,
        maintCostRatioPct: maintCostRatioPct ?? expMaintRatio,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGm,
        operatingIncome,
        depreciationAmort,
        ebitdaAdj,
        adjEbitda,
        adjEbitdaMarginPct: effEbM,
        fleetNewbuildCapex,
        maintTerminalCapex,
        totalGrossCapex,
        dispositionProceeds,
        netCapex,
        operatingCashFlow,
        freeCashFlow,
        fcfConversionPct: fcfConversionPct ?? expFcfConv,
        fleetNbv,
        fleetLtvPct: effLtvVal,
        totalEquity,
        debtToEquity: debtToEquity ?? expDte,
        interestExpense,
        interestCoverage: interestCoverage ?? expIntCov,
        totalDebt,
        unrestrictedCash,
        netDebt: effNetDebt,
        netDebtToEbitda: effLevVal,
      });
    }

    // 4. RAIL_FLEET_CARRYFORWARD_PROOF
    for (const sk of ["FY", "Q", "H"] as const) {
      const series = carryList.filter((x) => x.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < series.length; i++) {
        const prev = series[i - 1]!;
        const curr = series[i]!;
        if (curr.seqStep !== prev.seqStep + 1) continue;
        if (prev.endFleet !== undefined && curr.begFleet !== undefined) {
          const diff = curr.begFleet - prev.endFleet;
          const ok = Math.abs(diff) <= cntTol(Math.max(prev.endFleet, curr.begFleet));
          checks.push({
            id: `RAIL-${checkSeq++}`,
            kind: "RAIL_FLEET_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.period,
            currency: ccy,
            title: `${curr.period}: Fleet Units Carryforward (${prev.period} End → ${curr.period} Beg)`,
            detail: ok
              ? `${curr.period} Beginning Fleet (${fmtNum(curr.begFleet, 0)}) matches ${prev.period} Ending (${fmtNum(prev.endFleet, 0)}).`
              : `${curr.period} Beginning Fleet (${fmtNum(curr.begFleet, 0)}) differs from ${prev.period} Ending (${fmtNum(prev.endFleet, 0)}, variance ${fmtNum(diff, 0)}).`,
            expectedValue: prev.endFleet,
            actualValue: curr.begFleet,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endRef, curr.begRef].filter((r): r is RailAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: RailAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  if (checks.length === 0) {
    warnings.push("Railcar, intermodal or port terminal schedule detected, but insufficient paired lines were present to run quantitative reconciliation proofs.");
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
  const latestVal = <K extends keyof RailPeriodSchedule>(k: K): RailPeriodSchedule[K] | undefined => {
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
      subsectorLabel: formatRailSubsectorLabel(primarySub),
      primaryLatestPeriod: primaryLatest?.period,
      latestTotalRevenue: latestVal("totalRevenue"),
      latestCoreMixPct: latestVal("coreMixPct"),
      latestEndFleetUnits: latestVal("endFleetUnits"),
      latestFleetUtilPct: latestVal("fleetUtilPct"),
      latestRenewalRateChangePct: latestVal("renewalRateChangePct"),
      latestTeuThroughput: latestVal("teuThroughput"),
      latestRevPerTeu: latestVal("revPerTeu"),
      latestTerminalUtilPct: latestVal("terminalUtilPct"),
      latestBookToBill: latestVal("bookToBill"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestFcfConversionPct: latestVal("fcfConversionPct"),
      latestFleetLtvPct: latestVal("fleetLtvPct"),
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

export function renderRailcarIntermodalTerminalsAuditMarkdown(
  report: RailAuditReport,
  meta?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Railcar, Intermodal Container Leasing & Marine Port Terminals Audit Memo`,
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
  lines.push(`## Key Railcar, Intermodal & Port Terminal Metrics (${ccy})`);
  lines.push(
    `- **Total Revenue:** ${m.latestTotalRevenue !== undefined ? formatRailMoney(m.latestTotalRevenue, ccy) : "—"} · **Core Mix:** ${m.latestCoreMixPct !== undefined ? `${m.latestCoreMixPct.toFixed(1)}%` : "—"} · **Adj. EBITDA Margin:** ${m.latestAdjEbitdaMarginPct !== undefined ? `${m.latestAdjEbitdaMarginPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Ending Fleet / Utilization / LPI Renewal:** ${m.latestEndFleetUnits !== undefined ? Math.round(m.latestEndFleetUnits).toLocaleString("en-US") : "—"} / ${m.latestFleetUtilPct !== undefined ? `${m.latestFleetUtilPct.toFixed(1)}%` : "—"} / ${m.latestRenewalRateChangePct !== undefined ? `${m.latestRenewalRateChangePct >= 0 ? "+" : ""}${m.latestRenewalRateChangePct.toFixed(1)}%` : "—"} · **TEU Throughput / Rev per TEU:** ${m.latestTeuThroughput !== undefined ? Math.round(m.latestTeuThroughput).toLocaleString("en-US") : "—"} / ${m.latestRevPerTeu !== undefined ? formatRailMoney(m.latestRevPerTeu, ccy) : "—"}`,
  );
  lines.push(
    `- **Fleet LTV / Net Leverage / Interest Coverage:** ${m.latestFleetLtvPct !== undefined ? `${m.latestFleetLtvPct.toFixed(1)}%` : "—"} / ${m.latestNetDebtToEbitda !== undefined ? `${m.latestNetDebtToEbitda.toFixed(2)}×` : "—"} / ${m.latestInterestCoverage !== undefined ? `${m.latestInterestCoverage.toFixed(2)}×` : "—"}`,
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

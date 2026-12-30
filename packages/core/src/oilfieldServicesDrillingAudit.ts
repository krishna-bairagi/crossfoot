/**
 * Crossfoot v10.9.0 — Commercial Engine #87:
 * Institutional Oilfield Services, Offshore Drilling & Energy Equipment Audit Engine
 *
 * Covers global OFS Majors, Offshore/Onshore Contract Drillers, Subsea/Surface Equipment & Pressure Pumpers:
 *   SLB (Schlumberger), Halliburton (HAL), Baker Hughes (BKR), NOV Inc., TechnipFMC (FTI),
 *   Weatherford (WFRD), ChampionX (CHX), Helmerich & Payne (HP), Patterson-UTI (PTEN),
 *   Transocean (RIG), Valaris (VAL), Noble Corp (NE), Seadrill (SDRL), Borr Drilling (BORR),
 *   Tidewater (TDW), Liberty Energy (LBRT), ProPetro (PUMP), Subsea 7 (SUBC), Saipem (SPM).
 *
 * Deterministic Institutional Proofs (16 Core Proofs + 2 Consecutive Multi-Period Carryforwards + 5 Peer-Tiered AMBER Watches):
 *   1. OFS_REV_MIX_PROOF: Segment Revenues (Drilling/Well Construction + Completion/Production + Subsea/Equipment + Digital/Other) = Total Revenue
 *   2. OFS_GEO_MIX_PROOF: North America Revenue + International Revenue = Total Revenue & International Mix %
 *   3. OFS_RIG_REV_PROOF: Active/Contracted Rig Days × Average Daily Dayrate ($/day) = Contract Drilling Revenue
 *   4. OFS_RIG_UTIL_PROOF: Active/Contracted Rig Days ÷ Available Rig Days × 100 = Fleet Utilization % (and Revenue Efficiency % = Actual Billed ÷ Max Contracted × 100)
 *   5. OFS_FRAC_REV_PROOF: Active Frac Fleets × Revenue per Fleet (or Frac Stages × Price/Stage) = Pressure Pumping / Completion Revenue
 *   6. OFS_GROSS_PROFIT_PROOF: Total Revenue − Cost of Services & Sales = Gross Profit & Gross Margin %
 *   7. OFS_OP_MARGIN_PROOF: Operating Income (EBIT) ÷ Total Revenue × 100 = Operating Margin %
 *   8. OFS_EBITDA_BRIDGE_PROOF: Operating Income + D&A (+ Impairments/Restructuring/Adjustments) = Adjusted EBITDA & Adj. EBITDA Margin %
 *   9. OFS_BACKLOG_ROLLFORWARD_PROOF: Beginning Backlog + Inbound Orders / Contract Awards − Backlog Revenue Recognized (+ FX/Scope Adj) = Ending Backlog
 *  10. OFS_BACKLOG_CARRYFORWARD_PROOF: Current Beginning Backlog = Consecutive Prior Period Ending Backlog
 *  11. OFS_BOOK_TO_BILL_PROOF: Inbound Orders ÷ Recognized Revenue = Book-to-Bill (×) & Ending Backlog ÷ Annualized Revenue = Backlog Coverage (yrs)
 *  12. OFS_FLEET_ROLLFORWARD_PROOF: Beginning Active/Total Rigs (or Fleets) + Additions/Reactivations − Stacked/Retired = Ending Rigs/Fleets
 *  13. OFS_FLEET_CARRYFORWARD_PROOF: Current Beginning Rigs/Fleets = Consecutive Prior Period Ending Rigs/Fleets
 *  14. OFS_FCF_BRIDGE_PROOF: Operating Cash Flow (CFO) − Capital Expenditures = Free Cash Flow (FCF), FCF Conversion % & CapEx Intensity %
 *  15. OFS_ROCE_PROOF: Annualized NOPAT (or After-Tax EBIT) ÷ Average/Ending Capital Employed (Debt + Equity − Cash) × 100 = ROCE %
 *  16. OFS_NET_DEBT_PROOF & OFS_LEVERAGE_PROOF: Total Debt − Cash = Net Debt; Net Debt ÷ Annualized Adj. EBITDA = Net Debt / EBITDA (×)
 *
 * 5 Peer-Tiered AMBER Watches:
 *   - OFS_WATCH_RIG_UTIL: Fleet/Rig Utilization < 75% (Offshore Drillers) or < 70% (Onshore/Pressure Pumping)
 *   - OFS_WATCH_BOOK_TO_BILL: Book-to-Bill < 1.00× (backlog contraction)
 *   - OFS_WATCH_EBITDA_MARGIN: Adj. EBITDA Margin < 20% (Diversified Majors), < 30% (Offshore Drillers), < 15% (Onshore/Equipment)
 *   - OFS_WATCH_FCF_CONVERSION: FCF / Adj. EBITDA < 35% OR FCF <= 0 (capital-intensive cash burn)
 *   - OFS_WATCH_LEVERAGE: Net Debt / Adj. EBITDA > 2.5× (Diversified/Onshore) or > 3.5× (Offshore) OR Adj. EBITDA <= 0 with Net Debt > 0
 */

import type { PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type OfsSubsector =
  | "DIVERSIFIED_OFS_MAJOR"
  | "OFFSHORE_DRILLER_SUBSEA"
  | "ONSHORE_DRILLING_FRAC"
  | "ENERGY_EQUIPMENT_OEM"
  | "GENERAL_OFS_DRILLING";

export type OfsAuditCheckKind =
  | "OFS_REV_MIX_PROOF"
  | "OFS_GEO_MIX_PROOF"
  | "OFS_RIG_REV_PROOF"
  | "OFS_RIG_UTIL_PROOF"
  | "OFS_FRAC_REV_PROOF"
  | "OFS_GROSS_PROFIT_PROOF"
  | "OFS_OP_MARGIN_PROOF"
  | "OFS_EBITDA_BRIDGE_PROOF"
  | "OFS_BACKLOG_ROLLFORWARD_PROOF"
  | "OFS_BACKLOG_CARRYFORWARD_PROOF"
  | "OFS_BOOK_TO_BILL_PROOF"
  | "OFS_FLEET_ROLLFORWARD_PROOF"
  | "OFS_FLEET_CARRYFORWARD_PROOF"
  | "OFS_FCF_BRIDGE_PROOF"
  | "OFS_ROCE_PROOF"
  | "OFS_NET_DEBT_PROOF"
  | "OFS_LEVERAGE_PROOF"
  | "OFS_WATCH_RIG_UTIL"
  | "OFS_WATCH_BOOK_TO_BILL"
  | "OFS_WATCH_EBITDA_MARGIN"
  | "OFS_WATCH_FCF_CONVERSION"
  | "OFS_WATCH_LEVERAGE"
  | "OFS_DOMAIN_PROOF"
  | "OFS_EVAL_ERROR";

export interface OfsAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface OfsAuditCheck {
  id: string;
  kind: OfsAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency?: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "DAYS" | "COUNT" | "PER_UNIT";
  refs: OfsAuditRef[];
}

export interface OfsPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: OfsSubsector;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  isYtdOrPartial: boolean;
  // Segment & Geographic Revenue
  drillingWellRevenue?: number;
  completionProdRevenue?: number;
  subseaEquipmentRevenue?: number;
  digitalOtherRevenue?: number;
  northAmericaRevenue?: number;
  internationalRevenue?: number;
  internationalMixPct?: number;
  totalRevenue?: number;
  // Offshore/Onshore Rig Operations & Dayrates
  activeRigDays?: number;
  availableRigDays?: number;
  avgDayrate?: number; // $/day
  contractDrillingRevenue?: number;
  rigUtilizationPct?: number;
  maxContractedRevenue?: number;
  revenueEfficiencyPct?: number;
  // Pressure Pumping / Frac Fleet Economics
  activeFracFleets?: number;
  revPerFracFleet?: number;
  fracStages?: number;
  pricePerStage?: number;
  // Fleet Rollforward
  begRigs?: number;
  rigsAdded?: number;
  rigsRetired?: number;
  endRigs?: number;
  // Margins & EBITDA Bridge
  costOfServices?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  operatingIncome?: number;
  operatingMarginPct?: number;
  depreciationAmort?: number;
  ebitdaAdjustments?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  // Backlog & Book-to-Bill
  begBacklog?: number;
  inboundOrders?: number;
  backlogRevRecognized?: number;
  backlogFxAdj?: number;
  endBacklog?: number;
  bookToBill?: number;
  backlogCoverageYears?: number;
  // Cash Flow, CapEx, ROCE & Capital Structure
  operatingCashFlow?: number;
  capex?: number;
  freeCashFlow?: number;
  fcfConversionPct?: number;
  capexIntensityPct?: number;
  nopat?: number;
  stockholdersEquity?: number;
  investedCapital?: number;
  rocePct?: number;
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface OfsAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: OfsSubsector;
  subsectorLabel: string;
  latestTotalRevenue?: number;
  latestAvgDayrate?: number;
  latestRigUtilizationPct?: number;
  latestRevenueEfficiencyPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestEndBacklog?: number;
  latestBookToBill?: number;
  latestFreeCashFlow?: number;
  latestFcfConversionPct?: number;
  latestCapexIntensityPct?: number;
  latestRocePct?: number;
  latestNetDebtToEbitda?: number;
}

export interface OfsDrillingAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: OfsAuditMetrics;
  schedule: OfsPeriodSchedule[];
  checks: OfsAuditCheck[];
  warnings: string[];
}

export interface OfsAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface OfsAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatOfsCurrencySymbol(ccy: string): string {
  switch ((ccy || "USD").toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "NOK": return "NOK ";
    case "CAD": return "C$";
    case "CHF": return "CHF ";
    case "BRL": return "R$";
    case "AUD": return "A$";
    case "JPY": return "¥";
    default: return `${ccy.toUpperCase()} `;
  }
}

export function formatOfsSubsectorLabel(sub: OfsSubsector): string {
  switch (sub) {
    case "DIVERSIFIED_OFS_MAJOR": return "Diversified Oilfield Services Major";
    case "OFFSHORE_DRILLER_SUBSEA": return "Offshore Contract Drilling & Subsea EPCI";
    case "ONSHORE_DRILLING_FRAC": return "Onshore Land Drilling & Pressure Pumping";
    case "ENERGY_EQUIPMENT_OEM": return "Energy Equipment, Valves & Subsea OEM";
    default: return "Institutional Oilfield Services & Drilling";
  }
}

export function formatOfsMoney(v: number, ccy: string): string {
  const sym = formatOfsCurrencySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtNum(v: number, dec = 2): string {
  return Number.isFinite(v) ? v.toFixed(dec) : "N/A";
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ");
  if (/(?:^|[^A-Za-z])(?:CA|C)\$(?![A-Za-z0-9])|\bCAD\b/i.test(s)) return "CAD";
  if (/(?:^|[^A-Za-z])(?:AU|A)\$(?![A-Za-z0-9])|\bAUD\b/i.test(s)) return "AUD";
  if (/(?:^|[^A-Za-z])R\$(?![A-Za-z0-9])|\bBRL\b/i.test(s)) return "BRL";
  if (/(?:^|[^A-Za-z])US\$(?![A-Za-z0-9])|\bUSD\b/i.test(s)) return "USD";
  if (/\b(?:NOK|MNOK|NOKm|BNOK|NOKb)\b/i.test(s)) return "NOK";
  if (/\b(?:EUR|MEUR|EURm|BEUR|EURb)\b|€/.test(s)) return "EUR";
  if (/\b(?:GBP|MGBP|GBPm)\b|£/.test(s)) return "GBP";
  if (/\b(?:CHF|MCHF|CHFm)\b/i.test(s)) return "CHF";
  if (/\b(?:JPY)\b|¥/.test(s)) return "JPY";
  if (/\$/.test(s)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ").replace(/,?\s*except\s+[^)]+/gi, "");
  // RT99-09: Support NOKbn/EURbn/USDbn/GBPbn/CHFb and in-less "GBP millions" / "NOK millions" / "EUR billions"!
  if (/\b(?:BNOK|BEUR|BUSD|BCAD|BGBP|BCHF|NOKbn?|EURbn?|USDbn?|CADbn?|GBPbn?|CHFbn?)\b/i.test(s)) return 1e9;
  if (/\b(?:MNOK|MEUR|MUSD|MCAD|MGBP|MCHF|NOKm|EURm|USDm|CADm|GBPm|CHFm)\b/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:[$€£¥]|(?:US|C|CA|A|AU|R)\$|USD|EUR|GBP|NOK|CAD|AUD|BRL|CHF|JPY)?\s*(?:billions?|bn|b)\s*\)/i.test(s)) return 1e9;
  if (/\(\s*(?:[$€£¥]|(?:US|C|CA|A|AU|R)\$)\s*B\s*\)/i.test(s) || /\b(?:USD|EUR|GBP|NOK|CAD|CHF|AUD)\s+(?:billions?|bn|B)\b/i.test(s)) return 1e9;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥]|(?:US|C|CA|A|AU|R)\$|USD|EUR|GBP|NOK|CAD|AUD|BRL|CHF)?\s*billions?\b/i.test(s)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:[$€£¥]|(?:US|C|CA|A|AU|R)\$|USD|EUR|GBP|NOK|CAD|AUD|BRL|CHF|JPY)?\s*(?:millions?|mm|mn|m)\s*\)/i.test(s)) return 1e6;
  if (/\(\s*(?:[$€£¥]|(?:US|C|CA|A|AU|R)\$)\s*M\s*\)/i.test(s) || /\b(?:USD|EUR|GBP|NOK|CAD|CHF|AUD)\s+(?:millions?|mm|mn|M)\b/i.test(s) || /(?:^|[^A-Za-z])C\$\s*(?:M|millions?)\b/i.test(s)) return 1e6;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥]|(?:US|C|CA|A|AU|R)\$|USD|EUR|GBP|NOK|CAD|AUD|BRL|CHF)?\s*millions?\b/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:[$€£¥]|(?:US|C|CA|A|AU|R)\$|USD|EUR|GBP|NOK|CAD|AUD|BRL|CHF|JPY)?\s*(?:thousands?|k|'000|000s?)\s*\)/i.test(s)) return 1e3;
  if (/\b(?:USD|EUR|GBP|NOK|CAD|CHF|AUD)\s+(?:thousands?|'000|000s?)\b/i.test(s)) return 1e3;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥]|(?:US|C|CA|A|AU|R)\$|USD|EUR|GBP|NOK|CAD|AUD|BRL|CHF)?\s*thousands?\b/i.test(s)) return 1e3;
  if (/\(\s*(?:actuals?|exact|whole\s+dollars?|units?)\s*\)/i.test(s)) return 1;
  return undefined;
}

type FieldKey =
  | "DRILLING_WELL_REV"
  | "COMPLETION_PROD_REV"
  | "SUBSEA_EQUIP_REV"
  | "DIGITAL_OTHER_REV"
  | "NORTH_AMERICA_REV"
  | "INTERNATIONAL_REV"
  | "INTERNATIONAL_MIX_PCT"
  | "TOTAL_REV"
  | "ACTIVE_RIG_DAYS"
  | "AVAILABLE_RIG_DAYS"
  | "AVG_DAYRATE"
  | "CONTRACT_DRILLING_REV"
  | "RIG_UTIL_PCT"
  | "MAX_CONTRACTED_REV"
  | "REV_EFFICIENCY_PCT"
  | "ACTIVE_FRAC_FLEETS"
  | "REV_PER_FRAC_FLEET"
  | "FRAC_STAGES"
  | "PRICE_PER_STAGE"
  | "BEG_RIGS"
  | "RIGS_ADDED"
  | "RIGS_RETIRED"
  | "END_RIGS"
  | "COST_OF_SERVICES"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "OP_INCOME"
  | "OP_MARGIN_PCT"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "BEG_BACKLOG"
  | "INBOUND_ORDERS"
  | "BACKLOG_REV_REC"
  | "BACKLOG_FX_ADJ"
  | "END_BACKLOG"
  | "BOOK_TO_BILL"
  | "BACKLOG_COVERAGE_YRS"
  | "CFO"
  | "CAPEX"
  | "FCF"
  | "FCF_CONVERSION_PCT"
  | "CAPEX_INTENSITY_PCT"
  | "NOPAT"
  | "EQUITY"
  | "INVESTED_CAPITAL"
  | "ROCE_PCT"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

const COUNT_OR_UNIT_KEYS = new Set<FieldKey>([
  "ACTIVE_RIG_DAYS",
  "AVAILABLE_RIG_DAYS",
  "AVG_DAYRATE",
  "ACTIVE_FRAC_FLEETS",
  "FRAC_STAGES",
  "PRICE_PER_STAGE",
  "BEG_RIGS",
  "RIGS_ADDED",
  "RIGS_RETIRED",
  "END_RIGS",
  "BOOK_TO_BILL",
  "BACKLOG_COVERAGE_YRS",
  "NET_DEBT_EBITDA",
]);

function detectCountScaleFromText(label: string, key: FieldKey): number {
  const s = label.replace(/\u00A0/g, " ");
  // RT99-09: Dayrate ($/day) can be in ($000s/day), (USD '000/day), (NOK thousands/day), ($K/d), (CAD k/day)!
  if (key === "AVG_DAYRATE" || key === "PRICE_PER_STAGE") {
    if (/\(\s*(?:[$€£]|(?:US|C|CA|A|AU|R)\$|USD|CAD|AUD|CHF|NOK|EUR|GBP)?\s*(?:000s?|'000|k|thousands?)\s*(?:\/\s*(?:d(?:ay)?|stage))?\s*\)/i.test(s)) return 1e3;
    if (/(?:[$€£]|(?:US|C|CA)\$|USD|NOK|EUR|CAD)\s*(?:'000|000s?|k|thousands?)\s*\/\s*(?:d(?:ay)?|stage)\b/i.test(s)) return 1e3;
    return 1;
  }
  if (key === "ACTIVE_RIG_DAYS" || key === "AVAILABLE_RIG_DAYS" || key === "FRAC_STAGES") {
    if (/\(\s*(?:in\s+)?(?:thousands?|k|'000|000s?)\s*(?:days?|stages?)?\s*\)/i.test(s)) return 1e3;
    return 1;
  }
  return 1;
}

function detectRowScaleOverride(label: string, key: FieldKey, sheetScale = 1): number | undefined {
  if (COUNT_OR_UNIT_KEYS.has(key)) return detectCountScaleFromText(label, key);
  if (key === "REV_PER_FRAC_FLEET") {
    return detectMoneyScaleFromText(label) ?? sheetScale;
  }
  if (/\(\s*(?:[$€£]|C\$|US\$|NOK|EUR|CAD|USD)\s*(?:\/(?:day|stage|rig|fleet))?\s*\)/i.test(label)) {
    return 1;
  }
  return detectMoneyScaleFromText(label);
}

function isErrorToken(s: string): boolean {
  return /^#(?:DIV\/0!|N\/A|VALUE!|REF!|NAME\?|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!|ERROR!)$/i.test(s.trim());
}

function parseNumericToken(raw: string, isEuLocale = false): {
  value: number;
  fromPctString: boolean;
  hasInlineMult?: boolean;
  ccy?: string;
} | null {
  let s = raw.replace(/\u00A0/g, " ").trim();
  if (!s || isErrorToken(s)) return null;
  if (/^(?:n\/a|na|nm|n\.m\.|—|–|-|\*+|nil|none)$/i.test(s)) return null;

  const ccy = detectCurrencyFromText(s);
  let negative = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    negative = true;
    s = s.slice(1, -1).trim();
  }
  if (s.startsWith("-")) {
    negative = !negative;
    s = s.slice(1).trim();
  } else if (s.startsWith("+")) {
    s = s.slice(1).trim();
  }

  let fromPctString = false;
  if (s.endsWith("%")) {
    fromPctString = true;
    s = s.slice(0, -1).trim();
  }

  // Strip trailing unit tokens & trailing currency codes/symbols (longest-first)
  s = s.replace(/\s*(?:\/(?:day|d|stage|rig|fleet)|rig[- ]?days?|days?|rigs?|fleets?|stages?|yrs?|years?|x|×)$/i, "").trim();
  s = s.replace(/\s*(?:USD|CAD|EUR|GBP|NOK|AUD|BRL|CHF|JPY|[$€£¥])$/i, "").trim();

  // Strip leading currency symbols/codes
  s = s.replace(/^(?:US\$|CA\$|C\$|AU\$|A\$|R\$|USD|CAD|EUR|GBP|NOK|AUD|BRL|CHF|JPY|[$€£¥])\s*/i, "").trim();
  if (s.startsWith("-")) {
    negative = !negative;
    s = s.slice(1).trim();
  } else if (s.startsWith("+")) {
    s = s.slice(1).trim();
  }

  let mult = 1;
  let hasInlineMult = false;
  const suffM = s.match(/^([0-9][0-9.,\s]*)\s*([BMK])$/i);
  if (suffM) {
    s = suffM[1]!.trim();
    const u = suffM[2]!.toUpperCase();
    mult = u === "B" ? 1e9 : u === "M" ? 1e6 : 1e3;
    hasInlineMult = true;
  }

  s = s.replace(/\s+/g, "");
  if (!/^[0-9.,]+$/.test(s)) return null;

  if (isEuLocale) {
    if (s.includes(",") && s.includes(".")) {
      if (s.lastIndexOf(",") > s.lastIndexOf(".")) s = s.replace(/\./g, "").replace(",", ".");
      else s = s.replace(/,/g, "");
    } else if (s.includes(",")) {
      const parts = s.split(",");
      if (parts.length === 2 && (parts[0] === "0" || parts[1]!.length !== 3)) s = s.replace(",", ".");
      else s = s.replace(/,/g, "");
    } else if (/^\d{1,3}(?:\.\d{3})+$/.test(s)) {
      s = s.replace(/\./g, "");
    }
  } else {
    if (s.includes(",") && s.includes(".")) {
      if (s.lastIndexOf(",") > s.lastIndexOf(".")) s = s.replace(/\./g, "").replace(",", ".");
      else s = s.replace(/,/g, "");
    } else if (s.includes(",")) {
      const parts = s.split(",");
      if (parts.length === 2 && parts[1]!.length <= 2) s = s.replace(",", ".");
      else s = s.replace(/,/g, "");
    }
  }

  const n = Number(s);
  if (!Number.isFinite(n)) return null;
  return { value: (negative ? -n : n) * mult, fromPctString, hasInlineMult, ccy };
}

function detectPeriodLabel(raw: string): {
  label: string;
  ann: number;
  seq: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  isYtdOrPartial: boolean;
} | null {
  const s = raw.replace(/\u00A0/g, " ").trim();
  if (!s) return null;
  let m = s.match(/^(?:FY|CY|Year\s+Ended(?:\s+\w+\s+\d{1,2},?)?|Twelve\s+Months?\s+Ended(?:\s+\w+\s+\d{1,2},?)?)\s*['’]?(\d{2,4})(?:[EA])?$/i);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]) : Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 12, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^(20\d{2}|19\d{2})[EA]?$/);
  if (m) {
    const yr = Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 12, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^Q([1-4])\s*['’]?(\d{2,4})(?:[EA])?$/i) || s.match(/^(\d{4})\s*Q([1-4])$/i);
  if (m) {
    const isYrFirst = /^\d{4}/.test(s);
    const q = Number(isYrFirst ? m[2] : m[1]);
    const yrRaw = isYrFirst ? m[1]! : m[2]!;
    const yr = yrRaw.length === 2 ? 2000 + Number(yrRaw) : Number(yrRaw);
    return { label: s, ann: 4, seq: yr * 100 + q * 3, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^Three\s+Months?\s+Ended\s+(?:(\w+)\s+\d{1,2},?\s*)?(\d{4})$/i);
  if (m) {
    const yr = Number(m[2]);
    const mo = (m[1] ?? "").toLowerCase().slice(0, 3);
    const q = mo === "mar" ? 1 : mo === "jun" ? 2 : mo === "sep" ? 3 : 4;
    return { label: s, ann: 4, seq: yr * 100 + q * 3, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^([12])H\s*['’]?(\d{2,4})$/i) || s.match(/^H([12])\s*['’]?(\d{2,4})$/i);
  if (m) {
    const h = Number(m[1]);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    return { label: s, ann: 2, seq: yr * 100 + h * 6, seriesKey: "H", seqStep: yr * 2 + (h - 1), isYtdOrPartial: true };
  }
  m = s.match(/^(Six|Nine)\s+Months?\s+Ended\s+(?:\w+\s+\d{1,2},?\s*)?(\d{4})$/i);
  if (m) {
    const isNine = m[1]!.toLowerCase() === "nine";
    const yr = Number(m[2]);
    return { label: s, ann: isNine ? 12 / 9 : 2, seq: yr * 100 + (isNine ? 9 : 6), seriesKey: "YTD", seqStep: yr * 12 + (isNine ? 9 : 6), isYtdOrPartial: true };
  }
  m = s.match(/^(9M|6M|3M|YTD)\s*['’]?(\d{2,4})$/i);
  if (m) {
    const tag = m[1]!.toUpperCase();
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    const ann = tag === "9M" ? 12 / 9 : tag === "6M" ? 2 : tag === "3M" ? 4 : 1;
    return { label: s, ann, seq: yr * 100 + (tag === "9M" ? 9 : tag === "6M" ? 6 : 3), seriesKey: "YTD", seqStep: yr * 12 + (tag === "9M" ? 9 : tag === "6M" ? 6 : 3), isYtdOrPartial: true };
  }
  m = s.match(/^LTM\b|TTM\b/i);
  if (m) return { label: s, ann: 1, seq: 209912, seriesKey: "LTM", seqStep: 2099, isYtdOrPartial: false };
  return null;
}

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  hasInlineMult?: boolean;
  isAnnualized?: boolean;
  isQuarterly?: boolean;
  isMonths?: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex?: number;
  rawText: string;
  ref: OfsAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: OfsAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: OfsSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: OfsAuditRef }>;
  }>;
}

function classifyOfsRow(label: string): { key: FieldKey; priority: number; additive?: boolean; isStrongSignal?: boolean } | null {
  const low = label.replace(/\u00A0/g, " ").trim().toLowerCase();
  if (!low) return null;

  // Rig / Fleet Utilization, Revenue Efficiency & Dayrates
  if (/\b(?:revenue\s+efficiency|operating\s+efficiency)\b/i.test(low)) {
    return { key: "REV_EFFICIENCY_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:max(?:imum)?\s+contracted\s+revenues?|potential\s+contracted\s+revenues?)\b/i.test(low)) {
    return { key: "MAX_CONTRACTED_REV", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:rig|fleet|drilling|drillship|jack-?up|semisubmersible|frac\s+fleet)\s+utilization(?:\s+rate)?\b|\butilization\s*\(%\)/i.test(low)) {
    return { key: "RIG_UTIL_PCT", priority: 4, isStrongSignal: /\b(?:rig|drillship|jack-?up|semisub|frac|drilling)\b/i.test(low) };
  }
  // RT99-05: Match Transocean's exact "Total Fleet Average Daily Revenue" as AVG_DAYRATE!
  if (/\b(?:average\s+)?(?:daily\s+)?day[- ]?rate\b|\b(?:total\s+fleet\s+)?average\s+daily\s+revenue(?:\s+per\s+rig)?\b/i.test(low)) {
    return { key: "AVG_DAYRATE", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:active|contracted|operating|billed|working)\s+(?:rig\s+)?days?\b/i.test(low)) {
    return { key: "ACTIVE_RIG_DAYS", priority: 4, isStrongSignal: /\brig\b/i.test(low) };
  }
  if (/\b(?:available|marketed|total\s+fleet)\s+(?:rig\s+)?days?\b/i.test(low)) {
    return { key: "AVAILABLE_RIG_DAYS", priority: 4, isStrongSignal: /\brig\b/i.test(low) };
  }

  // Frac / Pressure Pumping Economics (match per-fleet / per-stage BEFORE fleet/stage counts!)
  if (/\b(?:revenue|annualized\s+revenue|quarterly\s+revenue)\s+per\s+(?:active\s+)?(?:frac\s+)?fleet\b/i.test(low)) {
    return { key: "REV_PER_FRAC_FLEET", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:active\s+)?(?:frac|hydraulic\s+fracturing|pressure\s+pumping)\s+fleets?\b/i.test(low) && !/\b(?:revenue|rev\b|per\s+(?:active\s+)?(?:frac\s+)?fleet|util|%)\b/i.test(low)) {
    return { key: "ACTIVE_FRAC_FLEETS", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:price|revenue)\s+per\s+(?:frac\s+)?stage\b/i.test(low)) {
    return { key: "PRICE_PER_STAGE", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:frac\s+stages?|stages?\s+completed)\b/i.test(low) && !/\b(?:price|revenue|rev\b|per\s+(?:frac\s+)?stage)\b/i.test(low)) {
    return { key: "FRAC_STAGES", priority: 4, isStrongSignal: true };
  }

  // Rig / Fleet Count Rollforward (RT99-04: bare "Fleet"/"Vessels" is NOT a strong OFS signal — only rig/drillship/jack-up/frac!)
  if (/\b(?:rigs?|drillships?|jack-?ups?|fleets?|vessels?)\b/i.test(low) && !/\b(?:days?|util|%|day[- ]?rate|rev|per\s+fleet|per\s+rig|cost|capex|aircraft|plane|jet)\b/i.test(low)) {
    const isOfsAsset = /\b(?:rigs?|drillships?|jack-?ups?|semisub|frac)\b/i.test(low);
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_RIGS", priority: 4, isStrongSignal: isOfsAsset };
    if (/\b(?:newbuilds?|additions?|reactivations?|acquired|delivered)\b/i.test(low)) return { key: "RIGS_ADDED", priority: 4, isStrongSignal: isOfsAsset };
    if (/\b(?:stacked|cold[- ]stacked|retired|scrapped|disposed|sold)\b/i.test(low)) return { key: "RIGS_RETIRED", priority: 4, isStrongSignal: isOfsAsset };
    if (/\b(?:ending|closing|end\.?)\b/i.test(low)) return { key: "END_RIGS", priority: 4, isStrongSignal: isOfsAsset };
  }

  // Backlog Rollforward, Inbound Orders & Book-to-Bill (RT99-04: bare backlog/book-to-bill is NOT a strong OFS signal unless OFS-qualified!)
  const isOfsQualified = /\b(?:subsea|drilling|offshore|oilfield|well|rig|frac|surface\s+tech|iet\b)\b/i.test(low);
  if (/\bbook[- ]?to[- ]?bill(?:\s+ratio)?\b/i.test(low)) return { key: "BOOK_TO_BILL", priority: 4, isStrongSignal: isOfsQualified };
  if (/\bbacklog\s+coverage\b/i.test(low)) return { key: "BACKLOG_COVERAGE_YRS", priority: 4, isStrongSignal: isOfsQualified };
  if (/\b(?:backlog|rpo|order\s+book)\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_BACKLOG", priority: 4, isStrongSignal: isOfsQualified };
    if (/\b(?:revenue\s+recognized|burn|converted\s+to\s+rev)\b/i.test(low)) return { key: "BACKLOG_REV_REC", priority: 4, isStrongSignal: isOfsQualified };
    if (/\b(?:fx|foreign\s+exchange|scope|adjustments?|revisions?)\b/i.test(low)) return { key: "BACKLOG_FX_ADJ", priority: 4, isStrongSignal: isOfsQualified };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_BACKLOG", priority: /\b(?:ending|closing)\b/i.test(low) ? 4 : 3, isStrongSignal: isOfsQualified };
  }
  if (/\b(?:inbound\s+orders?|new\s+orders?|contract\s+awards?|order\s+intake|bookings?)\b/i.test(low) && !/\b(?:backlog|book[- ]?to[- ]?bill|ratio)\b/i.test(low)) {
    return { key: "INBOUND_ORDERS", priority: 4, isStrongSignal: isOfsQualified };
  }

  // Geographic Mix (RT99-08: exclude operating income/ebit/ebitda/capex/backlog/D&A & sum Halliburton/SLB international sub-regions additively!)
  const nonRevExclusion = /\b(?:%|mix|share|margin|operating\s+(?:income|profit|loss|expenses?)|op\s+inc|ebitda|ebit\b|income|capex|backlog|d\s*&\s*a|depreciation|amortization|impairment|expenses?|assets?|days?|util|day[- ]?rate|cost|fleet|stage|orders?)\b/i;
  if (/\binternational\s+(?:revenue\s+)?(?:mix|share|%)\b/i.test(low)) return { key: "INTERNATIONAL_MIX_PCT", priority: 4 };
  if (/\bnorth\s+america(?:\s+(?:revenues?|sales))?\b/i.test(low) && !nonRevExclusion.test(low)) {
    return { key: "NORTH_AMERICA_REV", priority: 4 };
  }
  if (/\binternational(?:\s+(?:revenues?|sales))?\b/i.test(low) && !nonRevExclusion.test(low)) {
    return { key: "INTERNATIONAL_REV", priority: 4 };
  }
  if (/\b(?:latin\s+america|europe\s*\/\s*africa(?:\s*\/\s*cis)?|europe\s+(?:and|&)\s+africa|middle\s+east\s*\/\s*asia|middle\s+east\s+(?:and|&)\s+asia|middle\s+east|asia\s+pacific|\bapac\b)\b/i.test(low) && !nonRevExclusion.test(low)) {
    return { key: "INTERNATIONAL_REV", priority: 2, additive: true };
  }

  // Contract Drilling Revenue & Segment Revenues (RT99-01 & RT99-08: additive segment buckets for BKR/SLB/TechnipFMC/NOV + D&A/OpInc exclusion!)
  if (/\bcontract\s+drilling\s+(?:revenues?|sales)\b/i.test(low)) {
    return { key: "CONTRACT_DRILLING_REV", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:well\s+construction|drilling\s+(?:and|&)\s+evaluation|drilling\s+services?|land\s+drilling|offshore\s+drilling)\s*(?:revenues?|sales)?\b/i.test(low) && !nonRevExclusion.test(low)) {
    return { key: "DRILLING_WELL_REV", priority: 4, additive: true, isStrongSignal: true };
  }
  if (/\b(?:completion\s+(?:and|&)\s+production|reservoir\s+performance|pressure\s+pumping|production\s+systems?|well\s+completion)\s*(?:revenues?|sales)?\b/i.test(low) && !nonRevExclusion.test(low)) {
    return { key: "COMPLETION_PROD_REV", priority: 4, additive: true, isStrongSignal: true };
  }
  if (/\b(?:subsea(?:\s+(?:and|&)\s+surface)?|surface\s+technologies?|oilfield\s+(?:services?\s+(?:and|&)\s+)?equipment|industrial\s+(?:and|&)\s+energy\s+technology|\biet\b|energy\s+equipment|energy\s+products?\s+(?:and|&)\s+services?)\s*(?:revenues?|sales)?\b/i.test(low) && !nonRevExclusion.test(low)) {
    return { key: "SUBSEA_EQUIP_REV", priority: 4, additive: true, isStrongSignal: true };
  }
  if (/\b(?:digital\s+(?:and|&)\s+integration|seismic|other\s+(?:oilfield\s+)?(?:operating\s+)?revenues?)\b/i.test(low) && !nonRevExclusion.test(low)) {
    return { key: "DIGITAL_OTHER_REV", priority: 3, additive: true, isStrongSignal: /\bdigital\s+(?:and|&)\s+integration|seismic\b/i.test(low) };
  }
  if (/\b(?:total\s+(?:consolidated\s+)?(?:revenues?|sales)|consolidated\s+(?:revenues?|sales)|net\s+revenues?)\b/i.test(low) && !/\b(?:drilling|subsea|backlog|contracted|%|margin|efficiency)\b/i.test(low)) {
    return { key: "TOTAL_REV", priority: 4 };
  }

  // Cost of Services, Gross Profit, Operating Income, D&A, Adjusted EBITDA
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low)) return { key: "GROSS_MARGIN_PCT", priority: 4 };
  if (/\bgross\s+profit\b/i.test(low) && !/%|\bmargin\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\b(?:cost\s+of\s+(?:services?(?:\s+(?:and|&)\s+sales)?|revenues?|sales|goods\s+sold)|\bcogs\b)\b/i.test(low) && !/%|\bmargin\b/i.test(low)) {
    return { key: "COST_OF_SERVICES", priority: 4 };
  }
  if (/\b(?:operating\s+(?:income\s+)?margin|ebit\s+margin)\b/i.test(low)) return { key: "OP_MARGIN_PCT", priority: 4 };
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low)) return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 4 };
  // Match EBITDA_ADJ BEFORE ADJ_EBITDA!
  if (/\b(?:ebitda\s+adj(?:ustments?)?|impairments?\s*(?:&|and)\s*restructuring|special\s+(?:charges?|items?))\b/i.test(low)) {
    return { key: "EBITDA_ADJ", priority: 3 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/\b(?:margin|%|ratio|debt|leverage|adjustments?|conversion)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:operating\s+(?:income|earnings?|profit)|\bebit\b)\b/i.test(low) && !/\b(?:margin|%|cash\s+flow|cfo|efficiency)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|d\s*&\s*a|dd&a)\b/i.test(low)) return { key: "DA", priority: 3 };

  // Cash Flow, CapEx, FCF, ROCE, Debt, Cash, Leverage
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low)) return { key: "FCF_CONVERSION_PCT", priority: 4 };
  if (/\b(?:capex|capital\s+expenditures?)\s+(?:intensity|%|\s+of\s+rev)\b/i.test(low)) return { key: "CAPEX_INTENSITY_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low)) return { key: "CFO", priority: 4 };
  if (/\b(?:capital\s+expenditures?|\bcapex\b|additions?\s+to\s+pp&?e)\b/i.test(low) && !/\b(?:intensity|%)\b/i.test(low)) return { key: "CAPEX", priority: 4 };
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/\b(?:conversion|%|ratio)\b/i.test(low)) return { key: "FCF", priority: 4 };

  if (/\b(?:roce|return\s+on\s+capital\s+employed)\b/i.test(low)) return { key: "ROCE_PCT", priority: 4 };
  if (/\b(?:nopat|net\s+operating\s+profit\s+after\s+tax|after-?tax\s+(?:operating\s+income|ebit))\b/i.test(low)) return { key: "NOPAT", priority: 4 };
  if (/\b(?:invested\s+capital|capital\s+employed)\b/i.test(low) && !/\b(?:return|roce|%)\b/i.test(low)) return { key: "INVESTED_CAPITAL", priority: 4 };
  if (/\b(?:total\s+)?(?:stockholders?'?|shareholders?'?)\s+equity\b/i.test(low) && !/\b(?:return|roe|%)\b/i.test(low)) return { key: "EQUITY", priority: 3 };

  if (/\b(?:net\s+debt\s*\/\s*(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?|net\s+debt\s+to\s+ebitda)\b/i.test(low)) return { key: "NET_DEBT_EBITDA", priority: 4 };
  if (/\bnet\s+debt\b/i.test(low) && !/\b(?:ebitda|ratio|leverage|\/)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:corporate\s+)?debt|total\s+borrowings?)\b/i.test(low) && !/\b(?:net|ebitda|ratio|leverage|long-?term|short-?term)\b/i.test(low)) return { key: "TOTAL_DEBT", priority: 4 };
  if (/\b(?:(?:total\s+)?short-?term\s+debt|(?:total\s+)?long-?term\s+debt)\b/i.test(low) && !/\b(?:net|ebitda|ratio|leverage)\b/i.test(low)) return { key: "TOTAL_DEBT", priority: 2, additive: true };
  if (/\b(?:cash\s+(?:and|&)\s+cash\s+equivalents?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/\b(?:flow|from\s+operat)\b/i.test(low)) return { key: "CASH", priority: 4 };

  return null;
}

// RT99-04: Expand OFS issuers, tickers & real 10-K segment labels, and exclude Airlines/EPC/Defense/Offshore Wind!
const EXPLICIT_OFS_ISSUER_OR_TERM_RE =
  /\b(?:schlumberger|\bslb\b|halliburton|\bhal\b|baker\s+hughes|\bbkr\b|\bnov\s+inc\.?|technipfmc|\bfti\b|weatherford|\bwfrd\b|championx|\bchx\b|helmerich\s*&\s*payne|patterson-?uti|\bpten\b|transocean|valaris|noble\s+corp|seadrill|\bsdrl\b|borr\s+drilling|\bborr\b|tidewater|\btdw\b|liberty\s+energy|\blbrt\b|propetro|\bpump\b|subsea\s*7|saipem|oilfield\s+services?|contract\s+drilling|offshore\s+drilling|drillship|jack-?up|semisubmersible|active\s+frac\s+fleet|frac\s+fleet|pressure\s+pumping|well\s+construction|drilling\s+(?:and|&)\s+evaluation|completion\s+(?:and|&)\s+production|reservoir\s+performance|production\s+systems?|subsea\s+technologies?|surface\s+technologies?|oilfield\s+services?\s+(?:and|&)\s+equipment|energy\s+products?\s+(?:and|&)\s+services?|revenue\s+efficiency)\b/i;

function detectOfsSubsector(bannerText: string, corpus: string): OfsSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[OfsSubsector, number]> = [
    ["OFFSHORE_DRILLER_SUBSEA", scoreFor(/\b(?:transocean|valaris|noble\s+corp|seadrill|borr\s+drilling|tidewater|subsea\s*7|saipem|technipfmc|offshore\s+drilling|drillship|jack-?up|semisubmersible|day[- ]?rate|revenue\s+efficiency|contract\s+drilling)\b/i)],
    ["ONSHORE_DRILLING_FRAC", scoreFor(/\b(?:helmerich|patterson-?uti|liberty\s+energy|propetro|frac\s+fleet|frac\s+stages?|pressure\s+pumping|land\s+drilling)\b/i)],
    ["DIVERSIFIED_OFS_MAJOR", scoreFor(/\b(?:schlumberger|\bslb\b|halliburton|baker\s+hughes|weatherford|well\s+construction|reservoir\s+performance|digital\s+(?:and|&)\s+integration|completion\s+(?:and|&)\s+production|drilling\s+(?:and|&)\s+evaluation)\b/i)],
    ["ENERGY_EQUIPMENT_OEM", scoreFor(/\b(?:\bnov\s+inc\.?|championx|oilfield\s+equipment|surface\s+technologies?|energy\s+equipment|energy\s+products?\s+(?:and|&)\s+services?|book[- ]?to[- ]?bill)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_OFS_DRILLING";
}

function isNonOfsSheet(bannerText: string, corpus: string): boolean {
  const combined = `${bannerText} ${corpus}`.toLowerCase();
  if (/\b(?:offshore\s+wind|wtiv\b|wind\s+turbine|monopile|cadeler|orsted)\b/i.test(combined)) return true;
  if (EXPLICIT_OFS_ISSUER_OR_TERM_RE.test(combined)) return false;
  // Reject Airlines, EPC/Construction, Defense/Aerospace, Upstream E&P (ASC 932), Refiners, Mining, Timber, REITs, Banks, Insurance, SaaS!
  const nonOfsHits = [
    /\b(?:delta\s+air|united\s+airlines|american\s+airlines|southwest\s+airlines|lufthansa|ryanair|aircraft|available\s+seat\s+miles|\basm\b|rasm\b|casm\b|load\s+factor)\b/i,
    /\b(?:fluor\b|jacobs\b|quanta\s+services|aecom|kbr\b|emcor|epc\b|engineering\s+and\s+construction|aggregates|ready-?mix)\b/i,
    /\b(?:lockheed\s+martin|northrop\s+grumman|raytheon|\brtx\b|general\s+dynamics|boeing|aeronautics|defense\s+backlog|funded\s+backlog|unfunded\s+backlog|f-?35|missiles?\s+and\s+fire\s+control|aerospace\s+systems?)\b/i,
    /\b(?:boe\/d|mcf\/d|mbbl|proved\s+reserves|smog\b|asc\s*932|lifting\s+cost|finding\s+and\s+development|crack\s+spread)\b/i,
    /\b(?:all-?in\s+sustaining\s+cost|\baisc\b|gold\s+equivalent|ounces?\s+produced|stumpage|sawlog|pulpwood|timberland)\b/i,
    /\b(?:same-?store\s+noi|ffo\s+per\s+share|affo\s+per\s+share|cet1\b|net\s+interest\s+margin|naic\s+rbc|solvency\s+ii|policyholder\s+benefits?)\b/i,
    /\b(?:annual\s+recurring\s+revenue|\barr\b|net\s+dollar\s+retention|\bndr\b|same-?store\s+sales)\b/i,
  ].filter((re) => re.test(combined)).length;
  return nonOfsHits >= 1;
}

function normalizePct(
  entry: RawCellEntry,
  key: FieldKey,
  rowUsesPoints: boolean,
  expectedPct?: number,
): number {
  if (entry.isPercentFmt) return entry.value * 100;
  if (entry.fromPctString) return entry.value;

  if (expectedPct !== undefined && Number.isFinite(expectedPct)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const errPts = Math.abs(asPoints - expectedPct);
    const errDec = Math.abs(asDecimal - expectedPct);
    if (errPts < errDec * 0.25 && errPts <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asPoints;
    if (errDec < errPts * 0.25 && errDec <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asDecimal;
  }

  if (key === "FCF_CONVERSION_PCT" && entry.value > 0 && entry.value <= 2.5 && !rowUsesPoints) {
    return entry.value * 100;
  }
  if (rowUsesPoints && Math.abs(entry.value) >= 0.25) return entry.value;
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
    "INTERNATIONAL_MIX_PCT",
    "RIG_UTIL_PCT",
    "REV_EFFICIENCY_PCT",
    "GROSS_MARGIN_PCT",
    "OP_MARGIN_PCT",
    "ADJ_EBITDA_MARGIN_PCT",
    "FCF_CONVERSION_PCT",
    "CAPEX_INTENSITY_PCT",
    "ROCE_PCT",
  ];
  for (const pk of pctKeys) {
    let hasPoints = false;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) > (pk === "FCF_CONVERSION_PCT" ? 3.0 : 1.0)) {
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
        if (/^\d{1,3}(?:\.\d{3})+,\d+%?$/.test(rawStr) || /^(?:[€£$]?\s*)?\d+,\d{1,2}%?$/.test(rawStr)) euHits++;
        if (/^\d{1,3}(?:,\d{3})+\.\d+%?$/.test(rawStr) || /^(?:[€£$]?\s*)?\d+\.\d{1,2}%?$/.test(rawStr)) usHits++;
      }
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, {
        raw: rawStr,
        num: typeof effVal === "number" && Number.isFinite(effVal) ? effVal : undefined,
        isPercentFmt: Boolean(cell.isPercentFmt) || (typeof cell.numFmt === "string" && cell.numFmt.includes("%")),
        ccy: detectCurrencyFromText(cell.numFmt || rawStr),
        addr,
        err: cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || isErrorToken(rawStr),
      });
    }

    if (maxRow === 0 || maxCol === 0) continue;

    let headerRow = -1;
    let periodCols: Array<{ col: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let r = 1; r <= Math.min(maxRow, 10); r++) {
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

    let bannerText = sheet.name;
    for (let r = 1; r <= Math.min(maxRow, headerRow); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw) bannerText += " " + cell.raw;
      }
    }
    const corpus = allTexts.join(" | ");
    if (isNonOfsSheet(bannerText, corpus)) continue;

    const isEuLocale = euHits > usHits;
    const sheetScale = detectMoneyScaleFromText(bannerText) ?? 1;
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
      formulaErrors: [] as Array<{ label: string; raw: string; ref: OfsAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let strongSignals = 0;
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
        const secScale = detectMoneyScaleFromText(label);
        if (secScale !== undefined) currentSectionScale = secScale;
        continue;
      }

      const cls = classifyOfsRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal } = cls;
      if (isStrongSignal) strongSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale) ??
        (!COUNT_OR_UNIT_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: OfsAuditRef = { sheet: sheet.name, address: cell.addr, label };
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

        const rowLabelCcy = detectCurrencyFromText(label);
        ccy = ccy || rowLabelCcy;
        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          hasInlineMult,
          isAnnualized: /\bannualiz/i.test(label),
          isQuarterly: /\bquarterly\b/i.test(label),
          isMonths: /\b(?:months?|mos?\.?)\b/i.test(label),
          ccy,
          rowScaleOverride,
          rowIndex: r,
          rawText: cell.raw || String(val),
          ref,
          priority,
          additive,
          sourceRefs: [ref],
        };
        if (!existing) {
          pb.fields.set(key, nextEntry);
        } else if (priority > existing.priority) {
          pb.fields.set(key, nextEntry);
        } else if (priority === existing.priority && additive && existing.additive) {
          const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? sheetScale);
          const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? sheetScale);
          existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }

    const hasExplicitTitle = EXPLICIT_OFS_ISSUER_OR_TERM_RE.test(bannerText);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectOfsSubsector(bannerText, corpus),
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
    for (const r of t.rows) allParts.push(r.label);
  }
  const bannerText = bannerParts.join("\n");
  const fullText = allParts.join("\n");
  if (!fullText || isNonOfsSheet(bannerText, fullText)) return [];
  if (!EXPLICIT_OFS_ISSUER_OR_TERM_RE.test(fullText)) return [];

  const moneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: OfsAuditRef }> }>();
  let strongSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const tblScale = detectMoneyScaleFromText(tblBanner) ?? moneyScale;
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const cls = classifyOfsRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, tblScale) ??
        (!COUNT_OR_UNIT_KEYS.has(cls.key) && tblScale !== moneyScale ? tblScale : undefined);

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
        const ref: OfsAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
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
        const existing = pb.fields.get(cls.key);
        const nextEntry: RawCellEntry = {
          value: parsed.value,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: Boolean(parsed.hasInlineMult),
          isAnnualized: /\bannualiz/i.test(row.label),
          isQuarterly: /\bquarterly\b/i.test(row.label),
          isMonths: /\b(?:months?|mos?\.?)\b/i.test(row.label),
          ccy: parsed.ccy || detectCurrencyFromText(row.label),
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
          const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
          const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
          existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }
  }

  const periods = [...periodMap.values()].sort((a, b) => a.seq - b.seq);
  if (periods.length === 0 || strongSignals < 2) return [];

  return [
    {
      sheetName: "PDF_OFS_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectOfsSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runOilfieldServicesDrillingAudit(
  input: OfsAuditInput,
  opts?: OfsAuditOptions,
): OfsDrillingAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "ofs_schedule.xlsx";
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
        subsector: "GENERAL_OFS_DRILLING",
        subsectorLabel: formatOfsSubsectorLabel("GENERAL_OFS_DRILLING"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: OfsAuditCheck[] = [];
  const schedule: OfsPeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `OFS-${checkIdx++}`;

  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(scale * 0.5, Math.abs(mag) * 0.005, 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const countTol = (mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat === 0) return fpFloor;
    return Math.max(Math.abs(mag) * 0.005, 0.5);
  };

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const sym = formatOfsCurrencySymbol(ccy);
    const pushCheck = (chk: Omit<OfsAuditCheck, "id" | "currency">) => {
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
      sched: OfsPeriodSchedule;
      begBacklogRef?: OfsAuditRef;
      endBacklogRef?: OfsAuditRef;
      begRigsRef?: OfsAuditRef;
      endRigsRef?: OfsAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): OfsAuditRef[] => {
        const out: OfsAuditRef[] = [];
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
      const getP = (k: FieldKey, expPct?: number): number | undefined => {
        const e = f.get(k);
        return e ? normalizePct(e, k, tbl.rowPctUsesPoints.get(k) ?? false, expPct) : undefined;
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "OFS_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula Error in ${fe.label}`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluated to ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      const drillingWellRevenue = getM("DRILLING_WELL_REV");
      const completionProdRevenue = getM("COMPLETION_PROD_REV");
      const subseaEquipmentRevenue = getM("SUBSEA_EQUIP_REV");
      const digitalOtherRevenue = getM("DIGITAL_OTHER_REV");
      const northAmericaRevenue = getM("NORTH_AMERICA_REV");
      const internationalRevenue = getM("INTERNATIONAL_REV");
      const totalRevenue = getM("TOTAL_REV");

      const activeRigDays = getC("ACTIVE_RIG_DAYS");
      const availableRigDays = getC("AVAILABLE_RIG_DAYS");
      const avgDayrate = getC("AVG_DAYRATE");
      const contractDrillingRevenue = getM("CONTRACT_DRILLING_REV");
      const maxContractedRevenue = getM("MAX_CONTRACTED_REV");

      const activeFracFleets = getC("ACTIVE_FRAC_FLEETS");
      const revPerFracFleet = getM("REV_PER_FRAC_FLEET");
      const fracStages = getC("FRAC_STAGES");
      const pricePerStage = getC("PRICE_PER_STAGE");

      const begRigs = getC("BEG_RIGS");
      const rigsAdded = getC("RIGS_ADDED");
      const rigsRetired = getC("RIGS_RETIRED");
      const endRigs = getC("END_RIGS");

      const costOfServices = getM("COST_OF_SERVICES");
      const grossProfit = getM("GROSS_PROFIT");
      const operatingIncome = getM("OP_INCOME");
      const depreciationAmort = getM("DA");
      const ebitdaAdjustments = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const begBacklog = getM("BEG_BACKLOG");
      const inboundOrders = getM("INBOUND_ORDERS");
      const backlogRevRecognized = getM("BACKLOG_REV_REC");
      const backlogFxAdj = getM("BACKLOG_FX_ADJ");
      const endBacklog = getM("END_BACKLOG");
      const bookToBill = getC("BOOK_TO_BILL");
      const backlogCoverageYears = getC("BACKLOG_COVERAGE_YRS");

      const operatingCashFlow = getM("CFO");
      const capex = getM("CAPEX");
      const freeCashFlow = getM("FCF");
      const nopat = getM("NOPAT");
      const stockholdersEquity = getM("EQUITY");
      const investedCapital = getM("INVESTED_CAPITAL");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getC("NET_DEBT_EBITDA");

      // Strict non-negative physical/regulatory domain guards (RT99-14 explicit units + RT99-24 RIGS_ADDED guard!)
      const nonNegPairs: Array<[FieldKey, string, number | undefined, OfsAuditCheck["unit"]]> = [
        ["ACTIVE_RIG_DAYS", "Active Rig Days", activeRigDays, "DAYS"],
        ["AVAILABLE_RIG_DAYS", "Available Rig Days", availableRigDays, "DAYS"],
        ["AVG_DAYRATE", "Average Daily Dayrate", avgDayrate, "PER_UNIT"],
        ["ACTIVE_FRAC_FLEETS", "Active Frac Fleets", activeFracFleets, "COUNT"],
        ["FRAC_STAGES", "Frac Stages Completed", fracStages, "COUNT"],
        ["BEG_RIGS", "Beginning Rig/Fleet Count", begRigs, "COUNT"],
        ["RIGS_ADDED", "Rig / Fleet Additions", rigsAdded, "COUNT"],
        ["END_RIGS", "Ending Rig/Fleet Count", endRigs, "COUNT"],
        ["BEG_BACKLOG", "Beginning Backlog", begBacklog, "MONEY"],
        ["END_BACKLOG", "Ending Backlog", endBacklog, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "OFS_DOMAIN_PROOF",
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
      if (activeRigDays !== undefined && availableRigDays !== undefined && activeRigDays > availableRigDays) {
        pushCheck({
          kind: "OFS_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Active Rig Days Exceeds Available Rig Days`,
          detail: `Active Rig Days (${fmtNum(activeRigDays, 0)}) cannot exceed Available Rig Days (${fmtNum(availableRigDays, 0)}).`,
          expectedValue: availableRigDays,
          actualValue: activeRigDays,
          variance: activeRigDays - availableRigDays,
          unit: "DAYS",
          refs: refsOf("ACTIVE_RIG_DAYS", "AVAILABLE_RIG_DAYS"),
        });
      }

      // Compute expected % for disambiguation
      const expIntlMix = internationalRevenue !== undefined && totalRevenue && totalRevenue > 0 ? (internationalRevenue / totalRevenue) * 100 : undefined;
      const internationalMixPct = getP("INTERNATIONAL_MIX_PCT", expIntlMix);

      const expRigUtil = activeRigDays !== undefined && availableRigDays && availableRigDays > 0 ? (activeRigDays / availableRigDays) * 100 : undefined;
      const rigUtilizationPct = getP("RIG_UTIL_PCT", expRigUtil);

      const drillingRevTarget = contractDrillingRevenue ?? drillingWellRevenue ?? totalRevenue;
      const expRevEff = drillingRevTarget !== undefined && maxContractedRevenue && maxContractedRevenue > 0 ? (drillingRevTarget / maxContractedRevenue) * 100 : undefined;
      const revenueEfficiencyPct = getP("REV_EFFICIENCY_PCT", expRevEff);

      const expGmPct = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGmPct);

      const expOpMargin = operatingIncome !== undefined && totalRevenue && totalRevenue > 0 ? (operatingIncome / totalRevenue) * 100 : undefined;
      const operatingMarginPct = getP("OP_MARGIN_PCT", expOpMargin);

      const expEbitdaMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbitdaMargin);

      const expFcfConv = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONVERSION_PCT", expFcfConv);

      const expCapexInt = capex !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(capex) / totalRevenue) * 100 : undefined;
      const capexIntensityPct = getP("CAPEX_INTENSITY_PCT", expCapexInt);

      // RT99-07: Require cashAndEquivalents when computing Debt + Equity - Cash (never silently assume cash = 0!)
      const effInvestedCap =
        investedCapital ??
        (totalDebt !== undefined && stockholdersEquity !== undefined && cashAndEquivalents !== undefined
          ? totalDebt + stockholdersEquity - cashAndEquivalents
          : undefined);
      const prevIcPeriod = periodSchedulesForTable.find((p) => p.seriesKey === pb.seriesKey && p.seqStep === pb.seqStep - 1);
      const prevIc = prevIcPeriod?.sched.investedCapital;
      const avgInvestedCap = effInvestedCap !== undefined && prevIc !== undefined ? (prevIc + effInvestedCap) / 2 : undefined;
      const roceLabel = f.get("ROCE_PCT")?.ref.label ?? "";
      const roceRequiresAvg = /\b(?:avg\.?|average)\b/i.test(roceLabel);
      const expRoceEnd = nopat !== undefined && effInvestedCap && effInvestedCap > 0 ? ((nopat * pb.ann) / effInvestedCap) * 100 : undefined;
      const expRoceAvg = nopat !== undefined && avgInvestedCap && avgInvestedCap > 0 ? ((nopat * pb.ann) / avgInvestedCap) * 100 : undefined;
      const expRoce = roceRequiresAvg && expRoceAvg !== undefined ? expRoceAvg : (expRoceEnd ?? expRoceAvg);
      const rocePct = getP("ROCE_PCT", expRoce);

      // 1. OFS_REV_MIX_PROOF (RT99-01: count total distinct additive segment lines so BKR/SLB/TechnipFMC/NOV all cross-foot!)
      const segKeys: FieldKey[] = ["CONTRACT_DRILLING_REV", "DRILLING_WELL_REV", "COMPLETION_PROD_REV", "SUBSEA_EQUIP_REV", "DIGITAL_OTHER_REV"];
      const segLineCount = segKeys.reduce((acc, k) => {
        const e = f.get(k);
        return acc + (e ? (e.sourceRefs?.length ?? 1) : 0);
      }, 0);
      if (totalRevenue !== undefined && segLineCount >= 2) {
        const expRev =
          (contractDrillingRevenue ?? 0) +
          (drillingWellRevenue ?? 0) +
          (completionProdRevenue ?? 0) +
          (subseaEquipmentRevenue ?? 0) +
          (digitalOtherRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Revenue Segment Mix Cross-Foot`,
          detail: ok
            ? `OFS segment revenues sum to ${formatOfsMoney(expRev, ccy)}, matching Total Revenue ${formatOfsMoney(totalRevenue, ccy)}.`
            : `OFS segment revenues sum to ${formatOfsMoney(expRev, ccy)} vs reported Total Revenue ${formatOfsMoney(totalRevenue, ccy)} (variance ${formatOfsMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CONTRACT_DRILLING_REV", "DRILLING_WELL_REV", "COMPLETION_PROD_REV", "SUBSEA_EQUIP_REV", "DIGITAL_OTHER_REV", "TOTAL_REV"),
        });
      }

      // 2. OFS_GEO_MIX_PROOF: North America + International = Total Revenue & International Mix %
      if (northAmericaRevenue !== undefined && internationalRevenue !== undefined && totalRevenue !== undefined) {
        const expGeo = northAmericaRevenue + internationalRevenue;
        const diff = totalRevenue - expGeo;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expGeo)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_GEO_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Geographic Mix (North America + International = Total Revenue)`,
          detail: ok
            ? `North America (${formatOfsMoney(northAmericaRevenue, ccy)}) + International (${formatOfsMoney(internationalRevenue, ccy)}) = ${formatOfsMoney(expGeo, ccy)}, matching Total Revenue.`
            : `North America + International (${formatOfsMoney(expGeo, ccy)}) differs from Total Revenue (${formatOfsMoney(totalRevenue, ccy)}) by ${formatOfsMoney(diff, ccy)}.`,
          expectedValue: expGeo,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("NORTH_AMERICA_REV", "INTERNATIONAL_REV", "TOTAL_REV"),
        });
      }
      if (internationalRevenue !== undefined && totalRevenue && totalRevenue > 0 && internationalMixPct !== undefined) {
        const expMix = (internationalRevenue / totalRevenue) * 100;
        const diff = internationalMixPct - expMix;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "OFS_GEO_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: International Revenue Mix % Proof`,
          detail: ok
            ? `International Mix ${fmtNum(internationalMixPct, 1)}% matches International ÷ Total Revenue (${fmtNum(expMix, 1)}%).`
            : `Reported International Mix ${fmtNum(internationalMixPct, 1)}% differs from implied ${fmtNum(expMix, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expMix,
          actualValue: internationalMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("INTERNATIONAL_REV", "TOTAL_REV", "INTERNATIONAL_MIX_PCT"),
        });
      }

      // 3. OFS_RIG_REV_PROOF: Active Rig Days × Avg Dayrate = Contract Drilling Revenue
      if (activeRigDays !== undefined && activeRigDays > 0 && avgDayrate !== undefined && avgDayrate >= 0 && drillingRevTarget !== undefined) {
        const expDrillRev = activeRigDays * avgDayrate;
        const diff = drillingRevTarget - expDrillRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(drillingRevTarget), Math.abs(expDrillRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_RIG_REV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Active Rig Days × Avg Dayrate = Contract Drilling Revenue`,
          detail: ok
            ? `${fmtNum(activeRigDays, 0)} rig days × ${sym}${fmtNum(avgDayrate, 0)}/day = ${formatOfsMoney(expDrillRev, ccy)}, tying Drilling Revenue ${formatOfsMoney(drillingRevTarget, ccy)}.`
            : `Active Rig Days × Dayrate = ${formatOfsMoney(expDrillRev, ccy)} vs reported Drilling Revenue ${formatOfsMoney(drillingRevTarget, ccy)} (variance ${formatOfsMoney(diff, ccy)}).`,
          expectedValue: expDrillRev,
          actualValue: drillingRevTarget,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("ACTIVE_RIG_DAYS", "AVG_DAYRATE", "CONTRACT_DRILLING_REV", "DRILLING_WELL_REV", "TOTAL_REV"),
        });
      }

      // 4. OFS_RIG_UTIL_PROOF: Active ÷ Available Rig Days × 100 = Fleet Utilization % & Revenue Efficiency %
      if (activeRigDays !== undefined && availableRigDays && availableRigDays > 0 && rigUtilizationPct !== undefined) {
        const expUtil = (activeRigDays / availableRigDays) * 100;
        const diff = rigUtilizationPct - expUtil;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "OFS_RIG_UTIL_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Fleet / Rig Utilization % Proof`,
          detail: ok
            ? `Rig Utilization ${fmtNum(rigUtilizationPct, 1)}% matches Active ÷ Available Rig Days (${fmtNum(expUtil, 1)}%).`
            : `Reported Rig Utilization ${fmtNum(rigUtilizationPct, 1)}% differs from implied ${fmtNum(expUtil, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expUtil,
          actualValue: rigUtilizationPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ACTIVE_RIG_DAYS", "AVAILABLE_RIG_DAYS", "RIG_UTIL_PCT"),
        });
      }
      if (drillingRevTarget !== undefined && maxContractedRevenue && maxContractedRevenue > 0 && revenueEfficiencyPct !== undefined) {
        const expEff = (drillingRevTarget / maxContractedRevenue) * 100;
        const diff = revenueEfficiencyPct - expEff;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "OFS_RIG_UTIL_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Offshore Revenue Efficiency % Proof`,
          detail: ok
            ? `Revenue Efficiency ${fmtNum(revenueEfficiencyPct, 1)}% matches Billed Drilling Revenue ÷ Max Contracted (${fmtNum(expEff, 1)}%).`
            : `Reported Revenue Efficiency ${fmtNum(revenueEfficiencyPct, 1)}% differs from implied ${fmtNum(expEff, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEff,
          actualValue: revenueEfficiencyPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("CONTRACT_DRILLING_REV", "MAX_CONTRACTED_REV", "REV_EFFICIENCY_PCT"),
        });
      }

      // 5. OFS_FRAC_REV_PROOF: Active Frac Fleets × Rev/Fleet (RT99-02: enforce annualized/quarterly label strictly!)
      const fracTarget = completionProdRevenue ?? totalRevenue;
      if (activeFracFleets !== undefined && activeFracFleets > 0 && revPerFracFleet !== undefined && fracTarget !== undefined) {
        const revPerFleetEntry = f.get("REV_PER_FRAC_FLEET");
        const expFrac = (activeFracFleets * revPerFracFleet) / pb.ann;
        const expFracUnann = activeFracFleets * revPerFracFleet;
        const bestExp = revPerFleetEntry?.isAnnualized
          ? expFrac
          : revPerFleetEntry?.isQuarterly
            ? expFracUnann
            : Math.abs(fracTarget - expFrac) <= Math.abs(fracTarget - expFracUnann)
              ? expFrac
              : expFracUnann;
        const diff = fracTarget - bestExp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(fracTarget), Math.abs(bestExp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_FRAC_REV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Active Frac Fleets × Revenue/Fleet Proof`,
          detail: ok
            ? `${fmtNum(activeFracFleets, 1)} fleets × ${formatOfsMoney(revPerFracFleet, ccy)} ties Completion Revenue ${formatOfsMoney(fracTarget, ccy)}.`
            : `Implied Frac Revenue ${formatOfsMoney(bestExp, ccy)} differs from reported ${formatOfsMoney(fracTarget, ccy)} (variance ${formatOfsMoney(diff, ccy)}).`,
          expectedValue: bestExp,
          actualValue: fracTarget,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("ACTIVE_FRAC_FLEETS", "REV_PER_FRAC_FLEET", "COMPLETION_PROD_REV", "TOTAL_REV"),
        });
      } else if (fracStages !== undefined && fracStages > 0 && pricePerStage !== undefined && fracTarget !== undefined) {
        const expStg = fracStages * pricePerStage;
        const diff = fracTarget - expStg;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(fracTarget), Math.abs(expStg)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_FRAC_REV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Frac Stages × Price/Stage Proof`,
          detail: ok
            ? `${fmtNum(fracStages, 0)} stages × ${sym}${fmtNum(pricePerStage, 0)}/stage = ${formatOfsMoney(expStg, ccy)}, tying Completion Revenue.`
            : `Implied Stage Revenue ${formatOfsMoney(expStg, ccy)} differs from reported ${formatOfsMoney(fracTarget, ccy)} (variance ${formatOfsMoney(diff, ccy)}).`,
          expectedValue: expStg,
          actualValue: fracTarget,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("FRAC_STAGES", "PRICE_PER_STAGE", "COMPLETION_PROD_REV", "TOTAL_REV"),
        });
      }

      // 6. OFS_GROSS_PROFIT_PROOF
      if (totalRevenue !== undefined && costOfServices !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(costOfServices);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_GROSS_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit Cross-Foot`,
          detail: ok
            ? `Gross Profit ${formatOfsMoney(grossProfit, ccy)} reconciles to Total Revenue − Cost of Services (${formatOfsMoney(expGp, ccy)}).`
            : `Reported Gross Profit ${formatOfsMoney(grossProfit, ccy)} differs from implied ${formatOfsMoney(expGp, ccy)} (variance ${formatOfsMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COST_OF_SERVICES", "GROSS_PROFIT"),
        });
      }
      if (grossProfit !== undefined && totalRevenue && totalRevenue > 0 && grossMarginPct !== undefined) {
        const expGm = (grossProfit / totalRevenue) * 100;
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "OFS_GROSS_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Margin % Proof`,
          detail: ok
            ? `Gross Margin ${fmtNum(grossMarginPct, 1)}% matches Gross Profit ÷ Total Revenue (${fmtNum(expGm, 1)}%).`
            : `Reported Gross Margin ${fmtNum(grossMarginPct, 1)}% differs from implied ${fmtNum(expGm, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGm,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }

      // 7. OFS_OP_MARGIN_PROOF
      if (operatingIncome !== undefined && totalRevenue && totalRevenue > 0 && operatingMarginPct !== undefined) {
        const expOm = (operatingIncome / totalRevenue) * 100;
        const diff = operatingMarginPct - expOm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "OFS_OP_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating (EBIT) Margin % Proof`,
          detail: ok
            ? `Operating Margin ${fmtNum(operatingMarginPct, 1)}% matches EBIT ÷ Total Revenue (${fmtNum(expOm, 1)}%).`
            : `Reported Operating Margin ${fmtNum(operatingMarginPct, 1)}% differs from implied ${fmtNum(expOm, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOm,
          actualValue: operatingMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OP_INCOME", "TOTAL_REV", "OP_MARGIN_PCT"),
        });
      }

      // 8. OFS_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && adjEbitda !== undefined && (depreciationAmort !== undefined || ebitdaAdjustments !== undefined)) {
        const expEb = operatingIncome + Math.abs(depreciationAmort ?? 0) + (ebitdaAdjustments ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (EBIT + D&A + Adjustments)`,
          detail: ok
            ? `Adjusted EBITDA ${formatOfsMoney(adjEbitda, ccy)} ties to EBIT + D&A${ebitdaAdjustments ? " + Adjustments" : ""} (${formatOfsMoney(expEb, ccy)}).`
            : `Reported Adjusted EBITDA ${formatOfsMoney(adjEbitda, ccy)} differs from bridge ${formatOfsMoney(expEb, ccy)} (variance ${formatOfsMoney(diff, ccy)}).`,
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
          kind: "OFS_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Margin % Proof`,
          detail: ok
            ? `Adjusted EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 1)}% matches Adj. EBITDA ÷ Total Revenue (${fmtNum(expEm, 1)}%).`
            : `Reported Adjusted EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 1)}% differs from implied ${fmtNum(expEm, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEm,
          actualValue: adjEbitdaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_REV", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 9. OFS_BACKLOG_ROLLFORWARD_PROOF: Beg + Inbound − Backlog Rev Recognized (+ FX/Scope Adj) = End Backlog
      const revForBacklog = backlogRevRecognized ?? (begBacklog !== undefined && inboundOrders !== undefined && endBacklog !== undefined ? (subseaEquipmentRevenue ?? totalRevenue) : undefined);
      if (begBacklog !== undefined && endBacklog !== undefined && inboundOrders !== undefined && revForBacklog !== undefined) {
        const expEndBl = begBacklog + inboundOrders - Math.abs(revForBacklog) + (backlogFxAdj ?? 0);
        const diff = endBacklog - expEndBl;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endBacklog), Math.abs(expEndBl)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_BACKLOG_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Subsea / Drilling Backlog Rollforward`,
          detail: ok
            ? `Beginning (${formatOfsMoney(begBacklog, ccy)}) + Inbound (${formatOfsMoney(inboundOrders, ccy)}) − Recognized (${formatOfsMoney(Math.abs(revForBacklog), ccy)})${backlogFxAdj ? ` + FX/Adj (${formatOfsMoney(backlogFxAdj, ccy)})` : ""} = Ending (${formatOfsMoney(endBacklog, ccy)}).`
            : `Implied Ending Backlog ${formatOfsMoney(expEndBl, ccy)} differs from reported ${formatOfsMoney(endBacklog, ccy)} (variance ${formatOfsMoney(diff, ccy)}).`,
          expectedValue: expEndBl,
          actualValue: endBacklog,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_BACKLOG", "INBOUND_ORDERS", "BACKLOG_REV_REC", "BACKLOG_FX_ADJ", "END_BACKLOG"),
        });
      }

      // 11. OFS_BOOK_TO_BILL_PROOF: Inbound ÷ Recognized Revenue = Book-to-Bill & Backlog Coverage
      const b2bDenom = backlogRevRecognized ?? totalRevenue;
      const expB2b = inboundOrders !== undefined && b2bDenom && b2bDenom > 0 ? inboundOrders / Math.abs(b2bDenom) : undefined;
      if (expB2b !== undefined && bookToBill !== undefined) {
        const diff = bookToBill - expB2b;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "OFS_BOOK_TO_BILL_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Book-to-Bill Ratio Proof`,
          detail: ok
            ? `Book-to-Bill ${fmtNum(bookToBill, 2)}× matches Inbound Orders ÷ Recognized Revenue (${fmtNum(expB2b, 2)}×).`
            : `Reported Book-to-Bill ${fmtNum(bookToBill, 2)}× differs from implied ${fmtNum(expB2b, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expB2b,
          actualValue: bookToBill,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("INBOUND_ORDERS", "BACKLOG_REV_REC", "TOTAL_REV", "BOOK_TO_BILL"),
        });
      }
      // RT99-06: Support Backlog Coverage in months (normalize /12 to years) & Subsea-specific backlog revenue denominator + variance in fail detail!
      const rawCovEntry = f.get("BACKLOG_COVERAGE_YRS");
      const normBacklogCoverageYears =
        backlogCoverageYears !== undefined
          ? rawCovEntry?.isMonths
            ? backlogCoverageYears / 12
            : backlogCoverageYears
          : undefined;
      let covDenom = backlogRevRecognized ?? totalRevenue;
      if (
        backlogRevRecognized === undefined &&
        subseaEquipmentRevenue &&
        subseaEquipmentRevenue > 0 &&
        totalRevenue &&
        totalRevenue > 0 &&
        endBacklog !== undefined &&
        normBacklogCoverageYears !== undefined
      ) {
        const covBySubsea = endBacklog / (subseaEquipmentRevenue * pb.ann);
        const covByTotal = endBacklog / (totalRevenue * pb.ann);
        if (Math.abs(normBacklogCoverageYears - covBySubsea) < Math.abs(normBacklogCoverageYears - covByTotal)) {
          covDenom = subseaEquipmentRevenue;
        }
      }
      if (endBacklog !== undefined && covDenom && covDenom > 0 && normBacklogCoverageYears !== undefined) {
        const expCov = endBacklog / (covDenom * pb.ann);
        const diff = normBacklogCoverageYears - expCov;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "OFS_BOOK_TO_BILL_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Backlog Coverage (Years) Proof`,
          detail: ok
            ? `Backlog Coverage ${fmtNum(normBacklogCoverageYears, 2)} yrs${rawCovEntry?.isMonths ? ` (${fmtNum(backlogCoverageYears!, 1)} mos)` : ""} matches Ending Backlog ÷ Annualized Revenue (${fmtNum(expCov, 2)} yrs).`
            : `Reported Backlog Coverage ${fmtNum(normBacklogCoverageYears, 2)} yrs${rawCovEntry?.isMonths ? ` (${fmtNum(backlogCoverageYears!, 1)} mos)` : ""} differs from implied ${fmtNum(expCov, 2)} yrs (variance ${fmtNum(diff, 2)} yrs).`,
          expectedValue: expCov,
          actualValue: normBacklogCoverageYears,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("END_BACKLOG", "BACKLOG_REV_REC", "SUBSEA_EQUIP_REV", "TOTAL_REV", "BACKLOG_COVERAGE_YRS"),
        });
      }

      // 12. OFS_FLEET_ROLLFORWARD_PROOF: Beg Rigs + Added − Retired = End Rigs (RT99-24: preserve rigsAdded sign!)
      if (begRigs !== undefined && endRigs !== undefined && (rigsAdded !== undefined || rigsRetired !== undefined)) {
        const expEndR = begRigs + (rigsAdded ?? 0) - Math.abs(rigsRetired ?? 0);
        const diff = endRigs - expEndR;
        const ok = Math.abs(diff) <= countTol(Math.max(endRigs, expEndR));
        pushCheck({
          kind: "OFS_FLEET_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Rig / Fleet Count Rollforward`,
          detail: ok
            ? `Beginning (${fmtNum(begRigs, 0)}) + Added (${fmtNum(rigsAdded ?? 0, 0)}) − Retired/Stacked (${fmtNum(Math.abs(rigsRetired ?? 0), 0)}) = Ending (${fmtNum(endRigs, 0)}).`
            : `Implied Ending Rigs (${fmtNum(expEndR, 0)}) differs from reported (${fmtNum(endRigs, 0)}) by ${fmtNum(diff, 1)}.`,
          expectedValue: expEndR,
          actualValue: endRigs,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_RIGS", "RIGS_ADDED", "RIGS_RETIRED", "END_RIGS"),
        });
      }

      // 14. OFS_FCF_BRIDGE_PROOF: CFO − CapEx = FCF, FCF Conversion % & CapEx Intensity %
      if (operatingCashFlow !== undefined && capex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(capex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_FCF_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − CapEx) Bridge`,
          detail: ok
            ? `FCF ${formatOfsMoney(freeCashFlow, ccy)} ties to CFO (${formatOfsMoney(operatingCashFlow, ccy)}) − CapEx (${formatOfsMoney(Math.abs(capex), ccy)}).`
            : `Reported FCF ${formatOfsMoney(freeCashFlow, ccy)} differs from CFO − CapEx (${formatOfsMoney(expFcf, ccy)}, variance ${formatOfsMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "CAPEX", "FCF"),
        });
      }
      if (freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 && fcfConversionPct !== undefined) {
        const expFc = (freeCashFlow / adjEbitda) * 100;
        const diff = fcfConversionPct - expFc;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "OFS_FCF_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FCF / Adj. EBITDA Conversion % Proof`,
          detail: ok
            ? `FCF Conversion ${fmtNum(fcfConversionPct, 1)}% matches FCF ÷ Adj. EBITDA (${fmtNum(expFc, 1)}%).`
            : `Reported FCF Conversion ${fmtNum(fcfConversionPct, 1)}% differs from implied ${fmtNum(expFc, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expFc,
          actualValue: fcfConversionPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("FCF", "ADJ_EBITDA", "FCF_CONVERSION_PCT"),
        });
      }
      if (capex !== undefined && totalRevenue && totalRevenue > 0 && capexIntensityPct !== undefined) {
        const expCi = (Math.abs(capex) / totalRevenue) * 100;
        const diff = capexIntensityPct - expCi;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "OFS_FCF_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: CapEx Intensity % Proof`,
          detail: ok
            ? `CapEx Intensity ${fmtNum(capexIntensityPct, 1)}% matches CapEx ÷ Total Revenue (${fmtNum(expCi, 1)}%).`
            : `Reported CapEx Intensity ${fmtNum(capexIntensityPct, 1)}% differs from implied ${fmtNum(expCi, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCi,
          actualValue: capexIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("CAPEX", "TOTAL_REV", "CAPEX_INTENSITY_PCT"),
        });
      }

      // 15. OFS_ROCE_PROOF: Annualized NOPAT ÷ Average/Ending Capital Employed × 100 = ROCE % (RT99-07!)
      if (nopat !== undefined && rocePct !== undefined && (expRoceEnd !== undefined || expRoceAvg !== undefined)) {
        let chosenExp: number;
        let basisLabel: string;
        if (roceRequiresAvg && expRoceAvg !== undefined) {
          chosenExp = expRoceAvg;
          basisLabel = "Average Capital Employed";
        } else if (expRoceEnd !== undefined && expRoceAvg !== undefined) {
          if (Math.abs(rocePct - expRoceAvg) < Math.abs(rocePct - expRoceEnd)) {
            chosenExp = expRoceAvg;
            basisLabel = "Average Capital Employed";
          } else {
            chosenExp = expRoceEnd;
            basisLabel = "Ending Capital Employed";
          }
        } else if (expRoceEnd !== undefined) {
          chosenExp = expRoceEnd;
          basisLabel = "Ending Capital Employed";
        } else {
          chosenExp = expRoceAvg!;
          basisLabel = "Average Capital Employed";
        }
        const diff = rocePct - chosenExp;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "OFS_ROCE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Return on Capital Employed (ROCE %) Proof`,
          detail: ok
            ? `ROCE ${fmtNum(rocePct, 1)}% matches Annualized NOPAT ÷ ${basisLabel} (${fmtNum(chosenExp, 1)}%).`
            : `Reported ROCE ${fmtNum(rocePct, 1)}% differs from implied ${fmtNum(chosenExp, 1)}% on ${basisLabel} (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: chosenExp,
          actualValue: rocePct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("NOPAT", "INVESTED_CAPITAL", "TOTAL_DEBT", "EQUITY", "CASH", "ROCE_PCT"),
        });
      }

      // 16A. OFS_NET_DEBT_PROOF
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "OFS_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot`,
          detail: ok
            ? `Net Debt ${formatOfsMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatOfsMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatOfsMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatOfsMoney(expNd, ccy)}, variance ${formatOfsMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }

      // 16B. OFS_LEVERAGE_PROOF
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndEquivalents !== undefined ? totalDebt - cashAndEquivalents : undefined);
      if (effNetDebt !== undefined && adjEbitda && adjEbitda > 0 && netDebtToEbitda !== undefined) {
        const expLev = effNetDebt / (adjEbitda * pb.ann);
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "OFS_LEVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt / Adjusted EBITDA Proof`,
          detail: ok
            ? `Net Leverage ${fmtNum(netDebtToEbitda, 2)}× ties to Net Debt ÷ Annualized Adj. EBITDA (${fmtNum(expLev, 2)}×).`
            : `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× differs from implied ${fmtNum(expLev, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expLev,
          actualValue: netDebtToEbitda,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "CASH", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }

      // ── 5 Peer-Tiered AMBER Watches ──
      const effUtil = rigUtilizationPct ?? expRigUtil;
      const utilFloor = tbl.subsector === "OFFSHORE_DRILLER_SUBSEA" ? 75 : 70;
      if (effUtil !== undefined && effUtil < utilFloor) {
        pushCheck({
          kind: "OFS_WATCH_RIG_UTIL",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Low Fleet / Rig Utilization Watch (${fmtNum(effUtil, 1)}% < ${utilFloor}%)`,
          detail: `Fleet utilization ${fmtNum(effUtil, 1)}% sits below the ${utilFloor}% peer threshold for ${formatOfsSubsectorLabel(tbl.subsector)} — monitor idle-rig stacking costs and dayrate pricing power.`,
          expectedValue: utilFloor,
          actualValue: effUtil,
          variance: effUtil - utilFloor,
          unit: "PCT",
          refs: refsOf("RIG_UTIL_PCT", "ACTIVE_RIG_DAYS", "AVAILABLE_RIG_DAYS"),
        });
      }

      const effB2b = bookToBill ?? expB2b;
      if (effB2b !== undefined && effB2b < 1.0) {
        pushCheck({
          kind: "OFS_WATCH_BOOK_TO_BILL",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Sub-1.00× Book-to-Bill Watch (${fmtNum(effB2b, 2)}× < 1.00×)`,
          detail: `Book-to-Bill of ${fmtNum(effB2b, 2)}× indicates inbound orders are trailing revenue burn — forward subsea/equipment backlog is contracting.`,
          expectedValue: 1.0,
          actualValue: effB2b,
          variance: effB2b - 1.0,
          unit: "RATIO",
          refs: refsOf("BOOK_TO_BILL", "INBOUND_ORDERS", "BACKLOG_REV_REC", "TOTAL_REV"),
        });
      }

      const effEbitdaMargin = adjEbitdaMarginPct ?? expEbitdaMargin;
      const marginFloor = tbl.subsector === "OFFSHORE_DRILLER_SUBSEA" ? 30 : tbl.subsector === "DIVERSIFIED_OFS_MAJOR" ? 20 : 15;
      if (effEbitdaMargin !== undefined && effEbitdaMargin < marginFloor) {
        pushCheck({
          kind: "OFS_WATCH_EBITDA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Compressed Adj. EBITDA Margin Watch (${fmtNum(effEbitdaMargin, 1)}% < ${marginFloor}%)`,
          detail: `Adjusted EBITDA margin ${fmtNum(effEbitdaMargin, 1)}% is below the ${marginFloor}% institutional floor for ${formatOfsSubsectorLabel(tbl.subsector)}.`,
          expectedValue: marginFloor,
          actualValue: effEbitdaMargin,
          variance: effEbitdaMargin - marginFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA_MARGIN_PCT", "ADJ_EBITDA", "TOTAL_REV"),
        });
      }

      const effFcfConv = fcfConversionPct ?? expFcfConv;
      if (freeCashFlow !== undefined && freeCashFlow <= 0) {
        pushCheck({
          kind: "OFS_WATCH_FCF_CONVERSION",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Negative/Zero Free Cash Flow Watch`,
          detail: `Free Cash Flow (${formatOfsMoney(freeCashFlow, ccy)} <= 0) indicates capital-intensive cash burn from rig/fleet CapEx or working-capital build.`,
          expectedValue: 0,
          actualValue: freeCashFlow,
          variance: freeCashFlow,
          unit: "MONEY",
          refs: refsOf("FCF", "CFO", "CAPEX"),
        });
      } else if (effFcfConv !== undefined && effFcfConv < 35) {
        pushCheck({
          kind: "OFS_WATCH_FCF_CONVERSION",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Low FCF / EBITDA Conversion Watch (${fmtNum(effFcfConv, 1)}% < 35%)`,
          detail: `FCF Conversion of ${fmtNum(effFcfConv, 1)}% of Adj. EBITDA trails the 35% institutional cash-generation threshold.`,
          expectedValue: 35,
          actualValue: effFcfConv,
          variance: effFcfConv - 35,
          unit: "PCT",
          refs: refsOf("FCF_CONVERSION_PCT", "FCF", "ADJ_EBITDA"),
        });
      }

      const effLev = netDebtToEbitda ?? (effNetDebt !== undefined && adjEbitda && adjEbitda > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined);
      const levCap = tbl.subsector === "OFFSHORE_DRILLER_SUBSEA" ? 3.5 : 2.5;
      if (adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt !== undefined && effNetDebt > 0) {
        pushCheck({
          kind: "OFS_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Distressed Leverage Watch (Negative/Zero Adj. EBITDA)`,
          detail: `Net Debt (${formatOfsMoney(effNetDebt, ccy)}) against non-positive Adj. EBITDA (${formatOfsMoney(adjEbitda, ccy)}) indicates severe debt-service stress.`,
          expectedValue: 0,
          actualValue: adjEbitda,
          variance: adjEbitda,
          unit: "MONEY",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      } else if (effLev !== undefined && effLev > levCap) {
        pushCheck({
          kind: "OFS_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Debt / EBITDA Watch (${fmtNum(effLev, 2)}× > ${fmtNum(levCap, 1)}×)`,
          detail: `Net Debt / Adj. EBITDA of ${fmtNum(effLev, 2)}× exceeds the ${fmtNum(levCap, 1)}× guardrail for ${formatOfsSubsectorLabel(tbl.subsector)}.`,
          expectedValue: levCap,
          actualValue: effLev,
          variance: effLev - levCap,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "TOTAL_DEBT", "ADJ_EBITDA"),
        });
      }

      const sched: OfsPeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        isYtdOrPartial: pb.isYtdOrPartial,
        drillingWellRevenue,
        completionProdRevenue,
        subseaEquipmentRevenue,
        digitalOtherRevenue,
        northAmericaRevenue,
        internationalRevenue,
        internationalMixPct: internationalMixPct ?? expIntlMix,
        totalRevenue,
        activeRigDays,
        availableRigDays,
        avgDayrate,
        contractDrillingRevenue,
        rigUtilizationPct: effUtil,
        maxContractedRevenue,
        revenueEfficiencyPct: revenueEfficiencyPct ?? expRevEff,
        activeFracFleets,
        revPerFracFleet,
        fracStages,
        pricePerStage,
        begRigs,
        rigsAdded,
        rigsRetired,
        endRigs,
        costOfServices,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGmPct,
        operatingIncome,
        operatingMarginPct: operatingMarginPct ?? expOpMargin,
        depreciationAmort,
        ebitdaAdjustments,
        adjEbitda,
        adjEbitdaMarginPct: effEbitdaMargin,
        begBacklog,
        inboundOrders,
        backlogRevRecognized,
        backlogFxAdj,
        endBacklog,
        bookToBill: effB2b,
        backlogCoverageYears: normBacklogCoverageYears,
        operatingCashFlow,
        capex,
        freeCashFlow,
        fcfConversionPct: effFcfConv,
        capexIntensityPct: capexIntensityPct ?? expCapexInt,
        nopat,
        stockholdersEquity,
        investedCapital: effInvestedCap,
        rocePct: rocePct ?? expRoce,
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
        begBacklogRef: f.get("BEG_BACKLOG")?.ref,
        endBacklogRef: f.get("END_BACKLOG")?.ref,
        begRigsRef: f.get("BEG_RIGS")?.ref,
        endRigsRef: f.get("END_RIGS")?.ref,
      });
    }

    // 10 & 13: Strict consecutive series-grouped Carryforwards (FY/Q/H only)
    for (const sk of ["FY", "Q", "H"] as const) {
      const group = periodSchedulesForTable.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        if (prev.sched.endBacklog !== undefined && curr.sched.begBacklog !== undefined) {
          const diff = curr.sched.begBacklog - prev.sched.endBacklog;
          const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(curr.sched.begBacklog), Math.abs(prev.sched.endBacklog)));
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "OFS_BACKLOG_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Backlog Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Backlog (${formatOfsMoney(curr.sched.begBacklog, ccy)}) matches ${prev.sched.period} Ending Backlog (${formatOfsMoney(prev.sched.endBacklog, ccy)}).`
              : `${curr.sched.period} Beginning Backlog (${formatOfsMoney(curr.sched.begBacklog, ccy)}) breaks from ${prev.sched.period} Ending Backlog (${formatOfsMoney(prev.sched.endBacklog, ccy)}, variance ${formatOfsMoney(diff, ccy)}).`,
            expectedValue: prev.sched.endBacklog,
            actualValue: curr.sched.begBacklog,
            variance: diff,
            unit: "MONEY",
            refs: [prev.endBacklogRef, curr.begBacklogRef].filter((r): r is OfsAuditRef => Boolean(r)),
          });
        }
        if (prev.sched.endRigs !== undefined && curr.sched.begRigs !== undefined) {
          const diff = curr.sched.begRigs - prev.sched.endRigs;
          const ok = Math.abs(diff) <= countTol(Math.max(curr.sched.begRigs, prev.sched.endRigs));
          pushCheck({
            kind: "OFS_FLEET_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Rig / Fleet Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Rigs (${fmtNum(curr.sched.begRigs, 0)}) matches ${prev.sched.period} Ending Rigs (${fmtNum(prev.sched.endRigs, 0)}).`
              : `${curr.sched.period} Beginning Rigs (${fmtNum(curr.sched.begRigs, 0)}) breaks from ${prev.sched.period} Ending Rigs (${fmtNum(prev.sched.endRigs, 0)}, variance ${fmtNum(diff, 1)}).`,
            expectedValue: prev.sched.endRigs,
            actualValue: curr.sched.begRigs,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endRigsRef, curr.begRigsRef].filter((r): r is OfsAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: OfsDrillingAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT99-10: Anchor headline metrics to entries matching primaryCcy (never relabel USD metrics as NOK across sheets!)
  const latestEntry = schedule[schedule.length - 1];
  const primarySub = latestEntry?.subsector ?? tables[0]!.subsector;
  const primaryCcy = latestEntry?.currency ?? tables[0]!.currency;
  const latestVal = <K extends keyof OfsPeriodSchedule>(k: K, sameCcyOnly = false): OfsPeriodSchedule[K] | undefined => {
    for (let i = schedule.length - 1; i >= 0; i--) {
      const s = schedule[i]!;
      if (sameCcyOnly && s.currency !== primaryCcy) continue;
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
      subsectorLabel: formatOfsSubsectorLabel(primarySub),
      latestTotalRevenue: latestVal("totalRevenue", true),
      latestAvgDayrate: latestVal("avgDayrate", true),
      latestRigUtilizationPct: latestVal("rigUtilizationPct"),
      latestRevenueEfficiencyPct: latestVal("revenueEfficiencyPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestEndBacklog: latestVal("endBacklog", true),
      latestBookToBill: latestVal("bookToBill"),
      latestFreeCashFlow: latestVal("freeCashFlow", true),
      latestFcfConversionPct: latestVal("fcfConversionPct"),
      latestCapexIntensityPct: latestVal("capexIntensityPct"),
      latestRocePct: latestVal("rocePct"),
      latestNetDebtToEbitda: latestVal("netDebtToEbitda"),
    },
    schedule,
    checks,
    warnings,
  };
}

export function renderOilfieldServicesAuditMarkdown(report: OfsDrillingAuditReport): string {
  const ccy = report.metrics.currency;
  const sym = formatOfsCurrencySymbol(ccy);
  const lines: string[] = [
    `# Crossfoot Oilfield Services, Offshore Drilling & Energy Equipment Audit Memo`,
    ``,
    `- **Source:** \`${report.sourceName}\``,
    `- **Subsector:** ${report.metrics.subsectorLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail across ${report.metrics.periodCount} periods)`,
    ``,
    `## Key Headline Metrics`,
  ];
  if (report.metrics.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatOfsMoney(report.metrics.latestTotalRevenue, ccy)}`);
  if (report.metrics.latestAvgDayrate !== undefined) lines.push(`- **Average Daily Dayrate:** ${sym}${Math.round(report.metrics.latestAvgDayrate).toLocaleString("en-US")}/day`);
  if (report.metrics.latestRigUtilizationPct !== undefined) lines.push(`- **Fleet / Rig Utilization:** ${report.metrics.latestRigUtilizationPct.toFixed(1)}%`);
  if (report.metrics.latestAdjEbitdaMarginPct !== undefined) lines.push(`- **Adj. EBITDA Margin:** ${report.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
  if (report.metrics.latestEndBacklog !== undefined) lines.push(`- **Ending Backlog:** ${formatOfsMoney(report.metrics.latestEndBacklog, ccy)}${report.metrics.latestBookToBill !== undefined ? ` (Book-to-Bill ${report.metrics.latestBookToBill.toFixed(2)}×)` : ""}`);
  if (report.metrics.latestFreeCashFlow !== undefined) lines.push(`- **Free Cash Flow:** ${formatOfsMoney(report.metrics.latestFreeCashFlow, ccy)}${report.metrics.latestFcfConversionPct !== undefined ? ` (Conv ${report.metrics.latestFcfConversionPct.toFixed(1)}%)` : ""}`);
  if (report.metrics.latestRocePct !== undefined) lines.push(`- **ROCE:** ${report.metrics.latestRocePct.toFixed(1)}%`);
  if (report.metrics.latestNetDebtToEbitda !== undefined) lines.push(`- **Net Debt / Adj. EBITDA:** ${report.metrics.latestNetDebtToEbitda.toFixed(2)}×`);

  lines.push(``, `## Verification Checks`, `| ID | Period | Status | Check | Detail |`, `| --- | --- | --- | --- | --- |`);
  for (const c of report.checks) {
    lines.push(`| ${c.id} | ${c.period} | **${c.status}** | ${c.title} | ${c.detail.replace(/\|/g, "\\|")} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`);
    for (const w of report.warnings) lines.push(`- ${w}`);
  }
  return lines.join("\n") + "\n";
}

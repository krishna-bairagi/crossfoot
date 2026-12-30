/**
 * Crossfoot v10.8.0 — Commercial Engine #86:
 * Institutional Timberland, Forestry, Lumber & Wood Products REITs Audit Engine
 *
 * Covers global Timberland REITs, Lumber/OSB/Engineered Wood Producers & Integrated Forestry/Pulp Issuers:
 *   Weyerhaeuser (WY), Rayonier (RYN), PotlatchDeltic (PCH), Acadian Timber (ADN),
 *   West Fraser Timber (WFG), Interfor (IFP), Canfor (CFP), Louisiana-Pacific (LPX),
 *   Boise Cascade (BCC), UFP Industries (UFPI), Stora Enso, Svenska Cellulosa (SCA),
 *   UPM-Kymmene, Mercer International (MERC).
 *
 * Deterministic Institutional Proofs (15 Period Proofs + 2 Multi-Period Carryforwards + 5 Peer-Tiered AMBER Watches):
 *   1. TIMBER_REV_MIX_PROOF: Timberlands + Wood Products + Real Estate/ENE/Other = Total Revenue
 *   2. TIMBER_HARVEST_REV_PROOF: Harvest Volume × Stumpage / Delivered Log Realization = Timberlands Revenue
 *   3. TIMBER_SAWLOG_MIX_PROOF: Sawlog Volume + Pulpwood Volume = Total Harvest Volume & Sawlog Mix %
 *   4. TIMBER_WOOD_SHIP_REV_PROOF: Lumber / OSB / Panel Shipments × Mill Realization = Wood Products Revenue
 *   5. TIMBER_MILL_UTIL_PROOF: Lumber / Wood Shipments (or Production) ÷ Rated Mill Capacity × 100 = Mill Capacity Utilization %
 *   6. TIMBER_GROSS_PROFIT_PROOF: Total Revenue − Cost of Products Sold (− Separate Timber Depletion) = Gross Profit & Gross Margin %
 *   7. TIMBER_FIBER_COST_PCT_PROOF: Log & Fiber Cost ÷ Total Revenue × 100 = Log & Fiber Cost %
 *   8. TIMBER_EBITDA_BRIDGE_PROOF: Operating Income + D&A + Timber Depletion + Real Estate Non-Cash Basis (+ Adj) = Adj. EBITDA & Margin %
 *   9. TIMBER_ACRES_ROLLFORWARD_PROOF: Beginning Timberland Acres + Acquisitions − Dispositions/HBU Sales = Ending Timberland Acres
 *  10. TIMBER_ACRES_CARRYFORWARD_PROOF: Current Beginning Timberland Acres = Immediate Prior Ending Timberland Acres
 *  11. TIMBER_HARVEST_YIELD_PROOF: Annualized Harvest Volume ÷ Average (or Ending) Timberland Acres = Harvest Yield (tons/acre or m3/ha)
 *  12. TIMBER_STANDING_ROLLFORWARD_PROOF: Beginning Standing Timber (IAS 41 / Biological Assets) + Biological Growth/Acq − Harvest Depletion − Land Sales = Ending Standing Timber
 *  13. TIMBER_STANDING_CARRYFORWARD_PROOF: Current Beginning Standing Timber = Immediate Prior Ending Standing Timber
 *  14. TIMBER_FAD_BRIDGE_PROOF: Operating Cash Flow (CFO) − Capital Expenditures (+ Real Estate Proceeds / Adjustments) = Funds Available for Distribution (FAD)
 *  15. TIMBER_FAD_PAYOUT_PROOF: Cash Dividends Paid ÷ FAD × 100 = FAD Payout Ratio % (and FAD per Share = FAD ÷ Diluted Shares)
 *  16. TIMBER_NAV_PER_ACRE_PROOF: Timberland Asset Value / Enterprise Value ÷ Ending Timberland Acres = Implied Value per Acre ($/acre)
 *  17. TIMBER_NET_DEBT_PROOF & TIMBER_LEVERAGE_PROOF: Total Debt − Cash = Net Debt; Net Debt ÷ Annualized Adj. EBITDA = Net Debt / EBITDA (×)
 *
 * 5 Peer-Tiered AMBER Watches:
 *   - TIMBER_WATCH_MILL_UTIL: Mill Capacity Utilization < 75% (Lumber/Wood) or < 80% (Integrated Forestry)
 *   - TIMBER_WATCH_EBITDA_MARGIN: Adj. EBITDA Margin < 25% (Timberland REIT), < 12% (Lumber/Wood), < 18% (Integrated)
 *   - TIMBER_WATCH_FAD_PAYOUT: FAD Payout Ratio > 90% (or > 100% uncovered dividend)
 *   - TIMBER_WATCH_LEVERAGE: Net Debt / Adj. EBITDA > 4.0× (Timberland REIT), > 2.5× (Lumber/Wood), > 3.5× (Integrated)
 *   - TIMBER_WATCH_OVERHARVEST: Harvest Yield > 6.5 tons/acre or Harvest Depletion > Biological Growth
 */

import type { PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type TimberForestrySubsector =
  | "TIMBERLAND_REIT"
  | "LUMBER_WOOD_PRODUCTS"
  | "INTEGRATED_FORESTRY_PULP"
  | "GENERAL_TIMBER_FORESTRY";

export type TimberAuditCheckKind =
  | "TIMBER_REV_MIX_PROOF"
  | "TIMBER_HARVEST_REV_PROOF"
  | "TIMBER_SAWLOG_MIX_PROOF"
  | "TIMBER_WOOD_SHIP_REV_PROOF"
  | "TIMBER_MILL_UTIL_PROOF"
  | "TIMBER_GROSS_PROFIT_PROOF"
  | "TIMBER_FIBER_COST_PCT_PROOF"
  | "TIMBER_EBITDA_BRIDGE_PROOF"
  | "TIMBER_ACRES_ROLLFORWARD_PROOF"
  | "TIMBER_ACRES_CARRYFORWARD_PROOF"
  | "TIMBER_HARVEST_YIELD_PROOF"
  | "TIMBER_STANDING_ROLLFORWARD_PROOF"
  | "TIMBER_STANDING_CARRYFORWARD_PROOF"
  | "TIMBER_FAD_BRIDGE_PROOF"
  | "TIMBER_FAD_PAYOUT_PROOF"
  | "TIMBER_NAV_PER_ACRE_PROOF"
  | "TIMBER_NET_DEBT_PROOF"
  | "TIMBER_LEVERAGE_PROOF"
  | "TIMBER_WATCH_MILL_UTIL"
  | "TIMBER_WATCH_EBITDA_MARGIN"
  | "TIMBER_WATCH_FAD_PAYOUT"
  | "TIMBER_WATCH_LEVERAGE"
  | "TIMBER_WATCH_OVERHARVEST"
  | "TIMBER_DOMAIN_PROOF"
  | "TIMBER_EVAL_ERROR";

export interface TimberAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface TimberAuditCheck {
  id: string;
  kind: TimberAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency?: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "TONS" | "MBF" | "ACRES" | "PER_UNIT" | "RATIO" | "SHARES" | "YIELD";
  refs: TimberAuditRef[];
}

export interface TimberPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: TimberForestrySubsector;
  annualizationFactor: number;
  isYtdOrPartial: boolean;
  // Revenue & Segment Mix
  timberlandsRevenue?: number;
  woodProductsRevenue?: number;
  realEstateEneRevenue?: number;
  otherRevenue?: number;
  totalRevenue?: number;
  // Timber Harvest & Realizations
  sawlogVolume?: number;
  chipNSawVolume?: number;
  pulpwoodVolume?: number;
  totalHarvestVolume?: number;
  sawlogMixPct?: number;
  stumpageRealization?: number; // $/ton or $/MBF
  // Lumber / OSB / Wood Products Shipments & Mill Utilization
  woodShipments?: number; // MBF or MSF (scaled to base unit)
  woodProduction?: number;
  millCapacity?: number;
  millRealization?: number; // $/MBF or $/MSF
  millUtilizationPct?: number;
  // Cost, Depletion, Gross Profit & EBITDA
  logFiberCost?: number;
  logFiberCostPct?: number;
  costOfProductsSold?: number;
  timberDepletion?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  operatingIncome?: number;
  depreciationAmort?: number;
  realEstateNonCashBasis?: number;
  ebitdaAdjustments?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  // Timberland Acreage Rollforward & Harvest Yield
  begAcres?: number;
  acresAcquired?: number;
  acresSold?: number;
  endAcres?: number;
  harvestYieldPerAcre?: number;
  // Standing Timber / Biological Assets (IAS 41) Rollforward
  begStandingTimber?: number;
  biologicalGrowth?: number;
  standingHarvestDepletion?: number;
  standingLandSales?: number;
  endStandingTimber?: number;
  // Cash Flow, FAD, Dividends & Valuation
  operatingCashFlow?: number;
  capex?: number;
  realEstateProceedsAdj?: number;
  fad?: number;
  cashDividends?: number;
  fadPayoutPct?: number;
  dilutedShares?: number;
  fadPerShare?: number;
  timberlandAssetValue?: number;
  navPerAcre?: number;
  // Capital Structure & Leverage
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface TimberAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: TimberForestrySubsector;
  subsectorLabel: string;
  latestTotalRevenue?: number;
  latestHarvestVolume?: number;
  latestEndAcres?: number;
  latestHarvestYieldPerAcre?: number;
  latestMillUtilizationPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestFad?: number;
  latestFadPayoutPct?: number;
  latestNavPerAcre?: number;
  latestNetDebtToEbitda?: number;
}

export interface TimberForestryAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: TimberAuditMetrics;
  schedule: TimberPeriodSchedule[];
  checks: TimberAuditCheck[];
  warnings: string[];
}

export interface TimberAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface TimberAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatTimberCurrencySymbol(ccy: string): string {
  switch ((ccy || "USD").toUpperCase()) {
    case "USD": return "$";
    case "CAD": return "C$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "SEK": return "SEK ";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "BRL": return "R$";
    case "JPY": return "¥";
    case "CHF": return "CHF ";
    default: return `${ccy.toUpperCase()} `;
  }
}

export function formatTimberSubsectorLabel(sub: TimberForestrySubsector): string {
  switch (sub) {
    case "TIMBERLAND_REIT": return "Timberland REIT & Real Estate / ENE";
    case "LUMBER_WOOD_PRODUCTS": return "Lumber, OSB & Engineered Wood Products";
    case "INTEGRATED_FORESTRY_PULP": return "Integrated Forestry, Bio-Materials & Pulp";
    default: return "Institutional Timberland, Forestry & Wood Products";
  }
}

export function formatTimberMoney(v: number, ccy: string): string {
  const sym = formatTimberCurrencySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

export function formatTimberAcres(v: number): string {
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M ac`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K ac`;
  return `${sign}${abs.toFixed(0)} ac`;
}

function fmtNum(v: number, dec = 2): string {
  return Number.isFinite(v) ? v.toFixed(dec) : "N/A";
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ");
  // RT98-02: Do NOT use trailing \b after $ (fails on "C$ millions", "C$/MBF", "US$ ")!
  if (/(?:^|[^A-Za-z])(?:CA|C)\$(?![A-Za-z0-9])|\bCAD\b/i.test(s)) return "CAD";
  if (/(?:^|[^A-Za-z])NZ\$(?![A-Za-z0-9])|\bNZD\b/i.test(s)) return "NZD";
  if (/(?:^|[^A-Za-z])(?:AU|A)\$(?![A-Za-z0-9])|\bAUD\b/i.test(s)) return "AUD";
  if (/(?:^|[^A-Za-z])R\$(?![A-Za-z0-9])|\bBRL\b/i.test(s)) return "BRL";
  if (/(?:^|[^A-Za-z])US\$(?![A-Za-z0-9])|\bUSD\b/i.test(s)) return "USD";
  if (/\b(?:SEK|MSEK|SEKm|SEKb|BSEK)\b/i.test(s)) return "SEK";
  if (/\b(?:EUR|MEUR|EURm|EURb|BEUR)\b|€/.test(s)) return "EUR";
  if (/\b(?:GBP|MGBP|GBPm)\b|£/.test(s)) return "GBP";
  if (/\b(?:CHF|MCHF|CHFm)\b/i.test(s)) return "CHF";
  if (/\b(?:JPY)\b|¥/.test(s)) return "JPY";
  if (/\$/.test(s)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ").replace(/,?\s*except\s+[^)]+/gi, "");
  // RT98-03(d): Support Nordic/EU shorthand SEKm/EURm/MSEK/MEUR/CADm/USDm!
  if (/\b(?:BSEK|BEUR|BUSD|BCAD|SEKb|EURb|USDb|CADb)\b/i.test(s)) return 1e9;
  if (/\b(?:MSEK|MEUR|MUSD|MCAD|MGBP|MCHF|SEKm|EURm|USDm|CADm|GBPm|CHFm)\b/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:[$€£¥]|(?:US|C|CA|A|AU|NZ|R)\$|USD|CAD|EUR|GBP|SEK|AUD|NZD|BRL|CHF|JPY)?\s*(?:billions?|bn|b)\s*\)/i.test(s)) return 1e9;
  if (/\(\s*(?:[$€£¥]|(?:US|C|CA|A|AU|NZ|R)\$)\s*B\s*\)/i.test(s) || /\b(?:USD|CAD|EUR|GBP|SEK)\s*B\b/i.test(s)) return 1e9;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥]|(?:US|C|CA|A|AU|NZ|R)\$|USD|CAD|EUR|GBP|SEK|AUD|NZD|BRL)?\s*billions?\b/i.test(s)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:[$€£¥]|(?:US|C|CA|A|AU|NZ|R)\$|USD|CAD|EUR|GBP|SEK|AUD|NZD|BRL|CHF|JPY)?\s*(?:millions?|mm|mn|m)\s*\)/i.test(s)) return 1e6;
  if (/\(\s*(?:[$€£¥]|(?:US|C|CA|A|AU|NZ|R)\$)\s*M\s*\)/i.test(s) || /\b(?:USD|CAD|EUR|GBP|SEK)\s*M\b/i.test(s) || /(?:^|[^A-Za-z])C\$\s*(?:M|millions?)\b/i.test(s)) return 1e6;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥]|(?:US|C|CA|A|AU|NZ|R)\$|USD|CAD|EUR|GBP|SEK|AUD|NZD|BRL)?\s*millions?\b/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:[$€£¥]|(?:US|C|CA|A|AU|NZ|R)\$|USD|CAD|EUR|GBP|SEK|AUD|NZD|BRL|CHF|JPY)?\s*(?:thousands?|k|'000|000s?)\s*\)/i.test(s)) return 1e3;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥]|(?:US|C|CA|A|AU|NZ|R)\$|USD|CAD|EUR|GBP|SEK|AUD|NZD|BRL)?\s*thousands?\b/i.test(s)) return 1e3;
  if (/\(\s*(?:actuals?|exact|whole\s+dollars?|units?)\s*\)/i.test(s)) return 1;
  return undefined;
}

type FieldKey =
  | "TIMBERLANDS_REV"
  | "WOOD_PRODUCTS_REV"
  | "REAL_ESTATE_ENE_REV"
  | "OTHER_REV"
  | "TOTAL_REV"
  | "SAWLOG_VOL"
  | "CHIP_N_SAW_VOL"
  | "PULPWOOD_VOL"
  | "TOTAL_HARVEST_VOL"
  | "SAWLOG_MIX_PCT"
  | "STUMPAGE_REALIZATION"
  | "WOOD_SHIPMENTS"
  | "WOOD_PRODUCTION"
  | "MILL_CAPACITY"
  | "MILL_REALIZATION"
  | "MILL_UTIL_PCT"
  | "LOG_FIBER_COST"
  | "LOG_FIBER_COST_PCT"
  | "COGS"
  | "TIMBER_DEPLETION"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "OP_INCOME"
  | "DA"
  | "RE_NONCASH_BASIS"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "BEG_ACRES"
  | "ACRES_ACQUIRED"
  | "ACRES_SOLD"
  | "END_ACRES"
  | "HARVEST_YIELD_ACRE"
  | "BEG_STANDING"
  | "BIO_GROWTH"
  | "STANDING_DEPLETION"
  | "STANDING_LAND_SALES"
  | "END_STANDING"
  | "CFO"
  | "CAPEX"
  | "RE_PROCEEDS_ADJ"
  | "FAD"
  | "CASH_DIVIDENDS"
  | "FAD_PAYOUT_PCT"
  | "DILUTED_SHARES"
  | "FAD_PER_SHARE"
  | "TIMBERLAND_ASSET_VALUE"
  | "NAV_PER_ACRE"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

const PER_UNIT_KEYS = new Set<FieldKey>([
  "STUMPAGE_REALIZATION",
  "MILL_REALIZATION",
  "HARVEST_YIELD_ACRE",
  "FAD_PER_SHARE",
  "NAV_PER_ACRE",
  "NET_DEBT_EBITDA",
]);

const VOLUME_KEYS = new Set<FieldKey>([
  "SAWLOG_VOL",
  "CHIP_N_SAW_VOL",
  "PULPWOOD_VOL",
  "TOTAL_HARVEST_VOL",
  "WOOD_SHIPMENTS",
  "WOOD_PRODUCTION",
  "MILL_CAPACITY",
  "BEG_ACRES",
  "ACRES_ACQUIRED",
  "ACRES_SOLD",
  "END_ACRES",
  "BEG_STANDING",
  "BIO_GROWTH",
  "STANDING_DEPLETION",
  "STANDING_LAND_SALES",
  "END_STANDING",
]);

const STANDING_KEYS = new Set<FieldKey>([
  "BEG_STANDING",
  "BIO_GROWTH",
  "STANDING_DEPLETION",
  "STANDING_LAND_SALES",
  "END_STANDING",
]);

function isMonetaryStandingRow(label: string, key: FieldKey, sheetScale: number): boolean {
  if (!STANDING_KEYS.has(key)) return false;
  const s = label.replace(/\u00A0/g, " ");
  // Explicit physical volume unit -> physical standing timber (tons/m3/cunits/mbf)
  if (/\b(?:tons?|tonnes?|m3|m³|cunits?|mbf|mmbf|acres?|ha|hectares?|vol(?:ume)?)\b/i.test(s)) return false;
  // Explicit currency/monetary/IAS 41 fair-value cue OR monetary sheet scale with no physical unit on biological assets
  if (/(?:[$€£¥]|(?:US|C|CA|A|AU|NZ|R)\$|\b(?:USD|CAD|EUR|GBP|SEK|MSEK|MEUR|SEKm|EURm|fair\s+value|carrying|ias\s*41|biological\s+assets?)\b)/i.test(s)) return true;
  return sheetScale > 1 && detectMoneyScaleFromText(s) !== undefined;
}

function detectVolumeScaleFromText(label: string, key: FieldKey): number {
  const s = label.replace(/\u00A0/g, " ");
  // RT98-03(a)(b): Support MMBF/MMSF/BBF/BSF AND '000 MBF / thousand MBF on BOTH wood products AND harvest rows!
  const isBoardFootUnit =
    key === "WOOD_SHIPMENTS" ||
    key === "WOOD_PRODUCTION" ||
    key === "MILL_CAPACITY" ||
    /\b(?:bbf|bsf|mmbf|mmsf|mbf|msf|(?:board|sq(?:uare)?)\s+feet)\b/i.test(s);
  if (isBoardFootUnit) {
    if (/\b(?:bbf|bsf|billion\s+(?:board|sq(?:uare)?)\s+feet)\b/i.test(s)) return 1e6;
    if (/\b(?:mmbf|mmsf|m\.?m\.?\s*(?:bf|sf)|million\s+(?:board|sq(?:uare)?)\s+feet)\b/i.test(s)) return 1e3;
    // Check explicit thousands-of-MBF ('000 MBF, 000s MBF, k MBF, thousand MBF) BEFORE bare MBF!
    if (/(?:'000|000s?|thousands?|k)\s*(?:mbf|msf)\b/i.test(s)) return 1e3;
    if (/\b(?:mbf|msf|thousand\s+(?:board|sq(?:uare)?)\s+feet)\b/i.test(s)) return 1;
    if (/\(\s*(?:in\s+)?(?:millions?|mm|mn|m)\b/i.test(s)) return 1e3;
    if (/\(\s*(?:in\s+)?(?:thousands?|k|'000|000s?)\b/i.test(s)) return 1;
    return 1;
  }
  // Harvest / Standing Timber / Acres -> base unit (tons, tonnes, m3, cunits, acres, hectares)
  if (/\(\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*(?:tons?|tonnes?|acres?|ac|hectares?|ha|m3|m³|cunits?)?\s*\)|\b(?:mm\s*(?:tons?|tonnes?|m3|m³|cunits?)|millions?\s+(?:of\s+)?(?:tons?|tonnes?|acres?|hectares?|m3|m³|cunits?)|m\s*(?:acres?|tons?|tonnes?|m3|m³|cunits?))\b/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'000|000s?)\s*(?:tons?|tonnes?|acres?|ac|hectares?|ha|m3|m³|cunits?)?\s*\)|\b(?:k\s*(?:tons?|tonnes?|acres?|ha|m3|m³|cunits?)|thousands?\s+(?:of\s+)?(?:tons?|tonnes?|acres?|hectares?|m3|m³|cunits?)|(?:'000|000s?)\s*(?:tons?|tonnes?|acres?|ha|m3|m³|cunits?))\b/i.test(s)) return 1e3;
  return 1;
}

function detectShareScaleFromText(label: string, sheetScale: number): number {
  const s = label.replace(/\u00A0/g, " ");
  if (/\(\s*(?:in\s+)?(?:billions?|bn|b)\b|\bbillions?\s+of\s+shares\b/i.test(s)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:millions?|mm|mn|m)\b|\bmillions?\s+of\s+shares\b/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'000)\b|\bthousands?\s+of\s+shares\b/i.test(s)) return 1e3;
  if (/\(\s*(?:actual|exact|units?)\s*\)/i.test(s)) return 1;
  return sheetScale;
}

function detectRowScaleOverride(label: string, key: FieldKey, sheetScale = 1): number | undefined {
  if (PER_UNIT_KEYS.has(key)) return 1;
  // RT98-03(c): Monetary IAS 41 Biological Assets / Standing Timber scales with money scale instead of 1!
  if (isMonetaryStandingRow(label, key, sheetScale)) {
    return detectMoneyScaleFromText(label) ?? sheetScale;
  }
  if (VOLUME_KEYS.has(key)) return detectVolumeScaleFromText(label, key);
  // Explicit bare ($) / per-unit currency label
  if (/\(\s*(?:[$€£]|C\$|US\$|CAD|USD|EUR|SEK)\s*(?:\/(?:ton|tonne|mbf|msf|acre|ac|ha|m3|m³|cunit|sh|share))?\s*\)/i.test(label)) {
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

  // RT98-04(a): Strip leading sign BEFORE currency symbols so "-$45.20", "-€120", "-C$50" parse cleanly!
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

  // RT98-04(b): Strip trailing unit tokens AND trailing currency symbols/codes (order longest-first!)
  s = s.replace(/\s*(?:\/(?:ton|tonne|mbf|msf|acre|ac|ha|m3|m³|cunit|sh|share)|tons?\/(?:acre|ac)|m3\/ha|m³\/ha|mmbf|mmsf|mbf|msf|tons?|tonnes?|cunits?|m3|m³|acres?|ac|ha|hectares?|x|×)$/i, "").trim();
  s = s.replace(/\s*(?:USD|CAD|EUR|GBP|SEK|AUD|NZD|BRL|CHF|JPY|[$€£¥])$/i, "").trim();

  // Strip currency prefixes (and handle "$-45.20")
  s = s.replace(/^(?:US\$|CA\$|C\$|AU\$|A\$|NZ\$|R\$|USD|CAD|EUR|GBP|SEK|AUD|NZD|BRL|CHF|JPY|[$€£¥])\s*/i, "").trim();

  if (s.startsWith("-")) {
    negative = !negative;
    s = s.slice(1).trim();
  } else if (s.startsWith("+")) {
    s = s.slice(1).trim();
  }

  // Unit multipliers like 4.2B, 150M, 25K (NOT if followed by anything else)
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
      // RT98-04(d): "0,850" in EU locale is 0.850 (decimal comma), NOT 850!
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
  const val = (negative ? -n : n) * mult;
  return { value: val, fromPctString, hasInlineMult, ccy };
}

// RT98-08: Separate seriesKey ("FY" | "Q" | "H" | "YTD" | "LTM") & seqStep for strict consecutive carryforwards + parse 10-K/10-Q "Three/Six/Nine/Twelve Months Ended"!
function detectPeriodLabel(raw: string): { label: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean } | null {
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
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex?: number;
  rawText: string;
  ref: TimberAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: TimberAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: TimberForestrySubsector;
  harvestYieldIsMetric: boolean;
  standingIsMonetary: boolean;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: TimberAuditRef }>;
  }>;
}

function classifyTimberRow(label: string): { key: FieldKey; priority: number; additive?: boolean; isStrongSignal?: boolean } | null {
  const low = label.replace(/\u00A0/g, " ").trim().toLowerCase();
  if (!low) return null;

  // Standing Timber / Biological Assets (IAS 41) Rollforward (match BEFORE generic acres/depletion!)
  if (/\b(?:standing\s+timber|biological\s+assets?|forest\s+assets?\s+inventory|timber\s+inventory)\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_STANDING", priority: 4, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?)\b/i.test(low)) return { key: "END_STANDING", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:biological\s+(?:growth|accretion|revaluation)|timber\s+growth(?:\s+(?:and|&)\s+acquisitions?)?|net\s+biological\s+growth)\b/i.test(low)) {
    return { key: "BIO_GROWTH", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:standing\s+timber\s+harvest|harvest\s+depletion\s*\(?(?:tons?|m3|m³|vol)\)?|biological\s+harvest\s+depletion)\b/i.test(low)) {
    return { key: "STANDING_DEPLETION", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:standing\s+timber\s+land\s+sales?|timber\s+inventory\s+(?:dispositions?|land\s+sales?))\b/i.test(low)) {
    return { key: "STANDING_LAND_SALES", priority: 4, isStrongSignal: true };
  }

  // Timberland Acreage Rollforward & Harvest Yield
  if (/\b(?:timberland\s+)?(?:acres?|acreage|hectares?|forestland)\b/i.test(low) && !/\b(?:nav|value|price|yield|harvest\s+per|\/\s*(?:acre|ac|ha))\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_ACRES", priority: 4, isStrongSignal: true };
    if (/\b(?:acquisitions?|acquired|additions?|purchased)\b/i.test(low)) return { key: "ACRES_ACQUIRED", priority: 4, isStrongSignal: true };
    if (/\b(?:dispositions?|disposed|hbu\s+land\s+sales?|land\s+sales?|sold|divestitures?)\b/i.test(low)) return { key: "ACRES_SOLD", priority: 4, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?|owned(?:\s+and\s+leased)?|total)\b/i.test(low)) return { key: "END_ACRES", priority: /\b(?:ending|closing)\b/i.test(low) ? 4 : 3, isStrongSignal: true };
  }
  if (/\b(?:harvest\s+yield|sustainable\s+yield|tons?\s*\/\s*(?:acre|ac)|m3\s*\/\s*ha|m³\s*\/\s*ha|harvest\s+per\s+(?:acre|hectare))\b/i.test(low)) {
    return { key: "HARVEST_YIELD_ACRE", priority: 4, isStrongSignal: true };
  }

  // Timberland Valuation / NAV per Acre
  if (/\b(?:implied\s+)?(?:timberland\s+)?(?:nav|value)\s*(?:per\s*(?:acre|hectare)|\/\s*(?:acre|ac|ha))\b/i.test(low)) {
    return { key: "NAV_PER_ACRE", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:timberland\s+(?:asset\s+value|appraised\s+value|enterprise\s+value|fair\s+value|nav))\b/i.test(low) && !/\b(?:per\s*(?:acre|hectare)|\/\s*(?:acre|ac|ha))\b/i.test(low)) {
    return { key: "TIMBERLAND_ASSET_VALUE", priority: 4, isStrongSignal: true };
  }

  // Stumpage / Delivered Log Realization & Mill Realization
  if (/\b(?:stumpage|delivered\s+log|timber(?:\s+harvest)?)\s+(?:realization|price|pricing)\b|\brealization\s*\(\s*(?:[$€£]|C\$)\s*\/\s*(?:ton|tonne|m3|m³)\s*\)/i.test(low)) {
    return { key: "STUMPAGE_REALIZATION", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:lumber|osb|wood\s+products?|panel|mill)\s+(?:realization|selling\s+price|average\s+price)\b|\brealization\s*\(\s*(?:[$€£]|C\$)\s*\/\s*(?:mbf|msf)\s*\)/i.test(low)) {
    return { key: "MILL_REALIZATION", priority: 4, isStrongSignal: true };
  }

  // Sawlog, Chip-n-Saw, Pulpwood & Total Harvest Volume + Sawlog Mix % (RT98-09: separate CHIP_N_SAW_VOL & exclude cost/depletion/basis!)
  if (/\bsawlog\s+(?:mix|share|%)\b/i.test(low)) {
    return { key: "SAWLOG_MIX_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\bchip-?n-?saw\b/i.test(low) && !/\b(?:mix|%|price|realization|rev|sales|cost|depletion|basis|expense)\b/i.test(low)) {
    return { key: "CHIP_N_SAW_VOL", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:sawlog|sawtimber|grade\s+log)\s*(?:harvest|volume|tons?|tonnes?|m3|m³|mbf|mmbf|cunits?)?\b/i.test(low) && !/\b(?:mix|%|price|realization|rev|sales|cost|depletion|basis|expense)\b/i.test(low)) {
    return { key: "SAWLOG_VOL", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:pulpwood|fiber\s+wood|pulp\s+log)\s*(?:harvest|volume|tons?|tonnes?|m3|m³|mbf|mmbf|cunits?)?\b/i.test(low) && !/\b(?:mix|%|price|realization|rev|sales|cost|depletion|basis|expense)\b/i.test(low)) {
    return { key: "PULPWOOD_VOL", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:total\s+)?(?:timber\s+)?harvest\s+(?:volume|tons?|tonnes?|m3|m³|mbf|mmbf|cunits?)\b|\b(?:fee\s+)?timber\s+harvest(?:ed)?\b/i.test(low) && !/\b(?:yield|per\s+acre|\/acre|depletion|cost|rev|sales|price|realization|basis|expense)\b/i.test(low)) {
    return { key: "TOTAL_HARVEST_VOL", priority: 4, isStrongSignal: true };
  }

  // Lumber / OSB Shipments, Production, Mill Capacity & Mill Utilization %
  if (/\b(?:mill\s+)?(?:capacity\s+)?utilization(?:\s+rate)?\b/i.test(low)) {
    return { key: "MILL_UTIL_PCT", priority: 4, isStrongSignal: /\b(?:mill|lumber|osb|sawmill)\b/i.test(low) };
  }
  if (/\b(?:rated\s+)?(?:mill|sawmill|lumber|osb|wood\s+products?)\s+(?:rated\s+)?capacity\b/i.test(low) && !/\b(?:util|%|rate)\b/i.test(low)) {
    return { key: "MILL_CAPACITY", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:lumber|osb|panel|wood\s+products?|engineered\s+wood)\s+(?:shipments?|sales\s+volume|volume\s+shipped)\b/i.test(low) && !/\b(?:price|realization|rev|sales\s+\$)\b/i.test(low)) {
    return { key: "WOOD_SHIPMENTS", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:lumber|osb|panel|mill|wood\s+products?)\s+production\b/i.test(low) && !/\b(?:cost|capacity|util|%)\b/i.test(low)) {
    return { key: "WOOD_PRODUCTION", priority: 3, isStrongSignal: true };
  }

  // Timber Depletion & Real Estate Non-Cash Basis
  if (/\b(?:timber\s+)?depletion\b/i.test(low) && !/\b(?:standing\s+timber|biological|harvest\s+depletion\s*\(?(?:tons?|m3))\b/i.test(low)) {
    return { key: "TIMBER_DEPLETION", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:non-?cash\s+)?(?:basis|cost)\s+of\s+(?:real\s+estate|timberland)\s+sold\b|\breal\s+estate\s+non-?cash\s+basis\b/i.test(low)) {
    return { key: "RE_NONCASH_BASIS", priority: 4, isStrongSignal: true };
  }

  // Log & Fiber Cost & %
  if (/\b(?:log\s+(?:and|&)\s+fiber|fiber\s+(?:and|&)\s+log|wood\s+fiber)\s+cost\s*(?:%|ratio|pct|as\s+%)\b/i.test(low)) {
    return { key: "LOG_FIBER_COST_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:log\s+(?:and|&)\s+fiber|fiber\s+(?:and|&)\s+log|wood\s+fiber|stumpage\s+(?:and|&)\s+haul)\s+costs?\b/i.test(low) && !/%|\bratio\b/i.test(low)) {
    return { key: "LOG_FIBER_COST", priority: 4, isStrongSignal: true };
  }

  // Funds Available for Distribution (FAD), Payout & FAD/Share
  if (/\b(?:fad|funds?\s+available\s+for\s+distribution)\s+payout(?:\s+ratio)?\b|\bdividend\s+payout\s+(?:of\s+)?fad\b/i.test(low)) {
    return { key: "FAD_PAYOUT_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?(?:fad|funds?\s+available\s+for\s+distribution)\s*(?:per\s+share|\/\s*share)\b/i.test(low)) {
    return { key: "FAD_PER_SHARE", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?(?:funds?\s+available\s+for\s+distribution|\bfad\b)\b/i.test(low) && !/\b(?:payout|per\s+share|\/share|%|ratio)\b/i.test(low)) {
    return { key: "FAD", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:real\s+estate\s+(?:proceeds|basis)\s+adj(?:ustments?)?|hbu\s+proceeds\s+adj(?:ustments?)?|fad\s+adj(?:ustments?)?)\b/i.test(low)) {
    return { key: "RE_PROCEEDS_ADJ", priority: 3, isStrongSignal: true };
  }

  // Revenue Components & Total Revenue
  if (/\b(?:timberlands?|timber(?:\s+harvest)?|forestry)\s+(?:revenues?|net\s+sales|sales)\b/i.test(low) && !/\b(?:total\s+revenues?|real\s+estate|wood\s+products?)\b/i.test(low)) {
    return { key: "TIMBERLANDS_REV", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:wood\s+products?|lumber(?:\s+(?:and|&)\s+osb)?|engineered\s+wood|structural\s+panels?)\s+(?:revenues?|net\s+sales|sales)\b/i.test(low)) {
    return { key: "WOOD_PRODUCTS_REV", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:real\s+estate(?:\s*,?\s*energy\s*(?:and|&)\s*natural\s+resources|\s*(?:&|and|\/|,)\s*ene)?|ene\s+(?:and|&)\s+real\s+estate|climate\s+solutions?)\s+(?:revenues?|net\s+sales|sales)\b/i.test(low)) {
    return { key: "REAL_ESTATE_ENE_REV", priority: 4, isStrongSignal: true };
  }
  if (/\bother\s+(?:operating\s+)?(?:revenues?|net\s+sales|sales)\b/i.test(low)) {
    return { key: "OTHER_REV", priority: 2 };
  }
  if (/\b(?:total\s+(?:net\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|net\s+sales)\b/i.test(low) && !/\b(?:timberlands?|wood\s+products?|real\s+estate|%|ratio)\b/i.test(low)) {
    return { key: "TOTAL_REV", priority: 4 };
  }

  // COGS, Gross Profit, Gross Margin, Operating Income, D&A, Adj EBITDA
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low)) return { key: "GROSS_MARGIN_PCT", priority: 4 };
  if (/\bgross\s+profit\b/i.test(low) && !/%|\bmargin\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\b(?:cost\s+of\s+(?:products?\s+sold|sales|goods\s+sold|revenues?)|\bcogs\b)\b/i.test(low) && !/%|\bmargin\b|\bReal\s+estate\b/i.test(low)) {
    return { key: "COGS", priority: 4 };
  }
  // RT98-01: Match EBITDA_ADJ BEFORE ADJ_EBITDA and do NOT exclude "Adj. EBITDA" / "Adj EBITDA"!
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low)) return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 4 };
  if (/\b(?:ebitda\s+adj(?:ustments?)?|special\s+items?\s*(?:&|and)\s*adj(?:ustments?)?|other\s+ebitda\s+adj(?:ustments?)?)\b/i.test(low)) {
    return { key: "EBITDA_ADJ", priority: 3 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/\b(?:margin|%|ratio|debt|leverage|adjustments?)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:operating\s+(?:income|earnings?|profit)|\bebit\b)\b/i.test(low) && !/\b(?:margin|%|cash\s+flow|cfo)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|d\s*&\s*a|dd&a)\b/i.test(low) && !/\bdepletion\b/i.test(low)) {
    return { key: "DA", priority: 3 };
  }

  // Cash Flow, CapEx, Dividends, Diluted Shares, Debt, Cash, Net Debt, Net Debt / EBITDA
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low)) return { key: "CFO", priority: 4 };
  if (/\b(?:capital\s+expenditures?|silviculture\s+(?:and|&)\s+mill\s+capex|reforestation\s+(?:and|&)\s+capex|\bcapex\b)\b/i.test(low)) {
    return { key: "CAPEX", priority: 4, isStrongSignal: /\b(?:silviculture|reforestation)\b/i.test(low) };
  }
  if (/\b(?:cash\s+)?(?:common\s+)?dividends?\s*(?:paid|declared)?\b/i.test(low) && !/\b(?:per\s+share|yield|payout|%)\b/i.test(low)) {
    return { key: "CASH_DIVIDENDS", priority: 3 };
  }
  if (/\b(?:diluted\s+shares?|weighted[- ]average\s+diluted\s+shares?|common\s+shares?\s+outstanding)\b/i.test(low)) {
    return { key: "DILUTED_SHARES", priority: 3 };
  }
  if (/\b(?:net\s+debt\s*\/\s*(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?|net\s+debt\s+to\s+ebitda)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\b(?:ebitda|ratio|leverage|\/)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  // RT98-09: Only "Total Debt" / "Total Borrowings" has priority 4; "Total Long-Term Debt" stays additive with Short-Term Debt!
  if (/\b(?:total\s+(?:corporate\s+)?debt|total\s+borrowings?)\b/i.test(low) && !/\b(?:net|ebitda|ratio|leverage|long-?term|short-?term)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4 };
  }
  if (/\b(?:(?:total\s+)?short-?term\s+debt|(?:total\s+)?long-?term\s+debt)\b/i.test(low) && !/\b(?:net|ebitda|ratio|leverage)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 2, additive: true };
  }
  if (/\b(?:cash\s+(?:and|&)\s+cash\s+equivalents?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/\b(?:flow|dividend|basis|from\s+operat)\b/i.test(low)) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

// RT98-11: Include timberland acres/HBU/value-per-acre, remove bare "funds available for distribution" from anti-hijack bypass!
const EXPLICIT_TIMBER_ISSUER_OR_TERM_RE =
  /\b(?:weyerhaeuser|rayonier|potlatchdeltic|potlatch|west\s+fraser|interfor|canfor|louisiana-?pacific|boise\s+cascade|ufp\s+industries|stora\s+enso|svenska\s+cellulosa|\bsca\s+ab\b|upm-?kymmene|mercer\s+international|acadian\s+timber|timberland\s+reit|timberlands?\s+(?:revenues?|acres?|acreage|asset\s+value|appraised\s+value)|hbu\s+land\s+sales?|value\s+per\s+(?:acre|hectare)|stumpage|sawlog|sawtimber|pulpwood|silviculture|timber\s+depletion|standing\s+timber|\bmmbf\b|\bmmsf\b|oriented\s+strand\s+board|\bosb\b)\b/i;

function detectTimberSubsector(bannerText: string, corpus: string): TimberForestrySubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[TimberForestrySubsector, number]> = [
    ["TIMBERLAND_REIT", scoreFor(/\b(?:weyerhaeuser|rayonier|potlatchdeltic|acadian\s+timber|timberland\s+reit|funds?\s+available\s+for\s+distribution|\bfad\b|hbu\s+land\s+sales?|real\s+estate\s+ene)\b/i)],
    ["LUMBER_WOOD_PRODUCTS", scoreFor(/\b(?:west\s+fraser|interfor|canfor|louisiana-?pacific|boise\s+cascade|ufp\s+industries|lumber\s+shipments?|osb\s+shipments?|engineered\s+wood|sawmill)\b/i)],
    ["INTEGRATED_FORESTRY_PULP", scoreFor(/\b(?:stora\s+enso|svenska\s+cellulosa|upm-?kymmene|mercer\s+international|ias\s*41|biological\s+assets?|standing\s+timber|bio-?materials?)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_TIMBER_FORESTRY";
}

function isNonTimberSheet(bannerText: string, corpus: string): boolean {
  const combined = `${bannerText} ${corpus}`.toLowerCase();
  if (EXPLICIT_TIMBER_ISSUER_OR_TERM_RE.test(combined)) return false;
  // Reject non-timber REITs, Packaging/Corrugated, Oil & Gas, Mining, Banks, Insurance, SaaS, Airlines, Retail, Distribution!
  const nonTimberHits = [
    /\b(?:same-?store\s+noi|ffo\s+per\s+share|affo\s+per\s+share|occupancy\s+rate|revpar|adr\b|cap\s+rate|net\s+lease\s+reit|healthcare\s+reit)\b/i,
    /\b(?:containerboard|corrugated\s+box|beverage\s+can|folding\s+carton|packaging\s+integration)\b/i,
    /\b(?:all-?in\s+sustaining\s+cost|\baisc\b|gold\s+equivalent|ounces?\s+produced|proven\s+and\s+probable|ore\s+milled)\b/i,
    /\b(?:boe\/d|mcf\/d|proved\s+reserves|smog\b|asc\s*932|refining\s+crack\s+spread)\b/i,
    /\b(?:cet1\b|net\s+interest\s+margin|loan\s+loss\s+provision|basel\s+iii|naic\s+rbc|solvency\s+ii|combined\s+ratio|policyholder\s+benefits?)\b/i,
    /\b(?:annual\s+recurring\s+revenue|\barr\b|net\s+dollar\s+retention|\bndr\b|average\s+daily\s+sales|selling\s+days)\b/i,
    /\b(?:available\s+seat\s+miles|\basm\b|rasm\b|casm\b|load\s+factor|same-?store\s+sales)\b/i,
  ].filter((re) => re.test(combined)).length;
  return nonTimberHits >= 1;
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

  if (key === "FAD_PAYOUT_PCT" && entry.value > 0 && entry.value <= 2.5 && !rowUsesPoints) {
    return entry.value * 100;
  }
  if (rowUsesPoints && Math.abs(entry.value) >= 0.25) return entry.value;
  if (Math.abs(entry.value) <= 1.0) return entry.value * 100;
  return entry.value;
}

function normalizeMoney(entry: RawCellEntry, sheetScale: number): number {
  // RT98-04(c): Inline multiplier strings like "$4.2B" already scaled -> NEVER double-multiply by sheetScale!
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? sheetScale;
  return entry.value * sc;
}

function normalizeVolume(entry: RawCellEntry): number {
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

function buildRowPctPointsMap(
  periods: Array<{ fields: Map<FieldKey, RawCellEntry> }>,
): Map<FieldKey, boolean> {
  const map = new Map<FieldKey, boolean>();
  const pctKeys: FieldKey[] = [
    "SAWLOG_MIX_PCT",
    "MILL_UTIL_PCT",
    "LOG_FIBER_COST_PCT",
    "GROSS_MARGIN_PCT",
    "ADJ_EBITDA_MARGIN_PCT",
    "FAD_PAYOUT_PCT",
  ];
  for (const pk of pctKeys) {
    let hasPoints = false;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) > 1.0 && pk !== "FAD_PAYOUT_PCT") {
        hasPoints = true;
        break;
      }
      if (e && !e.isPercentFmt && !e.fromPctString && pk === "FAD_PAYOUT_PCT" && Math.abs(e.value) > 3.0) {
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

    // Detect headerRow FIRST so bannerText never captures data-row scale overrides!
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
    if (isNonTimberSheet(bannerText, corpus)) continue;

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
      formulaErrors: [] as Array<{ label: string; raw: string; ref: TimberAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let strongSignals = 0;
    let harvestYieldIsMetric = /\b(?:m3\s*\/\s*ha|m³\s*\/\s*ha|hectares?|\bha\b)\b/i.test(corpus);
    let standingIsMonetary = false;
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

      const cls = classifyTimberRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal } = cls;
      if (isStrongSignal) strongSignals++;
      if (key === "HARVEST_YIELD_ACRE" && /\b(?:m3\s*\/\s*ha|m³\s*\/\s*ha|per\s+hectare)\b/i.test(label)) {
        harvestYieldIsMetric = true;
      }
      if (isMonetaryStandingRow(label, key, currentSectionScale)) {
        standingIsMonetary = true;
      }

      const rowScaleOverride =
        key === "DILUTED_SHARES"
          ? detectShareScaleFromText(label, sheetScale)
          : detectRowScaleOverride(label, key, currentSectionScale) ?? (!VOLUME_KEYS.has(key) && !PER_UNIT_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: TimberAuditRef = { sheet: sheet.name, address: cell.addr, label };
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

    const hasExplicitTitle = EXPLICIT_TIMBER_ISSUER_OR_TERM_RE.test(bannerText);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectTimberSubsector(bannerText, corpus),
      harvestYieldIsMetric,
      standingIsMonetary,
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
  if (!fullText || isNonTimberSheet(bannerText, fullText)) return [];
  if (!EXPLICIT_TIMBER_ISSUER_OR_TERM_RE.test(fullText)) return [];

  const moneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: TimberAuditRef }> }>();
  let strongSignals = 0;
  let harvestYieldIsMetric = /\b(?:m3\s*\/\s*ha|m³\s*\/\s*ha|hectares?|\bha\b)\b/i.test(fullText);
  let standingIsMonetary = false;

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
      const cls = classifyTimberRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      if (cls.key === "HARVEST_YIELD_ACRE" && /\b(?:m3\s*\/\s*ha|m³\s*\/\s*ha|per\s+hectare)\b/i.test(row.label)) {
        harvestYieldIsMetric = true;
      }
      if (isMonetaryStandingRow(row.label, cls.key, tblScale)) standingIsMonetary = true;
      const rowScaleOverride =
        cls.key === "DILUTED_SHARES"
          ? detectShareScaleFromText(row.label, tblScale)
          : detectRowScaleOverride(row.label, cls.key, tblScale) ?? (!VOLUME_KEYS.has(cls.key) && !PER_UNIT_KEYS.has(cls.key) && tblScale !== moneyScale ? tblScale : undefined);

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
        const ref: TimberAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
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
          ccy: parsed.ccy,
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
      sheetName: "PDF_Timber_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectTimberSubsector(bannerText, fullText),
      harvestYieldIsMetric,
      standingIsMonetary,
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runTimberForestryLumberAudit(
  input: TimberAuditInput,
  opts?: TimberAuditOptions,
): TimberForestryAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "timber_schedule.xlsx";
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
        subsector: "GENERAL_TIMBER_FORESTRY",
        subsectorLabel: formatTimberSubsectorLabel("GENERAL_TIMBER_FORESTRY"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: TimberAuditCheck[] = [];
  const schedule: TimberPeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `TIMB-${checkIdx++}`;

  // RT98-06: Decouple dollar explicitMat from %/ratio/volume proofs so `--materiality 1000` NEVER disables % or leverage checks!
  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(scale * 0.5, Math.abs(mag) * 0.005, 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const volTol = (mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat === 0) return fpFloor;
    return Math.max(Math.abs(mag) * 0.005, 1.0);
  };

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const sym = formatTimberCurrencySymbol(ccy);
    const pushCheck = (chk: Omit<TimberAuditCheck, "id" | "currency">) => {
      checks.push({ id: nextId(), currency: ccy, ...chk });
    };

    // Cross-row currency mismatch warning
    const distinctCcys = new Set<string>([ccy]);
    for (const pb of tbl.periods) {
      for (const e of pb.fields.values()) {
        if (e.ccy) distinctCcys.add(e.ccy.toUpperCase());
      }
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
      isYtdOrPartial: boolean;
      sched: TimberPeriodSchedule;
      begAcresRef?: TimberAuditRef;
      endAcresRef?: TimberAuditRef;
      begStandingRef?: TimberAuditRef;
      endStandingRef?: TimberAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): TimberAuditRef[] => {
        const out: TimberAuditRef[] = [];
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
      const getV = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeVolume(e) : undefined;
      };
      const getU = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? e.value : undefined;
      };
      const getP = (k: FieldKey, expPct?: number): number | undefined => {
        const e = f.get(k);
        return e ? normalizePct(e, k, tbl.rowPctUsesPoints.get(k) ?? false, expPct) : undefined;
      };

      // Emit formula eval errors
      for (const fe of pb.formulaErrors) {
        checks.push({
          id: nextId(),
          kind: "TIMBER_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula Error in ${fe.label}`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluated to ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      const timberlandsRevenue = getM("TIMBERLANDS_REV");
      const woodProductsRevenue = getM("WOOD_PRODUCTS_REV");
      const realEstateEneRevenue = getM("REAL_ESTATE_ENE_REV");
      const otherRevenue = getM("OTHER_REV");
      const totalRevenue = getM("TOTAL_REV");

      const sawlogVolume = getV("SAWLOG_VOL");
      const chipNSawVolume = getV("CHIP_N_SAW_VOL");
      const pulpwoodVolume = getV("PULPWOOD_VOL");
      const totalHarvestVolume = getV("TOTAL_HARVEST_VOL");
      const stumpageRealization = getU("STUMPAGE_REALIZATION");

      const woodShipments = getV("WOOD_SHIPMENTS");
      const woodProduction = getV("WOOD_PRODUCTION");
      const millCapacity = getV("MILL_CAPACITY");
      const millRealization = getU("MILL_REALIZATION");

      const logFiberCost = getM("LOG_FIBER_COST");
      const costOfProductsSold = getM("COGS");
      const timberDepletion = getM("TIMBER_DEPLETION");
      const grossProfit = getM("GROSS_PROFIT");
      const operatingIncome = getM("OP_INCOME");
      const depreciationAmort = getM("DA");
      const realEstateNonCashBasis = getM("RE_NONCASH_BASIS");
      const ebitdaAdjustments = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const begAcres = getV("BEG_ACRES");
      const acresAcquired = getV("ACRES_ACQUIRED");
      const acresSold = getV("ACRES_SOLD");
      const endAcres = getV("END_ACRES");
      const harvestYieldPerAcre = getU("HARVEST_YIELD_ACRE");

      const begStandingTimber = getV("BEG_STANDING");
      const biologicalGrowth = getV("BIO_GROWTH");
      const standingHarvestDepletion = getV("STANDING_DEPLETION");
      const standingLandSales = getV("STANDING_LAND_SALES");
      const endStandingTimber = getV("END_STANDING");

      const operatingCashFlow = getM("CFO");
      const capex = getM("CAPEX");
      const realEstateProceedsAdj = getM("RE_PROCEEDS_ADJ");
      const fad = getM("FAD");
      const cashDividends = getM("CASH_DIVIDENDS");
      const dilutedShares = getM("DILUTED_SHARES");
      const fadPerShare = getU("FAD_PER_SHARE");
      const timberlandAssetValue = getM("TIMBERLAND_ASSET_VALUE");
      const navPerAcre = getU("NAV_PER_ACRE");

      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getU("NET_DEBT_EBITDA");

      // Domain non-negative guards (strict physical & regulatory domains)
      const nonNegPairs: Array<[FieldKey, string, number | undefined]> = [
        ["TOTAL_HARVEST_VOL", "Total Harvest Volume", totalHarvestVolume],
        ["SAWLOG_VOL", "Sawlog Volume", sawlogVolume],
        ["PULPWOOD_VOL", "Pulpwood Volume", pulpwoodVolume],
        ["WOOD_SHIPMENTS", "Wood Products Shipments", woodShipments],
        ["MILL_CAPACITY", "Rated Mill Capacity", millCapacity],
        ["BEG_ACRES", "Beginning Timberland Acres", begAcres],
        ["END_ACRES", "Ending Timberland Acres", endAcres],
        ["STUMPAGE_REALIZATION", "Stumpage Realization", stumpageRealization],
        ["MILL_REALIZATION", "Mill Realization", millRealization],
        ["DILUTED_SHARES", "Diluted Shares", dilutedShares],
        ["TOTAL_DEBT", "Total Debt", totalDebt],
      ];
      for (const [k, nm, v] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          checks.push({
            id: nextId(),
            kind: "TIMBER_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Negative ${nm}`,
            detail: `${nm} cannot be negative (reported ${fmtNum(v, 2)}).`,
            expectedValue: 0,
            actualValue: v,
            variance: v,
            refs: refsOf(k),
          });
        }
      }

      // Compute expected % values for disambiguation
      const expSawlogMix = sawlogVolume !== undefined && totalHarvestVolume && totalHarvestVolume > 0 ? (sawlogVolume / totalHarvestVolume) * 100 : undefined;
      const sawlogMixPct = getP("SAWLOG_MIX_PCT", expSawlogMix);

      const millOutputForUtil = woodProduction ?? woodShipments;
      const expMillUtil = millOutputForUtil !== undefined && millCapacity && millCapacity > 0 ? (millOutputForUtil / millCapacity) * 100 : undefined;
      const millUtilizationPct = getP("MILL_UTIL_PCT", expMillUtil);

      const expFiberPct = logFiberCost !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(logFiberCost) / totalRevenue) * 100 : undefined;
      const logFiberCostPct = getP("LOG_FIBER_COST_PCT", expFiberPct);

      const expGmPct = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGmPct);

      const expEbitdaMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbitdaMargin);

      const expFadPayout = cashDividends !== undefined && fad && fad > 0 ? (Math.abs(cashDividends) / fad) * 100 : undefined;
      const fadPayoutPct = getP("FAD_PAYOUT_PCT", expFadPayout);

      // 1. TIMBER_REV_MIX_PROOF
      const revComponents = [timberlandsRevenue, woodProductsRevenue, realEstateEneRevenue, otherRevenue].filter((v): v is number => v !== undefined);
      if (totalRevenue !== undefined && revComponents.length >= 2) {
        const expRev = (timberlandsRevenue ?? 0) + (woodProductsRevenue ?? 0) + (realEstateEneRevenue ?? 0) + (otherRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        checks.push({
          id: nextId(),
          kind: "TIMBER_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Revenue Segment Mix Cross-Foot`,
          detail: ok
            ? `Segment revenues sum to ${formatTimberMoney(expRev, ccy)}, matching Total Revenue ${formatTimberMoney(totalRevenue, ccy)}.`
            : `Segment revenues sum to ${formatTimberMoney(expRev, ccy)} vs reported Total Revenue ${formatTimberMoney(totalRevenue, ccy)} (variance ${formatTimberMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TIMBERLANDS_REV", "WOOD_PRODUCTS_REV", "REAL_ESTATE_ENE_REV", "OTHER_REV", "TOTAL_REV"),
        });
      }

      // 2. TIMBER_HARVEST_REV_PROOF: Harvest Volume × Stumpage/Log Realization = Timberlands Revenue
      if (totalHarvestVolume !== undefined && totalHarvestVolume > 0 && stumpageRealization !== undefined && stumpageRealization >= 0 && timberlandsRevenue !== undefined) {
        const expTimberRev = totalHarvestVolume * stumpageRealization;
        const diff = timberlandsRevenue - expTimberRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(timberlandsRevenue), Math.abs(expTimberRev)));
        const ok = Math.abs(diff) <= tol;
        checks.push({
          id: nextId(),
          kind: "TIMBER_HARVEST_REV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Harvest Volume × Realization = Timberlands Revenue`,
          detail: ok
            ? `Harvest ${fmtNum(totalHarvestVolume, 0)} × ${sym}${fmtNum(stumpageRealization, 2)} = ${formatTimberMoney(expTimberRev, ccy)}, tying Timberlands Revenue ${formatTimberMoney(timberlandsRevenue, ccy)}.`
            : `Harvest ${fmtNum(totalHarvestVolume, 0)} × ${sym}${fmtNum(stumpageRealization, 2)} = ${formatTimberMoney(expTimberRev, ccy)} vs reported Timberlands Revenue ${formatTimberMoney(timberlandsRevenue, ccy)} (variance ${formatTimberMoney(diff, ccy)}).`,
          expectedValue: expTimberRev,
          actualValue: timberlandsRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_HARVEST_VOL", "STUMPAGE_REALIZATION", "TIMBERLANDS_REV"),
        });
      }

      // 3. TIMBER_SAWLOG_MIX_PROOF: Sawlog (+ Chip-n-Saw) + Pulpwood = Total Harvest Volume & Sawlog Mix % (RT98-09!)
      if (sawlogVolume !== undefined && (pulpwoodVolume !== undefined || chipNSawVolume !== undefined) && totalHarvestVolume !== undefined) {
        const expTot = sawlogVolume + (chipNSawVolume ?? 0) + (pulpwoodVolume ?? 0);
        const diff = totalHarvestVolume - expTot;
        const ok = Math.abs(diff) <= volTol(Math.max(expTot, totalHarvestVolume));
        pushCheck({
          kind: "TIMBER_SAWLOG_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Sawlog${chipNSawVolume !== undefined ? " + Chip-n-Saw" : ""} + Pulpwood = Total Harvest Volume`,
          detail: ok
            ? `Sawlog (${fmtNum(sawlogVolume, 0)})${chipNSawVolume !== undefined ? ` + Chip-n-Saw (${fmtNum(chipNSawVolume, 0)})` : ""} + Pulpwood (${fmtNum(pulpwoodVolume ?? 0, 0)}) = ${fmtNum(expTot, 0)}, matching Total Harvest ${fmtNum(totalHarvestVolume, 0)}.`
            : `Harvest grade sum (${fmtNum(expTot, 0)}) differs from Total Harvest (${fmtNum(totalHarvestVolume, 0)}) by ${fmtNum(diff, 1)}.`,
          expectedValue: expTot,
          actualValue: totalHarvestVolume,
          variance: diff,
          unit: "TONS",
          refs: refsOf("SAWLOG_VOL", "CHIP_N_SAW_VOL", "PULPWOOD_VOL", "TOTAL_HARVEST_VOL"),
        });
      }
      if (sawlogVolume !== undefined && totalHarvestVolume && totalHarvestVolume > 0 && sawlogMixPct !== undefined) {
        const expMix = (sawlogVolume / totalHarvestVolume) * 100;
        const diff = sawlogMixPct - expMix;
        const ok = Math.abs(diff) <= pctTol();
        checks.push({
          id: nextId(),
          kind: "TIMBER_SAWLOG_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Sawlog Mix % Proof`,
          detail: ok
            ? `Sawlog Mix ${fmtNum(sawlogMixPct, 1)}% matches Sawlog ÷ Total Harvest (${fmtNum(expMix, 1)}%).`
            : `Reported Sawlog Mix ${fmtNum(sawlogMixPct, 1)}% differs from implied ${fmtNum(expMix, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expMix,
          actualValue: sawlogMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SAWLOG_VOL", "TOTAL_HARVEST_VOL", "SAWLOG_MIX_PCT"),
        });
      }

      // 4. TIMBER_WOOD_SHIP_REV_PROOF: Wood Shipments (MBF/MSF) × Mill Realization ($/MBF or $/MSF) = Wood Products Revenue
      if (woodShipments !== undefined && woodShipments > 0 && millRealization !== undefined && millRealization >= 0 && woodProductsRevenue !== undefined) {
        const expWoodRev = woodShipments * millRealization;
        const diff = woodProductsRevenue - expWoodRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(woodProductsRevenue), Math.abs(expWoodRev)));
        const ok = Math.abs(diff) <= tol;
        checks.push({
          id: nextId(),
          kind: "TIMBER_WOOD_SHIP_REV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Wood Shipments × Mill Realization = Wood Products Revenue`,
          detail: ok
            ? `Shipments (${fmtNum(woodShipments, 0)} MBF/MSF) × ${sym}${fmtNum(millRealization, 2)} = ${formatTimberMoney(expWoodRev, ccy)}, matching Wood Products Revenue ${formatTimberMoney(woodProductsRevenue, ccy)}.`
            : `Shipments × Mill Realization = ${formatTimberMoney(expWoodRev, ccy)} vs reported Wood Products Revenue ${formatTimberMoney(woodProductsRevenue, ccy)} (variance ${formatTimberMoney(diff, ccy)}).`,
          expectedValue: expWoodRev,
          actualValue: woodProductsRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("WOOD_SHIPMENTS", "MILL_REALIZATION", "WOOD_PRODUCTS_REV"),
        });
      }

      // 5. TIMBER_MILL_UTIL_PROOF: Output ÷ Rated Mill Capacity × 100 = Mill Capacity Utilization %
      if (millOutputForUtil !== undefined && millCapacity && millCapacity > 0 && millUtilizationPct !== undefined) {
        const expUtil = (millOutputForUtil / millCapacity) * 100;
        const diff = millUtilizationPct - expUtil;
        const ok = Math.abs(diff) <= pctTol();
        checks.push({
          id: nextId(),
          kind: "TIMBER_MILL_UTIL_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Mill Capacity Utilization % Proof`,
          detail: ok
            ? `Mill Utilization ${fmtNum(millUtilizationPct, 1)}% ties Output ÷ Rated Capacity (${fmtNum(expUtil, 1)}%).`
            : `Reported Mill Utilization ${fmtNum(millUtilizationPct, 1)}% differs from implied ${fmtNum(expUtil, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expUtil,
          actualValue: millUtilizationPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("WOOD_PRODUCTION", "WOOD_SHIPMENTS", "MILL_CAPACITY", "MILL_UTIL_PCT"),
        });
      }

      // 6. TIMBER_GROSS_PROFIT_PROOF: Total Revenue − COGS (− Separate Depletion ONLY when presented above Gross Profit or COGS excludes depletion! RT98-05!)
      if (totalRevenue !== undefined && costOfProductsSold !== undefined && grossProfit !== undefined) {
        const cogsMag = Math.abs(costOfProductsSold);
        const deplRow = f.get("TIMBER_DEPLETION")?.rowIndex;
        const gpRow = f.get("GROSS_PROFIT")?.rowIndex;
        const cogsLabel = f.get("COGS")?.ref.label ?? "";
        const depletionIsAboveGp =
          timberDepletion !== undefined &&
          (/\bex(?:cl(?:uding)?\.?)?[- ]?(?:depletion|d&a|dd&a)\b/i.test(cogsLabel) ||
            (deplRow !== undefined && gpRow !== undefined && deplRow < gpRow));
        const expGp = depletionIsAboveGp ? totalRevenue - cogsMag - Math.abs(timberDepletion!) : totalRevenue - cogsMag;
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "TIMBER_GROSS_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit Cross-Foot`,
          detail: ok
            ? `Gross Profit ${formatTimberMoney(grossProfit, ccy)} reconciles to Total Revenue − Cost of Products Sold${depletionIsAboveGp ? " − Depletion" : ""} (${formatTimberMoney(expGp, ccy)}).`
            : `Reported Gross Profit ${formatTimberMoney(grossProfit, ccy)} differs from implied ${formatTimberMoney(expGp, ccy)} (variance ${formatTimberMoney(diff, ccy)}${timberDepletion !== undefined && !depletionIsAboveGp && Math.abs(diff + Math.abs(timberDepletion)) <= tol ? " — Timber Depletion appears double-counted below COGS!" : ""}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COGS", ...(depletionIsAboveGp ? (["TIMBER_DEPLETION"] as FieldKey[]) : []), "GROSS_PROFIT"),
        });
      }
      if (grossProfit !== undefined && totalRevenue && totalRevenue > 0 && grossMarginPct !== undefined) {
        const expGm = (grossProfit / totalRevenue) * 100;
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        checks.push({
          id: nextId(),
          kind: "TIMBER_GROSS_PROFIT_PROOF",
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

      // 7. TIMBER_FIBER_COST_PCT_PROOF
      if (logFiberCost !== undefined && totalRevenue && totalRevenue > 0 && logFiberCostPct !== undefined) {
        const expFp = (Math.abs(logFiberCost) / totalRevenue) * 100;
        const diff = logFiberCostPct - expFp;
        const ok = Math.abs(diff) <= pctTol();
        checks.push({
          id: nextId(),
          kind: "TIMBER_FIBER_COST_PCT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Log & Fiber Cost % Proof`,
          detail: ok
            ? `Log & Fiber Cost % (${fmtNum(logFiberCostPct, 1)}%) ties to Log & Fiber Cost ÷ Total Revenue (${fmtNum(expFp, 1)}%).`
            : `Reported Log & Fiber Cost % (${fmtNum(logFiberCostPct, 1)}%) differs from implied ${fmtNum(expFp, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expFp,
          actualValue: logFiberCostPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("LOG_FIBER_COST", "TOTAL_REV", "LOG_FIBER_COST_PCT"),
        });
      }

      // 8. TIMBER_EBITDA_BRIDGE_PROOF: Operating Income + D&A + Timber Depletion + RE Non-Cash Basis + Adj = Adj. EBITDA & Margin %
      if (operatingIncome !== undefined && adjEbitda !== undefined && (depreciationAmort !== undefined || timberDepletion !== undefined || realEstateNonCashBasis !== undefined)) {
        const expEbitda =
          operatingIncome +
          Math.abs(depreciationAmort ?? 0) +
          Math.abs(timberDepletion ?? 0) +
          Math.abs(realEstateNonCashBasis ?? 0) +
          (ebitdaAdjustments ?? 0);
        const diff = adjEbitda - expEbitda;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEbitda)));
        const ok = Math.abs(diff) <= tol;
        checks.push({
          id: nextId(),
          kind: "TIMBER_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (EBIT + D&A + Depletion + RE Basis)`,
          detail: ok
            ? `Adjusted EBITDA ${formatTimberMoney(adjEbitda, ccy)} reconciles to EBIT + D&A + Timber Depletion + Non-Cash RE Basis (${formatTimberMoney(expEbitda, ccy)}).`
            : `Reported Adjusted EBITDA ${formatTimberMoney(adjEbitda, ccy)} differs from bridge ${formatTimberMoney(expEbitda, ccy)} (variance ${formatTimberMoney(diff, ccy)}).`,
          expectedValue: expEbitda,
          actualValue: adjEbitda,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "DA", "TIMBER_DEPLETION", "RE_NONCASH_BASIS", "EBITDA_ADJ", "ADJ_EBITDA"),
        });
      }
      if (adjEbitda !== undefined && totalRevenue && totalRevenue > 0 && adjEbitdaMarginPct !== undefined) {
        const expEm = (adjEbitda / totalRevenue) * 100;
        const diff = adjEbitdaMarginPct - expEm;
        const ok = Math.abs(diff) <= pctTol();
        checks.push({
          id: nextId(),
          kind: "TIMBER_EBITDA_BRIDGE_PROOF",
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

      // 9. TIMBER_ACRES_ROLLFORWARD_PROOF: Beg Acres + Acquired − Sold = End Acres
      if (begAcres !== undefined && endAcres !== undefined && (acresAcquired !== undefined || acresSold !== undefined)) {
        const expEnd = begAcres + Math.abs(acresAcquired ?? 0) - Math.abs(acresSold ?? 0);
        const diff = endAcres - expEnd;
        const ok = Math.abs(diff) <= volTol(Math.max(endAcres, expEnd));
        checks.push({
          id: nextId(),
          kind: "TIMBER_ACRES_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Timberland Acreage Rollforward`,
          detail: ok
            ? `Beginning (${formatTimberAcres(begAcres)}) + Acquired (${formatTimberAcres(Math.abs(acresAcquired ?? 0))}) − Sold (${formatTimberAcres(Math.abs(acresSold ?? 0))}) = Ending (${formatTimberAcres(endAcres)}).`
            : `Implied Ending Timberland Acres ${formatTimberAcres(expEnd)} differs from reported ${formatTimberAcres(endAcres)} (variance ${fmtNum(diff, 0)} ac).`,
          expectedValue: expEnd,
          actualValue: endAcres,
          variance: diff,
          unit: "ACRES",
          refs: refsOf("BEG_ACRES", "ACRES_ACQUIRED", "ACRES_SOLD", "END_ACRES"),
        });
      }

      // 11. TIMBER_HARVEST_YIELD_PROOF: Annualized Harvest Volume ÷ Avg (or Ending) Acres = Harvest Yield
      const avgAcres = begAcres !== undefined && endAcres !== undefined ? (begAcres + endAcres) / 2 : endAcres;
      if (totalHarvestVolume !== undefined && avgAcres && avgAcres > 0 && harvestYieldPerAcre !== undefined) {
        const annVol = totalHarvestVolume * pb.ann;
        const expAvg = annVol / avgAcres;
        const expEnd = endAcres && endAcres > 0 ? annVol / endAcres : expAvg;
        const expYield = Math.abs(harvestYieldPerAcre - expAvg) <= Math.abs(harvestYieldPerAcre - expEnd) ? expAvg : expEnd;
        const diff = harvestYieldPerAcre - expYield;
        const ok = Math.abs(diff) <= ratioTol();
        checks.push({
          id: nextId(),
          kind: "TIMBER_HARVEST_YIELD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Sustainable Harvest Yield / Acre Proof`,
          detail: ok
            ? `Harvest Yield ${fmtNum(harvestYieldPerAcre, 2)}/ac matches Annualized Harvest ÷ Timberland Acres (${fmtNum(expYield, 2)}/ac).`
            : `Reported Harvest Yield ${fmtNum(harvestYieldPerAcre, 2)}/ac differs from implied ${fmtNum(expYield, 2)}/ac (variance ${fmtNum(diff, 2)}).`,
          expectedValue: expYield,
          actualValue: harvestYieldPerAcre,
          variance: diff,
          unit: "PER_UNIT",
          refs: refsOf("TOTAL_HARVEST_VOL", "BEG_ACRES", "END_ACRES", "HARVEST_YIELD_ACRE"),
        });
      }

      // 12. TIMBER_STANDING_ROLLFORWARD_PROOF (IAS 41 / Biological Assets Inventory)
      if (begStandingTimber !== undefined && endStandingTimber !== undefined && (biologicalGrowth !== undefined || standingHarvestDepletion !== undefined)) {
        const expEndSt =
          begStandingTimber +
          (biologicalGrowth ?? 0) -
          Math.abs(standingHarvestDepletion ?? 0) -
          Math.abs(standingLandSales ?? 0);
        const diff = endStandingTimber - expEndSt;
        const ok = Math.abs(diff) <= volTol(Math.max(Math.abs(endStandingTimber), Math.abs(expEndSt)));
        checks.push({
          id: nextId(),
          kind: "TIMBER_STANDING_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Standing Timber / Biological Assets Rollforward`,
          detail: ok
            ? `Beginning (${fmtNum(begStandingTimber, 0)}) + Growth (${fmtNum(biologicalGrowth ?? 0, 0)}) − Depletion (${fmtNum(Math.abs(standingHarvestDepletion ?? 0), 0)}) − Land Sales (${fmtNum(Math.abs(standingLandSales ?? 0), 0)}) = Ending (${fmtNum(endStandingTimber, 0)}).`
            : `Implied Ending Standing Timber (${fmtNum(expEndSt, 0)}) differs from reported (${fmtNum(endStandingTimber, 0)}) by ${fmtNum(diff, 1)}.`,
          expectedValue: expEndSt,
          actualValue: endStandingTimber,
          variance: diff,
          unit: "TONS",
          refs: refsOf("BEG_STANDING", "BIO_GROWTH", "STANDING_DEPLETION", "STANDING_LAND_SALES", "END_STANDING"),
        });
      }

      // 14. TIMBER_FAD_BRIDGE_PROOF: CFO − CapEx (+ Real Estate Proceeds Adj) = FAD
      if (operatingCashFlow !== undefined && capex !== undefined && fad !== undefined) {
        const expFad = operatingCashFlow - Math.abs(capex) + (realEstateProceedsAdj ?? 0);
        const diff = fad - expFad;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(fad), Math.abs(expFad)));
        const ok = Math.abs(diff) <= tol;
        checks.push({
          id: nextId(),
          kind: "TIMBER_FAD_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Funds Available for Distribution (FAD) Bridge`,
          detail: ok
            ? `FAD ${formatTimberMoney(fad, ccy)} ties to CFO (${formatTimberMoney(operatingCashFlow, ccy)}) − CapEx (${formatTimberMoney(Math.abs(capex), ccy)})${realEstateProceedsAdj ? ` + RE Adj (${formatTimberMoney(realEstateProceedsAdj, ccy)})` : ""}.`
            : `Reported FAD ${formatTimberMoney(fad, ccy)} differs from CFO − CapEx bridge ${formatTimberMoney(expFad, ccy)} (variance ${formatTimberMoney(diff, ccy)}).`,
          expectedValue: expFad,
          actualValue: fad,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "CAPEX", "RE_PROCEEDS_ADJ", "FAD"),
        });
      }

      // 15. TIMBER_FAD_PAYOUT_PROOF: Cash Dividends ÷ FAD × 100 = FAD Payout % & FAD/Share
      if (cashDividends !== undefined && fad !== undefined && fad > 0 && fadPayoutPct !== undefined) {
        const expPayout = (Math.abs(cashDividends) / fad) * 100;
        const diff = fadPayoutPct - expPayout;
        const ok = Math.abs(diff) <= pctTol();
        checks.push({
          id: nextId(),
          kind: "TIMBER_FAD_PAYOUT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FAD Payout Ratio % Proof`,
          detail: ok
            ? `FAD Payout Ratio ${fmtNum(fadPayoutPct, 1)}% ties to Cash Dividends ÷ FAD (${fmtNum(expPayout, 1)}%).`
            : `Reported FAD Payout Ratio ${fmtNum(fadPayoutPct, 1)}% differs from implied ${fmtNum(expPayout, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expPayout,
          actualValue: fadPayoutPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("CASH_DIVIDENDS", "FAD", "FAD_PAYOUT_PCT"),
        });
      }
      if (fad !== undefined && dilutedShares && dilutedShares > 0 && fadPerShare !== undefined) {
        const expFps = fad / dilutedShares;
        const diff = fadPerShare - expFps;
        const fpsTol = explicitMat === 0 ? Math.max(1e-6, Math.abs(expFps) * 1e-9) : Math.max(0.02, Math.abs(expFps) * 0.005);
        const ok = Math.abs(diff) <= fpsTol;
        pushCheck({
          kind: "TIMBER_FAD_PAYOUT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FAD per Share Proof`,
          detail: ok
            ? `FAD/Share ${sym}${fmtNum(fadPerShare, 2)} ties to FAD ÷ Diluted Shares (${sym}${fmtNum(expFps, 2)}).`
            : `Reported FAD/Share ${sym}${fmtNum(fadPerShare, 2)} differs from implied ${sym}${fmtNum(expFps, 2)} (variance ${sym}${fmtNum(diff, 2)}).`,
          expectedValue: expFps,
          actualValue: fadPerShare,
          variance: diff,
          unit: "PER_UNIT",
          refs: refsOf("FAD", "DILUTED_SHARES", "FAD_PER_SHARE"),
        });
      }

      // 16. TIMBER_NAV_PER_ACRE_PROOF: Timberland Asset Value ÷ Ending Acres = Implied Value / Acre
      if (timberlandAssetValue !== undefined && endAcres && endAcres > 0 && navPerAcre !== undefined) {
        const expNav = timberlandAssetValue / endAcres;
        const diff = navPerAcre - expNav;
        const navTol = explicitMat === 0 ? Math.max(1e-6, Math.abs(expNav) * 1e-9) : Math.max(2.0, Math.abs(expNav) * 0.005);
        const ok = Math.abs(diff) <= navTol;
        pushCheck({
          kind: "TIMBER_NAV_PER_ACRE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Implied Timberland Value / Acre Proof`,
          detail: ok
            ? `Implied Value/Acre ${sym}${fmtNum(navPerAcre, 0)}/ac ties to Timberland Value ÷ Ending Acres (${sym}${fmtNum(expNav, 0)}/ac).`
            : `Reported Value/Acre ${sym}${fmtNum(navPerAcre, 0)}/ac differs from implied ${sym}${fmtNum(expNav, 0)}/ac (variance ${sym}${fmtNum(diff, 0)}/ac).`,
          expectedValue: expNav,
          actualValue: navPerAcre,
          variance: diff,
          unit: "PER_UNIT",
          refs: refsOf("TIMBERLAND_ASSET_VALUE", "END_ACRES", "NAV_PER_ACRE"),
        });
      }

      // 17A. TIMBER_NET_DEBT_PROOF: Total Debt − Cash = Net Debt
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        checks.push({
          id: nextId(),
          kind: "TIMBER_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot`,
          detail: ok
            ? `Net Debt ${formatTimberMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatTimberMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatTimberMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatTimberMoney(expNd, ccy)}, variance ${formatTimberMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }

      // 17B. TIMBER_LEVERAGE_PROOF: Net Debt ÷ Annualized Adj. EBITDA = Net Debt / EBITDA
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndEquivalents !== undefined ? totalDebt - cashAndEquivalents : undefined);
      if (effNetDebt !== undefined && adjEbitda && adjEbitda > 0 && netDebtToEbitda !== undefined) {
        const annEbitda = adjEbitda * pb.ann;
        const expLev = effNetDebt / annEbitda;
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        checks.push({
          id: nextId(),
          kind: "TIMBER_LEVERAGE_PROOF",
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
      const effMillUtil = millUtilizationPct ?? expMillUtil;
      const millFloor = tbl.subsector === "INTEGRATED_FORESTRY_PULP" ? 80 : 75;
      if (effMillUtil !== undefined && effMillUtil < millFloor) {
        checks.push({
          id: nextId(),
          kind: "TIMBER_WATCH_MILL_UTIL",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Low Mill Capacity Utilization Watch (${fmtNum(effMillUtil, 1)}% < ${millFloor}%)`,
          detail: `Mill utilization ${fmtNum(effMillUtil, 1)}% is below the ${millFloor}% peer threshold for ${formatTimberSubsectorLabel(tbl.subsector)} — monitor fixed-cost absorption and sawmill curtailment risk.`,
          expectedValue: millFloor,
          actualValue: effMillUtil,
          variance: effMillUtil - millFloor,
          unit: "PCT",
          refs: refsOf("MILL_UTIL_PCT", "WOOD_PRODUCTION", "WOOD_SHIPMENTS", "MILL_CAPACITY"),
        });
      }

      const effEbitdaMargin = adjEbitdaMarginPct ?? expEbitdaMargin;
      const marginFloor = tbl.subsector === "TIMBERLAND_REIT" ? 25 : tbl.subsector === "LUMBER_WOOD_PRODUCTS" ? 12 : 18;
      if (effEbitdaMargin !== undefined && effEbitdaMargin < marginFloor) {
        checks.push({
          id: nextId(),
          kind: "TIMBER_WATCH_EBITDA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Compressed Adj. EBITDA Margin Watch (${fmtNum(effEbitdaMargin, 1)}% < ${marginFloor}%)`,
          detail: `Adjusted EBITDA margin ${fmtNum(effEbitdaMargin, 1)}% sits below the ${marginFloor}% institutional floor for ${formatTimberSubsectorLabel(tbl.subsector)}.`,
          expectedValue: marginFloor,
          actualValue: effEbitdaMargin,
          variance: effEbitdaMargin - marginFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA_MARGIN_PCT", "ADJ_EBITDA", "TOTAL_REV"),
        });
      }

      const effFadPayout = fadPayoutPct ?? expFadPayout;
      // RT98-07: Explicitly catch uncovered dividend when FAD <= 0 and cashDividends > 0!
      if (cashDividends !== undefined && Math.abs(cashDividends) > 0 && fad !== undefined && fad <= 0) {
        pushCheck({
          kind: "TIMBER_WATCH_FAD_PAYOUT",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Uncovered Dividend Watch (Negative/Zero FAD)`,
          detail: `Cash dividends (${formatTimberMoney(Math.abs(cashDividends), ccy)}) are completely UNCOVERED by organic FAD (${formatTimberMoney(fad, ccy)} <= 0) — funded by debt, cash burn, or land sales.`,
          expectedValue: Math.abs(cashDividends),
          actualValue: fad,
          variance: fad - Math.abs(cashDividends),
          unit: "MONEY",
          refs: refsOf("CASH_DIVIDENDS", "FAD", "FAD_PAYOUT_PCT"),
        });
      } else if (effFadPayout !== undefined && effFadPayout > 90) {
        pushCheck({
          kind: "TIMBER_WATCH_FAD_PAYOUT",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated FAD Dividend Payout Watch (${fmtNum(effFadPayout, 1)}% > 90%)`,
          detail: `Cash dividend payout of ${fmtNum(effFadPayout, 1)}% of FAD exceeds 90%${effFadPayout > 100 ? " (dividend UNCOVERED by organic FAD!)" : " — limited buffer against lumber/stumpage cyclicality"}.`,
          expectedValue: 90,
          actualValue: effFadPayout,
          variance: effFadPayout - 90,
          unit: "PCT",
          refs: refsOf("FAD_PAYOUT_PCT", "CASH_DIVIDENDS", "FAD"),
        });
      }

      const effLev = netDebtToEbitda ?? (effNetDebt !== undefined && adjEbitda && adjEbitda > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined);
      const levCap = tbl.subsector === "TIMBERLAND_REIT" ? 4.0 : tbl.subsector === "LUMBER_WOOD_PRODUCTS" ? 2.5 : 3.5;
      // RT98-07: Explicitly catch distressed leverage when Adj. EBITDA <= 0 and Net Debt > 0!
      if (adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt !== undefined && effNetDebt > 0) {
        pushCheck({
          kind: "TIMBER_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Distressed Leverage Watch (Negative/Zero Adj. EBITDA)`,
          detail: `Net Debt (${formatTimberMoney(effNetDebt, ccy)}) against non-positive Adj. EBITDA (${formatTimberMoney(adjEbitda, ccy)}) indicates distressed debt-service coverage.`,
          expectedValue: 0,
          actualValue: adjEbitda,
          variance: adjEbitda,
          unit: "MONEY",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      } else if (effLev !== undefined && effLev > levCap) {
        pushCheck({
          kind: "TIMBER_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Debt / EBITDA Watch (${fmtNum(effLev, 2)}× > ${fmtNum(levCap, 1)}×)`,
          detail: `Net Debt / Adj. EBITDA of ${fmtNum(effLev, 2)}× exceeds the ${fmtNum(levCap, 1)}× institutional guardrail for ${formatTimberSubsectorLabel(tbl.subsector)}.`,
          expectedValue: levCap,
          actualValue: effLev,
          variance: effLev - levCap,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "TOTAL_DEBT", "ADJ_EBITDA"),
        });
      }

      // RT98-10: Metric m³/ha ceiling (10.0) vs imperial tons/acre (6.5), explicit unit (NEVER falls through to "$"), and clear write-down message when bioGrowth < 0!
      const effYield = harvestYieldPerAcre ?? (totalHarvestVolume !== undefined && avgAcres && avgAcres > 0 ? (totalHarvestVolume * pb.ann) / avgAcres : undefined);
      const yieldCap = tbl.harvestYieldIsMetric ? 10.0 : 6.5;
      const yieldUnitLabel = tbl.harvestYieldIsMetric ? "m³/ha" : "tons/acre";
      const bioDepletionExceedsGrowth =
        biologicalGrowth !== undefined && standingHarvestDepletion !== undefined && Math.abs(standingHarvestDepletion) > biologicalGrowth;
      const bioWriteDown = biologicalGrowth !== undefined && biologicalGrowth < 0 && (standingHarvestDepletion === undefined || Math.abs(standingHarvestDepletion) === 0);
      if ((effYield !== undefined && effYield > yieldCap) || bioDepletionExceedsGrowth || bioWriteDown) {
        pushCheck({
          kind: "TIMBER_WATCH_OVERHARVEST",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: bioWriteDown
            ? `${pb.period}: Biological Asset Fair-Value / Standing Timber Write-Down Watch`
            : `${pb.period}: Biological Over-Harvesting / Sustainability Watch`,
          detail: bioWriteDown
            ? `Negative net biological growth / revaluation (${tbl.standingIsMonetary ? formatTimberMoney(biologicalGrowth!, ccy) : fmtNum(biologicalGrowth!, 0)}) reduces standing timber inventory.`
            : bioDepletionExceedsGrowth
              ? `Standing timber harvest depletion (${tbl.standingIsMonetary ? formatTimberMoney(Math.abs(standingHarvestDepletion!), ccy) : fmtNum(Math.abs(standingHarvestDepletion!), 0)}) exceeds biological growth (${tbl.standingIsMonetary ? formatTimberMoney(biologicalGrowth!, ccy) : fmtNum(biologicalGrowth!, 0)}) — biological inventory is shrinking.`
              : `Annualized harvest yield (${fmtNum(effYield!, 2)} ${yieldUnitLabel}) exceeds ${fmtNum(yieldCap, 1)} ${yieldUnitLabel} sustainable growth ceiling — verify long-run merchantable inventory.`,
          expectedValue: bioWriteDown ? 0 : bioDepletionExceedsGrowth ? biologicalGrowth : yieldCap,
          actualValue: bioWriteDown ? biologicalGrowth : bioDepletionExceedsGrowth ? Math.abs(standingHarvestDepletion!) : effYield,
          unit: bioWriteDown || bioDepletionExceedsGrowth ? (tbl.standingIsMonetary ? "MONEY" : "TONS") : "YIELD",
          refs: refsOf("HARVEST_YIELD_ACRE", "TOTAL_HARVEST_VOL", "BIO_GROWTH", "STANDING_DEPLETION"),
        });
      }

      const sched: TimberPeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        isYtdOrPartial: pb.isYtdOrPartial,
        timberlandsRevenue,
        woodProductsRevenue,
        realEstateEneRevenue,
        otherRevenue,
        totalRevenue,
        sawlogVolume,
        chipNSawVolume,
        pulpwoodVolume,
        totalHarvestVolume,
        sawlogMixPct: sawlogMixPct ?? expSawlogMix,
        stumpageRealization,
        woodShipments,
        woodProduction,
        millCapacity,
        millRealization,
        millUtilizationPct: effMillUtil,
        logFiberCost,
        logFiberCostPct: logFiberCostPct ?? expFiberPct,
        costOfProductsSold,
        timberDepletion,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGmPct,
        operatingIncome,
        depreciationAmort,
        realEstateNonCashBasis,
        ebitdaAdjustments,
        adjEbitda,
        adjEbitdaMarginPct: effEbitdaMargin,
        begAcres,
        acresAcquired,
        acresSold,
        endAcres,
        harvestYieldPerAcre: effYield,
        begStandingTimber,
        biologicalGrowth,
        standingHarvestDepletion,
        standingLandSales,
        endStandingTimber,
        operatingCashFlow,
        capex,
        realEstateProceedsAdj,
        fad,
        cashDividends,
        fadPayoutPct: effFadPayout,
        dilutedShares,
        fadPerShare,
        timberlandAssetValue,
        navPerAcre,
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
        isYtdOrPartial: pb.isYtdOrPartial,
        sched,
        begAcresRef: f.get("BEG_ACRES")?.ref,
        endAcresRef: f.get("END_ACRES")?.ref,
        begStandingRef: f.get("BEG_STANDING")?.ref,
        endStandingRef: f.get("END_STANDING")?.ref,
      });
    }

    // 10 & 13: Multi-Period Carryforwards (RT98-08: strict seriesKey isolation [FY/Q/H ONLY — exclude YTD/LTM!] + strict consecutive adjacency!)
    for (const sk of ["FY", "Q", "H"] as const) {
      const group = periodSchedulesForTable.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue; // Skip non-consecutive gaps (e.g. FY22 -> FY25 or Q2 -> Q4)!
        // Timberland Acres Carryforward
        if (prev.sched.endAcres !== undefined && curr.sched.begAcres !== undefined) {
          const diff = curr.sched.begAcres - prev.sched.endAcres;
          const ok = Math.abs(diff) <= volTol(Math.max(curr.sched.begAcres, prev.sched.endAcres));
          pushCheck({
            kind: "TIMBER_ACRES_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Timberland Acreage Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Acres (${formatTimberAcres(curr.sched.begAcres)}) matches ${prev.sched.period} Ending Acres (${formatTimberAcres(prev.sched.endAcres)}).`
              : `${curr.sched.period} Beginning Acres (${formatTimberAcres(curr.sched.begAcres)}) breaks from ${prev.sched.period} Ending Acres (${formatTimberAcres(prev.sched.endAcres)}, variance ${fmtNum(diff, 0)} ac).`,
            expectedValue: prev.sched.endAcres,
            actualValue: curr.sched.begAcres,
            variance: diff,
            unit: "ACRES",
            refs: [prev.endAcresRef, curr.begAcresRef].filter((r): r is TimberAuditRef => Boolean(r)),
          });
        }
        // Standing Timber / Biological Assets Carryforward
        if (prev.sched.endStandingTimber !== undefined && curr.sched.begStandingTimber !== undefined) {
          const diff = curr.sched.begStandingTimber - prev.sched.endStandingTimber;
          const ok = Math.abs(diff) <= (tbl.standingIsMonetary ? moneyTol(tbl.moneyScale, Math.max(Math.abs(curr.sched.begStandingTimber), Math.abs(prev.sched.endStandingTimber))) : volTol(Math.max(curr.sched.begStandingTimber, prev.sched.endStandingTimber)));
          pushCheck({
            kind: "TIMBER_STANDING_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Standing Timber Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Standing Timber (${tbl.standingIsMonetary ? formatTimberMoney(curr.sched.begStandingTimber, ccy) : fmtNum(curr.sched.begStandingTimber, 0)}) matches ${prev.sched.period} Ending (${tbl.standingIsMonetary ? formatTimberMoney(prev.sched.endStandingTimber, ccy) : fmtNum(prev.sched.endStandingTimber, 0)}).`
              : `${curr.sched.period} Beginning Standing Timber (${tbl.standingIsMonetary ? formatTimberMoney(curr.sched.begStandingTimber, ccy) : fmtNum(curr.sched.begStandingTimber, 0)}) breaks from ${prev.sched.period} Ending (${tbl.standingIsMonetary ? formatTimberMoney(prev.sched.endStandingTimber, ccy) : fmtNum(prev.sched.endStandingTimber, 0)}, variance ${fmtNum(diff, 1)}).`,
            expectedValue: prev.sched.endStandingTimber,
            actualValue: curr.sched.begStandingTimber,
            variance: diff,
            unit: tbl.standingIsMonetary ? "MONEY" : "TONS",
            refs: [prev.endStandingRef, curr.begStandingRef].filter((r): r is TimberAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  // RT98-16: Attach currency to any remaining checks without one & derive metrics.currency/subsector from latest schedule entry!
  for (const c of checks) {
    if (!c.currency) {
      const match = schedule.find((s) => s.sheetName === c.sheetName && s.period === c.period);
      c.currency = match?.currency ?? tables[0]!.currency;
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: TimberForestryAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const latestVal = <K extends keyof TimberPeriodSchedule>(k: K): TimberPeriodSchedule[K] | undefined => {
    for (let i = schedule.length - 1; i >= 0; i--) {
      if (schedule[i]![k] !== undefined) return schedule[i]![k];
    }
    return undefined;
  };
  const latestEntry = schedule[schedule.length - 1];
  const primarySub = latestEntry?.subsector ?? tables[0]!.subsector;
  const primaryCcy = latestEntry?.currency ?? tables[0]!.currency;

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
      subsectorLabel: formatTimberSubsectorLabel(primarySub),
      latestTotalRevenue: latestVal("totalRevenue"),
      latestHarvestVolume: latestVal("totalHarvestVolume"),
      latestEndAcres: latestVal("endAcres"),
      latestHarvestYieldPerAcre: latestVal("harvestYieldPerAcre"),
      latestMillUtilizationPct: latestVal("millUtilizationPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestFad: latestVal("fad"),
      latestFadPayoutPct: latestVal("fadPayoutPct"),
      latestNavPerAcre: latestVal("navPerAcre"),
      latestNetDebtToEbitda: latestVal("netDebtToEbitda"),
    },
    schedule,
    checks,
    warnings,
  };
}

export function renderTimberForestryAuditMarkdown(report: TimberForestryAuditReport): string {
  const ccy = report.metrics.currency;
  const sym = formatTimberCurrencySymbol(ccy);
  const lines: string[] = [
    `# Crossfoot Timberland, Forestry & Wood Products Audit Memo`,
    ``,
    `- **Source:** \`${report.sourceName}\``,
    `- **Subsector:** ${report.metrics.subsectorLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail across ${report.metrics.periodCount} periods)`,
    ``,
    `## Key Headline Metrics`,
  ];
  if (report.metrics.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatTimberMoney(report.metrics.latestTotalRevenue, ccy)}`);
  if (report.metrics.latestEndAcres !== undefined) lines.push(`- **Ending Timberland Acres:** ${formatTimberAcres(report.metrics.latestEndAcres)}`);
  if (report.metrics.latestAdjEbitdaMarginPct !== undefined) lines.push(`- **Adj. EBITDA Margin:** ${report.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
  if (report.metrics.latestMillUtilizationPct !== undefined) lines.push(`- **Mill Capacity Utilization:** ${report.metrics.latestMillUtilizationPct.toFixed(1)}%`);
  if (report.metrics.latestFad !== undefined) lines.push(`- **Funds Available for Distribution (FAD):** ${formatTimberMoney(report.metrics.latestFad, ccy)}${report.metrics.latestFadPayoutPct !== undefined ? ` (Payout ${report.metrics.latestFadPayoutPct.toFixed(1)}%)` : ""}`);
  if (report.metrics.latestNavPerAcre !== undefined) lines.push(`- **Implied Timberland Value / Acre:** ${sym}${report.metrics.latestNavPerAcre.toFixed(0)}/ac`);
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

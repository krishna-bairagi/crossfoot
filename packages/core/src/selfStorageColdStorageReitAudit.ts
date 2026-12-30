/**
 * Crossfoot v11.0.0 — Commercial Engine #88 (MEGA MILESTONE · 100TH RED-TEAM EDITION):
 * Institutional Self-Storage, Cold-Storage & Specialty Infrastructure REITs Audit Engine
 *
 * Covers global Self-Storage, Cold-Storage Logistics & Specialty Infrastructure REITs:
 *   Public Storage (PSA), Extra Space Storage (EXR), CubeSmart (CUBE), National Storage Affiliates (NSA),
 *   SmartStop (SMA), Big Yellow Group (BYG), Safestore (SAFE), Shurgard (SHUR), Abacus Storage King (ASK),
 *   Lineage Inc. (LINE), Americold Realty Trust (COLD), Iron Mountain (IRM), Lamar Advertising (LAMR),
 *   Outfront Media (OUT), Gaming & Leisure Properties (GLPI), VICI Properties (VICI), EPR Properties (EPR).
 *
 * Deterministic Institutional Proofs (16 Core Proofs + 2 Consecutive Multi-Period Carryforwards + 5 Peer-Tiered AMBER Watches):
 *   1. STOR_REV_MIX_PROOF: Rental Income + Ancillary/Tenant Insurance/Services + Third-Party Management Fees = Total Revenue
 *   2. STOR_REVPAF_PROOF: Occupied SqFt × Realized Annual Rent/Occupied SqFt (RevPOF) ÷ Ann = Rental Revenue; RevPAF = RevPOF × Economic Occupancy % (or Rental Rev × Ann ÷ NRSF)
 *   3. STOR_OCC_PROOF: Occupied SqFt ÷ Net Rentable SqFt × 100 = Physical Occupancy %; Economic Occupancy % ≤ Physical Occupancy % & Discount/Bad-Debt Spread
 *   4. STOR_COLD_PALLET_PROOF: Economic Pallet Occupancy % × Total Pallet Positions = Occupied Pallets; Occupied Pallets × Rev/Occupied Pallet (or Throughput Tons × Handling Rev/Ton) = Warehouse Storage/Services Rev
 *   5. STOR_SS_NOI_PROOF: Same-Store Revenue − Same-Store Operating Expenses = Same-Store NOI, Same-Store NOI Margin % & Same-Store Expense Ratio %
 *   6. STOR_TOTAL_NOI_PROOF: Total Property Revenue − Property Operating Expenses = Total NOI & Total NOI Margin %
 *   7. STOR_ECRI_RENT_SPREAD_PROOF: (Street Rate − In-Place Rent) ÷ In-Place Rent × 100 = Street-to-In-Place Rent Spread % (ECRI / Move-In Roll-Down)
 *   8. STOR_FACILITY_ROLLFORWARD_PROOF: Beginning Facilities + Acquisitions/Developments − Dispositions = Ending Facilities
 *   9. STOR_FACILITY_CARRYFORWARD_PROOF: Current Beginning Facilities = Consecutive Prior Period Ending Facilities (strict FY/Q/H seriesKey)
 *  10. STOR_NRSF_ROLLFORWARD_PROOF: Beginning NRSF + Acquired/Developed SqFt − Disposed SqFt = Ending NRSF
 *  11. STOR_NRSF_CARRYFORWARD_PROOF: Current Beginning NRSF = Consecutive Prior Period Ending NRSF (strict FY/Q/H seriesKey)
 *  12. STOR_CORE_FFO_PROOF: Net Income + Real Estate D&A + Non-Core Adjustments − Gains on RE Sales = Core FFO & Core FFO/Share
 *  13. STOR_AFFO_PROOF: Core FFO − Recurring/Maintenance CapEx + Straight-Line/SBC Adjustments = AFFO & AFFO/Share
 *  14. STOR_PAYOUT_PROOF: Dividends/Share ÷ AFFO/Share × 100 (or Total Dividends ÷ AFFO × 100) = AFFO Payout Ratio %
 *  15. STOR_IMPLIED_NAV_PROOF: Annualized NOI ÷ Market Cap Rate = Implied GAV; GAV + Cash/Other Assets − Total Debt − Preferred = Implied NAV & NAV/Share
 *  16. STOR_NET_DEBT_PROOF & STOR_LEVERAGE_PROOF: Total Debt − Cash = Net Debt; Net Debt ÷ Annualized Adj. EBITDAre = Net Debt / EBITDAre (×) & Fixed Charge Coverage
 *
 * 5 Peer-Tiered AMBER Watches:
 *   - STOR_WATCH_OCCUPANCY: Physical/Economic Occupancy < 85% (Self-Storage) or < 75% (Cold-Storage)
 *   - STOR_WATCH_SS_NOI_MARGIN: Same-Store NOI Margin < 68% (Self-Storage), < 30% (Cold-Storage), < 45% (Specialty Infra)
 *   - STOR_WATCH_STREET_SPREAD: Street-to-In-Place Rent Spread < -15% (severe move-in roll-down / ECRI risk)
 *   - STOR_WATCH_AFFO_PAYOUT: AFFO Payout Ratio > 90% OR AFFO <= 0 (uncovered REIT dividend risk)
 *   - STOR_WATCH_LEVERAGE: Net Debt / Adj. EBITDAre > 5.5× (Self-Storage) or > 6.5× (Cold-Storage/Specialty Infra) OR Adj. EBITDAre <= 0 with Net Debt > 0
 */

import type { PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type StorageReitSubsector =
  | "SELF_STORAGE_REIT"
  | "COLD_STORAGE_REIT"
  | "SPECIALTY_INFRA_REIT"
  | "GENERAL_STORAGE_REIT";

export type StorageReitAuditCheckKind =
  | "STOR_REV_MIX_PROOF"
  | "STOR_REVPAF_PROOF"
  | "STOR_OCC_PROOF"
  | "STOR_COLD_PALLET_PROOF"
  | "STOR_SS_NOI_PROOF"
  | "STOR_TOTAL_NOI_PROOF"
  | "STOR_ECRI_RENT_SPREAD_PROOF"
  | "STOR_FACILITY_ROLLFORWARD_PROOF"
  | "STOR_FACILITY_CARRYFORWARD_PROOF"
  | "STOR_NRSF_ROLLFORWARD_PROOF"
  | "STOR_NRSF_CARRYFORWARD_PROOF"
  | "STOR_CORE_FFO_PROOF"
  | "STOR_AFFO_PROOF"
  | "STOR_PAYOUT_PROOF"
  | "STOR_IMPLIED_NAV_PROOF"
  | "STOR_NET_DEBT_PROOF"
  | "STOR_LEVERAGE_PROOF"
  | "STOR_WATCH_OCCUPANCY"
  | "STOR_WATCH_SS_NOI_MARGIN"
  | "STOR_WATCH_STREET_SPREAD"
  | "STOR_WATCH_AFFO_PAYOUT"
  | "STOR_WATCH_LEVERAGE"
  | "STOR_DOMAIN_PROOF"
  | "STOR_EVAL_ERROR";

export interface StorageReitAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface StorageReitAuditCheck {
  id: string;
  kind: StorageReitAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency?: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "SQFT" | "COUNT" | "PER_UNIT";
  refs: StorageReitAuditRef[];
}

export interface StorageReitPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: StorageReitSubsector;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  areaUnit: "sf" | "sqm";
  otherAssetsIncludesCash?: boolean;
  // Revenue Mix
  rentalRevenue?: number;
  ancillaryServicesRevenue?: number;
  mgmtFeeRevenue?: number;
  totalRevenue?: number;
  // Space, Occupancy, RevPOF, RevPAF & ECRI Street Spread
  netRentableSqFt?: number;
  occupiedSqFt?: number;
  physicalOccupancyPct?: number;
  economicOccupancyPct?: number;
  discountSpreadPct?: number;
  realizedRentPerOccSqFt?: number; // RevPOF ($/sqft/yr)
  revPaf?: number; // RevPAF ($/sqft/yr)
  streetRatePerSqFt?: number;
  inPlaceRentPerSqFt?: number;
  streetRentSpreadPct?: number;
  // Cold-Storage Pallet & Throughput Economics (LINE / COLD)
  totalPalletPositions?: number;
  occupiedPallets?: number;
  palletOccupancyPct?: number;
  revPerOccupiedPallet?: number;
  throughputTons?: number;
  handlingRevPerTon?: number;
  warehouseServicesRevenue?: number;
  // Same-Store & Total NOI
  sameStoreRevenue?: number;
  sameStoreOpEx?: number;
  sameStoreNoi?: number;
  sameStoreNoiMarginPct?: number;
  sameStoreExpenseRatioPct?: number;
  propertyOpEx?: number;
  totalNoi?: number;
  totalNoiMarginPct?: number;
  // Portfolio Rollforwards (Facilities & NRSF)
  begFacilities?: number;
  facilitiesAdded?: number;
  facilitiesDisposed?: number;
  endFacilities?: number;
  begNrsf?: number;
  nrsfAdded?: number;
  nrsfDisposed?: number;
  endNrsf?: number;
  // Core FFO, AFFO, Dividends & Payout
  netIncome?: number;
  realEstateDa?: number;
  gainsOnReSales?: number;
  ffoAdjustments?: number;
  coreFfo?: number;
  coreFfoPerShare?: number;
  recurringCapex?: number;
  affoAdjustments?: number;
  affo?: number;
  affoPerShare?: number;
  dilutedShares?: number;
  totalDividends?: number;
  dividendsPerShare?: number;
  affoPayoutPct?: number;
  // Implied GAV / NAV & Leverage
  marketCapRatePct?: number;
  impliedGav?: number;
  otherAssets?: number;
  preferredEquity?: number;
  impliedNav?: number;
  impliedNavPerShare?: number;
  adjEbitdare?: number;
  fixedCharges?: number;
  fixedChargeCoverage?: number;
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitdare?: number;
}

export interface StorageReitAuditMetrics {
  periodCount: number;
  currency: string;
  areaUnit: "sf" | "sqm";
  subsector: StorageReitSubsector;
  subsectorLabel: string;
  latestTotalRevenue?: number;
  latestPhysicalOccupancyPct?: number;
  latestEconomicOccupancyPct?: number;
  latestRevPaf?: number;
  latestSameStoreNoiMarginPct?: number;
  latestStreetRentSpreadPct?: number;
  latestCoreFfoPerShare?: number;
  latestAffoPerShare?: number;
  latestAffoPayoutPct?: number;
  latestImpliedNavPerShare?: number;
  latestNetDebtToEbitdare?: number;
  latestEndFacilities?: number;
}

export interface StorageReitAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: StorageReitAuditMetrics;
  schedule: StorageReitPeriodSchedule[];
  checks: StorageReitAuditCheck[];
  warnings: string[];
}

export interface StorageReitAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface StorageReitAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatStorageCurrencySymbol(ccy: string): string {
  switch ((ccy || "USD").toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "CHF": return "CHF ";
    case "JPY": return "¥";
    case "SEK": return "SEK ";
    default: return `${ccy.toUpperCase()} `;
  }
}

export function formatStorageSubsectorLabel(sub: StorageReitSubsector): string {
  switch (sub) {
    case "SELF_STORAGE_REIT": return "Institutional Self-Storage REIT";
    case "COLD_STORAGE_REIT": return "Temperature-Controlled Cold-Storage REIT";
    case "SPECIALTY_INFRA_REIT": return "Specialty Infrastructure & Records/Media REIT";
    default: return "Self-Storage, Cold-Storage & Specialty REIT";
  }
}

export function formatStorageMoney(v: number, ccy: string): string {
  const sym = formatStorageCurrencySymbol(ccy);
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
  if (/(?:^|[^A-Za-z])US\$(?![A-Za-z0-9])|\bUSD\b/i.test(s)) return "USD";
  if (/\b(?:GBP|MGBP|GBPm|BGBP|GBPb|GBPbn)\b|£/.test(s)) return "GBP";
  if (/\b(?:EUR|MEUR|EURm|BEUR|EURb|EURbn)\b|€/.test(s)) return "EUR";
  if (/\b(?:CHF|MCHF|CHFm|CHFb|CHFbn)\b/i.test(s)) return "CHF";
  if (/\b(?:SEK|MSEK)\b/i.test(s)) return "SEK";
  if (/\b(?:JPY)\b|¥/.test(s)) return "JPY";
  if (/\$/.test(s)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const s = text.replace(/\u00A0/g, " ").toLowerCase();
  if (/\b(?:in\s+)?(?:us\$|c\$|a\$|usd|eur|gbp|cad|aud|chf|sek|\$|€|£)?\s*(?:billions?|bn)\b|\(\s*(?:us\$|c\$|a\$|\$|€|£)?\s*b\s*\)|\b(?:usdbn|eurbn|gbpbn|cadbn|audbn|chfbn|beur|bgbp)\b/i.test(s)) {
    return 1e9;
  }
  if (/\b(?:in\s+)?(?:us\$|c\$|a\$|usd|eur|gbp|cad|aud|chf|sek|\$|€|£)?\s*(?:millions?|mm)\b|\(\s*(?:us\$|c\$|a\$|\$|€|£)?\s*m\s*\)|\b(?:usdm|eurm|gbpm|cadm|audm|chfm|meur|mgbp|msek)\b/i.test(s)) {
    return 1e6;
  }
  if (/\b(?:in\s+)?(?:us\$|c\$|a\$|usd|eur|gbp|cad|aud|chf|sek|\$|€|£)?\s*(?:thousands?|000s|'000)\b|\(\s*(?:us\$|c\$|a\$|\$|€|£)?\s*k\s*\)/i.test(s)) {
    return 1e3;
  }
  return undefined;
}

function detectVolumeScaleFromText(text: string): number | undefined {
  const s = text.replace(/\u00A0/g, " ").toLowerCase();
  if (/\b(?:millions?|mm)\b|\(\s*m\s*(?:sq\.?\s*ft\.?|sf|sq\.?\s*m\.?|sqm|m2|m²|nrsf|pallets?|tons?|shares?)\s*\)|\b(?:msf|m\s*sq\.?\s*ft\.?|mm\s*sf|m\s*(?:sqm|sq\.?\s*m\.?|m2|m²)|m\s*shares?)\b/i.test(s)) {
    return 1e6;
  }
  if (/\b(?:thousands?|000s|'000)\b|\(\s*k\s*(?:sq\.?\s*ft\.?|sf|sq\.?\s*m\.?|sqm|m2|m²|nrsf|pallets?|tons?|shares?)\s*\)|\b(?:ksf|k\s*sq\.?\s*ft\.?|k\s*(?:sqm|sq\.?\s*m\.?|m2|m²)|k\s*pallets?|k\s*tons?|k\s*shares?)\b/i.test(s)) {
    return 1e3;
  }
  return undefined;
}

function isErrorToken(raw: string): boolean {
  const s = raw.trim().toUpperCase();
  return /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)$/.test(s);
}

function parseNumericToken(raw: string, isEuLocale = false): { value: number; fromPctString: boolean; hasInlineMult?: boolean; ccy?: string } | null {
  if (!raw) return null;
  const orig = raw.replace(/\u00A0/g, " ").trim();
  if (!orig || orig === "-" || orig === "—" || orig === "–" || /^n\/?a$/i.test(orig) || isErrorToken(orig)) return null;
  const ccy = detectCurrencyFromText(orig);
  let s = orig;
  let neg = false;
  if (/^\((.*)\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  if (/^[−–-]/.test(s)) {
    neg = !neg;
    s = s.replace(/^[−–-]\s*/, "");
  } else if (/^\+/.test(s)) {
    s = s.replace(/^\+\s*/, "");
  }
  s = s.replace(/^(?:US\$|CA\$|AU\$|C\$|A\$|USD|EUR|GBP|CAD|AUD|CHF|SEK|JPY|\$|€|£|¥)\s*/i, "");
  if (/^[−–-]/.test(s)) {
    neg = !neg;
    s = s.replace(/^[−–-]\s*/, "");
  }
  const fromPctString = /%$/.test(s);
  s = s.replace(/%$/, "").trim();
  // RT100-09 & RT100-13: Strip compound per-area/per-month/per-year suffixes (€23.00/sf/mo, €21/sqm/month, $/sh)!
  s = s.replace(/\s*(?:x|×|sq\.?\s*ft\.?|sf|sq\.?\s*m\.?|sqm|m2|m²|nrsf|pallets?|tons?|facilities|stores|properties|(?:\/(?:sf|sq\.?\s*ft\.?|sq\.?\s*m\.?|sqm|m2|m²|pallet|ton|sh(?:are)?))(?:\/(?:mo(?:nth)?|yr|year|qtr))?)$/i, "").trim();

  let inlineMult = 1;
  let hasInlineMult = false;
  if (/^[\d.,\s]+(?:bn|b)$/i.test(s)) {
    inlineMult = 1e9;
    hasInlineMult = true;
    s = s.replace(/(?:bn|b)$/i, "").trim();
  } else if (/^[\d.,\s]+(?:mm|m)$/i.test(s)) {
    inlineMult = 1e6;
    hasInlineMult = true;
    s = s.replace(/(?:mm|m)$/i, "").trim();
  } else if (/^[\d.,\s]+k$/i.test(s)) {
    inlineMult = 1e3;
    hasInlineMult = true;
    s = s.replace(/k$/i, "").trim();
  }

  s = s.replace(/\s+/g, "");
  if (!s) return null;

  if (isEuLocale) {
    if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else if (/^\d+,\d+$/.test(s)) {
      const parts = s.split(",");
      if (parts[0] === "0" || parts[1]!.length !== 3) s = s.replace(",", ".");
      else s = s.replace(/,/g, "");
    } else if (/^\d{1,3}(?:\.\d{3})+$/.test(s)) {
      s = s.replace(/\./g, "");
    }
  } else {
    if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) s = s.replace(/,/g, "");
    else if (/^\d+,\d{1,2}$/.test(s)) s = s.replace(",", ".");
    else s = s.replace(/,/g, "");
  }

  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const val = (neg ? -num : num) * inlineMult;
  return { value: val === 0 ? 0 : val, fromPctString, hasInlineMult, ccy };
}

type FieldKey =
  | "RENTAL_REV"
  | "ANCILLARY_REV"
  | "MGMT_FEE_REV"
  | "TOTAL_REV"
  | "NRSF"
  | "OCCUPIED_SQFT"
  | "PHYS_OCC_PCT"
  | "ECON_OCC_PCT"
  | "DISCOUNT_SPREAD_PCT"
  | "REVPOF"
  | "REVPAF"
  | "STREET_RATE"
  | "IN_PLACE_RENT"
  | "STREET_SPREAD_PCT"
  | "TOTAL_PALLETS"
  | "OCCUPIED_PALLETS"
  | "PALLET_OCC_PCT"
  | "REV_PER_PALLET"
  | "THROUGHPUT_TONS"
  | "HANDLING_REV_PER_TON"
  | "WAREHOUSE_SVC_REV"
  | "SS_REV"
  | "SS_OPEX"
  | "SS_NOI"
  | "SS_NOI_MARGIN_PCT"
  | "SS_EXP_RATIO_PCT"
  | "PROP_OPEX"
  | "TOTAL_NOI"
  | "TOTAL_NOI_MARGIN_PCT"
  | "BEG_FACILITIES"
  | "FACILITIES_ADDED"
  | "FACILITIES_DISPOSED"
  | "END_FACILITIES"
  | "BEG_NRSF"
  | "NRSF_ADDED"
  | "NRSF_DISPOSED"
  | "END_NRSF"
  | "NET_INCOME"
  | "RE_DA"
  | "GAINS_RE_SALES"
  | "FFO_ADJ"
  | "CORE_FFO"
  | "CORE_FFO_PS"
  | "RECURRING_CAPEX"
  | "AFFO_ADJ"
  | "AFFO"
  | "AFFO_PS"
  | "DILUTED_SHARES"
  | "TOTAL_DIVIDENDS"
  | "DIVIDENDS_PS"
  | "AFFO_PAYOUT_PCT"
  | "CAP_RATE_PCT"
  | "IMPLIED_GAV"
  | "OTHER_ASSETS"
  | "PREFERRED_EQUITY"
  | "IMPLIED_NAV"
  | "IMPLIED_NAV_PS"
  | "ADJ_EBITDARE"
  | "FIXED_CHARGES"
  | "FIXED_CHARGE_COV"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDARE";

const VOLUME_OR_UNIT_KEYS = new Set<FieldKey>([
  "NRSF",
  "OCCUPIED_SQFT",
  "PHYS_OCC_PCT",
  "ECON_OCC_PCT",
  "DISCOUNT_SPREAD_PCT",
  "REVPOF",
  "REVPAF",
  "STREET_RATE",
  "IN_PLACE_RENT",
  "STREET_SPREAD_PCT",
  "TOTAL_PALLETS",
  "OCCUPIED_PALLETS",
  "PALLET_OCC_PCT",
  "REV_PER_PALLET",
  "THROUGHPUT_TONS",
  "HANDLING_REV_PER_TON",
  "SS_NOI_MARGIN_PCT",
  "SS_EXP_RATIO_PCT",
  "TOTAL_NOI_MARGIN_PCT",
  "BEG_FACILITIES",
  "FACILITIES_ADDED",
  "FACILITIES_DISPOSED",
  "END_FACILITIES",
  "BEG_NRSF",
  "NRSF_ADDED",
  "NRSF_DISPOSED",
  "END_NRSF",
  "CORE_FFO_PS",
  "AFFO_PS",
  "DILUTED_SHARES",
  "DIVIDENDS_PS",
  "AFFO_PAYOUT_PCT",
  "CAP_RATE_PCT",
  "IMPLIED_NAV_PS",
  "FIXED_CHARGE_COV",
  "NET_DEBT_EBITDARE",
]);

const SQFT_OR_SHARE_SCALE_KEYS = new Set<FieldKey>([
  "NRSF",
  "OCCUPIED_SQFT",
  "BEG_NRSF",
  "NRSF_ADDED",
  "NRSF_DISPOSED",
  "END_NRSF",
  "TOTAL_PALLETS",
  "OCCUPIED_PALLETS",
  "THROUGHPUT_TONS",
  "DILUTED_SHARES",
]);

function detectRowScaleOverride(label: string, key: FieldKey, sheetMoneyScale: number): number | undefined {
  if (SQFT_OR_SHARE_SCALE_KEYS.has(key)) {
    return detectVolumeScaleFromText(label);
  }
  if (VOLUME_OR_UNIT_KEYS.has(key)) return undefined;
  const s = label.replace(/\u00A0/g, " ").toLowerCase();
  if (/\b(?:actual|in\s+dollars|exact)\b/i.test(s) && !/millions?|billions?|thousands?/i.test(s)) return 1;
  const explicit = detectMoneyScaleFromText(label);
  if (explicit !== undefined && explicit !== sheetMoneyScale) return explicit;
  return undefined;
}

function detectPeriodLabel(
  raw: string,
): { label: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean } | null {
  const s = raw.replace(/\u00A0/g, " ").trim();
  if (!s) return null;
  let m = s.match(/^(?:FY|CY)\s*['’]?(\d{2,4})(?:[AEFP])?$/i);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]) : Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^Year\s+Ended\s+(?:\w+\s+\d{1,2},?\s*)?(\d{4})$/i);
  if (m) {
    const yr = Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^(20\d{2}|19\d{2})(?:[AEFP])?$/);
  if (m) {
    const yr = Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^Q([1-4])\s*['’]?(\d{2,4})(?:[AEFP])?$/i) || s.match(/^([1-4])Q\s*['’]?(\d{2,4})(?:[AEFP])?$/i);
  if (m) {
    const q = Number(m[1]);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    return { label: s, ann: 4, seq: yr * 100 + q * 3, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^(\d{4})\s*Q([1-4])$/i);
  if (m) {
    const yr = Number(m[1]);
    const q = Number(m[2]);
    return { label: s, ann: 4, seq: yr * 100 + q * 3, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^Three\s+Months?\s+Ended\s+(\w+)\s+\d{1,2},?\s*(\d{4})$/i);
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
    // RT100-10: Bare YTD has unknown elapsed months -> ann = 0 (never falsely assume full-year ann = 1!) and distinct seqStep!
    const ann = tag === "9M" ? 12 / 9 : tag === "6M" ? 2 : tag === "3M" ? 4 : 0;
    const seqOff = tag === "9M" ? 9 : tag === "6M" ? 6 : tag === "3M" ? 3 : 45;
    const stepOff = tag === "9M" ? 9 : tag === "6M" ? 6 : tag === "3M" ? 3 : 11;
    return { label: s, ann, seq: yr * 100 + seqOff, seriesKey: "YTD", seqStep: yr * 12 + stepOff, isYtdOrPartial: true };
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
  isMonthly?: boolean;
  isAnnualized?: boolean;
  isSameStore?: boolean;
  isLossLabel?: boolean;
  includesCash?: boolean;
  isSqm?: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex?: number;
  rawText: string;
  ref: StorageReitAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: StorageReitAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: StorageReitSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: StorageReitAuditRef }>;
  }>;
}

function classifyStorageRow(label: string): { key: FieldKey; priority: number; additive?: boolean; isStrongSignal?: boolean } | null {
  const low = label.replace(/\u00A0/g, " ").trim().toLowerCase();
  if (!low) return null;

  // Cold-Storage Pallet & Throughput Economics (LINE / COLD) — match BEFORE generic sq ft / revenue!
  if (/\b(?:economic\s+)?pallet\s+occupancy\b/i.test(low)) return { key: "PALLET_OCC_PCT", priority: 4, isStrongSignal: true };
  if (/\b(?:revenue|rent|storage\s+rev(?:enue)?)\s+per\s+occupied\s+pallet\b/i.test(low)) return { key: "REV_PER_PALLET", priority: 4, isStrongSignal: true };
  if (/\b(?:occupied\s+pallets?|avg\.?\s+occupied\s+pallets?)\b/i.test(low) && !/\b(?:per|rev|%|occ)\b/i.test(low)) {
    return { key: "OCCUPIED_PALLETS", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:total\s+)?pallet\s+positions?\b/i.test(low) && !/\b(?:occupied|per|rev|%)\b/i.test(low)) {
    return { key: "TOTAL_PALLETS", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:handling\s+rev(?:enue)?|services?\s+rev(?:enue)?)\s+per\s+(?:throughput\s+)?ton\b/i.test(low)) {
    return { key: "HANDLING_REV_PER_TON", priority: 4, isStrongSignal: true };
  }
  if (/\bthroughput\s+(?:tons?|tonnage|volume)\b/i.test(low) && !/\b(?:per|rev)\b/i.test(low)) {
    return { key: "THROUGHPUT_TONS", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:warehouse\s+(?:storage\s+(?:and|&)\s+)?services?\s+rev(?:enue)?|cold[- ]?storage\s+(?:warehouse\s+)?rev(?:enue)?|handling\s+(?:and|&)\s+services?\s+rev(?:enue)?)\b/i.test(low)) {
    return { key: "WAREHOUSE_SVC_REV", priority: 4, isStrongSignal: true };
  }

  // RevPAF, RevPOF, Street Rate, In-Place Rent & ECRI Spread (RT100-13: support sqm/m² too!)
  if (/\b(?:revpaf|revenue\s+per\s+available\s+(?:sq\.?\s*ft\.?|square\s+foot|foot|sq\.?\s*m\.?|sqm|m2|m²|square\s+met(?:re|er)))\b/i.test(low)) {
    return { key: "REVPAF", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:revpof|realized\s+(?:annual\s+)?rent\s+per\s+occupied\s+(?:sq\.?\s*ft\.?|square\s+foot|sq\.?\s*m\.?|sqm|m2|m²|square\s+met(?:re|er))|annualized\s+rent\s+per\s+occupied\s+(?:sq\.?\s*ft\.?|sf|sqm|m2|m²))\b/i.test(low)) {
    return { key: "REVPOF", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:street[- ]?to[- ]?in[- ]?place|street\s+rate\s+(?:vs\.?|spread)|ecri\s+spread|move-?in\s+rate\s+spread)\b/i.test(low)) {
    return { key: "STREET_SPREAD_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:street\s+rate|asking\s+rate|move-?in\s+rate)\b/i.test(low) && !/\b(?:spread|%)\b/i.test(low)) {
    return { key: "STREET_RATE", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:in[- ]?place\s+(?:rent|rate)|existing\s+customer\s+rate)\b/i.test(low) && !/\b(?:spread|%)\b/i.test(low)) {
    return { key: "IN_PLACE_RENT", priority: 4, isStrongSignal: true };
  }

  // Occupancy & Discount Spread
  if (/\b(?:discount|concession|bad[- ]?debt|economic\s+to\s+physical)\s+spread\b/i.test(low)) {
    return { key: "DISCOUNT_SPREAD_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\beconomic\s+occupancy\b/i.test(low)) return { key: "ECON_OCC_PCT", priority: 4, isStrongSignal: true };
  if (/\b(?:physical\s+occupancy|square\s+foot\s+occupancy|same-?store\s+(?:physical\s+)?occupancy|weighted\s+average\s+occupancy)\b/i.test(low)) {
    return { key: "PHYS_OCC_PCT", priority: 4, isStrongSignal: /\bphysical|square\s+foot\b/i.test(low) };
  }

  // NRSF & Facility Rollforwards (RT100-13: support sqm/m² & Storage Properties!)
  if (/\b(?:net\s+rentable\s+(?:sq\.?\s*ft\.?|square\s+feet|sq\.?\s*m\.?|sqm|m2|m²|square\s+met(?:re|er)s?)|\bnrsf\b|rentable\s+(?:sq\.?\s*ft\.?|sf|sqm|m2|m²))\b/i.test(low) && !/\b(?:per|rev|rent|occ|%)\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_NRSF", priority: 4, isStrongSignal: true };
    if (/\b(?:acquired|developed|additions?|expansions?|added)\b/i.test(low)) return { key: "NRSF_ADDED", priority: 4, isStrongSignal: true };
    if (/\b(?:disposed|sold|divested|closed|dispositions?)\b/i.test(low)) return { key: "NRSF_DISPOSED", priority: 4, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?)\b/i.test(low)) return { key: "END_NRSF", priority: 4, isStrongSignal: true };
    return { key: "NRSF", priority: 4, isStrongSignal: false };
  }
  if (/\boccupied\s+(?:sq\.?\s*ft\.?|square\s+feet|\bsf\b|sq\.?\s*m\.?|sqm|m2|m²|square\s+met(?:re|er)s?|nrsf)\b/i.test(low) && !/\b(?:per|rev|rent|%)\b/i.test(low)) {
    return { key: "OCCUPIED_SQFT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:storage\s+)?(?:facilities|self-?storage\s+properties|storage\s+properties|warehouses?|stores?)\b/i.test(low) && !/\b(?:rev|noi|opex|expense|cost|sq\.?\s*ft\.?|sqm|nrsf|occ|%|per)\b/i.test(low)) {
    const isStorFac = /\b(?:storage|facilities|warehouses?)\b/i.test(low);
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_FACILITIES", priority: 4, isStrongSignal: isStorFac };
    if (/\b(?:acquired|developed|additions?|opened|added)\b/i.test(low)) return { key: "FACILITIES_ADDED", priority: 4, isStrongSignal: isStorFac };
    if (/\b(?:disposed|sold|closed|divested|dispositions?)\b/i.test(low)) return { key: "FACILITIES_DISPOSED", priority: 4, isStrongSignal: isStorFac };
    if (/\b(?:ending|closing|end\.?)\b/i.test(low)) return { key: "END_FACILITIES", priority: 4, isStrongSignal: isStorFac };
  }

  // Same-Store NOI & Expense Ratio (RT100-13: support Same-Store Self-Storage Rental Revenue & Same-Store Property Operating Expenses!)
  if (/\bsame-?store\s+(?:noi\s+)?margin\b/i.test(low)) return { key: "SS_NOI_MARGIN_PCT", priority: 4, isStrongSignal: false };
  if (/\bsame-?store\s+(?:property\s+)?(?:operating\s+)?expense\s+ratio\b/i.test(low)) return { key: "SS_EXP_RATIO_PCT", priority: 4, isStrongSignal: false };
  if (/\bsame-?store\s+(?:net\s+operating\s+income|\bnoi\b)\b/i.test(low) && !/\b(?:margin|%|growth)\b/i.test(low)) {
    return { key: "SS_NOI", priority: 4, isStrongSignal: false };
  }
  if (/\bsame-?store\s+(?:property\s+)?(?:operating\s+)?(?:expenses?|opex|cost\s+of\s+operations?)\b/i.test(low) && !/\b(?:ratio|%|growth)\b/i.test(low)) {
    return { key: "SS_OPEX", priority: 4, isStrongSignal: false };
  }
  if (/\bsame-?store\s+(?:(?:self-?storage|storage)\s+)?(?:rental\s+)?(?:revenues?|income)\b/i.test(low) && !/\b(?:noi|opex|expense|margin|%|growth|per)\b/i.test(low)) {
    return { key: "SS_REV", priority: 4, isStrongSignal: /\bself-?storage|storage\b/i.test(low) };
  }

  // Total Property NOI & OpEx (RT100-13: support generic Operating Expenses at lower priority 2!)
  if (/\b(?:total\s+)?(?:property\s+)?noi\s+margin\b/i.test(low)) return { key: "TOTAL_NOI_MARGIN_PCT", priority: 4 };
  if (/\b(?:total\s+)?(?:property\s+)?(?:net\s+operating\s+income|\bnoi\b)\b/i.test(low) && !/\b(?:same-?store|margin|%|growth|cap\s+rate)\b/i.test(low)) {
    return { key: "TOTAL_NOI", priority: 4 };
  }
  if (/\b(?:property\s+(?:operating\s+)?expenses?|cost\s+of\s+(?:self-?storage\s+)?operations?|warehouse\s+operating\s+expenses?)\b/i.test(low) && !/\b(?:same-?store|ratio|%)\b/i.test(low)) {
    return { key: "PROP_OPEX", priority: 4 };
  }
  if (/^(?:total\s+)?operating\s+expenses?$/i.test(low)) {
    return { key: "PROP_OPEX", priority: 2 };
  }

  // Revenue Mix (RT100-03: exclude Total/Subtotal from additive RENTAL_REV & keep Net Storage Rental at priority 3 non-additive!)
  const nonRevExcl = /\b(?:%|margin|ratio|noi|opex|expense|cost|d\s*&\s*a|depreciation|capex|per\s+(?:sq|sf|sqm|pallet|ton|share)|same-?store|growth)\b/i;
  if (/\b(?:third[- ]?party\s+)?management\s+(?:fee\s+)?(?:revenues?|fees?|income)\b/i.test(low) && !nonRevExcl.test(low)) {
    return { key: "MGMT_FEE_REV", priority: 4, additive: true, isStrongSignal: true };
  }
  if (/\b(?:ancillary|tenant\s+(?:re)?insurance|merchandise|other\s+(?:storage|operating|property))\s*(?:revenues?|income|fees?)?\b/i.test(low) && !nonRevExcl.test(low) && !/\b(?:total|subtotal)\b/i.test(low)) {
    return { key: "ANCILLARY_REV", priority: 4, additive: true, isStrongSignal: /\btenant\s+(?:re)?insurance|ancillary\b/i.test(low) };
  }
  if (/\b(?:total\s+(?:consolidated\s+|storage\s+|property\s+)?revenues?|consolidated\s+revenues?)\b/i.test(low) && !/\b(?:same-?store|rental|per|%|margin|growth)\b/i.test(low)) {
    return { key: "TOTAL_REV", priority: 4 };
  }
  if (/\b(?:self-?storage\s+)?(?:rental|storage\s+rental|global\s+storage|billboard\s+rental|records\s+storage)\s*(?:revenues?|income)\b/i.test(low) && !nonRevExcl.test(low)) {
    if (/\b(?:total|subtotal)\b/i.test(low)) return null;
    if (/\bnet\s+(?:self-?storage\s+|storage\s+)?rental\b/i.test(low)) {
      return { key: "RENTAL_REV", priority: 3, additive: false, isStrongSignal: /\bself-?storage|storage\s+rental\b/i.test(low) };
    }
    return { key: "RENTAL_REV", priority: 4, additive: true, isStrongSignal: /\bself-?storage|storage\s+rental|billboard|records\s+storage\b/i.test(low) };
  }

  // Core FFO, AFFO, Dividends & Payout (RT100-06 & RT100-13: standalone Straight-Line Rent & Net Loss on Sale of Real Estate!)
  if (/\b(?:affo|fad)\s+payout(?:\s+ratio)?\b/i.test(low)) return { key: "AFFO_PAYOUT_PCT", priority: 4, isStrongSignal: false };
  if (/\b(?:core\s+|normalized\s+|nareit\s+)?ffo\s+per\s+(?:diluted\s+)?share\b/i.test(low)) return { key: "CORE_FFO_PS", priority: 4, isStrongSignal: false };
  if (/\b(?:affo|fad|adjusted\s+ffo)\s+per\s+(?:diluted\s+)?share\b/i.test(low)) return { key: "AFFO_PS", priority: 4, isStrongSignal: false };
  if (/\b(?:dividends?\s+per\s+(?:common\s+)?share|\bdps\b)\b/i.test(low)) return { key: "DIVIDENDS_PS", priority: 4 };
  if (/\b(?:total\s+(?:common\s+)?dividends?(?:\s+paid|\s+declared)?|common\s+distributions?)\b/i.test(low) && !/\b(?:per\s+share|yield|payout|%|preferred)\b/i.test(low)) {
    return { key: "TOTAL_DIVIDENDS", priority: 4 };
  }
  if (/\b(?:ffo\s+adj(?:ustments?)?|non-?core\s+(?:ffo\s+)?adj(?:ustments?)?|impairments?\s*(?:&|and)\s*merger\s+costs?)\b/i.test(low)) {
    return { key: "FFO_ADJ", priority: 3 };
  }
  if (/\b(?:affo\s+adj(?:ustments?)?|straight-?line\s+rent(?:\s*(?:&|and)\s*sbc)?)\b/i.test(low)) {
    return { key: "AFFO_ADJ", priority: 3, additive: true };
  }
  if (/\b(?:recurring|maintenance)\s+(?:capital\s+expenditures?|capex)\b/i.test(low)) return { key: "RECURRING_CAPEX", priority: 4 };
  if (/\b(?:(?:net\s+)?(?:gains?|loss(?:es)?)\s+on\s+(?:sale\s+of\s+)?real\s+estate(?:\s+sales?)?|real\s+estate\s+disposition\s+(?:gains?|loss(?:es)?))\b/i.test(low)) {
    return { key: "GAINS_RE_SALES", priority: 4 };
  }
  if (/\b(?:real\s+estate\s+)?(?:depreciation(?:\s+(?:and|&)\s+amortization)?|d\s*&\s*a)\b/i.test(low) && !/\b(?:%|margin)\b/i.test(low)) {
    return { key: "RE_DA", priority: 3 };
  }
  if (/\b(?:core\s+|normalized\s+|nareit\s+)?ffo\b/i.test(low) && !/\b(?:affo|per\s+share|payout|%|adj|multiple)\b/i.test(low)) {
    return { key: "CORE_FFO", priority: /\bcore|normalized\b/i.test(low) ? 4 : 3, isStrongSignal: false };
  }
  if (/\b(?:affo|adjusted\s+ffo|adjusted\s+funds\s+from\s+operations)\b/i.test(low) && !/\b(?:per\s+share|payout|%|adj|multiple)\b/i.test(low)) {
    return { key: "AFFO", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:net\s+income(?:\s+attributable\s+to\s+common)?|gaap\s+net\s+income)\b/i.test(low) && !/\b(?:per\s+share|margin|%)\b/i.test(low)) {
    return { key: "NET_INCOME", priority: 4 };
  }
  if (/\b(?:weighted\s+average\s+)?(?:diluted\s+)?(?:common\s+)?shares?(?:\s+and\s+units?)?(?:\s+outstanding)?\b/i.test(low) && !/\b(?:per\s+share|price|repurchase)\b/i.test(low)) {
    return { key: "DILUTED_SHARES", priority: 4 };
  }

  // Implied GAV / NAV & Leverage (RT100-04: exclude plural dividends/distributions from PREFERRED_EQUITY; RT100-13: support Gross Debt!)
  if (/\b(?:implied\s+)?nav\s+per\s+share\b/i.test(low)) return { key: "IMPLIED_NAV_PS", priority: 4 };
  if (/\b(?:implied\s+|market\s+|applied\s+)?cap(?:italization)?\s+rate\b/i.test(low)) return { key: "CAP_RATE_PCT", priority: 4 };
  if (/\b(?:implied\s+)?(?:gross\s+asset\s+value|\bgav\b|real\s+estate\s+value)\b/i.test(low)) return { key: "IMPLIED_GAV", priority: 4 };
  if (/\b(?:implied\s+)?(?:net\s+asset\s+value|\bnav\b)\b/i.test(low) && !/\b(?:per\s+share|%)\b/i.test(low)) {
    return { key: "IMPLIED_NAV", priority: 4 };
  }
  if (/\b(?:cash\s+(?:and|&)\s+other\s+assets?|other\s+(?:tangible\s+)?assets?)\b/i.test(low)) return { key: "OTHER_ASSETS", priority: 3 };
  if (/\bpreferred\s+(?:equity|stock|shares?)\b/i.test(low) && !/\b(?:dividends?|distributions?)\b/i.test(low)) return { key: "PREFERRED_EQUITY", priority: 4 };

  if (/\bfixed\s+charge\s+coverage(?:\s+ratio)?\b/i.test(low)) return { key: "FIXED_CHARGE_COV", priority: 4 };
  if (/\bfixed\s+charges?\b/i.test(low) && !/\b(?:coverage|ratio)\b/i.test(low)) return { key: "FIXED_CHARGES", priority: 4 };
  if (/\b(?:net\s+debt\s*\/\s*(?:adj(?:usted)?\.?\s+)?ebitda(?:re)?|net\s+leverage(?:\s+ratio)?)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDARE", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda(?:re)?\b/i.test(low) && !/\b(?:margin|%|ratio|debt|leverage|\/)\b/i.test(low)) {
    return { key: "ADJ_EBITDARE", priority: /\bebitdare\b/i.test(low) ? 4 : 3 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\b(?:ebitda|ratio|leverage|\/)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:(?:total\s+(?:consolidated\s+)?|gross\s+)debt|total\s+borrowings?)\b/i.test(low) && !/\b(?:net|ebitda|ratio|leverage)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4 };
  }
  if (/\b(?:cash\s+(?:and|&)\s+cash\s+equivalents?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/\b(?:flow|other\s+assets)\b/i.test(low)) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

// RT100-01 & RT100-14: Strictly specific Storage/Cold-Storage/Specialty-Infra issuers & terms (NEVER universal REIT terms like EBITDAre/NRSF or ambiguous PSA/COLD/CUBE!)
const EXPLICIT_STORAGE_ISSUER_OR_TERM_RE =
  /\b(?:public\s+storage|extra\s+space(?:\s+storage)?|cubesmart|national\s+storage\s+affiliates|smartstop|big\s+yellow(?:\s+group)?|safestore|shurgard|abacus\s+storage|lineage\s+inc\.?|americold|iron\s+mountain|lamar\s+advertising|outfront\s+media|vici\s+properties|gaming\s*(?:&|and)\s*leisure\s+properties|\bglpi\b|epr\s+properties|self-?storage|cold-?storage|temperature-?controlled|revpaf|revpof|tenant\s+(?:re)?insurance|ecri\b|records\s+storage|billboard\s+rental)\b/i;

function detectStorageSubsector(bannerText: string, corpus: string): StorageReitSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[StorageReitSubsector, number]> = [
    ["COLD_STORAGE_REIT", scoreFor(/\b(?:lineage|americold|cold-?storage|temperature-?controlled|pallet\s+positions?|occupied\s+pallets?|throughput\s+tons?|handling\s+rev)\b/i)],
    ["SELF_STORAGE_REIT", scoreFor(/\b(?:public\s+storage|extra\s+space|cubesmart|national\s+storage|smartstop|big\s+yellow|safestore|shurgard|self-?storage|revpaf|revpof|tenant\s+(?:re)?insurance|street\s+rate|ecri\b)\b/i)],
    ["SPECIALTY_INFRA_REIT", scoreFor(/\b(?:iron\s+mountain|lamar\s+advertising|outfront\s+media|vici\s+properties|gaming\s*(?:&|and)\s*leisure|glpi|epr\s+properties|billboard|records\s+storage|specialty\s+infra)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_STORAGE_REIT";
}

function isNonStorageReitSheet(bannerText: string, corpus: string): boolean {
  const combined = `${bannerText} ${corpus}`.toLowerCase();
  // RT100-01: Reject explicit peer REIT sectors & non-REIT industries BEFORE generic REIT/storage fallback!
  const peerReitOrOther = [
    /\b(?:weyerhaeuser|rayonier|potlatchdeltic|sawlog|pulpwood|timberland|stumpage|mbf\b|lumber\s+shipments)\b/i,
    /\b(?:contract\s+drilling|active\s+rig\s+days|day[- ]?rate|frac\s+fleet|subsea\s+backlog)\b/i,
    /\b(?:cet1\b|net\s+interest\s+margin|naic\s+rbc|solvency\s+ii|policyholder\s+benefits?|annuity\s+spread)\b/i,
    /\b(?:host\s+hotels?|marriott|hilton|lodging\s+reit|hotel\s+reit|revpar\b|\badr\b|available\s+seat\s+miles|\basm\b|rasm\b|load\s+factor)\b/i,
    /\b(?:prologis|\bpld\b|stag\s+industrial|rexford|eastgroup|industrial\s+(?:logistics\s+)?reit|distribution\s+centers?)\b/i,
    /\b(?:avalonbay|\bavb\b|equity\s+residential|\beqr\b|camden\s+property|mid-?america\s+apartment|multifamily\s+reit|apartment\s+reit|residential\s+reit|same-?store\s+sales|comp\s+sales)\b/i,
    /\b(?:simon\s+property|\bspg\b|kimco|regency\s+centers|mall\s+reit|retail\s+reit|shopping\s+center\s+reit|outlet\s+centers?)\b/i,
    /\b(?:boston\s+properties|\bbxp\b|sl\s+green|kilroy|office\s+reit|commercial\s+office)\b/i,
    /\b(?:welltower|\bwell\b|ventas|\bvtr\b|healthpeak|omega\s+healthcare|healthcare\s+reit|senior\s+housing|medical\s+office)\b/i,
    /\b(?:realty\s+income|agree\s+realty|nnn\s+reit|net-?lease\s+reit|triple-?net\s+reit)\b/i,
    /\b(?:equinix|\beqix\b|digital\s+realty|\bdlr\b|data\s+center\s+reit|data\s+center\s+mw|critical\s+load\s+mw)\b/i,
    /\b(?:medtech|screening\s+assay|clinical\s+phase|rnpv|annual\s+recurring\s+revenue|\barr\b|net\s+dollar\s+retention|\bndr\b|boe\/d|proved\s+reserves|all-?in\s+sustaining\s+cost|\baisc\b)\b/i,
  ].some((re) => re.test(combined));
  if (peerReitOrOther && !EXPLICIT_STORAGE_ISSUER_OR_TERM_RE.test(combined)) return true;
  // Reject non-REIT 3PL logistics warehouses unless explicitly Cold-Storage REIT / Lineage / Americold or REIT FFO/AFFO/NOI
  if (/\b(?:3pl|third-?party\s+logistics|freight\s+brokerage|truckload)\b/i.test(combined) && !/\b(?:reit|lineage|americold|cold-?storage|ffo|affo)\b/i.test(combined)) {
    return true;
  }
  return false;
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

  if (key === "AFFO_PAYOUT_PCT" && entry.value > 0 && entry.value <= 2.5 && !rowUsesPoints) {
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

function normalizeUnit(entry: RawCellEntry): number {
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
    "PHYS_OCC_PCT",
    "ECON_OCC_PCT",
    "DISCOUNT_SPREAD_PCT",
    "STREET_SPREAD_PCT",
    "PALLET_OCC_PCT",
    "SS_NOI_MARGIN_PCT",
    "SS_EXP_RATIO_PCT",
    "TOTAL_NOI_MARGIN_PCT",
    "AFFO_PAYOUT_PCT",
    "CAP_RATE_PCT",
  ];
  for (const pk of pctKeys) {
    let hasPoints = false;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) > (pk === "AFFO_PAYOUT_PCT" ? 3.0 : 1.0)) {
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
    if (isNonStorageReitSheet(bannerText, corpus)) continue;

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
      formulaErrors: [] as Array<{ label: string; raw: string; ref: StorageReitAuditRef }>,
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

      const cls = classifyStorageRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal } = cls;
      if (isStrongSignal) strongSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: StorageReitAuditRef = { sheet: sheet.name, address: cell.addr, label };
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
        ccy = ccy || detectCurrencyFromText(label);

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          hasInlineMult,
          isMonthly: /\b(?:monthly|month|mo)\b|\/mo(?:nth)?\b/i.test(label) || /\/mo(?:nth)?\b/i.test(cell.raw || ""),
          isAnnualized: /\bannual(?:ized)?\b|\/yr\b|\/year\b/i.test(label),
          isSameStore: /\bsame-?store\b/i.test(label),
          isLossLabel: /\bloss(?:es)?\b/i.test(label) && !/\bgains?\b/i.test(label),
          includesCash: /\bcash\s+(?:and|&)\s+other\s+assets?\b/i.test(label),
          isSqm: /\b(?:sqm|sq\.?\s*m\.?|m2|square\s+met(?:re|er)s?)\b|m²/i.test(label) || /\/(?:sqm|sq\.?\s*m\.?|m2|m²)/i.test(cell.raw || ""),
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

    const hasExplicitTitle = EXPLICIT_STORAGE_ISSUER_OR_TERM_RE.test(bannerText);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectStorageSubsector(bannerText, corpus),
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
  if (!fullText || isNonStorageReitSheet(bannerText, fullText)) return [];
  if (!EXPLICIT_STORAGE_ISSUER_OR_TERM_RE.test(fullText)) return [];

  const moneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: StorageReitAuditRef }> }>();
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
      const cls = classifyStorageRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, tblScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(cls.key) && tblScale !== moneyScale ? tblScale : undefined);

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
        const ref: StorageReitAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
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
          isMonthly: /\b(?:monthly|month|mo)\b|\/mo(?:nth)?\b/i.test(row.label) || /\/mo(?:nth)?\b/i.test(cellText),
          isAnnualized: /\bannual(?:ized)?\b|\/yr\b|\/year\b/i.test(row.label),
          isSameStore: /\bsame-?store\b/i.test(row.label),
          isLossLabel: /\bloss(?:es)?\b/i.test(row.label) && !/\bgains?\b/i.test(row.label),
          includesCash: /\bcash\s+(?:and|&)\s+other\s+assets?\b/i.test(row.label),
          isSqm: /\b(?:sqm|sq\.?\s*m\.?|m2|square\s+met(?:re|er)s?)\b|m²/i.test(row.label) || /\/(?:sqm|sq\.?\s*m\.?|m2|m²)/i.test(cellText),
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
      sheetName: "PDF_Storage_REIT_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectStorageSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runSelfStorageColdStorageReitAudit(
  input: StorageReitAuditInput,
  opts?: StorageReitAuditOptions,
): StorageReitAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "storage_reit_schedule.xlsx";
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
        areaUnit: "sf",
        subsector: "GENERAL_STORAGE_REIT",
        subsectorLabel: formatStorageSubsectorLabel("GENERAL_STORAGE_REIT"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: StorageReitAuditCheck[] = [];
  const schedule: StorageReitPeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `STOR-${checkIdx++}`;

  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(scale * 0.5, Math.abs(mag) * 0.005, 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const perUnitTol = (mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat === 0) return fpFloor;
    return Math.max(Math.abs(mag) * 0.005, 0.05);
  };
  const countTol = (mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat === 0) return fpFloor;
    return Math.max(Math.abs(mag) * 0.005, 0.5);
  };

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const sym = formatStorageCurrencySymbol(ccy);
    const pushCheck = (chk: Omit<StorageReitAuditCheck, "id" | "currency">) => {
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
      sched: StorageReitPeriodSchedule;
      begFacRef?: StorageReitAuditRef;
      endFacRef?: StorageReitAuditRef;
      begNrsfRef?: StorageReitAuditRef;
      endNrsfRef?: StorageReitAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): StorageReitAuditRef[] => {
        const out: StorageReitAuditRef[] = [];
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
      const getU = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeUnit(e) : undefined;
      };
      const getP = (k: FieldKey, expPct?: number): number | undefined => {
        const e = f.get(k);
        return e ? normalizePct(e, k, tbl.rowPctUsesPoints.get(k) ?? false, expPct) : undefined;
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "STOR_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula Error in ${fe.label}`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluated to ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      const rentalRevenue = getM("RENTAL_REV");
      const ancillaryServicesRevenue = getM("ANCILLARY_REV");
      const mgmtFeeRevenue = getM("MGMT_FEE_REV");
      const warehouseServicesRevenue = getM("WAREHOUSE_SVC_REV");
      const totalRevenue = getM("TOTAL_REV");

      const begNrsf = getU("BEG_NRSF");
      const nrsfAdded = getU("NRSF_ADDED");
      const nrsfDisposed = getU("NRSF_DISPOSED");
      const endNrsf = getU("END_NRSF");
      const netRentableSqFt = getU("NRSF") ?? endNrsf;
      const occupiedSqFt = getU("OCCUPIED_SQFT");

      const revPofEntry = f.get("REVPOF");
      const revPafEntry = f.get("REVPAF");
      const streetEntry = f.get("STREET_RATE");
      const inPlaceEntry = f.get("IN_PLACE_RENT");
      const nrsfEntry = f.get("NRSF") ?? f.get("END_NRSF");
      const areaUnit: "sf" | "sqm" =
        nrsfEntry?.isSqm || f.get("OCCUPIED_SQFT")?.isSqm || revPafEntry?.isSqm || revPofEntry?.isSqm || /\b(?:sqm|sq\.?\s*m\.?|m2|square\s+met(?:re|er)s?)\b|m²/i.test(tbl.corpus)
          ? "sqm"
          : "sf";
      const areaSuffix = areaUnit === "sqm" ? "sqm" : "sf";
      const rawRevPof = getU("REVPOF");
      const rawRevPaf = getU("REVPAF");
      const realizedRentPerOccSqFt = rawRevPof !== undefined ? (revPofEntry?.isMonthly ? rawRevPof * 12 : rawRevPof) : undefined;
      const revPaf = rawRevPaf !== undefined ? (revPafEntry?.isMonthly ? rawRevPaf * 12 : rawRevPaf) : undefined;
      // RT100-09: Normalize monthly Street Rate / In-Place Rent consistently to annual!
      const rawStreet = getU("STREET_RATE");
      const rawInPlace = getU("IN_PLACE_RENT");
      const streetRatePerSqFt = rawStreet !== undefined ? (streetEntry?.isMonthly ? rawStreet * 12 : rawStreet) : undefined;
      const inPlaceRentPerSqFt = rawInPlace !== undefined ? (inPlaceEntry?.isMonthly ? rawInPlace * 12 : rawInPlace) : undefined;
      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent RevPAF/GAV/Leverage proofs.`);
      }

      const totalPalletPositions = getU("TOTAL_PALLETS");
      const occupiedPallets = getU("OCCUPIED_PALLETS");
      const revPerOccupiedPallet = getU("REV_PER_PALLET");
      const throughputTons = getU("THROUGHPUT_TONS");
      const handlingRevPerTon = getU("HANDLING_REV_PER_TON");

      const sameStoreRevenue = getM("SS_REV");
      const sameStoreOpEx = getM("SS_OPEX");
      const sameStoreNoi = getM("SS_NOI");
      const propertyOpEx = getM("PROP_OPEX");
      const totalNoi = getM("TOTAL_NOI");

      const begFacilities = getU("BEG_FACILITIES");
      const facilitiesAdded = getU("FACILITIES_ADDED");
      const facilitiesDisposed = getU("FACILITIES_DISPOSED");
      const endFacilities = getU("END_FACILITIES");

      const netIncome = getM("NET_INCOME");
      const realEstateDa = getM("RE_DA");
      const gainsEntry = f.get("GAINS_RE_SALES");
      const rawGains = getM("GAINS_RE_SALES");
      // RT100-06: Preserve signed Gains/Loss on Sale of Real Estate; positive "Loss on Sale" label is negated into a signed loss!
      const gainsOnReSales = rawGains !== undefined ? (gainsEntry?.isLossLabel && rawGains > 0 ? -rawGains : rawGains) : undefined;
      const ffoAdjustments = getM("FFO_ADJ");
      const coreFfo = getM("CORE_FFO");
      const coreFfoPerShare = getU("CORE_FFO_PS");
      const recurringCapex = getM("RECURRING_CAPEX");
      const affoAdjustments = getM("AFFO_ADJ");
      const affo = getM("AFFO");
      const affoPerShare = getU("AFFO_PS");
      const dilutedShares = getU("DILUTED_SHARES");
      const totalDividends = getM("TOTAL_DIVIDENDS");
      const dividendsPerShare = getU("DIVIDENDS_PS");

      const impliedGav = getM("IMPLIED_GAV");
      const otherAssetsEntry = f.get("OTHER_ASSETS");
      const otherAssets = getM("OTHER_ASSETS");
      const otherAssetsIncludesCash = Boolean(otherAssetsEntry?.includesCash);
      const preferredEquity = getM("PREFERRED_EQUITY");
      const impliedNav = getM("IMPLIED_NAV");
      const impliedNavPerShare = getU("IMPLIED_NAV_PS");
      const adjEbitdare = getM("ADJ_EBITDARE");
      const fixedCharges = getM("FIXED_CHARGES");
      const fixedChargeCoverage = getU("FIXED_CHARGE_COV");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitdare = getU("NET_DEBT_EBITDARE");

      // Strict non-negative physical/regulatory domain guards (RT100-08: complete 11 domain guards!)
      const nonNegPairs: Array<[FieldKey, string, number | undefined, StorageReitAuditCheck["unit"]]> = [
        ["NRSF", "Net Rentable Area", netRentableSqFt, "SQFT"],
        ["OCCUPIED_SQFT", "Occupied Area", occupiedSqFt, "SQFT"],
        ["REVPOF", "Realized Rent / Occupied Area", realizedRentPerOccSqFt, "PER_UNIT"],
        ["REVPAF", "RevPAF", revPaf, "PER_UNIT"],
        ["STREET_RATE", "Street Rate", streetRatePerSqFt, "PER_UNIT"],
        ["IN_PLACE_RENT", "In-Place Rent", inPlaceRentPerSqFt, "PER_UNIT"],
        ["TOTAL_PALLETS", "Total Pallet Positions", totalPalletPositions, "COUNT"],
        ["OCCUPIED_PALLETS", "Occupied Pallets", occupiedPallets, "COUNT"],
        ["REV_PER_PALLET", "Revenue per Occupied Pallet", revPerOccupiedPallet, "PER_UNIT"],
        ["THROUGHPUT_TONS", "Throughput Tons", throughputTons, "COUNT"],
        ["HANDLING_REV_PER_TON", "Handling Revenue per Ton", handlingRevPerTon, "PER_UNIT"],
        ["BEG_FACILITIES", "Beginning Facilities", begFacilities, "COUNT"],
        ["FACILITIES_ADDED", "Facilities Added", facilitiesAdded, "COUNT"],
        ["FACILITIES_DISPOSED", "Facilities Disposed", facilitiesDisposed, "COUNT"],
        ["END_FACILITIES", "Ending Facilities", endFacilities, "COUNT"],
        ["BEG_NRSF", "Beginning NRSF", begNrsf, "SQFT"],
        ["NRSF_ADDED", "NRSF Added", nrsfAdded, "SQFT"],
        ["NRSF_DISPOSED", "NRSF Disposed", nrsfDisposed, "SQFT"],
        ["END_NRSF", "Ending NRSF", endNrsf, "SQFT"],
        ["DILUTED_SHARES", "Diluted Shares", dilutedShares, "COUNT"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "STOR_DOMAIN_PROOF",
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
      if (occupiedSqFt !== undefined && netRentableSqFt !== undefined && occupiedSqFt > netRentableSqFt) {
        pushCheck({
          kind: "STOR_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Occupied SqFt Exceeds Net Rentable SqFt`,
          detail: `Occupied SqFt (${fmtNum(occupiedSqFt, 0)}) cannot exceed Net Rentable SqFt (${fmtNum(netRentableSqFt, 0)}).`,
          expectedValue: netRentableSqFt,
          actualValue: occupiedSqFt,
          variance: occupiedSqFt - netRentableSqFt,
          unit: "SQFT",
          refs: refsOf("OCCUPIED_SQFT", "NRSF"),
        });
      }
      if (occupiedPallets !== undefined && totalPalletPositions !== undefined && occupiedPallets > totalPalletPositions) {
        pushCheck({
          kind: "STOR_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Occupied Pallets Exceeds Total Pallet Positions`,
          detail: `Occupied Pallets (${fmtNum(occupiedPallets, 0)}) cannot exceed Total Pallet Positions (${fmtNum(totalPalletPositions, 0)}).`,
          expectedValue: totalPalletPositions,
          actualValue: occupiedPallets,
          variance: occupiedPallets - totalPalletPositions,
          unit: "COUNT",
          refs: refsOf("OCCUPIED_PALLETS", "TOTAL_PALLETS"),
        });
      }

      // Disambiguate percentages
      const expPhysOcc = occupiedSqFt !== undefined && netRentableSqFt && netRentableSqFt > 0 ? (occupiedSqFt / netRentableSqFt) * 100 : undefined;
      const physicalOccupancyPct = getP("PHYS_OCC_PCT", expPhysOcc);
      const expEconOcc = revPaf !== undefined && realizedRentPerOccSqFt && realizedRentPerOccSqFt > 0 ? (revPaf / realizedRentPerOccSqFt) * 100 : undefined;
      const economicOccupancyPct = getP("ECON_OCC_PCT", expEconOcc);
      const expDiscSpread = physicalOccupancyPct !== undefined && economicOccupancyPct !== undefined ? physicalOccupancyPct - economicOccupancyPct : undefined;
      const discountSpreadPct = getP("DISCOUNT_SPREAD_PCT", expDiscSpread);

      const expStreetSpread = streetRatePerSqFt !== undefined && inPlaceRentPerSqFt && inPlaceRentPerSqFt > 0
        ? ((streetRatePerSqFt - inPlaceRentPerSqFt) / inPlaceRentPerSqFt) * 100
        : undefined;
      const streetRentSpreadPct = getP("STREET_SPREAD_PCT", expStreetSpread);

      const expPalletOcc = occupiedPallets !== undefined && totalPalletPositions && totalPalletPositions > 0
        ? (occupiedPallets / totalPalletPositions) * 100
        : undefined;
      const palletOccupancyPct = getP("PALLET_OCC_PCT", expPalletOcc);

      const expSsNoiMargin = sameStoreNoi !== undefined && sameStoreRevenue && sameStoreRevenue > 0 ? (sameStoreNoi / sameStoreRevenue) * 100 : undefined;
      const sameStoreNoiMarginPct = getP("SS_NOI_MARGIN_PCT", expSsNoiMargin);
      const expSsExpRatio = sameStoreOpEx !== undefined && sameStoreRevenue && sameStoreRevenue > 0 ? (Math.abs(sameStoreOpEx) / sameStoreRevenue) * 100 : undefined;
      const sameStoreExpenseRatioPct = getP("SS_EXP_RATIO_PCT", expSsExpRatio);

      const expTotNoiMargin = totalNoi !== undefined && totalRevenue && totalRevenue > 0 ? (totalNoi / totalRevenue) * 100 : undefined;
      const totalNoiMarginPct = getP("TOTAL_NOI_MARGIN_PCT", expTotNoiMargin);

      const expPayout =
        dividendsPerShare !== undefined && affoPerShare && affoPerShare > 0
          ? (dividendsPerShare / affoPerShare) * 100
          : totalDividends !== undefined && affo && affo > 0
            ? (Math.abs(totalDividends) / affo) * 100
            : undefined;
      const affoPayoutPct = getP("AFFO_PAYOUT_PCT", expPayout);

      const capRatePct = getP("CAP_RATE_PCT", 5.5);
      // RT100-08: Occupancy bounds [0, 100], Economic <= Physical, and Cap Rate (0, 100]!
      const occBoundChecks: Array<[FieldKey, string, number | undefined]> = [
        ["PHYS_OCC_PCT", "Physical Occupancy %", physicalOccupancyPct],
        ["ECON_OCC_PCT", "Economic Occupancy %", economicOccupancyPct],
        ["PALLET_OCC_PCT", "Pallet Occupancy %", palletOccupancyPct],
      ];
      for (const [k, nm, v] of occBoundChecks) {
        if (v !== undefined && (v < 0 || v > 100)) {
          pushCheck({
            kind: "STOR_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Out-of-Range ${nm}`,
            detail: `${nm} must lie in [0%, 100%] (reported ${fmtNum(v, 2)}%).`,
            expectedValue: v < 0 ? 0 : 100,
            actualValue: v,
            variance: v < 0 ? v : v - 100,
            unit: "PCT",
            refs: refsOf(k),
          });
        }
      }
      if (economicOccupancyPct !== undefined && physicalOccupancyPct !== undefined && economicOccupancyPct > physicalOccupancyPct + 0.05) {
        pushCheck({
          kind: "STOR_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Economic Occupancy Exceeds Physical Occupancy`,
          detail: `Economic Occupancy (${fmtNum(economicOccupancyPct, 2)}%) cannot exceed Physical Occupancy (${fmtNum(physicalOccupancyPct, 2)}%).`,
          expectedValue: physicalOccupancyPct,
          actualValue: economicOccupancyPct,
          variance: economicOccupancyPct - physicalOccupancyPct,
          unit: "PCT",
          refs: refsOf("ECON_OCC_PCT", "PHYS_OCC_PCT"),
        });
      }
      if (capRatePct !== undefined && (capRatePct <= 0 || capRatePct > 100)) {
        pushCheck({
          kind: "STOR_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Invalid Market Cap Rate`,
          detail: `Market Cap Rate must lie in (0%, 100%] (reported ${fmtNum(capRatePct, 2)}%).`,
          expectedValue: capRatePct <= 0 ? 1 : 100,
          actualValue: capRatePct,
          variance: capRatePct <= 0 ? capRatePct : capRatePct - 100,
          unit: "PCT",
          refs: refsOf("CAP_RATE_PCT"),
        });
      }

      // 1. STOR_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["RENTAL_REV", "WAREHOUSE_SVC_REV", "ANCILLARY_REV", "MGMT_FEE_REV"];
      const revLineCount = revKeys.reduce((acc, k) => {
        const e = f.get(k);
        return acc + (e ? (e.sourceRefs?.length ?? 1) : 0);
      }, 0);
      if (totalRevenue !== undefined && revLineCount >= 2) {
        const expRev = (rentalRevenue ?? 0) + (warehouseServicesRevenue ?? 0) + (ancillaryServicesRevenue ?? 0) + (mgmtFeeRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: REIT Revenue Segment Mix Cross-Foot`,
          detail: ok
            ? `Storage revenue lines sum to ${formatStorageMoney(expRev, ccy)}, tying Total Revenue ${formatStorageMoney(totalRevenue, ccy)}.`
            : `Storage revenue lines sum to ${formatStorageMoney(expRev, ccy)} vs reported Total Revenue ${formatStorageMoney(totalRevenue, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("RENTAL_REV", "WAREHOUSE_SVC_REV", "ANCILLARY_REV", "MGMT_FEE_REV", "TOTAL_REV"),
        });
      }

      // 2. STOR_REVPAF_PROOF: RevPAF = RevPOF × Economic Occupancy % & Rental Rev = NRSF × RevPAF ÷ Ann (RT100-05 & RT100-10!)
      if (realizedRentPerOccSqFt !== undefined && economicOccupancyPct !== undefined && revPaf !== undefined) {
        const expRevPaf = realizedRentPerOccSqFt * (economicOccupancyPct / 100);
        const diff = revPaf - expRevPaf;
        const ok = Math.abs(diff) <= perUnitTol(Math.max(revPaf, expRevPaf));
        pushCheck({
          kind: "STOR_REVPAF_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: RevPAF = RevPOF × Economic Occupancy % Proof`,
          detail: ok
            ? `RevPAF ${sym}${fmtNum(revPaf, 2)}/${areaSuffix} ties to RevPOF (${sym}${fmtNum(realizedRentPerOccSqFt, 2)}) × Economic Occ (${fmtNum(economicOccupancyPct, 1)}%) = ${sym}${fmtNum(expRevPaf, 2)}/${areaSuffix}.`
            : `Reported RevPAF ${sym}${fmtNum(revPaf, 2)}/${areaSuffix} differs from implied ${sym}${fmtNum(expRevPaf, 2)}/${areaSuffix} (variance ${sym}${fmtNum(diff, 2)}).`,
          expectedValue: expRevPaf,
          actualValue: revPaf,
          variance: diff,
          unit: "PER_UNIT",
          refs: refsOf("REVPOF", "ECON_OCC_PCT", "REVPAF"),
        });
      }
      // RT100-05: Match Total NRSF against Total Rental Revenue (only prefer Same-Store Revenue when NRSF row itself is labeled Same-Store!)
      const nrsfIsSameStore = Boolean(nrsfEntry?.isSameStore);
      const rentRevTarget = nrsfIsSameStore ? (sameStoreRevenue ?? rentalRevenue) : (rentalRevenue ?? sameStoreRevenue);
      if (pb.ann > 0 && netRentableSqFt && netRentableSqFt > 0 && revPaf !== undefined && rentRevTarget !== undefined) {
        const expRentRev = (netRentableSqFt * revPaf) / pb.ann;
        const diff = rentRevTarget - expRentRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(rentRevTarget), Math.abs(expRentRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_REVPAF_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Rentable Area × RevPAF = Storage Rental Revenue`,
          detail: ok
            ? `${fmtNum(netRentableSqFt / 1e6, 2)}M ${areaSuffix} × ${sym}${fmtNum(revPaf, 2)}/${areaSuffix} ÷ ${pb.ann} = ${formatStorageMoney(expRentRev, ccy)}, tying Rental Revenue ${formatStorageMoney(rentRevTarget, ccy)}.`
            : `Implied Rental Revenue ${formatStorageMoney(expRentRev, ccy)} differs from reported ${formatStorageMoney(rentRevTarget, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expRentRev,
          actualValue: rentRevTarget,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("NRSF", "REVPAF", nrsfIsSameStore ? "SS_REV" : "RENTAL_REV"),
        });
      }

      // 3. STOR_OCC_PROOF: Physical Occupancy % & Discount Spread
      if (occupiedSqFt !== undefined && netRentableSqFt && netRentableSqFt > 0 && physicalOccupancyPct !== undefined) {
        const expOcc = (occupiedSqFt / netRentableSqFt) * 100;
        const diff = physicalOccupancyPct - expOcc;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "STOR_OCC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Physical Square-Foot Occupancy % Proof`,
          detail: ok
            ? `Physical Occupancy ${fmtNum(physicalOccupancyPct, 1)}% matches Occupied ÷ Net Rentable SqFt (${fmtNum(expOcc, 1)}%).`
            : `Reported Physical Occupancy ${fmtNum(physicalOccupancyPct, 1)}% differs from implied ${fmtNum(expOcc, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOcc,
          actualValue: physicalOccupancyPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OCCUPIED_SQFT", "NRSF", "PHYS_OCC_PCT"),
        });
      }
      if (physicalOccupancyPct !== undefined && economicOccupancyPct !== undefined && discountSpreadPct !== undefined) {
        const expSpread = physicalOccupancyPct - economicOccupancyPct;
        const diff = discountSpreadPct - expSpread;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "STOR_OCC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Physical vs Economic Occupancy Spread Proof`,
          detail: ok
            ? `Discount/Bad-Debt Spread ${fmtNum(discountSpreadPct, 1)} pp ties to Physical (${fmtNum(physicalOccupancyPct, 1)}%) − Economic (${fmtNum(economicOccupancyPct, 1)}%).`
            : `Reported Spread ${fmtNum(discountSpreadPct, 1)} pp differs from implied ${fmtNum(expSpread, 1)} pp (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expSpread,
          actualValue: discountSpreadPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("PHYS_OCC_PCT", "ECON_OCC_PCT", "DISCOUNT_SPREAD_PCT"),
        });
      }

      // 4. STOR_COLD_PALLET_PROOF (Lineage LINE / Americold COLD)
      if (occupiedPallets !== undefined && totalPalletPositions && totalPalletPositions > 0 && palletOccupancyPct !== undefined) {
        const expPOcc = (occupiedPallets / totalPalletPositions) * 100;
        const diff = palletOccupancyPct - expPOcc;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "STOR_COLD_PALLET_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Cold-Storage Pallet Occupancy % Proof`,
          detail: ok
            ? `Pallet Occupancy ${fmtNum(palletOccupancyPct, 1)}% matches Occupied ÷ Total Pallet Positions (${fmtNum(expPOcc, 1)}%).`
            : `Reported Pallet Occupancy ${fmtNum(palletOccupancyPct, 1)}% differs from implied ${fmtNum(expPOcc, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expPOcc,
          actualValue: palletOccupancyPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OCCUPIED_PALLETS", "TOTAL_PALLETS", "PALLET_OCC_PCT"),
        });
      }
      const coldRevTarget = warehouseServicesRevenue ?? rentalRevenue ?? totalRevenue;
      if (pb.ann > 0 && occupiedPallets !== undefined && occupiedPallets > 0 && revPerOccupiedPallet !== undefined && coldRevTarget !== undefined) {
        // RT100-11: Support annualized vs period Revenue per Occupied Pallet on quarterly/partial periods!
        const revPalletEntry = f.get("REV_PER_PALLET");
        const expColdUnann = occupiedPallets * revPerOccupiedPallet;
        const expColdAnn = pb.ann > 0 ? (occupiedPallets * revPerOccupiedPallet) / pb.ann : expColdUnann;
        const expColdRev = revPalletEntry?.isAnnualized
          ? expColdAnn
          : pb.ann > 1 && Math.abs(coldRevTarget - expColdAnn) < Math.abs(coldRevTarget - expColdUnann)
            ? expColdAnn
            : expColdUnann;
        const diff = coldRevTarget - expColdRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(coldRevTarget), Math.abs(expColdRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_COLD_PALLET_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Occupied Pallets × Rev/Pallet = Cold-Storage Revenue`,
          detail: ok
            ? `${fmtNum(occupiedPallets, 0)} pallets × ${sym}${fmtNum(revPerOccupiedPallet, 2)} = ${formatStorageMoney(expColdRev, ccy)}, tying Warehouse Revenue ${formatStorageMoney(coldRevTarget, ccy)}.`
            : `Implied Pallet Revenue ${formatStorageMoney(expColdRev, ccy)} differs from reported ${formatStorageMoney(coldRevTarget, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expColdRev,
          actualValue: coldRevTarget,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OCCUPIED_PALLETS", "REV_PER_PALLET", "WAREHOUSE_SVC_REV", "RENTAL_REV", "TOTAL_REV"),
        });
      } else if (throughputTons !== undefined && throughputTons > 0 && handlingRevPerTon !== undefined && warehouseServicesRevenue !== undefined) {
        const expHand = throughputTons * handlingRevPerTon;
        const diff = warehouseServicesRevenue - expHand;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(warehouseServicesRevenue), Math.abs(expHand)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_COLD_PALLET_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Throughput Tons × Handling Rev/Ton = Warehouse Services Revenue`,
          detail: ok
            ? `${fmtNum(throughputTons, 0)} tons × ${sym}${fmtNum(handlingRevPerTon, 2)}/ton = ${formatStorageMoney(expHand, ccy)}, tying Warehouse Services Revenue.`
            : `Implied Handling Revenue ${formatStorageMoney(expHand, ccy)} differs from reported ${formatStorageMoney(warehouseServicesRevenue, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expHand,
          actualValue: warehouseServicesRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("THROUGHPUT_TONS", "HANDLING_REV_PER_TON", "WAREHOUSE_SVC_REV"),
        });
      }

      // 5. STOR_SS_NOI_PROOF
      if (sameStoreRevenue !== undefined && sameStoreOpEx !== undefined && sameStoreNoi !== undefined) {
        const expSsNoi = sameStoreRevenue - Math.abs(sameStoreOpEx);
        const diff = sameStoreNoi - expSsNoi;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(sameStoreNoi), Math.abs(expSsNoi)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_SS_NOI_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Same-Store NOI Cross-Foot`,
          detail: ok
            ? `Same-Store NOI ${formatStorageMoney(sameStoreNoi, ccy)} ties to Same-Store Revenue − OpEx (${formatStorageMoney(expSsNoi, ccy)}).`
            : `Reported Same-Store NOI ${formatStorageMoney(sameStoreNoi, ccy)} differs from implied ${formatStorageMoney(expSsNoi, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expSsNoi,
          actualValue: sameStoreNoi,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("SS_REV", "SS_OPEX", "SS_NOI"),
        });
      }
      if (sameStoreNoi !== undefined && sameStoreRevenue && sameStoreRevenue > 0 && sameStoreNoiMarginPct !== undefined) {
        const expM = (sameStoreNoi / sameStoreRevenue) * 100;
        const diff = sameStoreNoiMarginPct - expM;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "STOR_SS_NOI_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Same-Store NOI Margin % Proof`,
          detail: ok
            ? `Same-Store NOI Margin ${fmtNum(sameStoreNoiMarginPct, 1)}% matches Same-Store NOI ÷ Revenue (${fmtNum(expM, 1)}%).`
            : `Reported Same-Store NOI Margin ${fmtNum(sameStoreNoiMarginPct, 1)}% differs from implied ${fmtNum(expM, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expM,
          actualValue: sameStoreNoiMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SS_NOI", "SS_REV", "SS_NOI_MARGIN_PCT"),
        });
      }
      if (sameStoreOpEx !== undefined && sameStoreRevenue && sameStoreRevenue > 0 && sameStoreExpenseRatioPct !== undefined) {
        const expEr = (Math.abs(sameStoreOpEx) / sameStoreRevenue) * 100;
        const diff = sameStoreExpenseRatioPct - expEr;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "STOR_SS_NOI_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Same-Store Expense Ratio % Proof`,
          detail: ok
            ? `Same-Store Expense Ratio ${fmtNum(sameStoreExpenseRatioPct, 1)}% matches Same-Store OpEx ÷ Revenue (${fmtNum(expEr, 1)}%).`
            : `Reported Same-Store Expense Ratio ${fmtNum(sameStoreExpenseRatioPct, 1)}% differs from implied ${fmtNum(expEr, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEr,
          actualValue: sameStoreExpenseRatioPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SS_OPEX", "SS_REV", "SS_EXP_RATIO_PCT"),
        });
      }

      // 6. STOR_TOTAL_NOI_PROOF
      if (totalRevenue !== undefined && propertyOpEx !== undefined && totalNoi !== undefined) {
        const expNoi = totalRevenue - Math.abs(propertyOpEx);
        const diff = totalNoi - expNoi;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalNoi), Math.abs(expNoi)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_TOTAL_NOI_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Total Property NOI Cross-Foot`,
          detail: ok
            ? `Total NOI ${formatStorageMoney(totalNoi, ccy)} ties to Total Revenue − Property OpEx (${formatStorageMoney(expNoi, ccy)}).`
            : `Reported Total NOI ${formatStorageMoney(totalNoi, ccy)} differs from implied ${formatStorageMoney(expNoi, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expNoi,
          actualValue: totalNoi,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "PROP_OPEX", "TOTAL_NOI"),
        });
      }
      if (totalNoi !== undefined && totalRevenue && totalRevenue > 0 && totalNoiMarginPct !== undefined) {
        const expTm = (totalNoi / totalRevenue) * 100;
        const diff = totalNoiMarginPct - expTm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "STOR_TOTAL_NOI_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Total NOI Margin % Proof`,
          detail: ok
            ? `Total NOI Margin ${fmtNum(totalNoiMarginPct, 1)}% matches Total NOI ÷ Total Revenue (${fmtNum(expTm, 1)}%).`
            : `Reported Total NOI Margin ${fmtNum(totalNoiMarginPct, 1)}% differs from implied ${fmtNum(expTm, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expTm,
          actualValue: totalNoiMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("TOTAL_NOI", "TOTAL_REV", "TOTAL_NOI_MARGIN_PCT"),
        });
      }

      // 7. STOR_ECRI_RENT_SPREAD_PROOF
      if (streetRatePerSqFt !== undefined && inPlaceRentPerSqFt && inPlaceRentPerSqFt > 0 && streetRentSpreadPct !== undefined) {
        const expSp = ((streetRatePerSqFt - inPlaceRentPerSqFt) / inPlaceRentPerSqFt) * 100;
        const diff = streetRentSpreadPct - expSp;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "STOR_ECRI_RENT_SPREAD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Street vs In-Place Rent Spread % (ECRI) Proof`,
          detail: ok
            ? `Street-to-In-Place Spread ${fmtNum(streetRentSpreadPct, 1)}% matches (Street ${sym}${fmtNum(streetRatePerSqFt, 2)} − In-Place ${sym}${fmtNum(inPlaceRentPerSqFt, 2)}) ÷ In-Place (${fmtNum(expSp, 1)}%).`
            : `Reported Street Spread ${fmtNum(streetRentSpreadPct, 1)}% differs from implied ${fmtNum(expSp, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expSp,
          actualValue: streetRentSpreadPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("STREET_RATE", "IN_PLACE_RENT", "STREET_SPREAD_PCT"),
        });
      }

      // 8. STOR_FACILITY_ROLLFORWARD_PROOF
      if (begFacilities !== undefined && endFacilities !== undefined && (facilitiesAdded !== undefined || facilitiesDisposed !== undefined)) {
        const expEndF = begFacilities + (facilitiesAdded ?? 0) - Math.abs(facilitiesDisposed ?? 0);
        const diff = endFacilities - expEndF;
        const ok = Math.abs(diff) <= countTol(Math.max(endFacilities, expEndF));
        pushCheck({
          kind: "STOR_FACILITY_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Storage Facility Count Rollforward`,
          detail: ok
            ? `Beginning (${fmtNum(begFacilities, 0)}) + Added (${fmtNum(facilitiesAdded ?? 0, 0)}) − Disposed (${fmtNum(Math.abs(facilitiesDisposed ?? 0), 0)}) = Ending (${fmtNum(endFacilities, 0)}).`
            : `Implied Ending Facilities (${fmtNum(expEndF, 0)}) differs from reported (${fmtNum(endFacilities, 0)}) by ${fmtNum(diff, 1)}.`,
          expectedValue: expEndF,
          actualValue: endFacilities,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_FACILITIES", "FACILITIES_ADDED", "FACILITIES_DISPOSED", "END_FACILITIES"),
        });
      }

      // 10. STOR_NRSF_ROLLFORWARD_PROOF
      if (begNrsf !== undefined && endNrsf !== undefined && (nrsfAdded !== undefined || nrsfDisposed !== undefined)) {
        const expEndN = begNrsf + (nrsfAdded ?? 0) - Math.abs(nrsfDisposed ?? 0);
        const diff = endNrsf - expEndN;
        const ok = Math.abs(diff) <= countTol(Math.max(endNrsf, expEndN));
        pushCheck({
          kind: "STOR_NRSF_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Rentable SqFt (NRSF) Rollforward`,
          detail: ok
            ? `Beginning (${fmtNum(begNrsf / 1e6, 2)}M sf) + Added (${fmtNum((nrsfAdded ?? 0) / 1e6, 2)}M) − Disposed (${fmtNum(Math.abs(nrsfDisposed ?? 0) / 1e6, 2)}M) = Ending (${fmtNum(endNrsf / 1e6, 2)}M sf).`
            : `Implied Ending NRSF (${fmtNum(expEndN / 1e6, 2)}M sf) differs from reported (${fmtNum(endNrsf / 1e6, 2)}M sf, variance ${fmtNum(diff / 1e6, 2)}M sf).`,
          expectedValue: expEndN,
          actualValue: endNrsf,
          variance: diff,
          unit: "SQFT",
          refs: refsOf("BEG_NRSF", "NRSF_ADDED", "NRSF_DISPOSED", "END_NRSF"),
        });
      }

      // 12. STOR_CORE_FFO_PROOF (RT100-06: subtract signed gainsOnReSales so losses add back!)
      if (netIncome !== undefined && realEstateDa !== undefined && coreFfo !== undefined) {
        const expFfo = netIncome + Math.abs(realEstateDa) - (gainsOnReSales ?? 0) + (ffoAdjustments ?? 0);
        const diff = coreFfo - expFfo;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(coreFfo), Math.abs(expFfo)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_CORE_FFO_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: NAREIT / Core FFO Bridge`,
          detail: ok
            ? `Core FFO ${formatStorageMoney(coreFfo, ccy)} ties to Net Income + Real Estate D&A − Gains + Adj (${formatStorageMoney(expFfo, ccy)}).`
            : `Reported Core FFO ${formatStorageMoney(coreFfo, ccy)} differs from bridge ${formatStorageMoney(expFfo, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expFfo,
          actualValue: coreFfo,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("NET_INCOME", "RE_DA", "GAINS_RE_SALES", "FFO_ADJ", "CORE_FFO"),
        });
      }
      if (coreFfo !== undefined && dilutedShares && dilutedShares > 0 && coreFfoPerShare !== undefined) {
        const expPs = coreFfo / dilutedShares;
        const diff = coreFfoPerShare - expPs;
        const ok = Math.abs(diff) <= perUnitTol(Math.max(Math.abs(coreFfoPerShare), Math.abs(expPs)));
        pushCheck({
          kind: "STOR_CORE_FFO_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Core FFO per Diluted Share Proof`,
          detail: ok
            ? `Core FFO/Share ${sym}${fmtNum(coreFfoPerShare, 2)} ties to Core FFO ÷ Diluted Shares (${sym}${fmtNum(expPs, 2)}).`
            : `Reported Core FFO/Share ${sym}${fmtNum(coreFfoPerShare, 2)} differs from implied ${sym}${fmtNum(expPs, 2)} (variance ${sym}${fmtNum(diff, 2)}).`,
          expectedValue: expPs,
          actualValue: coreFfoPerShare,
          variance: diff,
          unit: "PER_UNIT",
          refs: refsOf("CORE_FFO", "DILUTED_SHARES", "CORE_FFO_PS"),
        });
      }

      // 13. STOR_AFFO_PROOF
      if (coreFfo !== undefined && recurringCapex !== undefined && affo !== undefined) {
        const expAffo = coreFfo - Math.abs(recurringCapex) + (affoAdjustments ?? 0);
        const diff = affo - expAffo;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(affo), Math.abs(expAffo)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_AFFO_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: AFFO / FAD Bridge (Core FFO − Recurring CapEx + Adj)`,
          detail: ok
            ? `AFFO ${formatStorageMoney(affo, ccy)} ties to Core FFO − Recurring CapEx${affoAdjustments ? " + Adj" : ""} (${formatStorageMoney(expAffo, ccy)}).`
            : `Reported AFFO ${formatStorageMoney(affo, ccy)} differs from bridge ${formatStorageMoney(expAffo, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expAffo,
          actualValue: affo,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CORE_FFO", "RECURRING_CAPEX", "AFFO_ADJ", "AFFO"),
        });
      }
      if (affo !== undefined && dilutedShares && dilutedShares > 0 && affoPerShare !== undefined) {
        const expAps = affo / dilutedShares;
        const diff = affoPerShare - expAps;
        const ok = Math.abs(diff) <= perUnitTol(Math.max(Math.abs(affoPerShare), Math.abs(expAps)));
        pushCheck({
          kind: "STOR_AFFO_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: AFFO per Diluted Share Proof`,
          detail: ok
            ? `AFFO/Share ${sym}${fmtNum(affoPerShare, 2)} ties to AFFO ÷ Diluted Shares (${sym}${fmtNum(expAps, 2)}).`
            : `Reported AFFO/Share ${sym}${fmtNum(affoPerShare, 2)} differs from implied ${sym}${fmtNum(expAps, 2)} (variance ${sym}${fmtNum(diff, 2)}).`,
          expectedValue: expAps,
          actualValue: affoPerShare,
          variance: diff,
          unit: "PER_UNIT",
          refs: refsOf("AFFO", "DILUTED_SHARES", "AFFO_PS"),
        });
      }

      // 14. STOR_PAYOUT_PROOF
      if (expPayout !== undefined && affoPayoutPct !== undefined) {
        const diff = affoPayoutPct - expPayout;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "STOR_PAYOUT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: AFFO Dividend Payout Ratio % Proof`,
          detail: ok
            ? `AFFO Payout Ratio ${fmtNum(affoPayoutPct, 1)}% ties to Dividends ÷ AFFO (${fmtNum(expPayout, 1)}%).`
            : `Reported AFFO Payout Ratio ${fmtNum(affoPayoutPct, 1)}% differs from implied ${fmtNum(expPayout, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expPayout,
          actualValue: affoPayoutPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("DIVIDENDS_PS", "AFFO_PS", "TOTAL_DIVIDENDS", "AFFO", "AFFO_PAYOUT_PCT"),
        });
      }

      // 15. STOR_IMPLIED_NAV_PROOF: GAV = Annualized NOI / Cap Rate; NAV = GAV + Cash/Other - Debt - Preferred; NAV/Share (RT100-02 & RT100-10!)
      const navNoiBase = totalNoi ?? sameStoreNoi;
      if (pb.ann > 0 && navNoiBase !== undefined && capRatePct && capRatePct > 0 && capRatePct <= 100 && impliedGav !== undefined) {
        const expGav = (navNoiBase * pb.ann) / (capRatePct / 100);
        const diff = impliedGav - expGav;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(impliedGav), Math.abs(expGav)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_IMPLIED_NAV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Implied Gross Asset Value (GAV = Annualized NOI ÷ Cap Rate)`,
          detail: ok
            ? `Implied GAV ${formatStorageMoney(impliedGav, ccy)} ties to Annualized NOI ÷ ${fmtNum(capRatePct, 2)}% Cap Rate (${formatStorageMoney(expGav, ccy)}).`
            : `Reported Implied GAV ${formatStorageMoney(impliedGav, ccy)} differs from implied ${formatStorageMoney(expGav, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expGav,
          actualValue: impliedGav,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_NOI", "SS_NOI", "CAP_RATE_PCT", "IMPLIED_GAV"),
        });
      }
      if (impliedGav !== undefined && totalDebt !== undefined && impliedNav !== undefined) {
        const cashOrOther =
          otherAssets !== undefined
            ? otherAssetsIncludesCash
              ? otherAssets
              : otherAssets + (cashAndEquivalents ?? 0)
            : (cashAndEquivalents ?? 0);
        const expNav = impliedGav + cashOrOther - totalDebt - (preferredEquity ?? 0);
        const diff = impliedNav - expNav;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(impliedNav), Math.abs(expNav)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_IMPLIED_NAV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Implied Net Asset Value (NAV) Bridge`,
          detail: ok
            ? `Implied NAV ${formatStorageMoney(impliedNav, ccy)} ties to GAV + Cash/Other − Total Debt${preferredEquity ? " − Preferred" : ""} (${formatStorageMoney(expNav, ccy)}).`
            : `Reported Implied NAV ${formatStorageMoney(impliedNav, ccy)} differs from bridge ${formatStorageMoney(expNav, ccy)} (variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expNav,
          actualValue: impliedNav,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("IMPLIED_GAV", "CASH", "OTHER_ASSETS", "TOTAL_DEBT", "PREFERRED_EQUITY", "IMPLIED_NAV"),
        });
      }
      if (impliedNav !== undefined && dilutedShares && dilutedShares > 0 && impliedNavPerShare !== undefined) {
        const expNps = impliedNav / dilutedShares;
        const diff = impliedNavPerShare - expNps;
        const ok = Math.abs(diff) <= perUnitTol(Math.max(Math.abs(impliedNavPerShare), Math.abs(expNps)));
        pushCheck({
          kind: "STOR_IMPLIED_NAV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Implied NAV per Diluted Share Proof`,
          detail: ok
            ? `Implied NAV/Share ${sym}${fmtNum(impliedNavPerShare, 2)} ties to Implied NAV ÷ Diluted Shares (${sym}${fmtNum(expNps, 2)}).`
            : `Reported Implied NAV/Share ${sym}${fmtNum(impliedNavPerShare, 2)} differs from implied ${sym}${fmtNum(expNps, 2)} (variance ${sym}${fmtNum(diff, 2)}).`,
          expectedValue: expNps,
          actualValue: impliedNavPerShare,
          variance: diff,
          unit: "PER_UNIT",
          refs: refsOf("IMPLIED_NAV", "DILUTED_SHARES", "IMPLIED_NAV_PS"),
        });
      }

      // 16A. STOR_NET_DEBT_PROOF
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "STOR_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot`,
          detail: ok
            ? `Net Debt ${formatStorageMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatStorageMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatStorageMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatStorageMoney(expNd, ccy)}, variance ${formatStorageMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }

      // 16B. STOR_LEVERAGE_PROOF (Net Debt / EBITDAre & Fixed Charge Coverage)
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndEquivalents !== undefined ? totalDebt - cashAndEquivalents : undefined);
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitdare && adjEbitdare > 0 && netDebtToEbitdare !== undefined) {
        const expLev = effNetDebt / (adjEbitdare * pb.ann);
        const diff = netDebtToEbitdare - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "STOR_LEVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt / Adjusted EBITDAre Proof`,
          detail: ok
            ? `Net Leverage ${fmtNum(netDebtToEbitdare, 2)}× ties to Net Debt ÷ Annualized Adj. EBITDAre (${fmtNum(expLev, 2)}×).`
            : `Reported Net Leverage ${fmtNum(netDebtToEbitdare, 2)}× differs from implied ${fmtNum(expLev, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expLev,
          actualValue: netDebtToEbitdare,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "CASH", "ADJ_EBITDARE", "NET_DEBT_EBITDARE"),
        });
      }
      if (adjEbitdare !== undefined && fixedCharges && fixedCharges > 0 && fixedChargeCoverage !== undefined) {
        const expFcc = adjEbitdare / Math.abs(fixedCharges);
        const diff = fixedChargeCoverage - expFcc;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "STOR_LEVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Fixed Charge Coverage Ratio Proof`,
          detail: ok
            ? `Fixed Charge Coverage ${fmtNum(fixedChargeCoverage, 2)}× ties to Adj. EBITDAre ÷ Fixed Charges (${fmtNum(expFcc, 2)}×).`
            : `Reported Fixed Charge Coverage ${fmtNum(fixedChargeCoverage, 2)}× differs from implied ${fmtNum(expFcc, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expFcc,
          actualValue: fixedChargeCoverage,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("ADJ_EBITDARE", "FIXED_CHARGES", "FIXED_CHARGE_COV"),
        });
      }

      // ── 5 Peer-Tiered AMBER Watches ──
      const effOcc = tbl.subsector === "COLD_STORAGE_REIT" ? (palletOccupancyPct ?? expPalletOcc ?? physicalOccupancyPct ?? expPhysOcc) : (physicalOccupancyPct ?? expPhysOcc ?? economicOccupancyPct ?? expEconOcc);
      const occFloor = tbl.subsector === "COLD_STORAGE_REIT" ? 75 : 85;
      if (effOcc !== undefined && effOcc < occFloor) {
        pushCheck({
          kind: "STOR_WATCH_OCCUPANCY",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Low Portfolio Occupancy Watch (${fmtNum(effOcc, 1)}% < ${occFloor}%)`,
          detail: `Occupancy of ${fmtNum(effOcc, 1)}% sits below the ${occFloor}% peer threshold for ${formatStorageSubsectorLabel(tbl.subsector)} — monitor move-in promotions and street-rate pressure.`,
          expectedValue: occFloor,
          actualValue: effOcc,
          variance: effOcc - occFloor,
          unit: "PCT",
          refs: refsOf("PHYS_OCC_PCT", "ECON_OCC_PCT", "PALLET_OCC_PCT"),
        });
      }

      const effSsNoiMargin = sameStoreNoiMarginPct ?? expSsNoiMargin ?? totalNoiMarginPct ?? expTotNoiMargin;
      const noiFloor = tbl.subsector === "COLD_STORAGE_REIT" ? 30 : tbl.subsector === "SPECIALTY_INFRA_REIT" ? 45 : 68;
      if (effSsNoiMargin !== undefined && effSsNoiMargin < noiFloor) {
        pushCheck({
          kind: "STOR_WATCH_SS_NOI_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Compressed Same-Store NOI Margin Watch (${fmtNum(effSsNoiMargin, 1)}% < ${noiFloor}%)`,
          detail: `Same-Store NOI Margin of ${fmtNum(effSsNoiMargin, 1)}% trails the ${noiFloor}% institutional benchmark for ${formatStorageSubsectorLabel(tbl.subsector)} — review property tax, payroll & utility inflation.`,
          expectedValue: noiFloor,
          actualValue: effSsNoiMargin,
          variance: effSsNoiMargin - noiFloor,
          unit: "PCT",
          refs: refsOf("SS_NOI_MARGIN_PCT", "SS_NOI", "SS_REV", "TOTAL_NOI_MARGIN_PCT"),
        });
      }

      const effStreetSpread = streetRentSpreadPct ?? expStreetSpread;
      if (effStreetSpread !== undefined && effStreetSpread < -15) {
        pushCheck({
          kind: "STOR_WATCH_STREET_SPREAD",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Severe Street-Rate Roll-Down Watch (${fmtNum(effStreetSpread, 1)}% < -15%)`,
          detail: `Street Rate sits ${fmtNum(Math.abs(effStreetSpread), 1)}% below In-Place Rent — steep move-in roll-down heightens reliance on aggressive ECRI rate hikes to sustain Same-Store Revenue.`,
          expectedValue: -15,
          actualValue: effStreetSpread,
          variance: effStreetSpread - -15,
          unit: "PCT",
          refs: refsOf("STREET_SPREAD_PCT", "STREET_RATE", "IN_PLACE_RENT"),
        });
      }

      const effPayout = affoPayoutPct ?? expPayout;
      if (affo !== undefined && affo <= 0) {
        pushCheck({
          kind: "STOR_WATCH_AFFO_PAYOUT",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Negative/Zero AFFO Dividend Coverage Watch`,
          detail: `AFFO (${formatStorageMoney(affo, ccy)} <= 0) indicates REIT distributions are not covered by recurring cash flow.`,
          expectedValue: 0,
          actualValue: affo,
          variance: affo,
          unit: "MONEY",
          refs: refsOf("AFFO", "CORE_FFO", "RECURRING_CAPEX"),
        });
      } else if (effPayout !== undefined && effPayout > 90) {
        pushCheck({
          kind: "STOR_WATCH_AFFO_PAYOUT",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated AFFO Payout Ratio Watch (${fmtNum(effPayout, 1)}% > 90%)`,
          detail: `AFFO Payout Ratio of ${fmtNum(effPayout, 1)}% exceeds the 90% REIT dividend safety guardrail — limited retained cash flow for debt paydown or development.`,
          expectedValue: 90,
          actualValue: effPayout,
          variance: effPayout - 90,
          unit: "PCT",
          refs: refsOf("AFFO_PAYOUT_PCT", "DIVIDENDS_PS", "AFFO_PS", "TOTAL_DIVIDENDS", "AFFO"),
        });
      }

      const effLev = netDebtToEbitdare ?? (pb.ann > 0 && effNetDebt !== undefined && adjEbitdare && adjEbitdare > 0 ? effNetDebt / (adjEbitdare * pb.ann) : undefined);
      const levCap = tbl.subsector === "SELF_STORAGE_REIT" ? 5.5 : 6.5;
      if (adjEbitdare !== undefined && adjEbitdare <= 0 && effNetDebt !== undefined && effNetDebt > 0) {
        pushCheck({
          kind: "STOR_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Distressed REIT Leverage Watch (Non-Positive EBITDAre)`,
          detail: `Net Debt (${formatStorageMoney(effNetDebt, ccy)}) against non-positive Adj. EBITDAre (${formatStorageMoney(adjEbitdare, ccy)}) flags acute debt-service stress.`,
          expectedValue: 0,
          actualValue: adjEbitdare,
          variance: adjEbitdare,
          unit: "MONEY",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "ADJ_EBITDARE", "NET_DEBT_EBITDARE"),
        });
      } else if (effLev !== undefined && effLev > levCap) {
        pushCheck({
          kind: "STOR_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Debt / EBITDAre Watch (${fmtNum(effLev, 2)}× > ${fmtNum(levCap, 1)}×)`,
          detail: `Net Debt / Adj. EBITDAre of ${fmtNum(effLev, 2)}× exceeds the ${fmtNum(levCap, 1)}× investment-grade guardrail for ${formatStorageSubsectorLabel(tbl.subsector)}.`,
          expectedValue: levCap,
          actualValue: effLev,
          variance: effLev - levCap,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDARE", "NET_DEBT", "TOTAL_DEBT", "ADJ_EBITDARE"),
        });
      }

      const sched: StorageReitPeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        areaUnit,
        otherAssetsIncludesCash,
        rentalRevenue,
        ancillaryServicesRevenue,
        mgmtFeeRevenue,
        totalRevenue,
        netRentableSqFt,
        occupiedSqFt,
        physicalOccupancyPct: physicalOccupancyPct ?? expPhysOcc,
        economicOccupancyPct: economicOccupancyPct ?? expEconOcc,
        discountSpreadPct: discountSpreadPct ?? expDiscSpread,
        realizedRentPerOccSqFt,
        revPaf,
        streetRatePerSqFt,
        inPlaceRentPerSqFt,
        streetRentSpreadPct: effStreetSpread,
        totalPalletPositions,
        occupiedPallets,
        palletOccupancyPct: palletOccupancyPct ?? expPalletOcc,
        revPerOccupiedPallet,
        throughputTons,
        handlingRevPerTon,
        warehouseServicesRevenue,
        sameStoreRevenue,
        sameStoreOpEx,
        sameStoreNoi,
        sameStoreNoiMarginPct: sameStoreNoiMarginPct ?? expSsNoiMargin,
        sameStoreExpenseRatioPct: sameStoreExpenseRatioPct ?? expSsExpRatio,
        propertyOpEx,
        totalNoi,
        totalNoiMarginPct: totalNoiMarginPct ?? expTotNoiMargin,
        begFacilities,
        facilitiesAdded,
        facilitiesDisposed,
        endFacilities,
        begNrsf,
        nrsfAdded,
        nrsfDisposed,
        endNrsf,
        netIncome,
        realEstateDa,
        gainsOnReSales,
        ffoAdjustments,
        coreFfo,
        coreFfoPerShare,
        recurringCapex,
        affoAdjustments,
        affo,
        affoPerShare,
        dilutedShares,
        totalDividends,
        dividendsPerShare,
        affoPayoutPct: effPayout,
        marketCapRatePct: capRatePct,
        impliedGav,
        otherAssets,
        preferredEquity,
        impliedNav,
        impliedNavPerShare,
        adjEbitdare,
        fixedCharges,
        fixedChargeCoverage,
        totalDebt,
        cashAndEquivalents,
        netDebt: effNetDebt,
        netDebtToEbitdare: effLev,
      };
      schedule.push(sched);
      periodSchedulesForTable.push({
        ann: pb.ann,
        seq: pb.seq,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        sched,
        begFacRef: f.get("BEG_FACILITIES")?.ref,
        endFacRef: f.get("END_FACILITIES")?.ref,
        begNrsfRef: f.get("BEG_NRSF")?.ref,
        endNrsfRef: f.get("END_NRSF")?.ref,
      });
    }

    // 9 & 11: Strict consecutive series-grouped Carryforwards (FY/Q/H only)
    for (const sk of ["FY", "Q", "H"] as const) {
      const group = periodSchedulesForTable.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        if (prev.sched.endFacilities !== undefined && curr.sched.begFacilities !== undefined) {
          const diff = curr.sched.begFacilities - prev.sched.endFacilities;
          const ok = Math.abs(diff) <= countTol(Math.max(curr.sched.begFacilities, prev.sched.endFacilities));
          pushCheck({
            kind: "STOR_FACILITY_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Facility Count Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Facilities (${fmtNum(curr.sched.begFacilities, 0)}) matches ${prev.sched.period} Ending Facilities (${fmtNum(prev.sched.endFacilities, 0)}).`
              : `${curr.sched.period} Beginning Facilities (${fmtNum(curr.sched.begFacilities, 0)}) breaks from ${prev.sched.period} Ending Facilities (${fmtNum(prev.sched.endFacilities, 0)}, variance ${fmtNum(diff, 1)}).`,
            expectedValue: prev.sched.endFacilities,
            actualValue: curr.sched.begFacilities,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endFacRef, curr.begFacRef].filter((r): r is StorageReitAuditRef => Boolean(r)),
          });
        }
        if (prev.sched.endNrsf !== undefined && curr.sched.begNrsf !== undefined) {
          const diff = curr.sched.begNrsf - prev.sched.endNrsf;
          const ok = Math.abs(diff) <= countTol(Math.max(curr.sched.begNrsf, prev.sched.endNrsf));
          pushCheck({
            kind: "STOR_NRSF_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: NRSF Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning NRSF (${fmtNum(curr.sched.begNrsf / 1e6, 2)}M sf) matches ${prev.sched.period} Ending NRSF (${fmtNum(prev.sched.endNrsf / 1e6, 2)}M sf).`
              : `${curr.sched.period} Beginning NRSF (${fmtNum(curr.sched.begNrsf / 1e6, 2)}M sf) breaks from ${prev.sched.period} Ending NRSF (${fmtNum(prev.sched.endNrsf / 1e6, 2)}M sf, variance ${fmtNum(diff / 1e6, 2)}M sf).`,
            expectedValue: prev.sched.endNrsf,
            actualValue: curr.sched.begNrsf,
            variance: diff,
            unit: "SQFT",
            refs: [prev.endNrsfRef, curr.begNrsfRef].filter((r): r is StorageReitAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: StorageReitAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT100-12: Select globally latest period by `seq` across sheets (never let an older FY2024 Sheet 2 override FY2025 Sheet 1!)
  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  const primarySub = latestEntry?.subsector ?? tables[0]!.subsector;
  const primaryCcy = latestEntry?.currency ?? tables[0]!.currency;
  const primaryAreaUnit: "sf" | "sqm" = latestEntry?.areaUnit ?? "sf";
  const latestVal = <K extends keyof StorageReitPeriodSchedule>(k: K, sameCcyOnly = false): StorageReitPeriodSchedule[K] | undefined => {
    for (let i = globalSorted.length - 1; i >= 0; i--) {
      const s = globalSorted[i]!;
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
      areaUnit: primaryAreaUnit,
      subsector: primarySub,
      subsectorLabel: formatStorageSubsectorLabel(primarySub),
      latestTotalRevenue: latestVal("totalRevenue", true),
      latestPhysicalOccupancyPct: latestVal("physicalOccupancyPct"),
      latestEconomicOccupancyPct: latestVal("economicOccupancyPct"),
      latestRevPaf: latestVal("revPaf", true),
      latestSameStoreNoiMarginPct: latestVal("sameStoreNoiMarginPct"),
      latestStreetRentSpreadPct: latestVal("streetRentSpreadPct"),
      latestCoreFfoPerShare: latestVal("coreFfoPerShare", true),
      latestAffoPerShare: latestVal("affoPerShare", true),
      latestAffoPayoutPct: latestVal("affoPayoutPct"),
      latestImpliedNavPerShare: latestVal("impliedNavPerShare", true),
      latestNetDebtToEbitdare: latestVal("netDebtToEbitdare"),
      latestEndFacilities: latestVal("endFacilities"),
    },
    schedule,
    checks,
    warnings,
  };
}

export function renderSelfStorageColdStorageAuditMarkdown(report: StorageReitAuditReport): string {
  const ccy = report.metrics.currency;
  const sym = formatStorageCurrencySymbol(ccy);
  const lines: string[] = [
    `# Crossfoot Self-Storage, Cold-Storage & Specialty Infrastructure REITs Audit Memo`,
    ``,
    `- **Source:** \`${report.sourceName}\``,
    `- **Subsector:** ${report.metrics.subsectorLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail across ${report.metrics.periodCount} periods)`,
    ``,
    `## Key Headline Metrics`,
  ];
  if (report.metrics.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatStorageMoney(report.metrics.latestTotalRevenue, ccy)}`);
  if (report.metrics.latestPhysicalOccupancyPct !== undefined) lines.push(`- **Physical Occupancy:** ${report.metrics.latestPhysicalOccupancyPct.toFixed(1)}%${report.metrics.latestEconomicOccupancyPct !== undefined ? ` (Economic ${report.metrics.latestEconomicOccupancyPct.toFixed(1)}%)` : ""}`);
  if (report.metrics.latestRevPaf !== undefined) lines.push(`- **RevPAF:** ${sym}${report.metrics.latestRevPaf.toFixed(2)}/${report.metrics.areaUnit ?? "sf"}`);
  if (report.metrics.latestSameStoreNoiMarginPct !== undefined) lines.push(`- **Same-Store NOI Margin:** ${report.metrics.latestSameStoreNoiMarginPct.toFixed(1)}%`);
  if (report.metrics.latestCoreFfoPerShare !== undefined) lines.push(`- **Core FFO / Share:** ${sym}${report.metrics.latestCoreFfoPerShare.toFixed(2)}${report.metrics.latestAffoPerShare !== undefined ? ` · AFFO/Sh ${sym}${report.metrics.latestAffoPerShare.toFixed(2)}` : ""}`);
  if (report.metrics.latestAffoPayoutPct !== undefined) lines.push(`- **AFFO Payout Ratio:** ${report.metrics.latestAffoPayoutPct.toFixed(1)}%`);
  if (report.metrics.latestImpliedNavPerShare !== undefined) lines.push(`- **Implied NAV / Share:** ${sym}${report.metrics.latestImpliedNavPerShare.toFixed(2)}`);
  if (report.metrics.latestNetDebtToEbitdare !== undefined) lines.push(`- **Net Debt / Adj. EBITDAre:** ${report.metrics.latestNetDebtToEbitdare.toFixed(2)}×`);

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

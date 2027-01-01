/**
 * Crossfoot v19.2.0 — 67th Enterprise Super-Engine (2,020 Canonical Functions!!):
 * Institutional Battery-Energy-Storage-System (BESS), Grid-Scale Arbitrage & Tolling-Agreement Project-Finance Engine
 *
 * Audits standalone & hybrid grid-scale LFP/BESS project financings (ERCOT, CAISO, PJM, UK National Grid, NEM, EU) across:
 *   - Physical Energy Capacity Bridge: Energy Capacity (MWh) = Power Capacity (MW) × Storage Duration (Hours) (BESS-01A)
 *   - Installed CapEx & Funding Stack Bridge: CapEx = ($/kWh) × MWh × 1,000 AND/OR Total Funding Sources = Total BESS CapEx (BESS-01B / BESS-01C)
 *   - Revenue Stack & Tolling Floor: Total Revenue = Tolling/Capacity + Energy Arbitrage + Ancillary Services (BESS-02A); Contracted Tolling Share >= 50% / < 30% FAIL (BESS-02)
 *   - Technical Performance & Warranty Bounds: Round-Trip Efficiency (RTE >= 84% / < 78% FAIL · BESS-03) & Annual Cell Degradation (<= 2.50%/yr / > 4.00%/yr FAIL · BESS-03B)
 *   - Battery Augmentation Reserve Coverage: Funded Reserve >= 100% of Lifecycle Augmentation CapEx / < 75% FAIL (BESS-04)
 *   - Contracted / P90 Project-Debt DSCR: BESS CFADS / Annual Debt Service (>= 1.35x / < 1.15x FAIL · BESS-05A / BESS-05)
 *   - Standalone §48E ITC Tax-Credit Stack: §48E ITC / Total BESS CapEx (>= 30% base / > 50% unverified adder WARN · BESS-06A / BESS-06)
 *   - Portfolio Site Schedule: Sum Site CapEx (BESS-07A), Sum Site MWh (BESS-07C), Single-ISO Concentration Cap (<= 40% / > 60% FAIL · BESS-07B), Total Portfolio Share <= 100% (BESS-07D)
 *   - Formula Integrity & Physical Bounds Gates (BESS-ERR, BESS-NEG)
 */

import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface BessStorageAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Minimum Contracted Tolling / Capacity Revenue Share (%). Default 50.0% (Hard Merchant Breach < 30.0%). */
  minTollingSharePct?: number;
  /** Minimum Round-Trip Efficiency (RTE %). Default 84.0% (Hard Technical Breach < 78.0%). */
  minRtePct?: number;
  /** Maximum Annual Cell Degradation (%/yr). Default 2.5% (Hard Warranty Breach > 4.0%). */
  maxDegradationPct?: number;
  /** Minimum Contracted / P90 BESS Project DSCR (x). Default 1.35x (Hard Covenant Breach < 1.15x). */
  minBessDscrX?: number;
  /** Maximum Single-ISO / Grid-Market Share (%). Default 40.0% (Hard Concentration Breach > 60.0%). */
  maxIsoSharePct?: number;
  currency?: string;
}

export type BessStorageCheckKind =
  | "BESS_CAPACITY_CAPEX"
  | "BESS_REVENUE_TOLLING"
  | "BESS_TECH_AUGMENTATION"
  | "BESS_DSCR_ITC"
  | "BESS_SITE_SCHEDULE"
  | "BESS_FORMULA_INTEGRITY";

export interface BessStorageCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface BessStorageCheck {
  id: string;
  kind: BessStorageCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULTIPLE" | "MWH" | "COUNT";
  detail: string;
  refs: BessStorageCellRef[];
}

export interface BessSiteRow {
  siteName: string;
  isoMarket?: string;
  powerMw?: number;
  energyMwh?: number;
  capexAmount?: number;
  portfolioSharePct?: number;
  tableIdx?: number;
  ref?: BessStorageCellRef;
  capexRef?: BessStorageCellRef;
  mwhRef?: BessStorageCellRef;
  shareRef?: BessStorageCellRef;
}

export interface BessStorageMetrics {
  powerCapacityMw?: number;
  storageDurationHrs?: number;
  energyCapacityMwh?: number;
  installedCostPerKwh?: number;
  totalBessCapex?: number;
  totalFundingSources?: number;
  tollingRevenue?: number;
  arbitrageRevenue?: number;
  ancillaryRevenue?: number;
  totalAnnualRevenue?: number;
  contractedTollingPct?: number;
  roundTripEfficiencyPct?: number;
  annualDegradationPct?: number;
  augmentationReservePct?: number;
  bessCfads?: number;
  annualDebtService?: number;
  bessDscrX?: number;
  itc48eCredit?: number;
  itcSharePct?: number;
  siteCount: number;
  scheduleSumCapex?: number;
  scheduleSumMwh?: number;
  maxIsoSharePct?: number;
  bessScore: number;
  bessGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface BessStorageReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: BessStorageMetrics;
  sites: BessSiteRow[];
  checks: BessStorageCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: BessStorageCellRef;
  rawText: string;
}

const BESS_ANCHOR_PATTERNS: RegExp[] = [
  /\b(?:battery\s+energy\s+storage|\bbess\b|grid[\s-]+scale\s+(?:battery|storage)|megapack|utility[\s-]+scale\s+storage)\b/i,
  /\b(?:round[\s-]+trip\s+efficiency|\brte\b|cell\s+degradation|battery\s+augmentation|augmentation\s+reserve)\b/i,
  /\b(?:tolling\s+(?:agreement|revenue|share)|energy\s+arbitrage|ancillary\s+services|storage\s+duration)\b/i,
  /\b(?:section\s*48e|§\s*48e|48e\s+itc|standalone\s+storage\s+itc|installed\s+cost\s*\(?[$€£]?\s*\/\s*kwh\)?)\b/i,
  /\b(?:energy\s+capacity\s*\(?mwh\)?|storage\s+capacity\s*\(?mwh\)?|bess\s+(?:capex|cfads|dscr))\b/i,
];

const BESS_PRIMARY_ANCHOR_RE =
  /\b(?:battery\s+energy\s+storage|\bbess\b|grid[\s-]+scale\s+(?:battery|storage)|megapack|round[\s-]+trip\s+efficiency|battery\s+augmentation|augmentation\s+reserve|§?\s*48e\s+itc|standalone\s+storage\s+itc|storage\s+duration)\b/i;

const NON_BESS_EXCLUSION_PATTERNS: RegExp[] = [
  /\b(?:semiconductor\s+fab|wafer\s+fab|chips\s+direct\s+grant|euv\s+(?:lithography|tool)|wafer\s+starts?\s+per\s+month|\bwspm\b)\b/i,
  /\b(?:cover[\s-]*2\s+stress\s+loss|skin[\s-]+in[\s-]+the[\s-]+game|mutualized\s+default\s+fund|qualifying\s+liquid\s+resources)\b/i,
  /\b(?:continuation\s+vehicle|gp\s+carry\s+rollover|nav[\s-]+loan\s+facility)\b/i,
  /\b(?:nuclear\s+ppa|hyperscale\s+lease[\s-]+abs|power\s+usage\s+effectiveness)\b/i,
  /\b(?:broadcast(?:ing)?\s+rights|player\s+payroll|stadium\s+bond)\b/i,
  /\b(?:life\s+settlement|mortality\s+bond|longevity\s+swap)\b/i,
  /\b(?:music\s+catalog|net\s+publisher'?s?\s+share)\b/i,
  /\b(?:collateralized\s+loan\s+obligation|clo\s+tranche|overcollateralization\s+test)\b/i,
];

function colToLetter(col: number): string {
  let s = "";
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function parseCellRawString(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (v === null || v === undefined) return "";
  return String(v).trim();
}

function isExcelPctFmt(cell: XlsxCellModel | undefined): boolean {
  const fmt = cell?.numFmt ?? "";
  if (!fmt) return false;
  return fmt.replace(/"[^"]*"/g, "").replace(/\\./g, "").includes("%");
}

function detectCurrency(text: string, fallback = "USD"): string {
  // RT179-04: Match USD / US$ first and anchor prefix-currency symbols so US$ != SGD and CA$ != AUD!
  if (/\bUSD\b|(?<![A-Z])US\$/i.test(text)) return "USD";
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bCAD\b|(?<![A-Z])C(?:A)?\$/i.test(text)) return "CAD";
  if (/\bAUD\b|(?<![A-Z])A(?:U)?\$/i.test(text)) return "AUD";
  if (/\bNZD\b|(?<![A-Z])NZ\$/i.test(text)) return "NZD";
  if (/\bHKD\b|(?<![A-Z])HK\$/i.test(text)) return "HKD";
  if (/\bKRW\b|₩/i.test(text)) return "KRW";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSGD\b|(?<![A-Z])S(?:G)?\$/i.test(text)) return "SGD";
  if (/\bINR\b|₹/i.test(text)) return "INR";
  if (/\b(?:CNY|RMB)\b/i.test(text)) return "CNY";
  return fallback;
}

function ccySymbol(ccy: string): string {
  switch (ccy) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "KRW": return "₩";
    case "CHF": return "CHF ";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "INR": return "₹";
    default: return `${ccy} `;
  }
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  const neg = v < 0;
  const a = Math.abs(v);
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  const body =
    a >= 1e12 ? `${(a / 1e12).toFixed(2)}T`
      : a >= 1e9 ? `${(a / 1e9).toFixed(2)}B`
        : a >= 1e6 ? `${(a / 1e6).toFixed(2)}M`
          : a >= 1e3 ? `${(a / 1e3).toFixed(2)}K`
            : isZeroDec ? Math.round(a).toLocaleString("en-US") : a.toFixed(2);
  return `${neg ? "-" : ""}${sym}${body}`;
}

const fmtPct = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
const fmtMult = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
const fmtMwh = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toLocaleString("en-US", { maximumFractionDigits: 1 })} MWh` : "—");

interface ParsedNumMeta {
  value: number;
  inlineSuffixScaled: boolean;
  isBps: boolean;
}

function getNumericCellMeta(cell: XlsxCellModel | undefined): ParsedNumMeta | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, inlineSuffixScaled: false, isBps: false };
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || /^#/.test(s)) return null;
    const stripped = s.replace(/\s*(?:x|mwh|mw|hrs?|hours?|\/\s*kwh|\/\s*yr|\/\s*year)$/i, "").trim();
    const p = parseFinancialNumber(stripped, { locale: "US", allowYearLikeNumber: true });
    if (p) {
      const raw = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(raw)) {
        return { value: raw, inlineSuffixScaled: p.scaleMultiplier > 1n, isBps: p.isBps };
      }
    }
  }
  return null;
}

function detectLabelScale(label: string): number | undefined {
  const b = detectScaleBanner(label);
  if (b !== undefined && b > 1n) return Number(b);
  if (/\(\s*(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|sgd|jpy|krw|inr)?\s*(?:b|bn|billions?)\s*\)/i.test(label)) return 1_000_000_000;
  if (/\(\s*(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|sgd|jpy|krw|inr)?\s*(?:m|mm|mn|millions?)\s*\)/i.test(label)) return 1_000_000;
  if (/\(\s*(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|sgd|jpy|krw|inr)?\s*(?:k|thousands?|000s?)\s*\)/i.test(label)) return 1_000;
  // RT179-06: Recognize bare literal-currency overrides like "($)", "(€)", "(£)", "(USD)" under $M banners (never matching $/kWh)!
  if (/\(\s*(?:(?:in\s+)?(?:actual\s+)?(?:dollars?|usd|eur|gbp|chf|cad|aud|jpy|exact)|(?:us|c|a|s|hk|nz)?[$€£¥₹₩])\s*\)/i.test(label)) return 1;
  if (/(?:^|[\s—–\-:,])(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*(?:bn|b)(?:\b|$)/i.test(label) && !/[0-9/]\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*(?:bn|b)\b/i.test(label)) return 1_000_000_000;
  if (/(?:^|[\s—–\-:,])(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*(?:mm|mn|m)(?:\b|$)/i.test(label) && !/[0-9/]\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*(?:mm|mn|m)\b/i.test(label)) return 1_000_000;
  if (/(?:^|[\s—–\-:,])(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*k(?:\b|$)/i.test(label) && !/[0-9/]\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud)\s*k\b/i.test(label)) return 1_000;
  return undefined;
}

function detectSheetScale(sheet: XlsxSheetModel): number | undefined {
  const nameSc = detectLabelScale(sheet.name);
  if (nameSc !== undefined) return nameSc;
  for (let r = 1; r <= Math.min(5, sheet.rowCount); r++) {
    for (let c = 1; c <= Math.min(8, sheet.colCount); c++) {
      const txt = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (!txt) continue;
      // RT179-01: Never drop an explicit monetary scale banner ("500 MW / 2,000 MWh BESS ($ in millions)")!
      // Only skip non-banner metric rows (e.g. Installed Cost ($/kWh) or data-row fields on r > 1).
      if (/\/\s*kwh\b|\bper\s+kwh\b/i.test(txt)) continue;
      const sc = detectLabelScale(txt);
      if (sc !== undefined && sc > 1) {
        if (r > 1 && c === 1 && matchBessField(txt)) continue;
        return sc;
      }
      if (c === 1 && matchBessField(txt) && r === 1) {
        if (sc !== undefined) return sc;
        continue;
      }
      if (sc !== undefined && !(r > 1 && c === 1 && matchBessField(txt))) return sc;
    }
  }
  return undefined;
}

function convertPhysicalUnit(key: FieldKey, rawVal: number, label: string, rawCell: string): number {
  const ctx = `${label} ${rawCell}`;
  if (key === "energyCapacityMwh") {
    if (/\bgwh\b/i.test(ctx)) return rawVal * 1_000;
    if (/\bkwh\b/i.test(ctx) && !/\/\s*kwh\b|\bper\s+kwh\b/i.test(ctx)) return rawVal / 1_000;
  } else if (key === "powerCapacityMw") {
    if (/\bgw\b(?!h)/i.test(ctx)) return rawVal * 1_000;
    if (/\bkw\b(?!h)/i.test(ctx)) return rawVal / 1_000;
  } else if (key === "storageDurationHrs") {
    if (/\b(?:minutes?|mins?)\b/i.test(ctx)) return rawVal / 60;
  }
  return rawVal;
}

function normalizeBessPctField(
  key: FieldKey,
  rawVal: number,
  excelPctFmt: boolean,
  litPctStr: boolean,
  isBps: boolean,
  sheetUsesDec: boolean,
  hasWholeEvidence: boolean,
): number {
  if (isBps) return rawVal / 100;
  if (excelPctFmt) return rawVal * 100;
  if (litPctStr) return rawVal;
  const a = Math.abs(rawVal);
  // RT179-02: Handle mixed whole/decimal sheets and augmentationReserve > 100% cleanly!
  if (key === "annualDegradationPct") {
    if (a > 0 && a <= 0.1) return rawVal * 100; // Unambiguously decimal (0.021 -> 2.1%/yr) even on mixed sheets
    if (sheetUsesDec && !hasWholeEvidence && a <= 0.25) return rawVal * 100;
    return rawVal; // Bare 0.8 or 2.1 stays 0.8% / 2.1%
  }
  if (key === "roundTripEfficiencyPct") {
    if (a > 0 && a <= 1.0) return rawVal * 100; // RTE 0.875 -> 87.5%
    return rawVal;
  }
  if (sheetUsesDec && a <= 5.0) return rawVal * 100;
  return rawVal;
}

function scaleMoneyValue(rawVal: number, label: string, cellRaw: string, sheetScale: number, inlineScaled: boolean): number {
  if (inlineScaled) return rawVal;
  const lblSc = detectLabelScale(label);
  if (lblSc !== undefined) return rawVal * lblSc;
  const cellSc = detectLabelScale(cellRaw);
  if (cellSc !== undefined) return rawVal * cellSc;
  return rawVal * sheetScale;
}

function normalizePctValue(rawVal: number, excelPctFmt: boolean, litPctStr: boolean, isBps: boolean, usesDecimalRatio: boolean): number {
  if (isBps) return rawVal / 100;
  if (excelPctFmt) return rawVal * 100;
  if (litPctStr) return rawVal;
  if (usesDecimalRatio && Math.abs(rawVal) <= 5.0) return rawVal * 100;
  return rawVal;
}

type FieldKey =
  | "powerCapacityMw"
  | "storageDurationHrs"
  | "energyCapacityMwh"
  | "installedCostPerKwh"
  | "totalBessCapex"
  | "totalFundingSources"
  | "tollingRevenue"
  | "arbitrageRevenue"
  | "ancillaryRevenue"
  | "totalAnnualRevenue"
  | "contractedTollingPct"
  | "roundTripEfficiencyPct"
  | "annualDegradationPct"
  | "augmentationReservePct"
  | "bessCfads"
  | "annualDebtService"
  | "bessDscrX"
  | "itc48eCredit"
  | "itcSharePct";

const MONEY_KEYS = new Set<FieldKey>([
  "totalBessCapex",
  "totalFundingSources",
  "tollingRevenue",
  "arbitrageRevenue",
  "ancillaryRevenue",
  "totalAnnualRevenue",
  "bessCfads",
  "annualDebtService",
  "itc48eCredit",
]);

const PCT_KEYS = new Set<FieldKey>([
  "contractedTollingPct",
  "roundTripEfficiencyPct",
  "annualDegradationPct",
  "augmentationReservePct",
  "itcSharePct",
]);

function matchBessField(label: string): { key: FieldKey } | null {
  const l = label.trim();
  if (!l || l.length > 130) return null;
  const hasQualifierGuard =
    /\b(?:max(?:imum)?|min(?:imum)?|ceiling|floor|prior|previous|historical|projected|pro[\s-]+forma|forecast|budget(?:ed)?|baseline|variance|carryforward|carry[\s-]*over|application\s+fee|fees?|future|commitments?|before\s+tax(?:es)?|pre[\s-]*tax|scenario|stress(?:ed)?|downside|upside|target|covenant|threshold|limit|cap\b(?!ex|acity)|unfunded|excess|deficit|shortfall|exceptions?|breach(?:es)?|count|breakeven)\b/i.test(l);
  if (hasQualifierGuard) return null;
  const hasPctOrBps = /%|\b(?:pct|percent|ratio|bps|share|rate|efficiency|degradation|coverage)\b/i.test(l);
  // RT179-03: Include bare currency parens ($), (USD), ($ in millions) so monetary Augmentation lines never hijack % fields!
  const hasMonetarySuffix =
    /\b(?:escrow|adjustment|bonus|penalty|surplus|cushion|collateral|amount|balance|dollars?|proceeds|expense|clawback|distribution|account|dsra)\b|\(\s*(?:(?:in\s+)?(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|sgd|jpy|krw|inr)(?:\s*(?:in\s+)?(?:m|mm|mn|bn|b|k|millions?|billions?|thousands?))?)\s*\)/i.test(l);
  const hasNonMoneyLineGuard =
    /\b(?:reserve|dsra|account|escrow|recapture|transfer|contingency|cushion|adjustment|bonus|penalty|amortization|paydown|repayment|swap|payable|receivable|allowance|clawback|distribution|term|tenor|years?|yrs?|months?|mos?|ratio|coverage|efficiency|degradation|spread|maturity|haircut|calls?|change|release|additional)\b/i.test(l);

  // Dimensionless ratios, multiples & physical specs FIRST (ZERO trailing \b after ) or %!)
  if (/\b(?:(?:bess|storage|battery|contracted|project)\s+dscr|debt\s+service\s+coverage\s+ratio|\bdscr\b)(?:\s*(?:\(\s*x\s*\)|x|ratio))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "bessDscrX" };
  }
  if (/\b(?:round[\s-]+trip\s+efficiency|bess\s+rte|\brte\b(?:\s*(?:\(\s*%\s*\)|%|rate|ratio))?)(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "roundTripEfficiencyPct" };
  }
  if (/\b(?:(?:annual\s+)?(?:cell|battery)\s+degradation|degradation\s+rate)(?:\s*(?:\(\s*%(?:\s*\/\s*yr)?\s*\)|%(?:\s*\/\s*yr)?|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "annualDegradationPct" };
  }
  // RT179-03: Require explicit coverage/ratio/%/bps on Augmentation Reserve so monetary "Augmentation Reserve Funded" ($M) is never misclassified!
  if (/\b(?:(?:battery\s+)?augmentation\s+reserve\s+(?:coverage|ratio|funded\s*(?:\(\s*%\s*\)|%|ratio))|augmentation\s+coverage)(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "augmentationReservePct" };
  }
  if (/\b(?:contracted\s+(?:tolling|capacity|revenue)\s+(?:share|mix|ratio|coverage)|tolling\s+(?:revenue\s+)?(?:share|mix|ratio))(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "contractedTollingPct" };
  }
  if (/\b(?:(?:§?\s*48e\s+|standalone\s+)?itc\s+(?:rate|share|ratio|credit\s*%)|itc\s*(?:\(\s*%\s*\)|%))(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "itcSharePct" };
  }
  if (/\b(?:(?:bess\s+)?installed\s+(?:bess\s+)?cost|bess\s+capex\s+per\s+kwh|capex\s*\/\s*kwh|cost\s*\/\s*kwh)\b/i.test(l) && (/(?:[$€£¥]|usd|eur|gbp)?\s*\/\s*kwh\b/i.test(l) || /\bper\s+kwh\b/i.test(l))) {
    return { key: "installedCostPerKwh" };
  }
  if (/\b(?:storage\s+duration|battery\s+duration|discharge\s+duration|bess\s+duration)\b/i.test(l) && !hasMonetarySuffix && !/%|\bpct|percent/i.test(l)) {
    return { key: "storageDurationHrs" };
  }
  if (/\b(?:(?:total\s+|installed\s+|nameplate\s+)?(?:energy|storage|battery)\s+capacity|total\s+(?:mwh|gwh)|bess\s+(?:mwh|gwh))\b/i.test(l) && !hasMonetarySuffix && !/%|\bpct|percent|ratio/i.test(l) && !/\b(?:mw|gw|kw)\b(?!h)/i.test(l)) {
    return { key: "energyCapacityMwh" };
  }
  if (/\b(?:(?:total\s+|installed\s+|nameplate\s+)?power\s+capacity|inverter\s+capacity|bess\s+power|total\s+(?:mw|gw))\b/i.test(l) && !hasMonetarySuffix && !/%|\bpct|percent|ratio/i.test(l) && !/\b(?:mwh|gwh|kwh)\b/i.test(l)) {
    return { key: "powerCapacityMw" };
  }

  // Monetary CapEx, Revenue Stack, CFADS & ITC lines
  if (/\b(?:total\s+bess\s+capex|total\s+(?:storage|battery|project)\s+capex|total\s+installed\s+capex)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard && !/\/\s*kwh\b|\bper\s+kwh\b/i.test(l)) {
    return { key: "totalBessCapex" };
  }
  if (/\b(?:total\s+(?:bess\s+)?funding(?:\s+sources)?|total\s+sources\s+of\s+funds|total\s+capital\s+sources)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "totalFundingSources" };
  }
  if (/\b(?:tolling(?:\s*\/\s*capacity)?\s+revenue|capacity\s+tolling\s+revenue|contracted\s+tolling\s+revenue|fixed\s+capacity\s+payments?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "tollingRevenue" };
  }
  if (/\b(?:energy\s+arbitrage\s+revenue|merchant\s+arbitrage\s+revenue|day[\s-]+ahead\s+arbitrage\s+revenue|wholesale\s+arbitrage\s+revenue)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "arbitrageRevenue" };
  }
  if (/\b(?:ancillary\s+services?\s+revenue|grid\s+services?\s+revenue|frequency\s+regulation\s+revenue)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "ancillaryRevenue" };
  }
  if (/\b(?:total\s+(?:annual\s+)?(?:bess\s+)?revenue|total\s+project\s+revenue|gross\s+bess\s+revenue)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "totalAnnualRevenue" };
  }
  if (/\b(?:(?:bess|storage|project)\s+cfads|cash\s+flow\s+available\s+for\s+debt\s+service|\bcfads\b)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "bessCfads" };
  }
  if (/\b(?:annual\s+debt\s+service|total\s+debt\s+service|scheduled\s+debt\s+service|bess\s+debt\s+service)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "annualDebtService" };
  }
  if (/\b(?:(?:section|sec\.?|§)\s*48e\s+(?:itc|tax\s+credit)|48e\s+(?:itc|investment\s+tax\s+credit)|standalone\s+storage\s+itc(?:\s+credit)?|bess\s+itc\s+credit)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "itc48eCredit" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|site|project|bess|aggregate|combined|sub[\s-]*)?\s*total\b.*|consolidated\s+total\b.*|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  sites: BessSiteRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: BessStorageAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const sites: BessSiteRow[] = [];
  const formulaErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const warnings: string[] = [];

  let allText = `${wb.fileName} `;
  let structuralText = "";
  let titleText = "";
  let primarySheetScale: number | undefined;
  for (const sh of wb.sheets) {
    allText += `${sh.name} `;
    structuralText += `${sh.name} `;
    titleText += `${sh.name} `;
    const shSc = detectSheetScale(sh);
    if (primarySheetScale === undefined && shSc !== undefined && shSc > 1) primarySheetScale = shSc;
    const maxR = Math.min(sh.rowCount, 120);
    const maxC = Math.min(sh.colCount, 14);
    for (let r = 1; r <= maxR; r++) {
      for (let c = 1; c <= maxC; c++) {
        const s = parseCellRawString(sh.cells.get(`${colToLetter(c)}${r}`));
        if (!s) continue;
        allText += `${s} `;
        if (c <= 2 && s.length <= 120) {
          structuralText += `${s} `;
          if (r <= 2) titleText += `${s} `;
        }
      }
    }
  }

  const anchorHits = BESS_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = BESS_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitTitle = /\b(?:battery\s+energy\s+storage|\bbess\b|grid[\s-]+scale\s+(?:battery|storage)|megapack)\b/i.test(titleText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_BESS_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;

  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\dE?)\b/i);
  if (pm) periodLabel = pm[1]!;

  let staleCount = 0;
  let siteTblIdx = 0;
  const seenSiteSigs = new Set<string>();
  const nonSiteRe = /(?:^|[\s_\-/])(?:terms|advisor|fees?|expenses?|commissions?|sensitivity|scenario|opex|payroll|utilities|sources|uses)(?:$|[\s_\-/])/i;

  for (const sheet of wb.sheets) {
    const ownScale = detectSheetScale(sheet);
    const sheetScale = ownScale ?? primarySheetScale ?? 1;
    const maxR = Math.min(sheet.rowCount, 250);
    const maxC = Math.min(sheet.colCount, 18);

    for (const [addr, cell] of sheet.cells.entries()) {
      const ev = cell.evaluatedValue ?? cell.cachedValue;
      const isErrStr = typeof ev === "string" && /^#(?:DIV\/0!|REF!|NAME\?|VALUE!|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(ev.trim());
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || isErrStr) {
        formulaErrors.push({ sheet: sheet.name, address: addr, code: String(ev ?? "ERROR").trim() });
      }
      if (cell.staleCheckStatus === "STALE_CACHE") staleCount++;
    }

    // Scan cols 1..3 for decimal ratio convention (strict <= 1.0!)
    let decPctEvidence = 0;
    let wholePctEvidence = 0;
    for (let r = 1; r <= maxR; r++) {
      let labelCol = -1;
      let m: { key: FieldKey } | null = null;
      for (let lc = 1; lc <= Math.min(3, maxC); lc++) {
        const lbl = parseCellRawString(sheet.cells.get(`${colToLetter(lc)}${r}`));
        if (!lbl) continue;
        const cand = matchBessField(lbl);
        if (cand) {
          m = cand;
          labelCol = lc;
          break;
        }
      }
      if (!m || !PCT_KEYS.has(m.key)) continue;
      for (let c = maxC; c > labelCol; c--) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta) continue;
        const rawStr = parseCellRawString(cell);
        if (isExcelPctFmt(cell) || rawStr.includes("%") || meta.isBps) break;
        const a = Math.abs(meta.value);
        // RT179-02: Do not let Augmentation Reserve <= 5.0 (e.g. 1.05 = 105%) flip wholePctEvidence, and do not let lone Degradation in (0.1, 1.0] flip decPctEvidence!
        if (m.key === "annualDegradationPct") {
          if (a > 0 && a <= 0.1) decPctEvidence++;
          else if (a > 1.0) wholePctEvidence++;
        } else if (m.key === "augmentationReservePct") {
          if (a > 0 && a <= 1.0) decPctEvidence++;
          else if (a > 5.0) wholePctEvidence++;
        } else {
          if (a > 0 && a <= 1.0) decPctEvidence++;
          else if (a > 1.0) wholePctEvidence++;
        }
        break;
      }
    }
    const sheetUsesDec = decPctEvidence > 0 && wholePctEvidence === 0;

    // 1. Parse BESS Site / Project Schedule Tables
    if (!nonSiteRe.test(sheet.name)) {
      for (let r = 1; r <= maxR; r++) {
        let nameCol = -1;
        let isoCol = -1;
        let mwCol = -1;
        let mwhCol = -1;
        let capexCol = -1;
        let shareCol = -1;
        let mwHdr = "";
        let mwhHdr = "";
        let capexHdr = "";
        let shareHdr = "";
        for (let c = 1; c <= maxC; c++) {
          const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
          if (!h) continue;
          if (nameCol < 0 && /^(?:bess\s+(?:site|project|asset)|storage\s+(?:site|project)|site(?:\s+name)?|project(?:\s+name)?|facility)$/i.test(h)) nameCol = c;
          else if (isoCol < 0 && /^(?:iso|grid\s+(?:iso|market)|market|region|rto)$/i.test(h)) isoCol = c;
          else if (mwhCol < 0 && /\b(?:mwh|gwh|energy\s+capacity|storage\s+capacity)\b/i.test(h) && !/%|\bpct|share/i.test(h)) { mwhCol = c; mwhHdr = h; }
          else if (mwCol < 0 && /\b(?:mw|gw|power\s+capacity)\b/i.test(h) && !/\b(?:mwh|gwh)\b|%|\bpct/i.test(h)) { mwCol = c; mwHdr = h; }
          else if (capexCol < 0 && /\b(?:capex|budget|project\s+cost|investment)\b/i.test(h) && !/%|\bpct|share|kwh/i.test(h)) { capexCol = c; capexHdr = h; }
          else if (shareCol < 0 && /\b(?:portfolio\s+share|capacity\s+share|market\s+share|iso\s+share|share\s*\(\s*%\s*\)|share\s*%)\b/i.test(h)) { shareCol = c; shareHdr = h; }
        }
        if (nameCol > 0 && (capexCol > 0 || mwhCol > 0 || shareCol > 0)) {
          let shareColUsesDec = false;
          if (shareCol > 0) {
            const bareVals: number[] = [];
            for (let rr = r + 1; rr <= Math.min(r + 60, maxR); rr++) {
              const nm = parseCellRawString(sheet.cells.get(`${colToLetter(nameCol)}${rr}`));
              if (!nm || isSummaryRowLabel(nm)) break;
              const cell = sheet.cells.get(`${colToLetter(shareCol)}${rr}`);
              const meta = getNumericCellMeta(cell);
              if (!meta) continue;
              const rawStr = parseCellRawString(cell);
              const isBps = meta.isBps || /\bbps\b/i.test(shareHdr);
              if (!isExcelPctFmt(cell) && !rawStr.includes("%") && !isBps && meta.value !== 0) {
                bareVals.push(Math.abs(meta.value));
              }
            }
            if (bareVals.length > 0) {
              const sumBare = bareVals.reduce((a, b) => a + b, 0);
              // RT179-09: Require at least one fractional value (< 1.0) so a 1-row table with bare `1` (=1%) stays 1% (not 100%)!
              shareColUsesDec = bareVals.every((v) => v <= 1.0) && bareVals.some((v) => v < 1.0) && sumBare <= 1.05;
            }
          }
          const parsed: BessSiteRow[] = [];
          for (let rr = r + 1; rr <= Math.min(r + 60, maxR); rr++) {
            const nm = parseCellRawString(sheet.cells.get(`${colToLetter(nameCol)}${rr}`));
            if (!nm || isSummaryRowLabel(nm)) break;

            let powerMw: number | undefined;
            if (mwCol > 0) {
              const cell = sheet.cells.get(`${colToLetter(mwCol)}${rr}`);
              const meta = getNumericCellMeta(cell);
              if (meta) powerMw = convertPhysicalUnit("powerCapacityMw", meta.value, mwHdr, parseCellRawString(cell));
            }

            let energyMwh: number | undefined;
            let mwhRef: BessStorageCellRef | undefined;
            if (mwhCol > 0) {
              const addr = `${colToLetter(mwhCol)}${rr}`;
              const cell = sheet.cells.get(addr);
              const meta = getNumericCellMeta(cell);
              if (meta) {
                energyMwh = convertPhysicalUnit("energyCapacityMwh", meta.value, mwhHdr, parseCellRawString(cell));
                mwhRef = { sheet: sheet.name, address: addr, label: `${nm} MWh`, sourceKind: "xlsx" };
              }
            }

            let capexAmount: number | undefined;
            let capexRef: BessStorageCellRef | undefined;
            if (capexCol > 0) {
              const addr = `${colToLetter(capexCol)}${rr}`;
              const cell = sheet.cells.get(addr);
              const meta = getNumericCellMeta(cell);
              if (meta) {
                capexAmount = scaleMoneyValue(meta.value, capexHdr, parseCellRawString(cell), sheetScale, meta.inlineSuffixScaled);
                capexRef = { sheet: sheet.name, address: addr, label: `${nm} CapEx`, sourceKind: "xlsx" };
              }
            }

            let portfolioSharePct: number | undefined;
            let shareRef: BessStorageCellRef | undefined;
            if (shareCol > 0) {
              const addr = `${colToLetter(shareCol)}${rr}`;
              const cell = sheet.cells.get(addr);
              const meta = getNumericCellMeta(cell);
              if (meta) {
                const rawStr = parseCellRawString(cell);
                const isBps = meta.isBps || /\bbps\b/i.test(shareHdr);
                portfolioSharePct = normalizePctValue(meta.value, isExcelPctFmt(cell), rawStr.includes("%"), isBps, shareColUsesDec);
                shareRef = { sheet: sheet.name, address: addr, label: `${nm} Share`, sourceKind: "xlsx" };
              }
            }

            if (capexAmount === undefined && energyMwh === undefined && portfolioSharePct === undefined) continue;
            const primaryRef = capexRef ?? mwhRef ?? shareRef!;
            parsed.push({
              siteName: nm,
              isoMarket: isoCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(isoCol)}${rr}`)) || undefined : undefined,
              powerMw,
              energyMwh,
              capexAmount,
              portfolioSharePct,
              tableIdx: siteTblIdx,
              ref: primaryRef,
              capexRef,
              mwhRef,
              shareRef,
            });
          }
          if (parsed.length > 0) {
            const sig = parsed.map((x) => `${x.siteName.toLowerCase()}:${Math.round(x.capexAmount ?? 0)}:${Math.round(x.energyMwh ?? 0)}`).sort().join("|");
            if (!seenSiteSigs.has(sig)) {
              seenSiteSigs.add(sig);
              sites.push(...parsed);
              siteTblIdx++;
            }
          }
        }
      }
    }

    // 2. Scan Key-Value Rows
    for (let r = 1; r <= maxR; r++) {
      let label = "";
      let labelCol = -1;
      let matched: { key: FieldKey } | null = null;
      for (let lc = 1; lc <= Math.min(3, maxC); lc++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(lc)}${r}`));
        if (!s) continue;
        const cand = matchBessField(s);
        if (cand) {
          label = s;
          labelCol = lc;
          matched = cand;
          break;
        }
      }
      if (!matched || fields[matched.key]) continue;

      let chosenCell: XlsxCellModel | undefined;
      let chosenAddr = "";
      let chosenMeta: ParsedNumMeta | null = null;
      for (let c = maxC; c > labelCol; c--) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        const meta = getNumericCellMeta(cell);
        if (!meta) continue;
        const rawStr = parseCellRawString(cell);
        if (MONEY_KEYS.has(matched.key) && (isExcelPctFmt(cell) || rawStr.includes("%") || meta.isBps)) continue;
        chosenCell = cell;
        chosenAddr = addr;
        chosenMeta = meta;
        break;
      }
      if (!chosenCell || !chosenMeta) continue;

      const rawStr = parseCellRawString(chosenCell);
      let val: number;
      if (MONEY_KEYS.has(matched.key)) {
        val = scaleMoneyValue(chosenMeta.value, label, rawStr, sheetScale, chosenMeta.inlineSuffixScaled);
      } else if (PCT_KEYS.has(matched.key)) {
        const isBpsLbl = chosenMeta.isBps || /\bbps\b/i.test(label);
        val = normalizeBessPctField(matched.key, chosenMeta.value, isExcelPctFmt(chosenCell), rawStr.includes("%"), isBpsLbl, sheetUsesDec, wholePctEvidence > 0);
      } else {
        val = convertPhysicalUnit(matched.key, chosenMeta.value, label, rawStr);
      }
      if (!Number.isFinite(val)) continue;
      fields[matched.key] = {
        value: val,
        ref: { sheet: sheet.name, address: chosenAddr, label, sourceKind: "xlsx" },
        rawText: rawStr,
      };
    }
  }

  if (staleCount > 0) {
    warnings.push(`${staleCount} workbook cell(s) have stale cached values; Crossfoot used re-evaluated formula results.`);
  }
  return { fields, sites, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: BessStorageAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const sites: BessSiteRow[] = [];
  const warnings: string[] = [];

  let allText = `${pdf.fileName} `;
  let structuralText = "";
  let pdfTitleText = `${pdf.fileName} `;
  for (const t of pdf.tables) {
    allText += `${t.title ?? ""} ${t.headers.join(" ")} `;
    structuralText += `${t.title ?? ""} ${t.headers.join(" ")} `;
    pdfTitleText += `${t.title ?? ""} `;
    for (const row of t.rows) {
      allText += `${row.label} `;
      structuralText += `${row.label} `;
    }
  }
  for (const nc of pdf.narrativeClaims ?? []) allText += `${nc.label} ${nc.contextSnippet} `;

  const anchorHits = BESS_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = BESS_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitTitle = /\b(?:battery\s+energy\s+storage|\bbess\b|grid[\s-]+scale\s+(?:battery|storage)|megapack)\b/i.test(pdfTitleText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_BESS_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;

  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\dE?)\b/i);
  if (pm) periodLabel = pm[1]!;

  let pdfTblIdx = 0;
  const seenPdfSigs = new Set<string>();

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = Number(t.bannerScale || 1n);
    const headers = t.headers.map((h) => h.trim());
    const tableCtx = `${t.title ?? ""} ${headers[0] ?? ""}`;
    const isNonSite = /(?:^|[\s_\-/])(?:terms|advisor|fees?|expenses?|commissions?|sensitivity|scenario|opex|payroll|utilities|sources|uses)(?:$|[\s_\-/])/i.test(tableCtx);
    const hasSiteHeader =
      headers.some((h) => /^(?:bess\s+(?:site|project|asset)|storage\s+(?:site|project)|site(?:\s+name)?|project(?:\s+name)?|facility)$/i.test(h)) ||
      /\b(?:bess\s+(?:site|portfolio|project)\s+schedule)\b/i.test(t.title ?? "");
    const isoCol = headers.findIndex((h) => /^(?:iso|grid\s+(?:iso|market)|market|region|rto)$/i.test(h));
    const mwhCol = headers.findIndex((h) => /\b(?:mwh|gwh|energy\s+capacity|storage\s+capacity)\b/i.test(h) && !/%|\bpct|share/i.test(h));
    const mwCol = headers.findIndex((h) => /\b(?:mw|gw|power\s+capacity)\b/i.test(h) && !/\b(?:mwh|gwh)\b|%|\bpct/i.test(h));
    const capexCol = headers.findIndex((h) => /\b(?:capex|budget|project\s+cost|investment)\b/i.test(h) && !/%|\bpct|share|kwh/i.test(h));
    const shareCol = headers.findIndex((h) => /\b(?:portfolio\s+share|capacity\s+share|market\s+share|iso\s+share|share\s*\(\s*%\s*\)|share\s*%)\b/i.test(h));

    if (hasSiteHeader && !isNonSite && (capexCol >= 0 || mwhCol >= 0 || shareCol >= 0)) {
      const explicitCapSc = capexCol >= 0 ? detectLabelScale(headers[capexCol]!) : undefined;
      let pdfShareColUsesDec = false;
      if (shareCol >= 0) {
        const bareVals: number[] = [];
        for (const row of t.rows) {
          if (!row.label.trim() || isSummaryRowLabel(row.label)) continue;
          const sc = row.cells.find((c) => c.colIndex === shareCol && c.parsed != null);
          if (!sc || !sc.parsed) continue;
          const isBps = sc.parsed.isBps || /\bbps\b/i.test(headers[shareCol]!);
          if (!sc.parsed.isPercent && !isBps) {
            const d = Math.abs(Number(sc.parsed.displayedValueMicro) / 1_000_000);
            if (d > 0) bareVals.push(d);
          }
        }
        if (bareVals.length > 0) {
          pdfShareColUsesDec = bareVals.every((v) => v <= 1.0) && bareVals.some((v) => v < 1.0) && bareVals.reduce((a, b) => a + b, 0) <= 1.05;
        }
      }
      const parsed: BessSiteRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;

        let powerMw: number | undefined;
        if (mwCol >= 0) {
          const mc = row.cells.find((c) => c.colIndex === mwCol && c.parsed != null && !c.parsed.isPercent && !c.parsed.isBps);
          if (mc && mc.parsed) powerMw = convertPhysicalUnit("powerCapacityMw", Number(mc.parsed.displayedValueMicro) / 1_000_000, headers[mwCol]!, mc.rawText);
        }

        let energyMwh: number | undefined;
        let mwhRef: BessStorageCellRef | undefined;
        if (mwhCol >= 0) {
          const ec = row.cells.find((c) => c.colIndex === mwhCol && c.parsed != null && !c.parsed.isPercent && !c.parsed.isBps);
          if (ec && ec.parsed) {
            energyMwh = convertPhysicalUnit("energyCapacityMwh", Number(ec.parsed.displayedValueMicro) / 1_000_000, headers[mwhCol]!, ec.rawText);
            mwhRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${mwhCol + 1}`, label: `${lbl} MWh`, sourceKind: "pdf" };
          }
        }

        let capexAmount: number | undefined;
        let capexRef: BessStorageCellRef | undefined;
        if (capexCol >= 0) {
          const cc = row.cells.find((c) => c.colIndex === capexCol && c.parsed != null && !c.parsed.isPercent && !c.parsed.isBps);
          if (cc && cc.parsed) {
            if (cc.scaleSource === "banner" && explicitCapSc !== undefined && explicitCapSc !== tblScale) {
              capexAmount = (Number(cc.parsed.displayedValueMicro) / 1_000_000) * explicitCapSc;
            } else {
              capexAmount = Number(cc.parsed.valueMicro) / 1_000_000;
              if (cc.parsed.scaleMultiplier <= 1n && cc.scaleSource !== "row_override") {
                capexAmount = scaleMoneyValue(capexAmount, headers[capexCol]!, cc.rawText, tblScale, false);
              }
            }
            capexRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${capexCol + 1}`, label: `${lbl} CapEx`, sourceKind: "pdf" };
          }
        }

        let portfolioSharePct: number | undefined;
        let shareRef: BessStorageCellRef | undefined;
        if (shareCol >= 0) {
          const sc = row.cells.find((c) => c.colIndex === shareCol && c.parsed != null);
          if (sc && sc.parsed) {
            const disp = Number(sc.parsed.displayedValueMicro) / 1_000_000;
            const isBps = sc.parsed.isBps || /\bbps\b/i.test(headers[shareCol]!);
            portfolioSharePct = normalizePctValue(disp, false, sc.parsed.isPercent, isBps, pdfShareColUsesDec);
            shareRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${shareCol + 1}`, label: `${lbl} Share`, sourceKind: "pdf" };
          }
        }

        if (capexAmount === undefined && energyMwh === undefined && portfolioSharePct === undefined) continue;
        const isoCell = isoCol >= 0 ? row.cells.find((c) => c.colIndex === isoCol) : undefined;
        const primaryRef = capexRef ?? mwhRef ?? shareRef!;
        parsed.push({
          siteName: lbl,
          isoMarket: isoCell?.rawText.trim() || undefined,
          powerMw,
          energyMwh,
          capexAmount,
          portfolioSharePct,
          tableIdx: pdfTblIdx,
          ref: primaryRef,
          capexRef,
          mwhRef,
          shareRef,
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.siteName.toLowerCase()}:${Math.round(x.capexAmount ?? 0)}:${Math.round(x.energyMwh ?? 0)}`).sort().join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          sites.push(...parsed);
          pdfTblIdx++;
        }
      }
    }

    let pdfDecEvidence = 0;
    let pdfWholeEvidence = 0;
    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const lbl = row.label.trim();
      const matched = matchBessField(lbl);
      if (!matched || !PCT_KEYS.has(matched.key)) continue;
      const cell = [...row.cells].reverse().find((c) => c.parsed != null);
      if (!cell || !cell.parsed) continue;
      const colHdr = cell.colHeader ?? headers[cell.colIndex] ?? "";
      const isBpsLbl = cell.parsed.isBps || /\bbps\b/i.test(lbl) || /\bbps\b/i.test(colHdr);
      if (cell.parsed.isPercent || isBpsLbl) continue;
      const disp = Number(cell.parsed.displayedValueMicro) / 1_000_000;
      const a = Math.abs(disp);
      if (matched.key === "annualDegradationPct") {
        if (a > 0 && a <= 0.1) pdfDecEvidence++;
        else if (a > 1.0) pdfWholeEvidence++;
      } else if (matched.key === "augmentationReservePct") {
        if (a > 0 && a <= 1.0) pdfDecEvidence++;
        else if (a > 5.0) pdfWholeEvidence++;
      } else {
        if (a > 0 && a <= 1.0) pdfDecEvidence++;
        else if (a > 1.0) pdfWholeEvidence++;
      }
    }
    const tblUsesDec = pdfDecEvidence > 0 && pdfWholeEvidence === 0;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const lbl = row.label.trim();
      const matched = matchBessField(lbl);
      if (!matched || fields[matched.key]) continue;
      const cell = MONEY_KEYS.has(matched.key)
        ? [...row.cells].reverse().find((c) => c.parsed != null && !c.parsed.isPercent && !c.parsed.isBps)
        : [...row.cells].reverse().find((c) => c.parsed != null);
      if (!cell || !cell.parsed) continue;
      let val: number;
      if (MONEY_KEYS.has(matched.key)) {
        const explicitSc = detectLabelScale(lbl);
        if (cell.scaleSource === "banner" && explicitSc !== undefined && explicitSc !== tblScale) {
          val = (Number(cell.parsed.displayedValueMicro) / 1_000_000) * explicitSc;
        } else {
          val = Number(cell.parsed.valueMicro) / 1_000_000;
          if (cell.parsed.scaleMultiplier <= 1n && cell.scaleSource !== "row_override") {
            val = scaleMoneyValue(val, lbl, cell.rawText, tblScale, false);
          }
        }
      } else if (PCT_KEYS.has(matched.key)) {
        const disp = Number(cell.parsed.displayedValueMicro) / 1_000_000;
        const colHdr = cell.colHeader ?? headers[cell.colIndex] ?? "";
        const isBpsField = cell.parsed.isBps || /\bbps\b/i.test(lbl) || /\bbps\b/i.test(colHdr);
        val = normalizeBessPctField(matched.key, disp, false, cell.parsed.isPercent, isBpsField, tblUsesDec, pdfWholeEvidence > 0);
      } else {
        val = convertPhysicalUnit(matched.key, Number(cell.parsed.displayedValueMicro) / 1_000_000, lbl, cell.rawText);
      }
      if (!Number.isFinite(val)) continue;
      fields[matched.key] = {
        value: val,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cell.colIndex + 1}`, label: lbl, sourceKind: "pdf" },
        rawText: cell.rawText,
      };
    }
  }

  return { fields, sites, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

function finiteOpt(v: number | undefined, fallback: number): number {
  return v !== undefined && Number.isFinite(v) ? v : fallback;
}

export function runBessStorageAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: BessStorageAuditOptions = {},
): BessStorageReport {
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 5_000));
  const pctTol = Math.max(0.05, Math.min(5.0, finiteOpt(opts.pctTolerance, 0.35)));
  const minTollingPct = Math.max(10, Math.min(95, finiteOpt(opts.minTollingSharePct, 50.0)));
  const minRtePct = Math.max(65, Math.min(98, finiteOpt(opts.minRtePct, 84.0)));
  const maxDegPct = Math.max(0.5, Math.min(10, finiteOpt(opts.maxDegradationPct, 2.5)));
  const minDscrX = Math.max(1.0, Math.min(5.0, finiteOpt(opts.minBessDscrX, 1.35)));
  const maxIsoSharePct = Math.max(15, Math.min(90, finiteOpt(opts.maxIsoSharePct, 40.0)));

  const bundle = "sheets" in source ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, sites, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = bundle;

  if (!hasDomainAnchor || hasExclusionSignal) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { siteCount: 0, bessScore: 0, bessGrade: "N/A" },
      sites: [],
      checks: [],
      warnings: [
        hasExclusionSignal
          ? "Workbook/PDF matches a non-BESS asset class; skipped to prevent false positives."
          : "No Battery-Energy-Storage (BESS) anchors detected (expected MW/MWh, Storage Duration, RTE %, Degradation %, Tolling Share, Augmentation Reserve & §48E ITC).",
      ],
    };
  }

  const checks: BessStorageCheck[] = [];
  if (formulaErrors.length > 0) {
    checks.push({
      id: "BESS-ERR",
      kind: "BESS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors (#DIV/0!, #REF!, #VALUE!, #NAME?, #N/A, #NUM!)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${formulaErrors.length} formula error(s): ${formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address}=${e.code}`).join(", ")}.`,
      refs: formulaErrors.slice(0, 4).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code, sourceKind: "xlsx" as const })),
    });
  }

  const mw = f.powerCapacityMw?.value;
  const hrs = f.storageDurationHrs?.value;
  const mwh = f.energyCapacityMwh?.value;
  const costKwh = f.installedCostPerKwh?.value;
  const totalCapex = f.totalBessCapex?.value;
  const totSources = f.totalFundingSources?.value;
  const tollRev = f.tollingRevenue?.value;
  const arbRev = f.arbitrageRevenue?.value;
  const ancRev = f.ancillaryRevenue?.value;
  const totRev = f.totalAnnualRevenue?.value;
  const repTollPct = f.contractedTollingPct?.value;
  const rtePct = f.roundTripEfficiencyPct?.value;
  const degPct = f.annualDegradationPct?.value;
  const augPct = f.augmentationReservePct?.value;
  const cfads = f.bessCfads?.value;
  const debtSvc = f.annualDebtService?.value;
  const repDscr = f.bessDscrX?.value;
  const itcCredit = f.itc48eCredit?.value;
  const repItcPct = f.itcSharePct?.value;

  // BESS-NEG: Strict non-negative & physical bounds guard
  const negItems: Array<{ name: string; val: number; ref: BessStorageCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Power Capacity (MW)", f.powerCapacityMw, true],
    ["Storage Duration (Hours)", f.storageDurationHrs, true],
    ["Energy Capacity (MWh)", f.energyCapacityMwh, true],
    ["Installed Cost ($/kWh)", f.installedCostPerKwh, true],
    ["Total BESS CapEx", f.totalBessCapex, true],
    ["Total Funding Sources", f.totalFundingSources, true],
    ["Tolling Revenue", f.tollingRevenue, false],
    ["Arbitrage Revenue", f.arbitrageRevenue, false],
    ["Ancillary Revenue", f.ancillaryRevenue, false],
    ["Total Annual Revenue", f.totalAnnualRevenue, true],
    ["Annual Debt Service", f.annualDebtService, true],
    ["Section 48E ITC Credit", f.itc48eCredit, false],
    ["Contracted Tolling Share (%)", f.contractedTollingPct, false],
    ["Round-Trip Efficiency (%)", f.roundTripEfficiencyPct, false],
    ["Annual Cell Degradation (%)", f.annualDegradationPct, false],
    ["Augmentation Reserve Coverage (%)", f.augmentationReservePct, false],
    ["ITC Share (%)", f.itcSharePct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (!Number.isFinite(fld.value) || (strictPos ? fld.value <= 0 : fld.value < 0))) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const [label, fld, maxBnd] of [
    ["Round-Trip Efficiency (%) > 100%", f.roundTripEfficiencyPct, 100.01],
    ["Contracted Tolling Share (%) > 100%", f.contractedTollingPct, 100.01],
    ["Annual Cell Degradation (%) > 25%", f.annualDegradationPct, 25.0],
    ["ITC Share (%) > 100%", f.itcSharePct, 100.01],
  ] as Array<[string, ExtractedField | undefined, number]>) {
    if (fld && fld.value > maxBnd && !negItems.some((x) => x.ref === fld.ref)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const s of sites) {
    if (s.capexAmount !== undefined && s.capexAmount < 0 && s.capexRef) negItems.push({ name: `${s.siteName} CapEx`, val: s.capexAmount, ref: s.capexRef });
    if (s.energyMwh !== undefined && s.energyMwh < 0 && s.mwhRef) negItems.push({ name: `${s.siteName} MWh`, val: s.energyMwh, ref: s.mwhRef });
    if (s.portfolioSharePct !== undefined && (s.portfolioSharePct < 0 || s.portfolioSharePct > 100.01) && s.shareRef) {
      negItems.push({ name: `${s.siteName} Share`, val: s.portfolioSharePct, ref: s.shareRef });
    }
  }
  if (negItems.length > 0) {
    checks.push({
      id: "BESS-NEG",
      kind: "BESS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative & Physical Bounds (MW/MWh, CapEx, RTE <= 100%, Degradation & Reserve)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // BESS-01A: Energy Capacity (MWh) = Power Capacity (MW) × Storage Duration (Hours)
  if (mw !== undefined && hrs !== undefined && mwh !== undefined && mw > 0 && hrs > 0) {
    const expMwh = mw * hrs;
    const diff = Math.abs(mwh - expMwh);
    const tol = Math.max(0.5, expMwh * 0.005);
    checks.push({
      id: "BESS-01A",
      kind: "BESS_CAPACITY_CAPEX",
      category: "Energy Capacity & Installed CapEx Bridge",
      title: "Energy Capacity (MWh) = Power Capacity (MW) × Storage Duration (Hours)",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expMwh,
      actualValue: mwh,
      unit: "MWH",
      detail:
        diff <= tol
          ? `Energy Capacity (${fmtMwh(mwh)}) ties cleanly to ${mw} MW × ${hrs} hrs = ${fmtMwh(expMwh)}.`
          : `CAPACITY BRIDGE BREAK: Reported Energy Capacity (${fmtMwh(mwh)}) vs ${mw} MW × ${hrs} hrs (${fmtMwh(expMwh)}).`,
      refs: [f.energyCapacityMwh!.ref, f.powerCapacityMw!.ref, f.storageDurationHrs!.ref],
    });
  }

  // BESS-01B: Total BESS CapEx = Installed Cost ($/kWh) × Energy Capacity (MWh) × 1,000
  if (totalCapex !== undefined && costKwh !== undefined && mwh !== undefined && costKwh > 0 && mwh > 0) {
    const expCapex = costKwh * mwh * 1_000;
    const diff = Math.abs(totalCapex - expCapex);
    const tol = Math.max(matDollars, expCapex * 0.005);
    checks.push({
      id: "BESS-01B",
      kind: "BESS_CAPACITY_CAPEX",
      category: "Energy Capacity & Installed CapEx Bridge",
      title: "Total BESS CapEx = Installed Cost ($/kWh) × Energy Capacity (MWh) × 1,000",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expCapex,
      actualValue: totalCapex,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total BESS CapEx (${fmtMoney(totalCapex, currency)}) ties to ${ccySymbol(currency)}${costKwh}/kWh × ${fmtMwh(mwh)} = ${fmtMoney(expCapex, currency)}.`
          : `INSTALLED CAPEX BREAK: Reported CapEx (${fmtMoney(totalCapex, currency)}) vs $/kWh × MWh implied (${fmtMoney(expCapex, currency)}).`,
      refs: [f.totalBessCapex!.ref, f.installedCostPerKwh!.ref, f.energyCapacityMwh!.ref],
    });
  }

  // BESS-01C: Total Funding Sources = Total BESS CapEx
  if (totSources !== undefined && totalCapex !== undefined) {
    const diff = Math.abs(totSources - totalCapex);
    const tol = Math.max(matDollars, Math.abs(totalCapex) * 0.005);
    checks.push({
      id: "BESS-01C",
      kind: "BESS_CAPACITY_CAPEX",
      category: "Energy Capacity & Installed CapEx Bridge",
      title: "Total BESS Funding Sources = Total BESS CapEx (Zero Unfunded Construction Gap)",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: totalCapex,
      actualValue: totSources,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total Funding Sources (${fmtMoney(totSources, currency)}) fully covers Total BESS CapEx (${fmtMoney(totalCapex, currency)}).`
          : `UNFUNDED CONSTRUCTION GAP: Funding Sources (${fmtMoney(totSources, currency)}) vs Total BESS CapEx (${fmtMoney(totalCapex, currency)}).`,
      refs: [f.totalFundingSources!.ref, f.totalBessCapex!.ref],
    });
  }

  // BESS-02A / BESS-02: Revenue Stack Bridge & Contracted Tolling Floor
  const revParts = [
    { v: tollRev, r: f.tollingRevenue?.ref },
    { v: arbRev, r: f.arbitrageRevenue?.ref },
    { v: ancRev, r: f.ancillaryRevenue?.ref },
  ].filter((x) => x.v !== undefined);
  if (totRev !== undefined && revParts.length >= 2) {
    const sumRev = revParts.reduce((a, b) => a + b.v!, 0);
    const diff = Math.abs(totRev - sumRev);
    const tol = Math.max(matDollars, Math.abs(sumRev) * 0.005);
    checks.push({
      id: "BESS-02A",
      kind: "BESS_REVENUE_TOLLING",
      category: "Revenue Stack & Contracted Tolling Floor",
      title: "Total BESS Revenue = Tolling / Capacity + Energy Arbitrage + Ancillary Services",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: sumRev,
      actualValue: totRev,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total BESS Revenue (${fmtMoney(totRev, currency)}) ties cleanly to Tolling + Arbitrage + Ancillary (${fmtMoney(sumRev, currency)}).`
          : `REVENUE STACK BREAK: Reported Total Revenue (${fmtMoney(totRev, currency)}) vs stacked streams (${fmtMoney(sumRev, currency)}).`,
      refs: [f.totalAnnualRevenue!.ref, ...revParts.map((x) => x.r!).filter(Boolean)],
    });
  }

  const badRevDenom = totRev !== undefined && (!Number.isFinite(totRev) || totRev <= 0);
  const compTollPct = tollRev !== undefined && totRev !== undefined && totRev > 0 ? (tollRev / totRev) * 100 : undefined;
  let effTollPct: number | undefined = badRevDenom
    ? 0
    : repTollPct !== undefined && compTollPct !== undefined
      ? Math.min(repTollPct, compTollPct)
      : (compTollPct ?? repTollPct);
  if (repTollPct !== undefined && compTollPct !== undefined) {
    const diff = Math.abs(repTollPct - compTollPct);
    checks.push({
      id: "BESS-02B",
      kind: "BESS_REVENUE_TOLLING",
      category: "Revenue Stack & Contracted Tolling Floor",
      title: "Contracted Tolling Share (%) = Tolling Revenue / Total Annual Revenue",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compTollPct,
      actualValue: repTollPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Tolling Share (${fmtPct(repTollPct)}) ties to ${fmtMoney(tollRev, currency)} / ${fmtMoney(totRev, currency)} = ${fmtPct(compTollPct)}.`
          : `TOLLING SHARE BREAK: Reported (${fmtPct(repTollPct)}) vs computed ${fmtPct(compTollPct)}.`,
      refs: [f.contractedTollingPct!.ref, f.tollingRevenue!.ref, f.totalAnnualRevenue!.ref],
    });
  }
  if (badRevDenom && (tollRev !== undefined || repTollPct !== undefined)) {
    checks.push({
      id: "BESS-02",
      kind: "BESS_REVENUE_TOLLING",
      category: "Revenue Stack & Contracted Tolling Floor",
      title: `Contracted Tolling / Capacity Revenue Floor (>= ${minTollingPct.toFixed(1)}% / Merchant Breach < 30.0%)`,
      status: "FAIL",
      expectedValue: minTollingPct,
      actualValue: 0,
      unit: "PCT",
      detail: `INVALID REVENUE DENOMINATOR: Total Annual Revenue (${totRev}) is <= 0; reported tolling share cannot pass.`,
      refs: [f.totalAnnualRevenue?.ref, f.contractedTollingPct?.ref, f.tollingRevenue?.ref].filter(Boolean) as BessStorageCellRef[],
    });
  } else if (effTollPct !== undefined) {
    const maxToll = repTollPct !== undefined && compTollPct !== undefined ? Math.max(repTollPct, compTollPct) : effTollPct;
    const isOver100 = maxToll > 100.01;
    const st = effTollPct < 30.0 || isOver100 ? "FAIL" : effTollPct < minTollingPct ? "WARN" : "PASS";
    // RT179-08: Expose breaching >100% share in metrics & accurately label reported vs computed!
    if (isOver100) effTollPct = maxToll;
    const overSrc = compTollPct !== undefined && compTollPct > 100.01 ? "Computed tolling share" : "Reported tolling share";
    checks.push({
      id: "BESS-02",
      kind: "BESS_REVENUE_TOLLING",
      category: "Revenue Stack & Contracted Tolling Floor",
      title: `Contracted Tolling / Capacity Revenue Floor (>= ${minTollingPct.toFixed(1)}% / Merchant Breach < 30.0%)`,
      status: st,
      expectedValue: minTollingPct,
      actualValue: effTollPct,
      unit: "PCT",
      detail:
        isOver100
          ? `INVALID TOLLING SHARE: ${overSrc} (${fmtPct(maxToll)}) exceeds 100.0%.`
          : st === "PASS"
            ? `Contracted tolling/capacity revenue (${fmtPct(effTollPct)}) anchors debt service stability (>= ${fmtPct(minTollingPct)}).`
            : st === "FAIL"
              ? `MERCHANT VOLATILITY BREACH: Contracted tolling share (${fmtPct(effTollPct)}) is below 30.0% — unbankable merchant arbitrage exposure.`
              : `Elevated Merchant Share: Contracted tolling (${fmtPct(effTollPct)}) is below ${fmtPct(minTollingPct)} project-finance target.`,
      refs: [f.contractedTollingPct?.ref, f.tollingRevenue?.ref, f.totalAnnualRevenue?.ref].filter(Boolean) as BessStorageCellRef[],
    });
  }

  // BESS-03 & BESS-03B: Round-Trip Efficiency & Annual Cell Degradation
  if (rtePct !== undefined) {
    const st = rtePct < 78.0 || rtePct > 100.01 ? "FAIL" : rtePct < minRtePct ? "WARN" : "PASS";
    checks.push({
      id: "BESS-03",
      kind: "BESS_TECH_AUGMENTATION",
      category: "Technical Performance & Augmentation Reserve",
      title: `Round-Trip Efficiency (RTE >= ${minRtePct.toFixed(1)}% / Technical Breach < 78.0%)`,
      status: st,
      expectedValue: minRtePct,
      actualValue: rtePct,
      unit: "PCT",
      detail:
        rtePct > 100.01
          ? `INVALID RTE: Reported round-trip efficiency (${fmtPct(rtePct)}) exceeds 100.0% (violates thermodynamics).`
          : st === "PASS"
            ? `AC-to-AC Round-Trip Efficiency (${fmtPct(rtePct)}) meets institutional LFP inverter/PCS benchmark (>= ${fmtPct(minRtePct)}).`
            : st === "FAIL"
              ? `RTE PERFORMANCE BREACH: Efficiency (${fmtPct(rtePct)}) fell below 78.0% — severe arbitrage spread erosion.`
              : `Sub-Target RTE: ${fmtPct(rtePct)} is below ${fmtPct(minRtePct)} Tier-1 LFP specification.`,
      refs: [f.roundTripEfficiencyPct!.ref],
    });
  }
  if (degPct !== undefined) {
    const st = degPct > 4.0 || degPct < 0 ? "FAIL" : degPct > maxDegPct ? "WARN" : "PASS";
    checks.push({
      id: "BESS-03B",
      kind: "BESS_TECH_AUGMENTATION",
      category: "Technical Performance & Augmentation Reserve",
      title: `Annual Cell Degradation Rate (<= ${maxDegPct.toFixed(2)}%/yr / Warranty Breach > 4.00%/yr)`,
      status: st,
      expectedValue: maxDegPct,
      actualValue: degPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Annual cell degradation (${fmtPct(degPct)}/yr) tracks within OEM LFP warranty envelope (<= ${fmtPct(maxDegPct)}/yr).`
          : st === "FAIL"
            ? `DEGRADATION WARRANTY BREACH: Cell degradation (${fmtPct(degPct)}/yr) exceeds 4.00%/yr — premature augmentation CapEx cliff.`
            : `Elevated Cell Degradation: ${fmtPct(degPct)}/yr exceeds ${fmtPct(maxDegPct)}/yr baseline cycling budget.`,
      refs: [f.annualDegradationPct!.ref],
    });
  }

  // BESS-04: Battery Augmentation Reserve Coverage
  if (augPct !== undefined) {
    const st = augPct < 75.0 ? "FAIL" : augPct < 100.0 ? "WARN" : "PASS";
    checks.push({
      id: "BESS-04",
      kind: "BESS_TECH_AUGMENTATION",
      category: "Technical Performance & Augmentation Reserve",
      title: "Battery Augmentation Reserve Coverage (>= 100.0% / Hard Deficit < 75.0%)",
      status: st,
      expectedValue: 100.0,
      actualValue: augPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Augmentation reserve (${fmtPct(augPct)}) fully funds scheduled cell augmentation CapEx (>= 100.0%).`
          : st === "FAIL"
            ? `AUGMENTATION RESERVE DEFICIT: Coverage (${fmtPct(augPct)}) is below 75.0% — unfunded Year-7/10 repowering cliff.`
            : `Partial Augmentation Reserve: ${fmtPct(augPct)} is below 100.0% full lifecycle funding target.`,
      refs: [f.augmentationReservePct!.ref],
    });
  }

  // BESS-05A / BESS-05: Contracted / P90 Project-Debt DSCR
  const badDsDenom = debtSvc !== undefined && (!Number.isFinite(debtSvc) || debtSvc <= 0);
  const rawDscr = cfads !== undefined && debtSvc !== undefined && debtSvc > 0 ? cfads / debtSvc : undefined;
  const compDscr = rawDscr !== undefined && Number.isFinite(rawDscr) ? rawDscr : undefined;
  if (repDscr !== undefined && compDscr !== undefined) {
    const diff = Math.abs(repDscr - compDscr);
    checks.push({
      id: "BESS-05A",
      kind: "BESS_DSCR_ITC",
      category: "Project-Debt DSCR & §48E ITC Tax Equity",
      title: "BESS Project-Debt DSCR (x) = BESS CFADS / Annual Debt Service",
      status: diff <= 0.03 ? "PASS" : "FAIL",
      expectedValue: compDscr,
      actualValue: repDscr,
      unit: "MULTIPLE",
      detail:
        diff <= 0.03
          ? `BESS DSCR (${fmtMult(repDscr)}) ties to ${fmtMoney(cfads, currency)} / ${fmtMoney(debtSvc, currency)} = ${fmtMult(compDscr)}.`
          : `DSCR BRIDGE BREAK: Reported (${fmtMult(repDscr)}) vs computed ${fmtMult(compDscr)}.`,
      refs: [f.bessDscrX!.ref, f.bessCfads!.ref, f.annualDebtService!.ref],
    });
  }
  const worstDscr = badDsDenom
    ? 0
    : repDscr !== undefined && compDscr !== undefined
      ? Math.min(repDscr, compDscr)
      : (compDscr ?? repDscr);
  if (badDsDenom) {
    checks.push({
      id: "BESS-05",
      kind: "BESS_DSCR_ITC",
      category: "Project-Debt DSCR & §48E ITC Tax Equity",
      title: `BESS Project-Debt DSCR Covenant (>= ${minDscrX.toFixed(2)}x / Hard Breach < 1.15x)`,
      status: "FAIL",
      expectedValue: minDscrX,
      actualValue: 0,
      unit: "MULTIPLE",
      detail: `INVALID DEBT SERVICE DENOMINATOR: Annual Debt Service (${debtSvc}) is <= 0; reported DSCR cannot pass.`,
      refs: [f.annualDebtService?.ref, f.bessDscrX?.ref, f.bessCfads?.ref].filter(Boolean) as BessStorageCellRef[],
    });
  } else if (worstDscr !== undefined) {
    const st = worstDscr < 1.15 ? "FAIL" : worstDscr < minDscrX ? "WARN" : "PASS";
    checks.push({
      id: "BESS-05",
      kind: "BESS_DSCR_ITC",
      category: "Project-Debt DSCR & §48E ITC Tax Equity",
      title: `BESS Project-Debt DSCR Covenant (>= ${minDscrX.toFixed(2)}x / Hard Breach < 1.15x)`,
      status: st,
      expectedValue: minDscrX,
      actualValue: worstDscr,
      unit: "MULTIPLE",
      detail:
        st === "PASS"
          ? `BESS DSCR (${fmtMult(worstDscr)}) satisfies lender covenant (>= ${fmtMult(minDscrX)}).`
          : st === "FAIL"
            ? `DSCR COVENANT BREACH: BESS DSCR (${fmtMult(worstDscr)}) fell below 1.15x lock-up / default floor.`
            : `Tight DSCR Cushion: ${fmtMult(worstDscr)} is below ${fmtMult(minDscrX)} contracted project-finance target.`,
      refs: [f.bessDscrX?.ref, f.bessCfads?.ref, f.annualDebtService?.ref].filter(Boolean) as BessStorageCellRef[],
    });
  }

  // BESS-06A / BESS-06: Standalone §48E ITC Tax-Credit Stack
  const badCapexDenom = totalCapex !== undefined && (!Number.isFinite(totalCapex) || totalCapex <= 0);
  const compItcPct = itcCredit !== undefined && totalCapex !== undefined && totalCapex > 0 ? (itcCredit / totalCapex) * 100 : undefined;
  if (repItcPct !== undefined && compItcPct !== undefined) {
    const diff = Math.abs(repItcPct - compItcPct);
    checks.push({
      id: "BESS-06A",
      kind: "BESS_DSCR_ITC",
      category: "Project-Debt DSCR & §48E ITC Tax Equity",
      title: "Standalone §48E ITC Share (%) = §48E ITC Credit / Total BESS CapEx",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compItcPct,
      actualValue: repItcPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `§48E ITC Share (${fmtPct(repItcPct)}) ties to ${fmtMoney(itcCredit, currency)} / ${fmtMoney(totalCapex, currency)} = ${fmtPct(compItcPct)}.`
          : `ITC SHARE BREAK: Reported (${fmtPct(repItcPct)}) vs computed ${fmtPct(compItcPct)}.`,
      refs: [f.itcSharePct!.ref, f.itc48eCredit!.ref, f.totalBessCapex!.ref],
    });
  }
  const lowItcPct = repItcPct !== undefined && compItcPct !== undefined ? Math.min(repItcPct, compItcPct) : (compItcPct ?? repItcPct);
  const highItcPct = repItcPct !== undefined && compItcPct !== undefined ? Math.max(repItcPct, compItcPct) : (compItcPct ?? repItcPct);
  let effItcPct: number | undefined = badCapexDenom ? 0 : lowItcPct;
  if (badCapexDenom && (itcCredit !== undefined || repItcPct !== undefined)) {
    checks.push({
      id: "BESS-06",
      kind: "BESS_DSCR_ITC",
      category: "Project-Debt DSCR & §48E ITC Tax Equity",
      title: "Standalone §48E ITC Qualification (30.0%–50.0% Prevailing Wage + Energy/Domestic Adders)",
      status: "FAIL",
      expectedValue: 30.0,
      actualValue: 0,
      unit: "PCT",
      detail: `INVALID CAPEX DENOMINATOR: Total BESS CapEx (${totalCapex}) is <= 0; reported §48E ITC share cannot pass.`,
      refs: [f.totalBessCapex?.ref, f.itcSharePct?.ref, f.itc48eCredit?.ref].filter(Boolean) as BessStorageCellRef[],
    });
  } else if (lowItcPct !== undefined && highItcPct !== undefined) {
    // RT179-07: Strictly order FAIL conditions (>70% and <6%) before WARN conditions (>50% and <30%)!
    let st: "PASS" | "WARN" | "FAIL" = "PASS";
    let detail = "";
    if (highItcPct > 70.0) {
      st = "FAIL";
      effItcPct = highItcPct;
      detail = `STATUTORY ITC CAP BREACH: Modeled ITC (${fmtPct(highItcPct)}) exceeds 70% maximum §48E statutory ceiling.`;
    } else if (lowItcPct < 6.0) {
      st = "FAIL";
      effItcPct = lowItcPct;
      detail = `ITC ELIGIBILITY FAILURE: Modeled ITC (${fmtPct(lowItcPct)}) is below 6.0% statutory base.`;
    } else if (highItcPct > 50.0) {
      st = "WARN";
      effItcPct = highItcPct;
      detail = `Aggressive Adder Stacking: Modeled ITC (${fmtPct(highItcPct)}) exceeds 50% — confirm Low-Income / Domestic Content eligibility.`;
    } else if (lowItcPct < 30.0) {
      st = "WARN";
      effItcPct = lowItcPct;
      detail = `Sub-30% ITC Rate: ${fmtPct(lowItcPct)} indicates missing Prevailing Wage & Apprenticeship (PWA) 5x multiplier.`;
    } else {
      effItcPct = compItcPct ?? repItcPct;
      detail = `Standalone §48E ITC (${fmtPct(effItcPct)}) sits cleanly in 30%–50% PWA + Energy-Community / Domestic-Content band.`;
    }
    checks.push({
      id: "BESS-06",
      kind: "BESS_DSCR_ITC",
      category: "Project-Debt DSCR & §48E ITC Tax Equity",
      title: "Standalone §48E ITC Qualification (30.0%–50.0% Prevailing Wage + Energy/Domestic Adders)",
      status: st,
      expectedValue: 30.0,
      actualValue: effItcPct,
      unit: "PCT",
      detail,
      refs: [f.itcSharePct?.ref, f.itc48eCredit?.ref, f.totalBessCapex?.ref].filter(Boolean) as BessStorageCellRef[],
    });
  }

  // BESS-07A / BESS-07B / BESS-07C / BESS-07D: Portfolio Site Schedule Tie-Outs & ISO Concentration
  let scheduleSumCapex: number | undefined;
  let scheduleSumMwh: number | undefined;
  let maxIsoShareFound: number | undefined;

  if (sites.length > 0) {
    const groups = new Map<number, BessSiteRow[]>();
    for (const s of sites) {
      const k = s.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(s);
      groups.set(k, arr);
    }
    const gList = [...groups.values()];

    // BESS-07A: Site Schedule CapEx Tie-Out
    if (totalCapex !== undefined) {
      let bestSum = 0;
      let bestDiff = Infinity;
      let bestRows: BessSiteRow[] = [];
      for (const grp of gList) {
        const rows = grp.filter((x) => x.capexAmount !== undefined);
        if (rows.length === 0) continue;
        const s = rows.reduce((a, x) => a + (x.capexAmount ?? 0), 0);
        const d = Math.abs(s - totalCapex);
        if (d < bestDiff) {
          bestDiff = d;
          bestSum = s;
          bestRows = rows;
        }
      }
      if (bestRows.length > 0) {
        scheduleSumCapex = bestSum;
        const tol = Math.max(matDollars, Math.abs(totalCapex) * 0.005);
        checks.push({
          id: "BESS-07A",
          kind: "BESS_SITE_SCHEDULE",
          category: "Portfolio Site Schedule & ISO Concentration",
          title: "BESS Site Schedule Sum CapEx = Reported Total BESS CapEx",
          status: bestDiff <= tol ? "PASS" : "FAIL",
          expectedValue: totalCapex,
          actualValue: bestSum,
          unit: "MONEY",
          detail:
            bestDiff <= tol
              ? `${bestRows.length} BESS sites sum to ${fmtMoney(bestSum, currency)}, tying to Total BESS CapEx (${fmtMoney(totalCapex, currency)}).`
              : `SITE CAPEX SCHEDULE BREAK: Sum of ${bestRows.length} sites (${fmtMoney(bestSum, currency)}) vs Total BESS CapEx (${fmtMoney(totalCapex, currency)}).`,
          refs: [f.totalBessCapex!.ref, ...bestRows.slice(0, 4).map((x) => x.capexRef!).filter(Boolean)],
        });
      }
    }

    // BESS-07C: Hoisted MWh schedule tie-out
    if (mwh !== undefined) {
      let bestMwhSum = 0;
      let bestMwhDiff = Infinity;
      let bestMwhRows: BessSiteRow[] = [];
      for (const grp of gList) {
        const rows = grp.filter((x) => x.energyMwh !== undefined);
        if (rows.length === 0) continue;
        const s = rows.reduce((a, x) => a + (x.energyMwh ?? 0), 0);
        const d = Math.abs(s - mwh);
        if (d < bestMwhDiff) {
          bestMwhDiff = d;
          bestMwhSum = s;
          bestMwhRows = rows;
        }
      }
      if (bestMwhRows.length > 0) {
        scheduleSumMwh = bestMwhSum;
        const mTol = Math.max(0.5, Math.abs(mwh) * 0.005);
        checks.push({
          id: "BESS-07C",
          kind: "BESS_SITE_SCHEDULE",
          category: "Portfolio Site Schedule & ISO Concentration",
          title: "BESS Site Schedule Sum Energy Capacity (MWh) = Reported Total MWh",
          status: bestMwhDiff <= mTol ? "PASS" : "FAIL",
          expectedValue: mwh,
          actualValue: bestMwhSum,
          unit: "MWH",
          detail:
            bestMwhDiff <= mTol
              ? `${bestMwhRows.length} BESS sites sum to ${fmtMwh(bestMwhSum)}, tying to Total Energy Capacity (${fmtMwh(mwh)}).`
              : `SITE MWH SCHEDULE BREAK: Sum of ${bestMwhRows.length} sites (${fmtMwh(bestMwhSum)}) vs Total Capacity (${fmtMwh(mwh)}).`,
          refs: [f.energyCapacityMwh!.ref, ...bestMwhRows.slice(0, 4).map((x) => x.mwhRef!).filter(Boolean)],
        });
      }
    }

    // BESS-07B & BESS-07D: Single-ISO Concentration Cap (by explicit share OR MWh/CapEx share grouped by ISO) & Total Share <= 100%
    let worstShare = -1;
    let worstIso = "";
    let worstRefs: BessStorageCellRef[] = [];
    let overSoldSum: number | undefined;
    let overSoldRefs: BessStorageCellRef[] = [];
    for (const grp of gList) {
      const shareRows = grp.filter((s) => s.portfolioSharePct !== undefined && s.portfolioSharePct > 0);
      if (shareRows.length > 0) {
        const grpSum = shareRows.reduce((a, x) => a + (x.portfolioSharePct ?? 0), 0);
        if (grpSum > 100.01 && (overSoldSum === undefined || grpSum > overSoldSum)) {
          overSoldSum = grpSum;
          overSoldRefs = shareRows.slice(0, 4).map((x) => x.shareRef!).filter(Boolean);
        }
        const byIso = new Map<string, { display: string; pct: number; refs: BessStorageCellRef[] }>();
        for (const s of shareRows) {
          const disp = (s.isoMarket || s.siteName).trim();
          if (!disp || /^(?:[-—–]+|n\/a|na|tbd|none|other)$/i.test(disp)) continue;
          const key = disp.toLowerCase();
          const cur = byIso.get(key) ?? { display: disp, pct: 0, refs: [] };
          cur.pct += s.portfolioSharePct!;
          if (s.shareRef && cur.refs.length < 4) cur.refs.push(s.shareRef);
          byIso.set(key, cur);
        }
        for (const e of byIso.values()) {
          if (e.pct > worstShare) {
            worstShare = e.pct;
            worstIso = e.display;
            worstRefs = e.refs;
          }
        }
      } else {
        // RT179-05: Derive ISO share from MWh (or CapEx fallback) across >=1 site using TOTAL group MWh/CapEx as denominator & filtering placeholder ISO tags!
        const isPlaceholderIso = (s: string) => !s || /^(?:[-—–]+|n\/a|na|tbd|none|other|all\s+other|misc(?:ellaneous)?|unknown|various|multiple)$/i.test(s);
        const allMwhRows = grp.filter((s) => s.energyMwh !== undefined && s.energyMwh > 0);
        const totGrpMwh = allMwhRows.reduce((a, x) => a + (x.energyMwh ?? 0), 0);
        const taggedMwhRows = allMwhRows.filter((s) => !isPlaceholderIso((s.isoMarket ?? "").trim()));
        if (taggedMwhRows.length >= 1 && totGrpMwh > 0) {
          const byIso = new Map<string, { display: string; mwh: number; refs: BessStorageCellRef[] }>();
          for (const s of taggedMwhRows) {
            const disp = s.isoMarket!.trim();
            const key = disp.toLowerCase();
            const cur = byIso.get(key) ?? { display: disp, mwh: 0, refs: [] };
            cur.mwh += s.energyMwh!;
            if (s.mwhRef && cur.refs.length < 4) cur.refs.push(s.mwhRef);
            byIso.set(key, cur);
          }
          for (const e of byIso.values()) {
            const pct = (e.mwh / totGrpMwh) * 100;
            if (pct > worstShare) {
              worstShare = pct;
              worstIso = e.display;
              worstRefs = e.refs;
            }
          }
        } else {
          const allCapRows = grp.filter((s) => s.capexAmount !== undefined && s.capexAmount > 0);
          const totGrpCap = allCapRows.reduce((a, x) => a + (x.capexAmount ?? 0), 0);
          const taggedCapRows = allCapRows.filter((s) => !isPlaceholderIso((s.isoMarket ?? "").trim()));
          if (taggedCapRows.length >= 1 && totGrpCap > 0) {
            const byIso = new Map<string, { display: string; cap: number; refs: BessStorageCellRef[] }>();
            for (const s of taggedCapRows) {
              const disp = s.isoMarket!.trim();
              const key = disp.toLowerCase();
              const cur = byIso.get(key) ?? { display: disp, cap: 0, refs: [] };
              cur.cap += s.capexAmount!;
              if (s.capexRef && cur.refs.length < 4) cur.refs.push(s.capexRef);
              byIso.set(key, cur);
            }
            for (const e of byIso.values()) {
              const pct = (e.cap / totGrpCap) * 100;
              if (pct > worstShare) {
                worstShare = pct;
                worstIso = e.display;
                worstRefs = e.refs;
              }
            }
          }
        }
      }
    }
    if (worstIso && worstShare >= 0) {
      maxIsoShareFound = worstShare;
      const st = maxIsoShareFound > 60.0 ? "FAIL" : maxIsoShareFound > maxIsoSharePct ? "WARN" : "PASS";
      checks.push({
        id: "BESS-07B",
        kind: "BESS_SITE_SCHEDULE",
        category: "Portfolio Site Schedule & ISO Concentration",
        title: `Single-ISO / Grid-Market Concentration Cap (<= ${maxIsoSharePct.toFixed(1)}% / Hard Cap > 60.0%)`,
        status: st,
        expectedValue: maxIsoSharePct,
        actualValue: maxIsoShareFound,
        unit: "PCT",
        detail:
          st === "PASS"
            ? `Largest ISO market exposure (${worstIso}: ${fmtPct(maxIsoShareFound)}) is well diversified across grids (<= ${fmtPct(maxIsoSharePct)}).`
            : st === "FAIL"
              ? `SINGLE-ISO CONCENTRATION BREACH: ${worstIso} accounts for ${fmtPct(maxIsoShareFound)} (> 60.0%) — acute nodal curtailment & saturation risk.`
              : `Elevated Grid-Market Concentration: ${worstIso} is ${fmtPct(maxIsoShareFound)} (> ${fmtPct(maxIsoSharePct)} target cap).`,
        refs: worstRefs,
      });
    }
    if (overSoldSum !== undefined) {
      checks.push({
        id: "BESS-07D",
        kind: "BESS_SITE_SCHEDULE",
        category: "Portfolio Site Schedule & ISO Concentration",
        title: "Portfolio Site Share Sum <= 100.0%",
        status: "FAIL",
        expectedValue: 100.0,
        actualValue: overSoldSum,
        unit: "PCT",
        detail: `PORTFOLIO SHARE OVERFLOW: Sum of site shares (${fmtPct(overSoldSum)}) exceeds 100.0%.`,
        refs: overSoldRefs,
      });
    }
  }

  if (checks.length === 0) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { siteCount: sites.length, bessScore: 0, bessGrade: "N/A" },
      sites,
      checks: [],
      warnings: ["Detected BESS keywords, but insufficient numeric metrics to evaluate Capacity/Tolling/RTE/DSCR proofs."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let score = 100 - failCount * 15 - warningCount * 5;
  if (formulaErrors.length > 0 || negItems.length > 0) score = Math.min(score, 40);
  if (checks.some((c) => (c.id === "BESS-01A" || c.id === "BESS-01B" || c.id === "BESS-01C" || c.id === "BESS-02" || c.id === "BESS-03" || c.id === "BESS-03B" || c.id === "BESS-04" || c.id === "BESS-05" || c.id === "BESS-06") && c.status === "FAIL")) {
    score = Math.min(score, 50);
  }
  score = Math.max(0, Math.min(100, Math.round(score)));
  const bessGrade: BessStorageMetrics["bessGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: BessStorageReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  return {
    version: CROSSFOOT_VERSION,
    sourceName: source.fileName,
    periodLabel,
    currency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      powerCapacityMw: mw,
      storageDurationHrs: hrs,
      energyCapacityMwh: mwh,
      installedCostPerKwh: costKwh,
      totalBessCapex: totalCapex,
      totalFundingSources: totSources,
      tollingRevenue: tollRev,
      arbitrageRevenue: arbRev,
      ancillaryRevenue: ancRev,
      totalAnnualRevenue: totRev,
      contractedTollingPct: effTollPct,
      roundTripEfficiencyPct: rtePct,
      annualDegradationPct: degPct,
      augmentationReservePct: augPct,
      bessCfads: cfads,
      annualDebtService: debtSvc,
      bessDscrX: worstDscr,
      itc48eCredit: itcCredit,
      itcSharePct: effItcPct,
      siteCount: sites.length,
      scheduleSumCapex,
      scheduleSumMwh,
      maxIsoSharePct: maxIsoShareFound,
      bessScore: score,
      bessGrade,
    },
    sites,
    checks,
    warnings,
  };
}

function escMd(s: string): string {
  return s
    .replace(/[\u0000-\u001F\u007F-\u009F\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]")
    .replace(/`/g, "\\`")
    .replace(/[*_~<>]/g, (ch) => `\\${ch}`);
}

export function renderBessStorageMarkdown(report: BessStorageReport, meta?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    `# Crossfoot Battery-Energy-Storage (BESS), Grid Arbitrage & Tolling Project-Finance Audit Memo`,
    ``,
    `- **Engine Version:** v${escMd(report.version)}`,
    `- **Source:** ${escMd(report.sourceName)} (${escMd(report.periodLabel)})`,
    `- **Currency:** ${escMd(ccy)}`,
  ];
  if (meta?.clientName) lines.push(`- **Client / Sponsor:** ${escMd(meta.clientName)}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${escMd(meta.preparedBy)}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${escMd(meta.reviewer)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** — BESS Integrity Score **${m.bessScore}/100 (${m.bessGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    ``,
    `## Key BESS Capacity, Revenue Stack, Technical & DSCR Metrics (${escMd(ccy)})`,
    ``,
    `| Metric | Value |`,
    `| --- | --- |`,
    `| Power / Duration / Energy Capacity | ${m.powerCapacityMw !== undefined ? `${m.powerCapacityMw} MW` : "—"} / ${m.storageDurationHrs !== undefined ? `${m.storageDurationHrs} hrs` : "—"} / ${fmtMwh(m.energyCapacityMwh)} |`,
    `| Total BESS CapEx / Installed Cost | ${fmtMoney(m.totalBessCapex, ccy)} / ${m.installedCostPerKwh !== undefined ? `${ccySymbol(ccy)}${m.installedCostPerKwh}/kWh` : "—"} |`,
    `| Total Revenue / Contracted Tolling Share | ${fmtMoney(m.totalAnnualRevenue, ccy)} / ${fmtPct(m.contractedTollingPct)} |`,
    `| Round-Trip Efficiency / Annual Degradation | ${fmtPct(m.roundTripEfficiencyPct)} / ${fmtPct(m.annualDegradationPct)} |`,
    `| Augmentation Reserve / §48E ITC Stack | ${fmtPct(m.augmentationReservePct)} / ${fmtMoney(m.itc48eCredit, ccy)} (${fmtPct(m.itcSharePct)}) |`,
    `| BESS CFADS / Debt Service / Project DSCR | ${fmtMoney(m.bessCfads, ccy)} / ${fmtMoney(m.annualDebtService, ccy)} / ${fmtMult(m.bessDscrX)} |`,
    `| Sites / Largest ISO Share | ${m.siteCount} / ${fmtPct(m.maxIsoSharePct)} |`,
    ``,
    `## Deterministic Audit Proofs (${report.checks.length} Checks)`,
    ``,
    `| ID | Category | Proof | Expected | Actual | Status | Refs |`,
    `| --- | --- | --- | --- | --- | --- | --- |`,
  );
  const fmtVal = (v: number | undefined, unit: BessStorageCheck["unit"]) => {
    if (v === undefined) return "—";
    if (unit === "MONEY") return fmtMoney(v, ccy);
    if (unit === "PCT") return fmtPct(v);
    if (unit === "MULTIPLE") return fmtMult(v);
    if (unit === "MWH") return fmtMwh(v);
    return String(v);
  };
  for (const c of report.checks) {
    const refsStr = c.refs.slice(0, 4).map((r) => `${escMd(r.sheet)}!${escMd(r.address)}`).join(", ") || "—";
    lines.push(`| ${c.id} | ${escMd(c.category)} | ${escMd(c.title)} | ${fmtVal(c.expectedValue, c.unit)} | ${fmtVal(c.actualValue, c.unit)} | **${c.status}** | ${refsStr} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Advisory Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  lines.push(``);
  return lines.join("\n");
}

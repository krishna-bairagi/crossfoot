/**
 * Crossfoot v18.8.0 — Enterprise Super-Engine #63:
 * Institutional Data-Center Power-PPA, Nuclear-Colocation & Hyperscale Lease-ABS Verification Engine
 *
 * Audits institutional AI data-center power-PPA, behind-the-meter nuclear colocation & hyperscale
 * lease-backed ABS securitizations across:
 *   - Revenue & NOI Bridge (Colocation/Lease + Power Pass-Through = Total Revenue; Revenue - Power Cost - OpEx = NOI; NOI Margin)
 *   - Power Economics & Hedge Cushion (Contracted IT MW, PUE <= 1.35x / > 1.65x FAIL, Power Density kW/rack, PPA Strike vs Wholesale LMP $/MWh Spread)
 *   - Take-or-Pay Floor (>= 85% / < 65% FAIL)
 *   - Hyperscale ABS Credit & Leverage (ABS DSCR >= 1.40x / < 1.15x FAIL, ABS LTV <= 65% / > 80% FAIL)
 *   - Contracted Visibility & Tenant Credit (WA Remaining Lease/PPA Term >= 10 yrs / < 5 yrs FAIL, IG Hyperscaler Share >= 75% / < 50% FAIL)
 *   - Hyperscale Lease & PPA Schedule Tie-Out + Single-Tenant Concentration (<= 40% / > 60% FAIL, including 100% single-tenant!)
 *   - Formula Integrity & Non-Negative Domain Guards (PPPA-ERR, PPPA-NEG)
 */

import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface PowerPpaAbsAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum Power Usage Effectiveness (PUE) ratio. Default 1.35x (Hard Thermal/Efficiency Breach > 1.65x). */
  maxPueX?: number;
  /** Minimum ABS Debt Service Coverage Ratio (DSCR). Default 1.40x (Hard Cash-Trap / Lock-Up < 1.15x). */
  minPowerDscrX?: number;
  /** Maximum ABS Loan-to-Value (%). Default 65.0% (Hard Advance-Rate Breach > 80.0%). */
  maxPowerLtvPct?: number;
  /** Minimum Weighted-Average Remaining Lease / PPA Term (Years). Default 10.0 yrs (Hard Re-Leasing Cliff < 5.0 yrs). */
  minPpaTermYrs?: number;
  currency?: string;
}

export type PowerPpaAbsCheckKind =
  | "PPPA_REVENUE_NOI"
  | "PPPA_POWER_ECONOMICS"
  | "PPPA_ABS_CREDIT"
  | "PPPA_LEASE_SCHEDULE"
  | "PPPA_FORMULA_INTEGRITY";

export interface PowerPpaCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface PowerPpaAbsCheck {
  id: string;
  kind: PowerPpaAbsCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULT" | "YEARS" | "MW" | "PRICE_MWH" | "KW_RACK" | "COUNT";
  detail: string;
  refs: PowerPpaCellRef[];
}

export interface PowerPpaTenantLeaseRow {
  tenantName: string;
  creditRating?: string;
  powerSource?: string;
  contractedMw?: number;
  remainingYrs?: number;
  annualRent?: number;
  tableIdx?: number;
  ref?: PowerPpaCellRef;
  rentRef?: PowerPpaCellRef;
}

export interface PowerPpaAbsMetrics {
  contractedMw?: number;
  pueRatio?: number;
  powerDensityKwRack?: number;
  colocationLeaseRev?: number;
  powerPassThroughRev?: number;
  totalCampusRev?: number;
  powerSupplyCost?: number;
  campusOpex?: number;
  campusNoi?: number;
  noiMarginPct?: number;
  ppaStrikePriceMwh?: number;
  wholesaleLmpMwh?: number;
  ppaHedgeSpreadMwh?: number;
  takeOrPayPct?: number;
  annualDebtService?: number;
  absDscrX?: number;
  totalAbsDebt?: number;
  appraisedCampusVal?: number;
  absLtvPct?: number;
  waLeaseTermYrs?: number;
  igTenantSharePct?: number;
  leaseCount: number;
  scheduleSumAnnualRent?: number;
  scheduleSumMw?: number;
  maxTenantSharePct?: number;
  pppaScore: number;
  pppaGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface PowerPpaAbsReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: PowerPpaAbsMetrics;
  leases: PowerPpaTenantLeaseRow[];
  checks: PowerPpaAbsCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: PowerPpaCellRef;
  rawText?: string;
}

const PPPA_PRIMARY_ANCHOR_RE =
  /\bpower[\s-]+ppa\b|\bnuclear[\s-]+colocation\b|\bbehind[\s-]+the[\s-]+meter\b|\bhyperscale\s+(?:lease|campus|abs|data[\s-]+center)\b|\bpower\s+usage\s+effectiveness\b|\bpue\b|\bppa\s+strike\b|\bpower\s+pass[\s-]+through\b|\bcontracted\s+(?:it\s+)?(?:power|capacity)\s*(?:\(\s*mw\s*\))?\b|\btake[\s-]+or[\s-]+pay\b/i;

const PPPA_ANCHOR_PATTERNS: RegExp[] = [
  /\bpower[\s-]+ppa\b|\bnuclear[\s-]+colocation\b|\bbehind[\s-]+the[\s-]+meter\b|\bsmr\s+ppa\b/i,
  /\bhyperscale\s+(?:lease|campus|abs|tenant|colocation|data[\s-]+center)\b|\bcolocation\s+(?:&|and)?\s*lease\s+rev/i,
  /\bpower\s+usage\s+effectiveness\b|\bpue\b|\bpower\s+density\b|\bkw\s*\/\s*rack\b/i,
  /\bppa\s+strike\b|\bwholesale\s+lmp\b|\b\$\s*\/\s*mwh\b|\bpower\s+pass[\s-]+through\b/i,
  /\btake[\s-]+or[\s-]+pay\b|\bcontracted\s+(?:it\s+)?(?:mw|capacity|power)\b/i,
  /\bdata[\s-]+center\s+(?:abs|noi|campus|lease|debt)\b|\bcampus\s+(?:noi|opex|valuation)\b/i,
  /\babs\s+dscr\b|\babs\s+ltv\b|\binvestment[\s-]+grade\s+(?:hyperscaler|tenant)\b/i,
  /\bweighted[\s-]+average\s+(?:remaining\s+)?(?:lease|ppa)\s+term\b|\bwa\s+(?:lease|ppa)\s+term\b/i,
];

const NON_PPPA_EXCLUSION_PATTERNS: RegExp[] = [
  /\bplayer\s+payroll\b|\bstadium[\s-]+(?:financing|bond|dscr|ltv)\b|\bmatchday\s+&\s+ticketing\b/i,
  /\beuler\s+hermes\b|\bus\s+exim\b|\boecd\s+cirr\b|\bexport[\s-]+credit\s+agency\b/i,
  /\blife[\s-]+settlement\b|\bmortality\s+table\b|\bnet\s+publisher(?:'s)?\s+share\b/i,
  /\bcredit[\s-]+card\s+master\s+trust\b|\bstudent[\s-]+loan\s+abs\b|\bcat(?:astrophe)?\s+bond\b|\bmsr\s+valuation\b/i,
];

function colToLetter(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || "A";
}

function parseCellRawString(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string") return v.trim();
  if (typeof v === "number" && Number.isFinite(v)) return String(v);
  return "";
}

function isExcelNumericPercentFormat(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const nf = (cell.numFmt ?? "").toLowerCase();
  return nf.includes("%");
}

function isLiteralPercentString(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  return typeof v === "string" && /%/.test(v);
}

function detectCurrency(text: string, fallback = "USD"): string {
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bCAD\b|C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$/i.test(text)) return "AUD";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSGD\b|S\$/i.test(text)) return "SGD";
  if (/\bKRW\b|₩/i.test(text)) return "KRW";
  if (/\bINR\b|₹/i.test(text)) return "INR";
  return fallback;
}

function currencySymbol(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "KRW": return "₩";
    case "INR": return "₹";
    default: return `${ccy.toUpperCase()} `;
  }
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = currencySymbol(ccy);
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
const fmtYrs = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} yrs` : "—");
const fmtMw = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} MW` : "—");
const fmtMwh = (v: number | undefined, ccy: string) => (v !== undefined && Number.isFinite(v) ? `${currencySymbol(ccy)}${v.toFixed(2)}/MWh` : "—");
const fmtKw = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} kW/rack` : "—");

interface ParsedNumMeta {
  value: number;
  inlineSuffixScaled: boolean;
  isBps: boolean;
  isMonthsUnit: boolean;
  isYearsUnit: boolean;
}

function getNumericCellMeta(cell: XlsxCellModel | undefined, allowUnits = false): ParsedNumMeta | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: false };
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || /^#/.test(s)) return null;
    if (allowUnits) {
      const xM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*x$/i);
      if (xM) {
        const n = Number(xM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: false };
      }
      const mwM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:mw|kw\s*\/\s*rack|kw)$/i);
      if (mwM) {
        const n = Number(mwM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: false };
      }
      // RT175-08: Support multi-char currency prefixes (C$, A$, S$, HK$, NZ$, USD/EUR/etc.) & thousands commas on $/MWh
      const mwhM = s.match(/^(?:(?:US|C|A|S|HK|NZ)?[$€£¥₹₩]|USD|EUR|GBP|CAD|AUD|CHF|JPY|KRW|INR|SGD|HKD|NZD)?\s*([+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)\s*\/\s*mwh$/i);
      if (mwhM) {
        const n = Number(mwhM[1]!.replace(/,/g, ""));
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: false };
      }
      const yrM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:y|yr|yrs|years?)$/i);
      if (yrM) {
        const n = Number(yrM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: true };
      }
      const moM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:m|mo|mos|months?)$/i);
      if (moM) {
        const n = Number(moM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: true, isYearsUnit: false };
      }
    }
    const p = parseFinancialNumber(s, { locale: "US" });
    if (p) {
      const raw = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(raw)) {
        return { value: raw, inlineSuffixScaled: p.scaleMultiplier > 1n, isBps: p.isBps, isMonthsUnit: false, isYearsUnit: false };
      }
    }
  }
  return null;
}

function detectLabelScale(label: string): number | undefined {
  const b = detectScaleBanner(label);
  if (b !== undefined && b > 1n) return Number(b);
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)?\s*(?:b|bn|billions?)\s*\)/i.test(label)) return 1_000_000_000;
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)?\s*(?:m|mm|mn|millions?)\s*\)/i.test(label)) return 1_000_000;
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)?\s*(?:k|thousands?|000s?)\s*\)/i.test(label)) return 1_000;
  if (/\(\s*(?:in\s+)?(?:actual\s+)?(?:dollars?|usd|eur|gbp|chf|cad|aud|jpy|exact)\s*\)/i.test(label)) return 1;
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
      if (c === 1 && matchPppaField(txt) && r === 1) {
        const inline = detectLabelScale(txt);
        if (inline !== undefined) return inline;
        continue;
      }
      const sc = detectLabelScale(txt);
      if (sc !== undefined) return sc;
    }
  }
  return undefined;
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
  if (usesDecimalRatio && Math.abs(rawVal) <= 2.5) return rawVal * 100;
  return rawVal;
}

type FieldKey =
  | "contractedMw"
  | "pueRatio"
  | "powerDensityKwRack"
  | "colocationLeaseRev"
  | "powerPassThroughRev"
  | "totalCampusRev"
  | "powerSupplyCost"
  | "campusOpex"
  | "campusNoi"
  | "noiMarginPct"
  | "ppaStrikePriceMwh"
  | "wholesaleLmpMwh"
  | "ppaHedgeSpreadMwh"
  | "takeOrPayPct"
  | "annualDebtService"
  | "absDscrX"
  | "totalAbsDebt"
  | "appraisedCampusVal"
  | "absLtvPct"
  | "waLeaseTermYrs"
  | "igTenantSharePct";

const MONEY_KEYS = new Set<FieldKey>([
  "colocationLeaseRev",
  "powerPassThroughRev",
  "totalCampusRev",
  "powerSupplyCost",
  "campusOpex",
  "campusNoi",
  "annualDebtService",
  "totalAbsDebt",
  "appraisedCampusVal",
]);

const PCT_KEYS = new Set<FieldKey>([
  "noiMarginPct",
  "takeOrPayPct",
  "absLtvPct",
  "igTenantSharePct",
]);

const UNIT_KEYS = new Set<FieldKey>([
  "contractedMw",
  "pueRatio",
  "powerDensityKwRack",
  "ppaStrikePriceMwh",
  "wholesaleLmpMwh",
  "ppaHedgeSpreadMwh",
  "absDscrX",
  "waLeaseTermYrs",
]);

function matchPppaField(label: string): { key: FieldKey } | null {
  const l = label.trim();
  if (!l || l.length > 130) return null;
  const hasPctOrBps = /%|\b(?:pct|percent|ratio|bps|share|mix|margin)\b/i.test(l);
  const hasMonetarySuffix =
    /\b(?:reserve|escrow|adjustment|bonus|penalty|shortfall|surplus|cushion|collateral|amount|balance|dollars?|proceeds|expense|cost)\b|\(\s*(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|jpy)\s*(?:m|mm|mn|bn|b|k)?\s*\)/i.test(l);
  // RT175-03: Block adjustments, amortization, paydowns, issuance costs, swaps, covenants, payables/receivables from hijacking core monetary lines
  const hasNonMoneyLineGuard =
    /\b(?:reserve|escrow|cushion|shortfall|adjustment|bonus|penalty|amortization|paydown|issuance|swap|covenant|payable|receivable|allowance|term|tenor|years?|yrs?|months?|mos?|ratio|dscr|ltv|pue|strike|lmp|mwh|mw|kw|rack|rating|spread|coupon|yield|maturity)\b/i.test(l);
  const hasScaleMoneySuffix =
    /\(\s*(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|jpy)\s*(?:m|mm|mn|bn|b|k)\s*\)/i.test(l);

  // Dimensionless ratios, multiples, unit prices & physical capacity FIRST (ZERO trailing \b after ) or %!)
  if (/\b(?:power\s+usage\s+effectiveness|campus\s+pue|design\s+pue|average\s+pue|\bpue\b)(?:\s*(?:\(\s*pue\s*\)|ratio|\(\s*x\s*\)|x))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "pueRatio" };
  }
  if (/\b(?:power\s+density|rack\s+density|average\s+kw\s*\/\s*rack|kw\s*\/\s*rack)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "powerDensityKwRack" };
  }
  if (/\b(?:contracted\s+(?:it\s+)?(?:power|capacity|load|mw)|critical\s+it\s+(?:load|capacity)|leased\s+(?:it\s+)?(?:capacity|mw)|nuclear\s+ppa\s+capacity)\b/i.test(l) && !hasMonetarySuffix && !hasPctOrBps) {
    return { key: "contractedMw" };
  }
  if (/\b(?:campus\s+|data[\s-]+center\s+)?noi\s+margin(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "noiMarginPct" };
  }
  if (/\b(?:ppa\s+strike(?:\s+price)?|nuclear\s+ppa\s+(?:strike|price|rate)|contracted\s+power\s+price)\b/i.test(l) && !/\b(?:cost|expense|revenue|amount|total|spend|spread)\b/i.test(l) && !hasScaleMoneySuffix && !hasMonetarySuffix) {
    return { key: "ppaStrikePriceMwh" };
  }
  if (/\b(?:wholesale\s+(?:power\s+)?lmp|market\s+lmp|grid\s+lmp|hub\s+lmp|forward\s+lmp|wholesale\s+power\s+price)\b/i.test(l) && !/\b(?:cost|expense|revenue|amount|total|spend|spread)\b/i.test(l) && !hasScaleMoneySuffix && !hasMonetarySuffix) {
    return { key: "wholesaleLmpMwh" };
  }
  if (/\b(?:ppa\s+(?:hedge\s+)?spread|lmp[\s-]+to[\s-]+ppa\s+spread|power\s+hedge\s+spread|ppa\s+discount\s+to\s+lmp)\b/i.test(l) && !/\b(?:cost|expense|revenue|amount|total)\b/i.test(l) && !hasScaleMoneySuffix && !hasMonetarySuffix) {
    return { key: "ppaHedgeSpreadMwh" };
  }
  if (/\b(?:take[\s-]+or[\s-]+pay(?:\s+(?:floor|commitment|minimum|share|ratio))?|minimum\s+power\s+offtake)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "takeOrPayPct" };
  }
  if (/\b(?:(?:abs(?:\s+(?:notes?|bonds?))?|data[\s-]+center|campus|lease[\s-]+abs|project)\s+dscr|debt\s+service\s+coverage\s+ratio|^dscr(?:\s*\(\s*x\s*\)|\s*x)?$)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "absDscrX" };
  }
  if (/\b(?:(?:abs(?:\s+(?:notes?|bonds?))?|data[\s-]+center|campus|securitization|lease[\s-]+abs)\s+ltv|loan[\s-]+to[\s-]+value|^ltv(?:\s*(?:\(\s*%\s*\)|%|pct|percent))?$)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "absLtvPct" };
  }
  if (/\b(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|average)\s+(?:remaining\s+)?(?:lease|ppa|colocation|power\s+ppa)\s+(?:term|tenor)|(?:lease|ppa)\s+remaining\s+(?:term|tenor)|walt)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "waLeaseTermYrs" };
  }
  if (/\b(?:investment[\s-]+grade|ig)\s+(?:hyperscaler|tenant|lessee|credit|counterparty)(?:\s+(?:share|mix|concentration|exposure|revenue\s+share))?(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "igTenantSharePct" };
  }

  // Monetary fields (RT175-03 + RT175-07)
  if (/\b(?:colocation\s*(?:&|and)?\s*(?:hyperscale\s+)?lease\s+rev(?:enue)?|base\s+(?:colocation|lease)\s+(?:rev(?:enue)?|rent)|base\s+rent|hyperscale\s+lease\s+rev(?:enue)?|colocation\s+rev(?:enue)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard && !/\b(?:cost|expense|opex|fee)\b/i.test(l)) {
    return { key: "colocationLeaseRev" };
  }
  if (/\b(?:power\s+pass[\s-]+through(?:\s+rev(?:enue)?|\s+reimbursement)?|met(?:er|r)ed\s+power(?:\s+rev(?:enue)?)?|utility\s+pass[\s-]+through(?:\s+rev(?:enue)?)?|power\s+(?:rev(?:enue)?|reimbursement))\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard && !/\b(?:cost|expense|fee)\b/i.test(l)) {
    return { key: "powerPassThroughRev" };
  }
  if (/\b(?:total\s+(?:data[\s-]+center|campus|hyperscale|colocation)?\s*rev(?:enue)?|gross\s+campus\s+rev(?:enue)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "totalCampusRev" };
  }
  if (/\b(?:(?:grid\s+)?power\s+(?:supply\s+)?(?:cost|expense)|(?:nuclear\s+)?ppa\s+(?:power\s+|strike\s+)?(?:cost|expense)|electricity\s+(?:cost|expense)|utility\s+cost)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard.valueOf() && !/\b(?:reserve|escrow|cushion|shortfall|adjustment|bonus|penalty|amortization|paydown|issuance|swap|covenant|payable|receivable|allowance|term|tenor|years?|yrs?|months?|mos?|ratio|dscr|ltv|pue|lmp|mwh|mw|kw|rack|rating|spread|coupon|yield|maturity)\b/i.test(l)) {
    return { key: "powerSupplyCost" };
  }
  if (/\b(?:(?:campus|data[\s-]+center|colocation|facility)\s+(?:operating\s+expenses?|opex)|other\s+operating\s+expenses?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "campusOpex" };
  }
  if (/\b(?:(?:campus|data[\s-]+center|property|net)\s+(?:operating\s+income|noi)|\bnoi\b)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "campusNoi" };
  }
  if (/\b(?:(?:annual|total|scheduled)\s+(?:abs\s+)?debt\s+service|abs\s+debt\s+service)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "annualDebtService" };
  }
  if (
    /\b(?:total\s+(?:abs|securitization|campus|data[\s-]+center)\s+(?:debt|notes?)|abs\s+(?:notes?|bonds?|principal|debt)(?!\s+(?:dscr|ltv|service|interest|coupon|yield|maturity|tenor|rating|coverage|ratio|spread|reserve|amortization|paydown|issuance|swap|covenant|fee)\b)|total\s+debt)(?!\s+service\b)\b/i.test(l) &&
    !hasPctOrBps &&
    !hasNonMoneyLineGuard &&
    !/\b(?:service|interest|coupon|yield|maturity|tenor|rating|coverage|spread|margin|fee)\b/i.test(l)
  ) {
    return { key: "totalAbsDebt" };
  }
  if (/\b(?:appraised\s+(?:(?:campus|data[\s-]+center|property)\s+)?val(?:ue|uation)|campus\s+(?:appraised\s+)?val(?:ue|uation)|data[\s-]+center\s+val(?:ue|uation)|collateral\s+val(?:ue|uation))\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "appraisedCampusVal" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|lease|tenant|campus|aggregate|combined|sub[\s-]*)?\s*total\b.*|consolidated\s+total\b.*|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  leases: PowerPpaTenantLeaseRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: PowerPpaAbsAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const leases: PowerPpaTenantLeaseRow[] = [];
  const formulaErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const warnings: string[] = [];

  let allText = `${wb.fileName} `;
  let structuralText = "";
  let primarySheetScale: number | undefined;
  for (const sh of wb.sheets) {
    allText += `${sh.name} `;
    structuralText += `${sh.name} `;
    const shSc = detectSheetScale(sh);
    if (primarySheetScale === undefined && shSc !== undefined && shSc > 1) primarySheetScale = shSc;
    const maxR = Math.min(sh.rowCount, 120);
    const maxC = Math.min(sh.colCount, 14);
    for (let r = 1; r <= maxR; r++) {
      for (let c = 1; c <= maxC; c++) {
        const s = parseCellRawString(sh.cells.get(`${colToLetter(c)}${r}`));
        if (!s) continue;
        allText += `${s} `;
        if (c <= 2 && s.length <= 120) structuralText += `${s} `;
      }
    }
  }

  const anchorHits = PPPA_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = PPPA_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitTitle = /\bpower[\s-]+ppa\b|\bnuclear[\s-]+colocation\b|\bhyperscale\s+(?:lease[\s-]+abs|data[\s-]+center)\b|\bdata[\s-]+center\s+(?:abs|power[\s-]+ppa|master\s+trust)\b|\bdigital\s+infrastructure\s+master\s+trust\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_PPPA_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;

  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\dE?)\b/i);
  if (pm) periodLabel = pm[1]!;

  let staleCount = 0;
  let leaseTblIdx = 0;
  const seenLeaseSigs = new Set<string>();

  for (const sheet of wb.sheets) {
    const ownScale = detectSheetScale(sheet);
    const sheetScale = ownScale ?? primarySheetScale ?? 1;
    const maxR = Math.min(sheet.rowCount, 250);
    const maxC = Math.min(sheet.colCount, 18);

    // Check sheet-level formula errors & stale values
    for (const [addr, cell] of sheet.cells.entries()) {
      const ev = cell.evaluatedValue ?? cell.cachedValue;
      const isErrStr = typeof ev === "string" && /^#(?:DIV\/0!|REF!|NAME\?|VALUE!|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(ev.trim());
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || isErrStr) {
        formulaErrors.push({ sheet: sheet.name, address: addr, code: String(ev ?? "ERROR").trim() });
      }
      if (cell.staleCheckStatus === "STALE_CACHE") staleCount++;
    }

    // Detect decimal ratio convention on this sheet
    let decPctEvidence = 0;
    let wholePctEvidence = 0;
    for (let r = 1; r <= maxR; r++) {
      const lbl = parseCellRawString(sheet.cells.get(`A${r}`));
      const m = matchPppaField(lbl);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      for (let c = maxC; c >= 2; c--) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta) continue;
        if (!isExcelNumericPercentFormat(cell) && !isLiteralPercentString(cell)) {
          if (Math.abs(meta.value) > 0 && Math.abs(meta.value) <= 1) decPctEvidence++;
          else if (Math.abs(meta.value) > 1 && Math.abs(meta.value) <= 100) wholePctEvidence++;
        }
        break;
      }
    }
    const sheetUsesDec = decPctEvidence > wholePctEvidence;

    // Pass 1: Key-value metrics
    for (let r = 1; r <= maxR; r++) {
      let label = "";
      let labelCol = 1;
      for (let lc = 1; lc <= Math.min(3, maxC); lc++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(lc)}${r}`));
        if (s && matchPppaField(s)) {
          label = s;
          labelCol = lc;
          break;
        }
      }
      if (!label) continue;
      const matched = matchPppaField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = maxC; c > labelCol; c--) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        const meta = getNumericCellMeta(cell, UNIT_KEYS.has(matched.key));
        if (!meta) continue;
        const rawText = parseCellRawString(cell);
        if (r === 1 && sheetScale === 1 && ownScale === undefined && MONEY_KEYS.has(matched.key) && Number.isInteger(meta.value) && meta.value >= 1900 && meta.value <= 2100 && !detectLabelScale(label)) {
          continue;
        }
        const excelPct = isExcelNumericPercentFormat(cell);
        const litPct = isLiteralPercentString(cell);
        let val = meta.value;
        if (MONEY_KEYS.has(matched.key)) {
          val = scaleMoneyValue(val, label, rawText, sheetScale, meta.inlineSuffixScaled);
        } else if (PCT_KEYS.has(matched.key)) {
          const explicitPct = /%|\b(?:pct|percent)\b/i.test(label);
          const labelBps = !excelPct && !litPct && /\(\s*bps\s*\)|\bbps\b/i.test(label);
          if (explicitPct && !excelPct && !litPct && !meta.isBps && !labelBps && val > 0 && val <= 1) {
            warnings.push(
              `Unformatted decimal (${val}) next to percentage label "${label}" at ${sheet.name}!${addr} — treated as literal ${val}%; format cell as '%' if ${(val * 100).toFixed(1)}% was intended.`,
            );
          }
          val = normalizePctValue(val, excelPct, litPct, meta.isBps || labelBps, explicitPct ? false : sheetUsesDec);
        } else if (matched.key === "waLeaseTermYrs") {
          if (meta.isMonthsUnit || /\(\s*(?:mos?|months?)\s*\)/i.test(label)) val = val / 12;
        }
        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
        };
        break;
      }
    }

    // Pass 2: Hyperscale Tenant Lease & Nuclear Power-PPA Schedule
    for (let r = 1; r <= maxR; r++) {
      let tenCol = -1;
      let ratCol = -1;
      let srcCol = -1;
      let mwCol = -1;
      let termCol = -1;
      let termHdr = "";
      let rentCol = -1;
      let rentHdr = "";

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (tenCol < 0 && /^(?:(?:hyperscale\s+|anchor\s+)?tenant(?:\s+name)?|lessee|customer|offtaker|counterparty)$/i.test(h)) tenCol = c;
        else if (ratCol < 0 && /^(?:credit\s+rating|rating|s&p\s*\/\s*moody'?s|tier)$/i.test(h)) ratCol = c;
        else if (srcCol < 0 && /^(?:power\s+source|energy\s+source|ppa\s+source|supply\s+type|generation)$/i.test(h)) srcCol = c;
        else if (mwCol < 0 && /\b(?:contracted\s+mw|it\s+mw|capacity\s*\(\s*mw\s*\)|load\s*\(\s*mw\s*\)|mw)\b/i.test(h) && !/mwh/i.test(h)) mwCol = c;
        else if (termCol < 0 && /\b(?:remaining\s+term|lease\s+term|ppa\s+term|term|tenor|years?\s+left)\b/i.test(h)) {
          termCol = c;
          termHdr = h;
        } else if (rentCol < 0 && /\b(?:annual\s+(?:rent|lease|revenue|base\s+rent|fee|value)|base\s+rent|annualized\s+rent)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          rentCol = c;
          rentHdr = h;
        }
      }

      if (tenCol > 0 && rentCol > 0) {
        const parsed: PowerPpaTenantLeaseRow[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nm = parseCellRawString(sheet.cells.get(`${colToLetter(tenCol)}${rr}`));
          if (!nm || isSummaryRowLabel(nm)) break;
          const rentAddr = `${colToLetter(rentCol)}${rr}`;
          const rentCell = sheet.cells.get(rentAddr);
          const rentMeta = getNumericCellMeta(rentCell);
          if (!rentMeta) continue;
          const annualRent = scaleMoneyValue(rentMeta.value, rentHdr, parseCellRawString(rentCell), sheetScale, rentMeta.inlineSuffixScaled);
          let contractedMw: number | undefined;
          if (mwCol > 0) {
            const mm = getNumericCellMeta(sheet.cells.get(`${colToLetter(mwCol)}${rr}`), true);
            if (mm) contractedMw = mm.value;
          }
          let remainingYrs: number | undefined;
          if (termCol > 0) {
            const tm = getNumericCellMeta(sheet.cells.get(`${colToLetter(termCol)}${rr}`), true);
            // RT175-10: Preserve negative remainingYrs so PPPA-NEG flags invalid negative lease terms!
            if (tm && Number.isFinite(tm.value)) {
              const inMos = /\(\s*(?:mos?|months?)\s*\)|\b(?:mos?|months?)\b/i.test(termHdr);
              remainingYrs = tm.isYearsUnit ? tm.value : tm.isMonthsUnit || inMos ? tm.value / 12 : tm.value;
            }
          }
          const rentRef: PowerPpaCellRef = { sheet: sheet.name, address: rentAddr, label: `${nm} Annual Rent`, sourceKind: "xlsx" };
          parsed.push({
            tenantName: nm,
            creditRating: ratCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(ratCol)}${rr}`)) || undefined : undefined,
            powerSource: srcCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(srcCol)}${rr}`)) || undefined : undefined,
            contractedMw,
            remainingYrs,
            annualRent,
            tableIdx: leaseTblIdx,
            ref: rentRef,
            rentRef,
          });
        }
        if (parsed.length > 0) {
          const sig = parsed.map((x) => `${x.tenantName.toLowerCase()}:${Math.round(x.annualRent ?? 0)}`).sort().join("|");
          if (!seenLeaseSigs.has(sig)) {
            seenLeaseSigs.add(sig);
            leases.push(...parsed);
            leaseTblIdx++;
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }

  return { fields, leases, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: PowerPpaAbsAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const leases: PowerPpaTenantLeaseRow[] = [];
  const warnings: string[] = [];
  let allText = `${pdf.fileName} `;
  let structuralText = "";
  for (const t of pdf.tables) {
    allText += `${t.title ?? ""} ${t.bannerText ?? ""} ${t.headers.join(" ")} `;
    structuralText += `${t.title ?? ""} ${t.headers.join(" ")} `;
    for (const r of t.rows) {
      allText += `${r.label} `;
      if (r.label.length <= 120) structuralText += `${r.label} `;
    }
  }
  for (const nc of pdf.narrativeClaims) {
    allText += `${nc.label} ${nc.contextSnippet} `;
    if (nc.label.length <= 120) structuralText += `${nc.label} `;
  }

  const anchorHits = PPPA_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = PPPA_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitTitle = /\bpower[\s-]+ppa\b|\bnuclear[\s-]+colocation\b|\bhyperscale\s+(?:lease[\s-]+abs|data[\s-]+center)\b|\bdata[\s-]+center\s+(?:abs|power[\s-]+ppa|master\s+trust)\b|\bdigital\s+infrastructure\s+master\s+trust\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_PPPA_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;
  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d)\b/i);
  if (pm) periodLabel = pm[1]!;

  const seenPdfSigs = new Set<string>();
  let pdfTblIdx = 0;

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = Number(t.bannerScale || 1n);
    const headers = t.headers.map((h) => h.trim());
    const tableCtx = `${t.title ?? ""} ${headers[0] ?? ""}`;
    const isNonLeaseSchedule = /\b(?:maintenance|opex|operating\s+expense|capex|construction|debt\s+service|payroll|utilities|amortization)\b/i.test(tableCtx);
    const hasTenHeader =
      headers.some((h) => /^(?:(?:hyperscale\s+|anchor\s+)?tenant(?:\s+name)?|lessee|customer|offtaker|counterparty)$/i.test(h)) ||
      /\b(?:tenant|lease|hyperscale|offtaker|colocation)\b/i.test(t.title ?? "");
    const ratCol = headers.findIndex((h) => /^(?:credit\s+rating|rating|s&p\s*\/\s*moody'?s|tier)$/i.test(h));
    const srcCol = headers.findIndex((h) => /^(?:power\s+source|energy\s+source|ppa\s+source|supply\s+type|generation)$/i.test(h));
    const mwCol = headers.findIndex((h) => /\b(?:contracted\s+mw|it\s+mw|capacity\s*\(\s*mw\s*\)|load\s*\(\s*mw\s*\)|mw)\b/i.test(h) && !/mwh/i.test(h));
    const termCol = headers.findIndex((h) => /\b(?:remaining\s+term|lease\s+term|ppa\s+term|term|tenor|years?\s+left)\b/i.test(h));
    const rentCol = headers.findIndex((h) => /\b(?:annual\s+(?:rent|lease|revenue|base\s+rent|fee|value)|base\s+rent|annualized\s+rent)\b/i.test(h) && !/%|\bpct\b/i.test(h));

    if (rentCol >= 0 && hasTenHeader && !isNonLeaseSchedule) {
      const explicitRentSc = detectLabelScale(headers[rentCol]!);
      const parsed: PowerPpaTenantLeaseRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;
        const rc = row.cells.find((c) => c.colIndex === rentCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        if (!rc) continue;
        let annualRent: number;
        if (rc.scaleSource === "banner" && explicitRentSc !== undefined && explicitRentSc !== tblScale) {
          annualRent = (Number(rc.parsed.displayedValueMicro) / 1_000_000) * explicitRentSc;
        } else {
          annualRent = Number(rc.parsed.valueMicro) / 1_000_000;
          if (rc.parsed.scaleMultiplier <= 1n && rc.scaleSource !== "row_override") annualRent = scaleMoneyValue(annualRent, headers[rentCol]!, rc.rawText, tblScale, false);
        }
        let contractedMw: number | undefined;
        if (mwCol >= 0) {
          const mc = row.cells.find((c) => c.colIndex === mwCol && c.parsed);
          if (mc) contractedMw = Number(mc.parsed.displayedValueMicro) / 1_000_000;
        }
        let remainingYrs: number | undefined;
        if (termCol >= 0) {
          const tc = row.cells.find((c) => c.colIndex === termCol && c.parsed);
          if (tc) {
            const rawT = Number(tc.parsed.displayedValueMicro) / 1_000_000;
            // RT175-10: Preserve negative remainingYrs so PPPA-NEG flags invalid negative terms!
            if (Number.isFinite(rawT)) {
              const inMos = /\(\s*(?:mos?|months?)\s*\)|\b(?:mos?|months?)\b/i.test(headers[termCol]!);
              remainingYrs = inMos ? rawT / 12 : rawT;
            }
          }
        }
        const ratCell = ratCol >= 0 ? row.cells.find((c) => c.colIndex === ratCol) : undefined;
        const srcCell = srcCol >= 0 ? row.cells.find((c) => c.colIndex === srcCol) : undefined;
        const rentRef: PowerPpaCellRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${rentCol + 1}`, label: `${lbl} Annual Rent`, sourceKind: "pdf" };
        parsed.push({
          tenantName: lbl,
          creditRating: ratCell?.rawText.trim() || undefined,
          powerSource: srcCell?.rawText.trim() || undefined,
          contractedMw,
          remainingYrs,
          annualRent,
          tableIdx: pdfTblIdx,
          ref: rentRef,
          rentRef,
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.tenantName.toLowerCase()}:${Math.round(x.annualRent ?? 0)}`).sort().join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          leases.push(...parsed);
          pdfTblIdx++;
        }
      }
    }

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const lbl = row.label.trim();
      const matched = matchPppaField(lbl);
      if (!matched || fields[matched.key]) continue;
      const cell = [...row.cells].reverse().find((c) => c.parsed !== undefined);
      if (!cell || !cell.parsed) continue;
      let val: number;
      if (MONEY_KEYS.has(matched.key)) {
        const explicitSc = detectLabelScale(lbl);
        if (cell.scaleSource === "banner" && explicitSc !== undefined && explicitSc !== tblScale) {
          val = (Number(cell.parsed.displayedValueMicro) / 1_000_000) * explicitSc;
        } else {
          val = Number(cell.parsed.valueMicro) / 1_000_000;
          // RT175-04: Align PDF key-value scaling guard with lease-schedule guard (`scaleSource !== "row_override"`)
          if (cell.parsed.scaleMultiplier <= 1n && cell.scaleSource !== "row_override") {
            val = scaleMoneyValue(val, lbl, cell.rawText, tblScale, false);
          }
        }
      } else if (PCT_KEYS.has(matched.key)) {
        const disp = Number(cell.parsed.displayedValueMicro) / 1_000_000;
        val = cell.parsed.isBps ? disp / 100 : disp;
      } else {
        val = Number(cell.parsed.displayedValueMicro) / 1_000_000;
        if (matched.key === "waLeaseTermYrs" && /\(\s*(?:mos?|months?)\s*\)/i.test(lbl)) val = val / 12;
      }
      if (!Number.isFinite(val)) continue;
      fields[matched.key] = {
        value: val,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cell.colIndex + 1}`, label: lbl, sourceKind: "pdf" },
        rawText: cell.rawText,
      };
    }
  }

  return { fields, leases, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

function finiteOpt(v: number | undefined, fallback: number): number {
  return v !== undefined && Number.isFinite(v) ? v : fallback;
}

export function runPowerPpaAbsAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: PowerPpaAbsAuditOptions = {},
): PowerPpaAbsReport {
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 50_000));
  const pctTol = Math.max(0.05, finiteOpt(opts.pctTolerance, 0.25));
  const maxPueX = Math.max(1.05, Math.min(2.0, finiteOpt(opts.maxPueX, 1.35)));
  const minPowerDscrX = Math.max(1.05, Math.min(3.0, finiteOpt(opts.minPowerDscrX, 1.40)));
  const maxPowerLtvPct = Math.max(30, Math.min(85, finiteOpt(opts.maxPowerLtvPct, 65.0)));
  const minPpaTermYrs = Math.max(2, Math.min(25, finiteOpt(opts.minPpaTermYrs, 10.0)));

  const isXlsx = "sheets" in source;
  const bundle = isXlsx ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, leases, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = bundle;

  const extractedCount = Object.keys(f).length;
  if (!hasDomainAnchor || hasExclusionSignal || (extractedCount < 3 && leases.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { leaseCount: 0, pppaScore: 0, pppaGrade: "N/A" },
      leases: [],
      checks: [],
      warnings: [
        hasExclusionSignal
          ? "Workbook appears to belong to a non-Data-Center Power-PPA domain (e.g., Stadium / ECA / Life-Settlement / ABS trust)."
          : "No Institutional Data-Center Power-PPA, Nuclear-Colocation or Hyperscale Lease-ABS schedule detected.",
      ],
    };
  }

  const checks: PowerPpaAbsCheck[] = [];

  if (formulaErrors.length > 0) {
    checks.push({
      id: "PPPA-ERR",
      kind: "PPPA_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Formula Errors on Data-Center Power-PPA & ABS Sheets",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `${formulaErrors.length} Excel formula error(s) detected: ${formulaErrors.slice(0, 5).map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`,
      refs: formulaErrors.slice(0, 5).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code, sourceKind: "xlsx" })),
    });
  }

  const mw = f.contractedMw?.value;
  const pue = f.pueRatio?.value;
  const density = f.powerDensityKwRack?.value;
  const coloRev = f.colocationLeaseRev?.value;
  const pwrRev = f.powerPassThroughRev?.value;
  const totRev = f.totalCampusRev?.value;
  const pwrCost = f.powerSupplyCost?.value;
  const opex = f.campusOpex?.value;
  const noi = f.campusNoi?.value;
  const repNoiMargin = f.noiMarginPct?.value;
  const ppaStrike = f.ppaStrikePriceMwh?.value;
  const lmp = f.wholesaleLmpMwh?.value;
  const repSpread = f.ppaHedgeSpreadMwh?.value;
  const takeOrPay = f.takeOrPayPct?.value;
  const debtSvc = f.annualDebtService?.value;
  const repDscr = f.absDscrX?.value;
  const debt = f.totalAbsDebt?.value;
  const campusVal = f.appraisedCampusVal?.value;
  const repLtv = f.absLtvPct?.value;
  const waTerm = f.waLeaseTermYrs?.value;
  const igShare = f.igTenantSharePct?.value;

  // PPPA-NEG: Non-negative & physical/credit domain sanity guards (zero silent Math.abs masking!)
  const negItems: Array<{ name: string; val: number; ref: PowerPpaCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Contracted IT Capacity (MW)", f.contractedMw, true],
    ["Power Density (kW/rack)", f.powerDensityKwRack, true],
    ["Colocation / Lease Revenue", f.colocationLeaseRev, false],
    ["Power Pass-Through Revenue", f.powerPassThroughRev, false],
    ["Total Campus Revenue", f.totalCampusRev, true],
    ["Power Supply Cost", f.powerSupplyCost, false],
    ["Campus OpEx", f.campusOpex, false],
    ["PPA Strike Price ($/MWh)", f.ppaStrikePriceMwh, true],
    ["Take-or-Pay Floor (%)", f.takeOrPayPct, false],
    ["Annual Debt Service", f.annualDebtService, false],
    ["ABS DSCR (x)", f.absDscrX, false],
    ["Total ABS Debt", f.totalAbsDebt, false],
    ["Appraised Campus Valuation", f.appraisedCampusVal, true],
    ["ABS LTV (%)", f.absLtvPct, false],
    ["WA Lease / PPA Term (Yrs)", f.waLeaseTermYrs, false],
    ["IG Hyperscaler Share (%)", f.igTenantSharePct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (!Number.isFinite(fld.value) || (strictPos ? fld.value <= 0 : fld.value < 0))) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  // PUE physically cannot be < 1.00 (thermodynamic impossible!)
  if (f.pueRatio && (!Number.isFinite(f.pueRatio.value) || f.pueRatio.value < 1.0)) {
    negItems.push({ name: "Power Usage Effectiveness (PUE < 1.00)", val: f.pueRatio.value, ref: f.pueRatio.ref });
  }
  for (const [label, fld] of [
    ["Take-or-Pay Floor (%)", f.takeOrPayPct],
    ["IG Hyperscaler Share (%)", f.igTenantSharePct],
  ] as Array<[string, ExtractedField | undefined]>) {
    if (fld && fld.value > 100.5 && !negItems.some((x) => x.ref === fld.ref)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const l of leases) {
    if (l.annualRent !== undefined && l.annualRent < 0 && l.rentRef) negItems.push({ name: `${l.tenantName} Annual Rent`, val: l.annualRent, ref: l.rentRef });
    if (l.contractedMw !== undefined && l.contractedMw < 0 && l.rentRef) negItems.push({ name: `${l.tenantName} Contracted MW`, val: l.contractedMw, ref: l.rentRef });
    if (l.remainingYrs !== undefined && l.remainingYrs < 0 && l.rentRef) negItems.push({ name: `${l.tenantName} Remaining Term (Yrs)`, val: l.remainingYrs, ref: l.rentRef });
  }
  if (negItems.length > 0) {
    checks.push({
      id: "PPPA-NEG",
      kind: "PPPA_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Physical & Credit Domain Bounds (PUE >= 1.00, Non-Negative MW/Revenue/Costs/Debt/Valuation)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative or physically impossible values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // PPPA-01A: Total Campus Revenue = Colocation/Lease + Power Pass-Through
  if (totRev !== undefined && coloRev !== undefined && pwrRev !== undefined) {
    const expRev = coloRev + pwrRev;
    const diff = Math.abs(totRev - expRev);
    const tol = Math.max(matDollars, Math.abs(expRev) * 0.005);
    checks.push({
      id: "PPPA-01A",
      kind: "PPPA_REVENUE_NOI",
      category: "Campus Revenue & NOI Bridge",
      title: "Total Campus Revenue = Colocation/Lease Revenue + Power Pass-Through Revenue",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expRev,
      actualValue: totRev,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total Campus Revenue (${fmtMoney(totRev, currency)}) ties to Colocation (${fmtMoney(coloRev, currency)}) + Power Pass-Through (${fmtMoney(pwrRev, currency)}).`
          : `CAMPUS REVENUE BREAK: Reported (${fmtMoney(totRev, currency)}) vs Colocation + Power Pass-Through (${fmtMoney(expRev, currency)}).`,
      refs: [f.totalCampusRev!.ref, f.colocationLeaseRev!.ref, f.powerPassThroughRev!.ref],
    });
  }

  // PPPA-02A / PPPA-02B: Campus NOI Bridge & NOI Margin
  if (noi !== undefined && totRev !== undefined && (pwrCost !== undefined || opex !== undefined)) {
    const expNoi = totRev - (pwrCost ?? 0) - (opex ?? 0);
    const diff = Math.abs(noi - expNoi);
    const tol = Math.max(matDollars, Math.abs(totRev) * 0.005);
    checks.push({
      id: "PPPA-02A",
      kind: "PPPA_REVENUE_NOI",
      category: "Campus Revenue & NOI Bridge",
      title: "Campus NOI = Total Campus Revenue − Power Supply Cost − Campus OpEx",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expNoi,
      actualValue: noi,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Campus NOI (${fmtMoney(noi, currency)}) ties to Revenue (${fmtMoney(totRev, currency)}) − Power/OpEx (${fmtMoney(expNoi, currency)}).`
          : `CAMPUS NOI BREAK: Reported (${fmtMoney(noi, currency)}) vs Revenue − Power/OpEx (${fmtMoney(expNoi, currency)}).`,
      refs: [f.campusNoi!.ref, f.totalCampusRev!.ref, f.powerSupplyCost?.ref, f.campusOpex?.ref].filter(Boolean) as PowerPpaCellRef[],
    });
  }
  const rawNoiMargin = noi !== undefined && totRev !== undefined && totRev > 0 ? (noi / totRev) * 100 : undefined;
  const compNoiMargin = rawNoiMargin !== undefined && Number.isFinite(rawNoiMargin) ? rawNoiMargin : undefined;
  if (repNoiMargin !== undefined && compNoiMargin !== undefined) {
    const diff = Math.abs(repNoiMargin - compNoiMargin);
    checks.push({
      id: "PPPA-02B",
      kind: "PPPA_REVENUE_NOI",
      category: "Campus Revenue & NOI Bridge",
      title: "Campus NOI Margin (%) = Campus NOI / Total Campus Revenue",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compNoiMargin,
      actualValue: repNoiMargin,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `NOI Margin (${fmtPct(repNoiMargin)}) ties to ${fmtMoney(noi, currency)} / ${fmtMoney(totRev, currency)} = ${fmtPct(compNoiMargin)}.`
          : `NOI MARGIN BREAK: Reported (${fmtPct(repNoiMargin)}) vs computed ${fmtPct(compNoiMargin)}.`,
      refs: [f.noiMarginPct!.ref, f.campusNoi!.ref, f.totalCampusRev!.ref],
    });
  }

  // PPPA-03: PUE Efficiency Ceiling & PPPA-03A/03B: Nuclear/Renewable PPA Strike vs Wholesale LMP Hedge Spread
  if (pue !== undefined && pue >= 1.0) {
    const st = pue > 1.65 ? "FAIL" : pue > maxPueX ? "WARN" : "PASS";
    checks.push({
      id: "PPPA-03",
      kind: "PPPA_POWER_ECONOMICS",
      category: "Nuclear/Renewable Power-PPA & Efficiency",
      title: `Power Usage Effectiveness (PUE) Ceiling (<= ${maxPueX.toFixed(2)}x / Hard Thermal Breach > 1.65x)`,
      status: st,
      expectedValue: maxPueX,
      actualValue: pue,
      unit: "MULT",
      detail:
        st === "PASS"
          ? `Campus PUE (${fmtMult(pue)}) confirms modern liquid/direct-to-chip hyperscale cooling efficiency (<= ${fmtMult(maxPueX)}).`
          : st === "FAIL"
            ? `THERMAL EFFICIENCY BREACH: PUE (${fmtMult(pue)}) exceeds 1.65x legacy cooling limit — severe power overhead drag.`
            : `Elevated Campus PUE: ${fmtMult(pue)} exceeds ${fmtMult(maxPueX)} hyperscale efficiency target.`,
      refs: [f.pueRatio!.ref],
    });
  }
  const compSpread = lmp !== undefined && ppaStrike !== undefined ? lmp - ppaStrike : undefined;
  if (repSpread !== undefined && compSpread !== undefined) {
    const diff = Math.abs(repSpread - compSpread);
    checks.push({
      id: "PPPA-03A",
      kind: "PPPA_POWER_ECONOMICS",
      category: "Nuclear/Renewable Power-PPA & Efficiency",
      title: "PPA Hedge Spread ($/MWh) = Wholesale LMP − PPA Strike Price",
      status: diff <= 0.5 ? "PASS" : "FAIL",
      expectedValue: compSpread,
      actualValue: repSpread,
      unit: "PRICE_MWH",
      detail:
        diff <= 0.5
          ? `PPA Hedge Spread (${fmtMwh(repSpread, currency)}) ties to Wholesale LMP (${fmtMwh(lmp, currency)}) − PPA Strike (${fmtMwh(ppaStrike, currency)}).`
          : `PPA SPREAD BREAK: Reported (${fmtMwh(repSpread, currency)}) vs LMP − Strike (${fmtMwh(compSpread, currency)}).`,
      refs: [f.ppaHedgeSpreadMwh!.ref, f.wholesaleLmpMwh!.ref, f.ppaStrikePriceMwh!.ref],
    });
  }
  const effSpread = repSpread !== undefined && compSpread !== undefined ? Math.min(repSpread, compSpread) : (compSpread ?? repSpread);
  if (effSpread !== undefined) {
    const st = effSpread < -15.0 ? "FAIL" : effSpread < 0 ? "WARN" : "PASS";
    checks.push({
      id: "PPPA-03B",
      kind: "PPPA_POWER_ECONOMICS",
      category: "Nuclear/Renewable Power-PPA & Efficiency",
      title: "PPA Strike vs Wholesale LMP Economics (In-the-Money >= $0/MWh / Underwater < -$15/MWh)",
      status: st,
      expectedValue: 0,
      actualValue: effSpread,
      unit: "PRICE_MWH",
      detail:
        st === "PASS"
          ? `Nuclear/Renewable PPA is in-the-money by ${fmtMwh(effSpread, currency)} vs wholesale grid LMP.`
          : st === "FAIL"
            ? `OUT-OF-THE-MONEY PPA EXPOSURE: Strike exceeds wholesale LMP by ${fmtMwh(Math.abs(effSpread), currency)} (> $15/MWh underwater).`
            : `Slightly Above-Market PPA: Strike exceeds wholesale LMP by ${fmtMwh(Math.abs(effSpread), currency)}.`,
      refs: [f.ppaHedgeSpreadMwh?.ref, f.ppaStrikePriceMwh?.ref, f.wholesaleLmpMwh?.ref].filter(Boolean) as PowerPpaCellRef[],
    });
  }

  // PPPA-04: Take-or-Pay Offtake Floor
  if (takeOrPay !== undefined) {
    const st = takeOrPay < 65.0 ? "FAIL" : takeOrPay < 85.0 ? "WARN" : "PASS";
    checks.push({
      id: "PPPA-04",
      kind: "PPPA_POWER_ECONOMICS",
      category: "Nuclear/Renewable Power-PPA & Efficiency",
      title: "Hyperscale Take-or-Pay Power Offtake Floor (>= 85.0% / Merchant Risk < 65.0%)",
      status: st,
      expectedValue: 85.0,
      actualValue: takeOrPay,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Take-or-Pay commitment (${fmtPct(takeOrPay)}) locks in institutional hyperscale power pass-through coverage.`
          : st === "FAIL"
            ? `MERCHANT POWER EXPOSURE: Take-or-Pay floor (${fmtPct(takeOrPay)}) fell below 65.0% ABS covenant minimum.`
            : `Sub-Optimal Take-or-Pay: ${fmtPct(takeOrPay)} is below 85.0% investment-grade floor.`,
      refs: [f.takeOrPayPct!.ref],
    });
  }

  // PPPA-05A / PPPA-05: ABS DSCR = Campus NOI / Annual Debt Service (RT175-01 + RT175-09 hardened!)
  const rawDscr = noi !== undefined && debtSvc !== undefined && debtSvc > 0 ? noi / debtSvc : undefined;
  const compDscr = rawDscr !== undefined && Number.isFinite(rawDscr) ? rawDscr : undefined;
  const zeroDebtSvcWithDebt = debt !== undefined && debt > 0 && debtSvc !== undefined && debtSvc === 0;
  const negNoiWithDebt = noi !== undefined && noi <= 0 && debt !== undefined && debt > 0;
  if (repDscr !== undefined && zeroDebtSvcWithDebt) {
    checks.push({
      id: "PPPA-05A",
      kind: "PPPA_ABS_CREDIT",
      category: "Hyperscale Lease-ABS Credit & Leverage",
      title: "ABS DSCR (x) = Campus NOI / Annual Debt Service",
      status: "FAIL",
      expectedValue: 0,
      actualValue: repDscr,
      unit: "MULT",
      detail: `ABS DSCR BREAK: Reported (${fmtMult(repDscr)}) cannot be validated because Annual Debt Service is $0 while Total ABS Debt is ${fmtMoney(debt, currency)}.`,
      refs: [f.absDscrX!.ref, f.annualDebtService!.ref, f.totalAbsDebt!.ref],
    });
  } else if (repDscr !== undefined && compDscr !== undefined) {
    const diff = Math.abs(repDscr - compDscr);
    checks.push({
      id: "PPPA-05A",
      kind: "PPPA_ABS_CREDIT",
      category: "Hyperscale Lease-ABS Credit & Leverage",
      title: "ABS DSCR (x) = Campus NOI / Annual Debt Service",
      status: diff <= 0.05 ? "PASS" : "FAIL",
      expectedValue: compDscr,
      actualValue: repDscr,
      unit: "MULT",
      detail:
        diff <= 0.05
          ? `ABS DSCR (${fmtMult(repDscr)}) ties to ${fmtMoney(noi, currency)} / ${fmtMoney(debtSvc, currency)} = ${fmtMult(compDscr)}.`
          : `ABS DSCR BREAK: Reported (${fmtMult(repDscr)}) vs computed ${fmtMult(compDscr)}.`,
      refs: [f.absDscrX!.ref, f.campusNoi!.ref, f.annualDebtService!.ref],
    });
  }
  const worstDscr = zeroDebtSvcWithDebt
    ? 0
    : negNoiWithDebt && compDscr === undefined && repDscr === undefined
      ? 0
      : repDscr !== undefined && compDscr !== undefined
        ? Math.min(repDscr, compDscr)
        : (compDscr ?? repDscr);
  if (zeroDebtSvcWithDebt) {
    checks.push({
      id: "PPPA-05",
      kind: "PPPA_ABS_CREDIT",
      category: "Hyperscale Lease-ABS Credit & Leverage",
      title: `Hyperscale Lease-ABS DSCR Floor (>= ${minPowerDscrX.toFixed(2)}x / Cash-Trap Lock-Up < 1.15x)`,
      status: "FAIL",
      expectedValue: minPowerDscrX,
      actualValue: 0,
      unit: "MULT",
      detail: `ZERO DEBT SERVICE WITH OUTSTANDING ABS DEBT: Annual Debt Service is $0 while Total ABS Debt is ${fmtMoney(debt, currency)}.`,
      refs: [f.annualDebtService!.ref, f.totalAbsDebt!.ref],
    });
  } else if (negNoiWithDebt) {
    checks.push({
      id: "PPPA-05",
      kind: "PPPA_ABS_CREDIT",
      category: "Hyperscale Lease-ABS Credit & Leverage",
      title: `Hyperscale Lease-ABS DSCR Floor (>= ${minPowerDscrX.toFixed(2)}x / Cash-Trap Lock-Up < 1.15x)`,
      status: "FAIL",
      expectedValue: minPowerDscrX,
      actualValue: compDscr ?? 0,
      unit: "MULT",
      detail: `DISTRESSED NEGATIVE/ZERO NOI WITH ABS DEBT: Campus NOI (${fmtMoney(noi, currency)}) cannot service ${fmtMoney(debt, currency)} of ABS debt.`,
      refs: [f.campusNoi!.ref, f.totalAbsDebt!.ref, f.annualDebtService?.ref].filter(Boolean) as PowerPpaCellRef[],
    });
  } else if (worstDscr !== undefined) {
    const st = worstDscr < 1.15 ? "FAIL" : worstDscr < minPowerDscrX ? "WARN" : "PASS";
    checks.push({
      id: "PPPA-05",
      kind: "PPPA_ABS_CREDIT",
      category: "Hyperscale Lease-ABS Credit & Leverage",
      title: `Hyperscale Lease-ABS DSCR Floor (>= ${minPowerDscrX.toFixed(2)}x / Cash-Trap Lock-Up < 1.15x)`,
      status: st,
      expectedValue: minPowerDscrX,
      actualValue: worstDscr,
      unit: "MULT",
      detail:
        st === "PASS"
          ? `ABS DSCR (${fmtMult(worstDscr)}) comfortably exceeds investment-grade securitization floor (>= ${fmtMult(minPowerDscrX)}).`
          : st === "FAIL"
            ? `ABS CASH-TRAP BREACH: DSCR (${fmtMult(worstDscr)}) fell below 1.15x rapid-amortization lock-up trigger.`
            : `Tight ABS Coverage: DSCR (${fmtMult(worstDscr)}) is below ${fmtMult(minPowerDscrX)} target.`,
      refs: [f.absDscrX?.ref, f.campusNoi?.ref, f.annualDebtService?.ref].filter(Boolean) as PowerPpaCellRef[],
    });
  }

  // PPPA-06A / PPPA-06: ABS LTV = Total ABS Debt / Appraised Campus Valuation
  const rawLtv = debt !== undefined && campusVal !== undefined && campusVal > 0 ? (debt / campusVal) * 100 : undefined;
  const compLtv = rawLtv !== undefined && Number.isFinite(rawLtv) ? rawLtv : undefined;
  if (repLtv !== undefined && compLtv !== undefined) {
    const diff = Math.abs(repLtv - compLtv);
    checks.push({
      id: "PPPA-06A",
      kind: "PPPA_ABS_CREDIT",
      category: "Hyperscale Lease-ABS Credit & Leverage",
      title: "ABS LTV (%) = Total ABS Debt / Appraised Campus Valuation",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compLtv,
      actualValue: repLtv,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `ABS LTV (${fmtPct(repLtv)}) ties to ${fmtMoney(debt, currency)} / ${fmtMoney(campusVal, currency)} = ${fmtPct(compLtv)}.`
          : `ABS LTV BREAK: Reported (${fmtPct(repLtv)}) vs computed ${fmtPct(compLtv)}.`,
      refs: [f.absLtvPct!.ref, f.totalAbsDebt!.ref, f.appraisedCampusVal!.ref],
    });
  }
  const worstLtv = repLtv !== undefined && compLtv !== undefined ? Math.max(repLtv, compLtv) : (compLtv ?? repLtv);
  if (worstLtv !== undefined) {
    const st = worstLtv > 80.0 ? "FAIL" : worstLtv > maxPowerLtvPct ? "WARN" : "PASS";
    checks.push({
      id: "PPPA-06",
      kind: "PPPA_ABS_CREDIT",
      category: "Hyperscale Lease-ABS Credit & Leverage",
      title: `Hyperscale Lease-ABS LTV Ceiling (<= ${maxPowerLtvPct.toFixed(1)}% / Advance-Rate Breach > 80.0%)`,
      status: st,
      expectedValue: maxPowerLtvPct,
      actualValue: worstLtv,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `ABS LTV (${fmtPct(worstLtv)}) is within investment-grade advance-rate limit (<= ${fmtPct(maxPowerLtvPct)}).`
          : st === "FAIL"
            ? `ABS LTV BREACH: Leverage (${fmtPct(worstLtv)}) exceeds 80.0% hard collateral ceiling.`
            : `Elevated ABS LTV: ${fmtPct(worstLtv)} exceeds ${fmtPct(maxPowerLtvPct)} target cap.`,
      refs: [f.absLtvPct?.ref, f.totalAbsDebt?.ref, f.appraisedCampusVal?.ref].filter(Boolean) as PowerPpaCellRef[],
    });
  }

  // PPPA-07 / PPPA-07B: WA Lease/PPA Term & Investment-Grade Hyperscaler Share
  if (waTerm !== undefined) {
    const st = waTerm < 5.0 ? "FAIL" : waTerm < minPpaTermYrs ? "WARN" : "PASS";
    checks.push({
      id: "PPPA-07",
      kind: "PPPA_ABS_CREDIT",
      category: "Hyperscale Lease-ABS Credit & Leverage",
      title: `Weighted-Average Remaining Lease / PPA Term (>= ${minPpaTermYrs.toFixed(1)} yrs / Re-Leasing Cliff < 5.0 yrs)`,
      status: st,
      expectedValue: minPpaTermYrs,
      actualValue: waTerm,
      unit: "YEARS",
      detail:
        st === "PASS"
          ? `WA Lease/PPA Term (${fmtYrs(waTerm)}) covers ABS anticipated repayment date with long-dated hyperscale visibility.`
          : st === "FAIL"
            ? `RE-LEASING CLIFF BREACH: Remaining term (${fmtYrs(waTerm)}) is below 5.0-year ABS refinancing horizon.`
            : `Shortening Lease Runway: Remaining term (${fmtYrs(waTerm)}) is below ${fmtYrs(minPpaTermYrs)} target.`,
      refs: [f.waLeaseTermYrs!.ref],
    });
  }
  if (igShare !== undefined) {
    const st = igShare < 50.0 ? "FAIL" : igShare < 75.0 ? "WARN" : "PASS";
    checks.push({
      id: "PPPA-07B",
      kind: "PPPA_ABS_CREDIT",
      category: "Hyperscale Lease-ABS Credit & Leverage",
      title: "Investment-Grade Hyperscaler Tenant Share Floor (>= 75.0% / Sub-IG Exposure < 50.0%)",
      status: st,
      expectedValue: 75.0,
      actualValue: igShare,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Investment-grade hyperscalers represent ${fmtPct(igShare)} of contracted rent (>= 75.0%).`
          : st === "FAIL"
            ? `TENANT CREDIT QUALITY BREACH: IG hyperscaler share (${fmtPct(igShare)}) fell below 50.0% minimum.`
            : `Moderate Non-IG Exposure: IG share (${fmtPct(igShare)}) is below 75.0% institutional target.`,
      refs: [f.igTenantSharePct!.ref],
    });
  }

  // PPPA-08A / PPPA-08B: Hyperscale Lease Schedule Tie-Out & Single-Tenant Concentration
  let scheduleSumAnnualRent: number | undefined;
  let scheduleSumMw: number | undefined;
  let maxTenantSharePct: number | undefined;

  if (leases.length > 0) {
    const groups = new Map<number, PowerPpaTenantLeaseRow[]>();
    for (const l of leases) {
      const k = l.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(l);
      groups.set(k, arr);
    }
    const gList = [...groups.values()];

    // RT175-02: Derive implied Colocation/Lease Revenue = Total Campus Rev - Power Pass-Through when coloRev is absent!
    const derivedColoRev = coloRev === undefined && totRev !== undefined && pwrRev !== undefined ? totRev - pwrRev : undefined;
    const targetRev = coloRev ?? derivedColoRev ?? totRev;
    const targetRefs: PowerPpaCellRef[] =
      coloRev !== undefined && f.colocationLeaseRev
        ? [f.colocationLeaseRev.ref]
        : derivedColoRev !== undefined && f.totalCampusRev && f.powerPassThroughRev
          ? [f.totalCampusRev.ref, f.powerPassThroughRev.ref]
          : f.totalCampusRev
            ? [f.totalCampusRev.ref]
            : [];
    const targetName =
      coloRev !== undefined
        ? "Colocation/Lease Revenue"
        : derivedColoRev !== undefined
          ? "Implied Colocation/Lease Revenue (Total − Power Pass-Through)"
          : "Total Campus Revenue";

    if (targetRev !== undefined && targetRefs.length > 0) {
      let bestSum = 0;
      let bestDiff = Infinity;
      let bestGrp = gList[0]!;
      for (const grp of gList) {
        const s = grp.reduce((a, x) => a + (x.annualRent ?? 0), 0);
        const d = Math.abs(s - targetRev);
        if (d < bestDiff) {
          bestDiff = d;
          bestSum = s;
          bestGrp = grp;
        }
      }
      scheduleSumAnnualRent = bestSum;
      const mwSum = bestGrp.reduce((a, x) => a + (x.contractedMw ?? 0), 0);
      if (mwSum > 0) scheduleSumMw = mwSum;
      // RT175-13: Warn if inherited multi-sheet scale likely over-scaled an actual-dollar lease tab
      if (targetRev > 0 && bestSum / targetRev > 1e4) {
        warnings.push(
          `Lease schedule sum (${fmtMoney(bestSum, currency)}) is >10,000x ${targetName} (${fmtMoney(targetRev, currency)}) — check whether the lease tab is in actual dollars while the summary sheet is in $M.`,
        );
      }
      const tol = Math.max(matDollars, Math.abs(targetRev) * 0.005);
      checks.push({
        id: "PPPA-08A",
        kind: "PPPA_LEASE_SCHEDULE",
        category: "Hyperscale Tenant Lease & PPA Schedule",
        title: `Tenant Lease Schedule Sum Annual Rent = Reported ${targetName}`,
        status: bestDiff <= tol ? "PASS" : "FAIL",
        expectedValue: targetRev,
        actualValue: bestSum,
        unit: "MONEY",
        detail:
          bestDiff <= tol
            ? `${bestGrp.length} hyperscale leases sum to ${fmtMoney(bestSum, currency)}, tying to ${targetName} (${fmtMoney(targetRev, currency)}).`
            : `LEASE SCHEDULE BREAK: Sum of ${bestGrp.length} leases (${fmtMoney(bestSum, currency)}) vs ${targetName} (${fmtMoney(targetRev, currency)}).`,
        refs: [...targetRefs, ...bestGrp.slice(0, 4).map((x) => x.rentRef).filter(Boolean) as PowerPpaCellRef[]],
      });
      // RT175-02: Tie out Schedule Sum Contracted MW vs Reported Contracted IT Capacity (MW)!
      if (mw !== undefined && mw > 0 && mwSum > 0) {
        const mwDiff = Math.abs(mwSum - mw);
        const mwTol = Math.max(0.5, mw * 0.005);
        checks.push({
          id: "PPPA-08C",
          kind: "PPPA_LEASE_SCHEDULE",
          category: "Hyperscale Tenant Lease & PPA Schedule",
          title: "Tenant Lease Schedule Sum Contracted MW = Reported Contracted IT Capacity (MW)",
          status: mwDiff <= mwTol ? "PASS" : "FAIL",
          expectedValue: mw,
          actualValue: mwSum,
          unit: "MW",
          detail:
            mwDiff <= mwTol
              ? `${bestGrp.length} hyperscale leases sum to ${fmtMw(mwSum)}, tying to Contracted IT Capacity (${fmtMw(mw)}).`
              : `CAPACITY MW BREAK: Sum of lease schedule (${fmtMw(mwSum)}) vs Reported Contracted IT Capacity (${fmtMw(mw)}).`,
          refs: [f.contractedMw!.ref, ...bestGrp.slice(0, 4).map((x) => x.rentRef).filter(Boolean) as PowerPpaCellRef[]],
        });
      }
    } else {
      scheduleSumAnnualRent = gList[0]!.reduce((a, x) => a + (x.annualRent ?? 0), 0);
      const mwSum = gList[0]!.reduce((a, x) => a + (x.contractedMw ?? 0), 0);
      if (mwSum > 0) scheduleSumMw = mwSum;
    }

    // Single-tenant concentration (including 100% single-tenant!)
    let worstTenShare = -1;
    let worstTenName = "";
    let worstTenRefs: PowerPpaCellRef[] = [];
    for (const grp of gList) {
      const denom = targetRev && targetRev > 0 ? targetRev : grp.reduce((a, x) => a + (x.annualRent ?? 0), 0);
      if (denom <= 0) continue;
      const byTen = new Map<string, { display: string; amt: number; refs: PowerPpaCellRef[] }>();
      for (const l of grp) {
        const amt = l.annualRent ?? 0;
        const disp = l.tenantName.trim();
        if (!disp || amt <= 0 || /^(?:[-—–]+|n\/a|na|tbd|none|other|all\s+other|misc(?:ellaneous)?|unknown|various|multiple)$/i.test(disp)) continue;
        const key = disp.toLowerCase();
        const cur = byTen.get(key) ?? { display: disp, amt: 0, refs: [] };
        cur.amt += amt;
        if (l.rentRef && cur.refs.length < 4) cur.refs.push(l.rentRef);
        byTen.set(key, cur);
      }
      if (byTen.size >= 1) {
        for (const e of byTen.values()) {
          const sh = (e.amt / denom) * 100;
          if (sh > worstTenShare) {
            worstTenShare = sh;
            worstTenName = e.display;
            worstTenRefs = e.refs;
          }
        }
      }
    }
    if (worstTenName && worstTenShare >= 0) {
      maxTenantSharePct = worstTenShare;
      const st = maxTenantSharePct > 60.0 ? "FAIL" : maxTenantSharePct > 40.0 ? "WARN" : "PASS";
      checks.push({
        id: "PPPA-08B",
        kind: "PPPA_LEASE_SCHEDULE",
        category: "Hyperscale Tenant Lease & PPA Schedule",
        title: "Single-Hyperscaler Tenant Concentration Cap (<= 40.0% / Hard Cap 60.0%)",
        status: st,
        expectedValue: 40.0,
        actualValue: maxTenantSharePct,
        unit: "PCT",
        detail:
          st === "PASS"
            ? `Largest hyperscale tenant (${worstTenName}: ${fmtPct(maxTenantSharePct)}) is well diversified (<= 40.0%).`
            : st === "FAIL"
              ? `TENANT CONCENTRATION BREACH: ${worstTenName} accounts for ${fmtPct(maxTenantSharePct)} (> 60.0%) of lease revenue.`
              : `Elevated Single-Tenant Concentration: ${worstTenName} is ${fmtPct(maxTenantSharePct)} (> 40.0% target cap).`,
        refs: worstTenRefs,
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
      metrics: { leaseCount: leases.length, pppaScore: 0, pppaGrade: "N/A" },
      leases,
      checks: [],
      warnings: ["Detected Power-PPA keywords, but insufficient numeric metrics to evaluate ABS/PPA proofs."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let score = 100 - failCount * 15 - warningCount * 5;
  if (formulaErrors.length > 0 || negItems.length > 0) score = Math.min(score, 40);
  if (checks.some((c) => (c.id === "PPPA-05" || c.id === "PPPA-06" || c.id === "PPPA-01A" || c.id === "PPPA-02A") && c.status === "FAIL")) {
    score = Math.min(score, 55);
  }
  score = Math.max(0, Math.min(100, Math.round(score)));
  const pppaGrade: PowerPpaAbsMetrics["pppaGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: PowerPpaAbsReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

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
      contractedMw: mw,
      pueRatio: pue,
      powerDensityKwRack: density,
      colocationLeaseRev: coloRev,
      powerPassThroughRev: pwrRev,
      totalCampusRev: totRev,
      powerSupplyCost: pwrCost,
      campusOpex: opex,
      campusNoi: noi,
      noiMarginPct: compNoiMargin ?? repNoiMargin,
      ppaStrikePriceMwh: ppaStrike,
      wholesaleLmpMwh: lmp,
      ppaHedgeSpreadMwh: effSpread,
      takeOrPayPct: takeOrPay,
      annualDebtService: debtSvc,
      absDscrX: worstDscr,
      totalAbsDebt: debt,
      appraisedCampusVal: campusVal,
      absLtvPct: worstLtv,
      waLeaseTermYrs: waTerm,
      igTenantSharePct: igShare,
      leaseCount: leases.length,
      scheduleSumAnnualRent,
      scheduleSumMw,
      maxTenantSharePct,
      pppaScore: score,
      pppaGrade,
    },
    leases,
    checks,
    warnings,
  };
}

function escapeMd(s: string): string {
  // RT175-12: Neutralize CR/LF, control/BiDi chars, pipes, Markdown links & HTML tags
  return s
    .replace(/\r?\n/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[|[\]<>`]/g, (ch) => `\\${ch}`);
}

export function renderPowerPpaAbsMarkdown(report: PowerPpaAbsReport, engagement?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Data-Center Power-PPA, Nuclear-Colocation & Hyperscale Lease-ABS Audit (v${report.version})`,
    "",
    `- **Campus / ABS Issuer:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} | **Currency:** ${escapeMd(ccy)}`,
    `- **Integrity Score:** **${m.pppaScore}/100 (${m.pppaGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Power-PPA & Hyperscale ABS Metrics",
    `- **Contracted IT Load / PUE / Rack Density:** ${fmtMw(m.contractedMw)} | PUE ${fmtMult(m.pueRatio)} | ${fmtKw(m.powerDensityKwRack)}`,
    `- **Campus Revenue / NOI / Margin:** ${fmtMoney(m.totalCampusRev, ccy)} | NOI ${fmtMoney(m.campusNoi, ccy)} (${fmtPct(m.noiMarginPct)})`,
    `- **PPA Strike / Wholesale LMP / Spread:** ${fmtMwh(m.ppaStrikePriceMwh, ccy)} vs ${fmtMwh(m.wholesaleLmpMwh, ccy)} (Spread ${fmtMwh(m.ppaHedgeSpreadMwh, ccy)}) · Take-or-Pay ${fmtPct(m.takeOrPayPct)}`,
    `- **ABS Credit & Leverage:** DSCR ${fmtMult(m.absDscrX)} | LTV ${fmtPct(m.absLtvPct)} | Debt ${fmtMoney(m.totalAbsDebt, ccy)} | WA Term ${fmtYrs(m.waLeaseTermYrs)} | IG Share ${fmtPct(m.igTenantSharePct)}`,
    "",
    "## Verification Proof Ledger",
    "| ID | Proof | Status | Detail |",
    "| --- | --- | --- | --- |",
  ];
  for (const c of report.checks) {
    lines.push(`| ${escapeMd(c.id)} | ${escapeMd(c.title)} | **${c.status}** | ${escapeMd(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Audit Scope Notes");
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
  }
  return lines.join("\n");
}

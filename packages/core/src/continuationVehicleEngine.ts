/**
 * Crossfoot v18.9.0 — Enterprise Super-Engine #64:
 * Institutional Venture-Secondaries, GP-Led Continuation-Vehicle (CV) & NAV-Loan Waterfall Engine
 *
 * Audits institutional GP-led continuation funds, single/multi-asset continuation vehicles (CVs),
 * venture/PE secondaries & NAV-loan credit facilities across:
 *   - Reference NAV vs CV Purchase Price & Purchase Discount / (Premium) Bridge (CV-01A / CV-01)
 *   - Sources & Uses Capitalization Bridge: New Secondary LP + Rolling LP + GP Rollover + NAV Loan = Total CV Capitalization (CV-02A)
 *   - ILPA GP Alignment Proof: GP Rollover % of Crystallized Carry (>= 75% target / < 50% FAIL · CV-03A / CV-03)
 *   - LP Liquidity Election vs Status-Quo Rollover Split (CV-04A)
 *   - NAV-Loan Credit Facility: NAV-Loan LTV (<= 25% / > 40% FAIL · CV-05A / CV-05) & Interest/Cash Coverage (>= 2.0x / < 1.25x FAIL · CV-05B)
 *   - Fee & Carry Terms: Preferred Return Hurdle (>= 8.0% · CV-06A) & Base Carry Rate (<= 20% / > 25% FAIL · CV-06B)
 *   - Underlying Portfolio Company Schedule Tie-Out (CV-07A) & Single-Asset Concentration Cap (<= 35% / > 55% FAIL · CV-07B)
 *   - Formula Integrity & Non-Negative Domain Guards (CV-ERR, CV-NEG)
 */

import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface ContinuationVehicleAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Minimum GP Rollover (% of Crystallized Carry). Default 75.0% (Hard ILPA Alignment Breach < 50.0%). */
  minGpRolloverPct?: number;
  /** Maximum NAV-Loan LTV (% of CV NAV). Default 25.0% (Hard LTV Breach > 40.0%). */
  maxNavLtvPct?: number;
  /** Maximum CV Purchase Discount to Reference NAV (%). Default 20.0% (Hard Deep-Discount Conflict Flag > 35.0%). */
  maxCvDiscountPct?: number;
  /** Maximum CV Base Carried Interest Rate (%). Default 20.0% (Hard Fee-Stacking Breach > 25.0%). */
  maxCvCarryPct?: number;
  currency?: string;
}

export type ContinuationVehicleCheckKind =
  | "CV_PRICING_CAPITALIZATION"
  | "CV_GP_LP_ALIGNMENT"
  | "CV_NAV_LOAN_WATERFALL"
  | "CV_ASSET_SCHEDULE"
  | "CV_FORMULA_INTEGRITY";

export interface ContinuationVehicleCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface ContinuationVehicleCheck {
  id: string;
  kind: ContinuationVehicleCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULT" | "COUNT";
  detail: string;
  refs: ContinuationVehicleCellRef[];
}

export interface CvPortfolioAssetRow {
  assetName: string;
  sector?: string;
  vintageYear?: string;
  referenceNav?: number;
  cvTransferValue?: number;
  discountPct?: number;
  tableIdx?: number;
  ref?: ContinuationVehicleCellRef;
  valRef?: ContinuationVehicleCellRef;
  navRef?: ContinuationVehicleCellRef;
}

export interface ContinuationVehicleMetrics {
  referenceNav?: number;
  cvPurchasePrice?: number;
  purchaseDiscountPct?: number;
  newSecondaryLpCapital?: number;
  rollingLpEquity?: number;
  gpRolloverCapital?: number;
  navLoanDebt?: number;
  totalCvCapitalization?: number;
  crystallizedCarry?: number;
  gpRolloverPct?: number;
  lpLiquidityElectionPct?: number;
  lpStatusQuoRollPct?: number;
  navLoanLtvPct?: number;
  navLoanAnnualInterest?: number;
  cvCashFlowAvailable?: number;
  navLoanCoverageX?: number;
  prefReturnHurdlePct?: number;
  cvCarryRatePct?: number;
  assetCount: number;
  scheduleSumTransferVal?: number;
  maxAssetSharePct?: number;
  cvScore: number;
  cvGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface ContinuationVehicleReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: ContinuationVehicleMetrics;
  assets: CvPortfolioAssetRow[];
  checks: ContinuationVehicleCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: ContinuationVehicleCellRef;
  rawText?: string;
}

// RT176-14: Require CV / secondary / GP-rollover / LP-election / crystallized-carry primary anchor (not bare NAV-loan alone)
const CV_PRIMARY_ANCHOR_RE =
  /\bcontinuation[\s-]+(?:vehicle|fund)\b|\bgp[\s-]+led\s+(?:secondary|secondaries|cv|continuation)\b|\bcrystallized\s+carry\b|\bgp\s+(?:rollover|commit(?:ment)?)\b|\brolling\s+lp\b|\blp\s+liquidity\s+election\b|\bstatus[\s-]+quo\s+(?:rollover|option)\b|\bventure[\s-]+secondar|\bsecondary\s+(?:lp|investor|purchase\s+price)\b/i;

const CV_ANCHOR_PATTERNS: RegExp[] = [
  /\bcontinuation[\s-]+(?:vehicle|fund)\b|\bgp[\s-]+led\s+(?:secondary|secondaries|cv)\b/i,
  /\breference\s+nav\b|\bcv\s+(?:purchase\s+price|transfer\s+value|capitalization|carry)\b/i,
  /\bnew\s+secondary\s+lp\b|\brolling\s+lp\b|\bgp\s+rollover\b/i,
  /\bcrystallized\s+carry\b|\bcarry\s+rollover\b|\bpreferred\s+return\s+hurdle\b/i,
  /\blp\s+liquidity\s+election\b|\bstatus[\s-]+quo\s+roll/i,
  /\bnav[\s-]+loan\b|\bnav\s+facility\b|\bnav[\s-]+loan\s+ltv\b/i,
  /\bpurchase\s+discount\s+to\s+nav\b|\bsecondary\s+discount\b/i,
  /\bventure[\s-]+secondar|\btender\s+offer\b|\bfairness\s+opinion\b/i,
];

const NON_CV_EXCLUSION_PATTERNS: RegExp[] = [
  /\bplayer\s+payroll\b|\bstadium[\s-]+(?:financing|bond|dscr|ltv)\b|\bmatchday\s+&\s+ticketing\b/i,
  /\bpower\s+usage\s+effectiveness\b|\bnuclear[\s-]+colocation\b|\bppa\s+strike\b/i,
  /\beuler\s+hermes\b|\bus\s+exim\b|\boecd\s+cirr\b|\bexport[\s-]+credit\s+agency\b/i,
  /\blife[\s-]+settlement\b|\bmortality\s+table\b|\bnet\s+publisher(?:'s)?\s+share\b/i,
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
  return (cell.numFmt ?? "").toLowerCase().includes("%");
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

interface ParsedNumMeta {
  value: number;
  inlineSuffixScaled: boolean;
  isBps: boolean;
}

function getNumericCellMeta(cell: XlsxCellModel | undefined, allowMult = false): ParsedNumMeta | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, inlineSuffixScaled: false, isBps: false };
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || /^#/.test(s)) return null;
    if (allowMult) {
      const xM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*x$/i);
      if (xM) {
        const n = Number(xM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false };
      }
    }
    const p = parseFinancialNumber(s, { locale: "US" });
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
      if (c === 1 && matchCvField(txt) && r === 1) {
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
  | "referenceNav"
  | "cvPurchasePrice"
  | "purchaseDiscountPct"
  | "newSecondaryLpCapital"
  | "rollingLpEquity"
  | "gpRolloverCapital"
  | "navLoanDebt"
  | "totalCvCapitalization"
  | "crystallizedCarry"
  | "gpRolloverPct"
  | "lpLiquidityElectionPct"
  | "lpStatusQuoRollPct"
  | "navLoanLtvPct"
  | "navLoanAnnualInterest"
  | "cvCashFlowAvailable"
  | "navLoanCoverageX"
  | "prefReturnHurdlePct"
  | "cvCarryRatePct";

const MONEY_KEYS = new Set<FieldKey>([
  "referenceNav",
  "cvPurchasePrice",
  "newSecondaryLpCapital",
  "rollingLpEquity",
  "gpRolloverCapital",
  "navLoanDebt",
  "totalCvCapitalization",
  "crystallizedCarry",
  "navLoanAnnualInterest",
  "cvCashFlowAvailable",
]);

const PCT_KEYS = new Set<FieldKey>([
  "purchaseDiscountPct",
  "gpRolloverPct",
  "lpLiquidityElectionPct",
  "lpStatusQuoRollPct",
  "navLoanLtvPct",
  "prefReturnHurdlePct",
  "cvCarryRatePct",
]);

function matchCvField(label: string): { key: FieldKey } | null {
  const l = label.trim();
  if (!l || l.length > 130) return null;
  const hasPctOrBps = /%|\b(?:pct|percent|ratio|bps|share|rate|split|election)\b/i.test(l);
  // RT176-03: Block monetary/tax/fee/FX/distribution suffixes on ratio lines
  const hasMonetarySuffix =
    /\b(?:reserve|escrow|adjustment|bonus|penalty|shortfall|surplus|cushion|collateral|amount|balance|dollars?|proceeds|expense|cost|capital|equity|debt|loan|tax(?:es)?|withholding|fees?|repayment|clawback|distribution)\b|\(\s*(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)\s*(?:m|mm|mn|bn|b|k)?\s*\)/i.test(l);
  const hasNonMoneyLineGuard =
    /\b(?:reserve|escrow|cushion|shortfall|adjustment|bonus|penalty|amortization|paydown|repayment|issuance|swap|covenant|payable|receivable|allowance|tax(?:es)?|withholding|fees?|clawback|distribution|term|tenor|years?|yrs?|months?|mos?|ratio|ltv|coverage|hurdle|discount|spread|yield|maturity)\b/i.test(l);

  // Dimensionless percentages & multiples FIRST (RT176-06: ZERO trailing \b after ) or %!)
  if (/\b(?:(?:cv\s+)?purchase\s+discount(?:\s+to\s+nav)?|discount\s+to\s+(?:reference\s+)?nav|secondary\s+discount)(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "purchaseDiscountPct" };
  }
  if (
    (/\b(?:gp\s+(?:carry\s+)?rollover\s*(?:\(\s*%\s*\)|%|(?:pct|percent|ratio|share)\b)|gp\s+rollover\s+(?:\(\s*%\s*\)|%)\s+of\s+(?:crystallized\s+)?carry)/i.test(l) ||
      /^gp\s+(?:carry\s+)?rollover\s*(?:\(\s*%\s*\)|%)$/i.test(l)) &&
    !hasMonetarySuffix
  ) {
    return { key: "gpRolloverPct" };
  }
  if (/\b(?:lp\s+liquidity\s+election|selling\s+lp\s+(?:share|election)|cash[\s-]+out\s+election)(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|share|ratio)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "lpLiquidityElectionPct" };
  }
  if (/\b(?:(?:lp\s+)?status[\s-]+quo\s+roll(?:over)?|rolling\s+lp\s+(?:share|election|ratio)|lp\s+rollover\s+(?:share|election|rate))(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|share|ratio)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "lpStatusQuoRollPct" };
  }
  if (/\b(?:nav[\s-]+(?:loan|facility)\s+ltv|cv\s+ltv|facility\s+ltv|^ltv(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent)\b))?$)/i.test(l) && !/\b(?:reserve|escrow|adjustment|bonus|penalty|shortfall|surplus|cushion|collateral|amount|balance|dollars?|proceeds|expense|cost|capital|equity|tax(?:es)?|withholding|fees?|repayment|clawback|distribution)\b|\(\s*(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)\s*(?:m|mm|mn|bn|b|k)?\s*\)/i.test(l)) {
    return { key: "navLoanLtvPct" };
  }
  if (/\b(?:nav[\s-]+(?:loan|facility)\s+(?:interest\s+|cash[\s-]+flow\s+)?coverage|interest\s+coverage(?:\s+ratio)?|nav\s+icr)\b/i.test(l) && !/\b(?:reserve|escrow|adjustment|bonus|penalty|shortfall|surplus|cushion|collateral|amount|balance|dollars?|proceeds|expense|cost|capital|equity|tax(?:es)?|withholding|fees?|repayment|clawback|distribution)\b|\(\s*(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)\s*(?:m|mm|mn|bn|b|k)?\s*\)/i.test(l)) {
    return { key: "navLoanCoverageX" };
  }
  if (/\b(?:preferred\s+return(?:\s+hurdle)?|pref(?:erred)?\s+hurdle|lp\s+hurdle(?:\s+rate)?|hurdle\s+rate)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "prefReturnHurdlePct" };
  }
  if (
    (/\b(?:(?:cv|continuation\s+vehicle|base|gp)\s+carry\s+(?:rate|percentage|pct)\b|carried\s+interest\s+rate\b|(?:cv\s+)?carry\s*(?:\(\s*%\s*\)|%))|^carried\s+interest(?:\s*(?:\(\s*%\s*\)|%))?$/i.test(l)) &&
    !hasMonetarySuffix &&
    !/\bcrystallized\b/i.test(l)
  ) {
    return { key: "cvCarryRatePct" };
  }

  // Monetary fields (RT176-08: added institutional aliases!)
  if (/\b(?:reference\s+nav|prior\s+fund\s+nav|gross\s+reference\s+nav|underlying\s+nav|portfolio\s+nav)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "referenceNav" };
  }
  if (/\b(?:cv\s+(?:purchase\s+price|transfer\s+value|transaction\s+value)|continuation\s+(?:vehicle|fund)\s+purchase\s+price|secondary\s+purchase\s+price|transfer\s+price)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "cvPurchasePrice" };
  }
  if (/\b(?:new\s+secondary\s+lp(?:\s+(?:capital|equity|commitments?))?|lead\s+(?:secondary\s+|investor\s+)(?:lp\s+)?(?:capital|equity)|secondary\s+investor\s+(?:capital|equity)|new\s+lp\s+equity)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "newSecondaryLpCapital" };
  }
  if (/\b(?:rolling\s+lp(?:\s+(?:equity|capital|rollover))?|status[\s-]+quo\s+lp\s+(?:equity|capital))\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "rollingLpEquity" };
  }
  if (/\b(?:gp\s+rollover(?:\s+(?:capital|equity|commitment|carry))?|gp\s+(?:carry\s+)?reinvestment|gp\s+commit(?:ment)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "gpRolloverCapital" };
  }
  if (/\b(?:nav[\s-]+loan(?:\s+(?:debt|facility|balance|principal))?|nav\s+(?:credit\s+)?facility(?:\s+balance)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard && !/\b(?:interest|fee|cost|expense|service)\b/i.test(l)) {
    return { key: "navLoanDebt" };
  }
  if (/\b(?:total\s+(?:cv|continuation\s+(?:vehicle|fund))\s+(?:capitalization|sources|funding|size)|total\s+sources(?:\s+of\s+capital)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "totalCvCapitalization" };
  }
  if (/\b(?:crystallized\s+(?:gp\s+)?carry|gp\s+crystallized\s+carry|total\s+crystallized\s+carry)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "crystallizedCarry" };
  }
  if (/\b(?:nav[\s-]+loan\s+(?:annual\s+)?interest(?:\s+expense)?|(?:annual\s+)?nav\s+(?:facility\s+)?interest(?:\s+expense)?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "navLoanAnnualInterest" };
  }
  if (/\b(?:(?:cv|portfolio)\s+(?:annual\s+)?(?:cash\s+flow|distributions?)\s+available|available\s+portfolio\s+cash\s+flow|distributable\s+cash\s+flow)\b/i.test(l) && !hasPctOrBps && !/\b(?:reserve|escrow|cushion|shortfall|adjustment|bonus|penalty|amortization|paydown|repayment|issuance|swap|covenant|payable|receivable|allowance|tax(?:es)?|withholding|fees?|clawback|term|tenor|years?|yrs?|months?|mos?|ratio|ltv|coverage|hurdle|discount|spread|yield|maturity)\b/i.test(l)) {
    return { key: "cvCashFlowAvailable" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|asset|cv|fund|aggregate|combined|sub[\s-]*)?\s*total\b.*|consolidated\s+total\b.*|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  assets: CvPortfolioAssetRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: ContinuationVehicleAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const assets: CvPortfolioAssetRow[] = [];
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

  const anchorHits = CV_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = CV_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitTitle = /\bcontinuation[\s-]+(?:vehicle|fund)\b|\bgp[\s-]+led\s+(?:secondary|secondaries|cv)\b|\bventure[\s-]+secondar/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_CV_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;

  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\dE?)\b/i);
  if (pm) periodLabel = pm[1]!;

  let staleCount = 0;
  let assetTblIdx = 0;
  const seenAssetSigs = new Set<string>();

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

    // RT176-09: Scan cols 1..3 for sheetUsesDec (matching indented Pass 1 labels!)
    let decPctEvidence = 0;
    let wholePctEvidence = 0;
    for (let r = 1; r <= maxR; r++) {
      let labelCol = -1;
      let m: { key: FieldKey } | null = null;
      for (let lc = 1; lc <= Math.min(3, maxC); lc++) {
        const lbl = parseCellRawString(sheet.cells.get(`${colToLetter(lc)}${r}`));
        if (!lbl) continue;
        const cand = matchCvField(lbl);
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
        if (s && matchCvField(s)) {
          label = s;
          labelCol = lc;
          break;
        }
      }
      if (!label) continue;
      const matched = matchCvField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = maxC; c > labelCol; c--) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        const meta = getNumericCellMeta(cell, matched.key === "navLoanCoverageX");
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
          // RT176-12: Warn for both positive & negative unformatted decimals in [-1, 1] next to (%)
          if (explicitPct && !excelPct && !litPct && !meta.isBps && !labelBps && val !== 0 && Math.abs(val) <= 1) {
            warnings.push(
              `Unformatted decimal (${val}) next to percentage label "${label}" at ${sheet.name}!${addr} — treated as literal ${val}%; format cell as '%' if ${(val * 100).toFixed(1)}% was intended.`,
            );
          }
          val = normalizePctValue(val, excelPct, litPct, meta.isBps || labelBps, explicitPct ? false : sheetUsesDec);
        }
        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
        };
        break;
      }
    }

    // Pass 2: Underlying Portfolio Company / CV Asset Transfer Schedule (RT176-10: non-asset schedule guard in XLSX too, handling underscore sheet names like Fee_Schedule!)
    const nonAssetRe = /(?:^|[\s_\-/])(?:terms|advisor|fees?|expenses?|commissions?|sensitivity|scenario|returns|valuation[\s_]+summary|comparable|opex|capex|debt[\s_]+service|payroll|utilities|sources|uses)(?:$|[\s_\-/])/i;
    const isNonAssetSheet = nonAssetRe.test(sheet.name);
    for (let r = 1; r <= maxR && !isNonAssetSheet; r++) {
      let assetCol = -1;
      let secCol = -1;
      let vinCol = -1;
      let navCol = -1;
      let navHdr = "";
      let valCol = -1;
      let valHdr = "";
      let discCol = -1;

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (assetCol < 0 && /^(?:portfolio\s+company|company(?:\s+name)?|asset(?:\s+name)?|underlying\s+asset|investment)$/i.test(h)) assetCol = c;
        else if (secCol < 0 && /^(?:sector|industry|vertical|stage)$/i.test(h)) secCol = c;
        else if (vinCol < 0 && /^(?:vintage|vintage\s+year|year)$/i.test(h)) vinCol = c;
        else if (navCol < 0 && /\b(?:reference\s+nav|prior\s+nav|holding\s+nav|nav)\b/i.test(h) && !/%|\bpct|discount|ltv/i.test(h)) {
          navCol = c;
          navHdr = h;
        } else if (valCol < 0 && /\b(?:cv\s+transfer\s+value|transfer\s+value|purchase\s+price|cv\s+value|transaction\s+value)\b/i.test(h) && !/%|\bpct/i.test(h)) {
          valCol = c;
          valHdr = h;
        } else if (discCol < 0 && /\b(?:discount|premium)\b/i.test(h)) {
          discCol = c;
        }
      }

      if (assetCol > 0 && valCol > 0) {
        const parsed: CvPortfolioAssetRow[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nm = parseCellRawString(sheet.cells.get(`${colToLetter(assetCol)}${rr}`));
          if (!nm || isSummaryRowLabel(nm)) break;
          const valAddr = `${colToLetter(valCol)}${rr}`;
          const valCell = sheet.cells.get(valAddr);
          const valMeta = getNumericCellMeta(valCell);
          if (!valMeta) continue;
          const cvTransferValue = scaleMoneyValue(valMeta.value, valHdr, parseCellRawString(valCell), sheetScale, valMeta.inlineSuffixScaled);
          let referenceNav: number | undefined;
          let navRef: ContinuationVehicleCellRef | undefined;
          if (navCol > 0) {
            const navAddr = `${colToLetter(navCol)}${rr}`;
            const nc = sheet.cells.get(navAddr);
            const nmMeta = getNumericCellMeta(nc);
            if (nmMeta) {
              referenceNav = scaleMoneyValue(nmMeta.value, navHdr, parseCellRawString(nc), sheetScale, nmMeta.inlineSuffixScaled);
              navRef = { sheet: sheet.name, address: navAddr, label: `${nm} Reference NAV`, sourceKind: "xlsx" };
            }
          }
          let discountPct: number | undefined;
          if (discCol > 0) {
            const dc = sheet.cells.get(`${colToLetter(discCol)}${rr}`);
            const dm = getNumericCellMeta(dc);
            if (dm) discountPct = normalizePctValue(dm.value, isExcelNumericPercentFormat(dc), isLiteralPercentString(dc), dm.isBps, sheetUsesDec);
          }
          const valRef: ContinuationVehicleCellRef = { sheet: sheet.name, address: valAddr, label: `${nm} Transfer Value`, sourceKind: "xlsx" };
          parsed.push({
            assetName: nm,
            sector: secCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(secCol)}${rr}`)) || undefined : undefined,
            vintageYear: vinCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(vinCol)}${rr}`)) || undefined : undefined,
            referenceNav,
            cvTransferValue,
            discountPct,
            tableIdx: assetTblIdx,
            ref: valRef,
            valRef,
            navRef,
          });
        }
        if (parsed.length > 0) {
          const sig = parsed.map((x) => `${x.assetName.toLowerCase()}:${Math.round(x.cvTransferValue ?? 0)}`).sort().join("|");
          if (!seenAssetSigs.has(sig)) {
            seenAssetSigs.add(sig);
            assets.push(...parsed);
            assetTblIdx++;
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }

  return { fields, assets, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: ContinuationVehicleAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const assets: CvPortfolioAssetRow[] = [];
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

  const anchorHits = CV_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = CV_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitTitle = /\bcontinuation[\s-]+(?:vehicle|fund)\b|\bgp[\s-]+led\s+(?:secondary|secondaries|cv)\b|\bventure[\s-]+secondar/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_CV_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;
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
    // RT176-10: Shared non-asset schedule rejection + extract vintageYear & discountPct in PDF!
    const isNonAssetSchedule = /(?:^|[\s_\-/])(?:terms|advisor|fees?|expenses?|commissions?|sensitivity|scenario|returns|valuation[\s_]+summary|comparable|opex|capex|debt[\s_]+service|payroll|utilities|sources|uses)(?:$|[\s_\-/])/i.test(tableCtx);
    const hasAssetHeader =
      headers.some((h) => /^(?:portfolio\s+company|company(?:\s+name)?|asset(?:\s+name)?|underlying\s+asset|investment)$/i.test(h)) ||
      /\b(?:portfolio\s+compan|underlying\s+asset|cv\s+asset)\b/i.test(t.title ?? "");
    const secCol = headers.findIndex((h) => /^(?:sector|industry|vertical|stage)$/i.test(h));
    const vinCol = headers.findIndex((h) => /^(?:vintage|vintage\s+year|year)$/i.test(h));
    const navCol = headers.findIndex((h) => /\b(?:reference\s+nav|prior\s+nav|holding\s+nav|nav)\b/i.test(h) && !/%|\bpct|discount|ltv/i.test(h));
    const valCol = headers.findIndex((h) => /\b(?:cv\s+transfer\s+value|transfer\s+value|purchase\s+price|cv\s+value|transaction\s+value)\b/i.test(h) && !/%|\bpct/i.test(h));
    const discCol = headers.findIndex((h) => /\b(?:discount|premium)\b/i.test(h));

    if (valCol >= 0 && hasAssetHeader && !isNonAssetSchedule) {
      const explicitValSc = detectLabelScale(headers[valCol]!);
      const explicitNavSc = navCol >= 0 ? detectLabelScale(headers[navCol]!) : undefined;
      const parsed: CvPortfolioAssetRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;
        const vc = row.cells.find((c) => c.colIndex === valCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        if (!vc) continue;
        let cvTransferValue: number;
        if (vc.scaleSource === "banner" && explicitValSc !== undefined && explicitValSc !== tblScale) {
          cvTransferValue = (Number(vc.parsed.displayedValueMicro) / 1_000_000) * explicitValSc;
        } else {
          cvTransferValue = Number(vc.parsed.valueMicro) / 1_000_000;
          if (vc.parsed.scaleMultiplier <= 1n && vc.scaleSource !== "row_override") {
            cvTransferValue = scaleMoneyValue(cvTransferValue, headers[valCol]!, vc.rawText, tblScale, false);
          }
        }
        let referenceNav: number | undefined;
        let navRef: ContinuationVehicleCellRef | undefined;
        if (navCol >= 0) {
          const nc = row.cells.find((c) => c.colIndex === navCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
          if (nc) {
            if (nc.scaleSource === "banner" && explicitNavSc !== undefined && explicitNavSc !== tblScale) {
              referenceNav = (Number(nc.parsed.displayedValueMicro) / 1_000_000) * explicitNavSc;
            } else {
              referenceNav = Number(nc.parsed.valueMicro) / 1_000_000;
              if (nc.parsed.scaleMultiplier <= 1n && nc.scaleSource !== "row_override") {
                referenceNav = scaleMoneyValue(referenceNav, headers[navCol]!, nc.rawText, tblScale, false);
              }
            }
            navRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${navCol + 1}`, label: `${lbl} Reference NAV`, sourceKind: "pdf" };
          }
        }
        let discountPct: number | undefined;
        if (discCol >= 0) {
          const dc = row.cells.find((c) => c.colIndex === discCol && c.parsed);
          if (dc) {
            const disp = Number(dc.parsed.displayedValueMicro) / 1_000_000;
            discountPct = dc.parsed.isBps ? disp / 100 : disp;
          }
        }
        const secCell = secCol >= 0 ? row.cells.find((c) => c.colIndex === secCol) : undefined;
        const vinCell = vinCol >= 0 ? row.cells.find((c) => c.colIndex === vinCol) : undefined;
        const valRef: ContinuationVehicleCellRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${valCol + 1}`, label: `${lbl} Transfer Value`, sourceKind: "pdf" };
        parsed.push({
          assetName: lbl,
          sector: secCell?.rawText.trim() || undefined,
          vintageYear: vinCell?.rawText.trim() || undefined,
          referenceNav,
          cvTransferValue,
          discountPct,
          tableIdx: pdfTblIdx,
          ref: valRef,
          valRef,
          navRef,
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.assetName.toLowerCase()}:${Math.round(x.cvTransferValue ?? 0)}`).sort().join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          assets.push(...parsed);
          pdfTblIdx++;
        }
      }
    }

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const lbl = row.label.trim();
      const matched = matchCvField(lbl);
      if (!matched || fields[matched.key]) continue;
      // RT176-02: For MONEY_KEYS in PDF, skip YoY % / bps columns so dollar metrics never pick a trailing % column!
      const cell = MONEY_KEYS.has(matched.key)
        ? [...row.cells].reverse().find((c) => c.parsed !== undefined && !c.parsed.isPercent && !c.parsed.isBps)
        : [...row.cells].reverse().find((c) => c.parsed !== undefined);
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
        val = cell.parsed.isBps ? disp / 100 : disp;
      } else {
        val = Number(cell.parsed.displayedValueMicro) / 1_000_000;
      }
      if (!Number.isFinite(val)) continue;
      fields[matched.key] = {
        value: val,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cell.colIndex + 1}`, label: lbl, sourceKind: "pdf" },
        rawText: cell.rawText,
      };
    }
  }

  return { fields, assets, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

function finiteOpt(v: number | undefined, fallback: number): number {
  return v !== undefined && Number.isFinite(v) ? v : fallback;
}

export function runContinuationVehicleAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: ContinuationVehicleAuditOptions = {},
): ContinuationVehicleReport {
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 50_000));
  const pctTol = Math.max(0.05, finiteOpt(opts.pctTolerance, 0.25));
  const minGpRolloverPct = Math.max(25, Math.min(100, finiteOpt(opts.minGpRolloverPct, 75.0)));
  const maxNavLtvPct = Math.max(5, Math.min(60, finiteOpt(opts.maxNavLtvPct, 25.0)));
  const maxCvDiscountPct = Math.max(5, Math.min(50, finiteOpt(opts.maxCvDiscountPct, 20.0)));
  const maxCvCarryPct = Math.max(10, Math.min(35, finiteOpt(opts.maxCvCarryPct, 20.0)));

  const isXlsx = "sheets" in source;
  const bundle = isXlsx ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, assets, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = bundle;

  const extractedCount = Object.keys(f).length;
  if (!hasDomainAnchor || hasExclusionSignal || (extractedCount < 3 && assets.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { assetCount: 0, cvScore: 0, cvGrade: "N/A" },
      assets: [],
      checks: [],
      warnings: [
        hasExclusionSignal
          ? "Workbook appears to belong to a non-Continuation-Vehicle domain."
          : "No Institutional Venture-Secondaries, GP-Led Continuation-Vehicle (CV) or NAV-Loan schedule detected.",
      ],
    };
  }

  const checks: ContinuationVehicleCheck[] = [];

  if (formulaErrors.length > 0) {
    checks.push({
      id: "CV-ERR",
      kind: "CV_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Formula Errors on Continuation-Vehicle & NAV-Loan Sheets",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `${formulaErrors.length} Excel formula error(s) detected: ${formulaErrors.slice(0, 5).map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`,
      refs: formulaErrors.slice(0, 5).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code, sourceKind: "xlsx" })),
    });
  }

  const refNav = f.referenceNav?.value;
  const cvPrice = f.cvPurchasePrice?.value;
  const repDisc = f.purchaseDiscountPct?.value;
  const newLp = f.newSecondaryLpCapital?.value;
  const rollLp = f.rollingLpEquity?.value;
  const gpRoll = f.gpRolloverCapital?.value;
  const navDebt = f.navLoanDebt?.value;
  const totCap = f.totalCvCapitalization?.value;
  const crystCarry = f.crystallizedCarry?.value;
  const repGpRollPct = f.gpRolloverPct?.value;
  const lpLiqPct = f.lpLiquidityElectionPct?.value;
  const lpRollPct = f.lpStatusQuoRollPct?.value;
  const repLtv = f.navLoanLtvPct?.value;
  const navInt = f.navLoanAnnualInterest?.value;
  const cvCf = f.cvCashFlowAvailable?.value;
  const repCov = f.navLoanCoverageX?.value;
  const prefHurdle = f.prefReturnHurdlePct?.value;
  const cvCarry = f.cvCarryRatePct?.value;

  // CV-NEG: Non-negative & domain bounds (zero silent Math.abs masking!)
  const negItems: Array<{ name: string; val: number; ref: ContinuationVehicleCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Reference NAV", f.referenceNav, true],
    ["CV Purchase Price", f.cvPurchasePrice, true],
    ["New Secondary LP Capital", f.newSecondaryLpCapital, false],
    ["Rolling LP Equity", f.rollingLpEquity, false],
    ["GP Rollover Capital", f.gpRolloverCapital, false],
    ["NAV-Loan Debt", f.navLoanDebt, false],
    ["Total CV Capitalization", f.totalCvCapitalization, true],
    ["Crystallized Carry", f.crystallizedCarry, false],
    ["GP Rollover (%)", f.gpRolloverPct, false],
    ["LP Liquidity Election (%)", f.lpLiquidityElectionPct, false],
    ["LP Status-Quo Rollover (%)", f.lpStatusQuoRollPct, false],
    ["NAV-Loan LTV (%)", f.navLoanLtvPct, false],
    ["NAV-Loan Annual Interest", f.navLoanAnnualInterest, false],
    ["NAV-Loan Coverage (x)", f.navLoanCoverageX, false],
    ["Preferred Return Hurdle (%)", f.prefReturnHurdlePct, false],
    ["CV Carry Rate (%)", f.cvCarryRatePct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (!Number.isFinite(fld.value) || (strictPos ? fld.value <= 0 : fld.value < 0))) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const [label, fld] of [
    ["LP Liquidity Election (%)", f.lpLiquidityElectionPct],
    ["LP Status-Quo Rollover (%)", f.lpStatusQuoRollPct],
    ["Preferred Return Hurdle (%)", f.prefReturnHurdlePct],
  ] as Array<[string, ExtractedField | undefined]>) {
    if (fld && fld.value > 100.5 && !negItems.some((x) => x.ref === fld.ref)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const a of assets) {
    if (a.cvTransferValue !== undefined && a.cvTransferValue < 0 && a.valRef) negItems.push({ name: `${a.assetName} Transfer Value`, val: a.cvTransferValue, ref: a.valRef });
    // RT176-13: Cite navRef (not valRef!) for negative asset Reference NAV
    if (a.referenceNav !== undefined && a.referenceNav < 0 && (a.navRef || a.valRef)) negItems.push({ name: `${a.assetName} Reference NAV`, val: a.referenceNav, ref: (a.navRef ?? a.valRef)! });
  }
  if (negItems.length > 0) {
    checks.push({
      id: "CV-NEG",
      kind: "CV_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative & Continuation-Vehicle Domain Bounds (NAV, Capital, Elections & Carry)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // CV-01A / CV-01: Purchase Discount to Reference NAV = (Reference NAV - CV Purchase Price) / Reference NAV
  const rawDisc = refNav !== undefined && refNav > 0 && cvPrice !== undefined ? ((refNav - cvPrice) / refNav) * 100 : undefined;
  const compDisc = rawDisc !== undefined && Number.isFinite(rawDisc) ? rawDisc : undefined;
  if (repDisc !== undefined && compDisc !== undefined) {
    const diff = Math.abs(repDisc - compDisc);
    checks.push({
      id: "CV-01A",
      kind: "CV_PRICING_CAPITALIZATION",
      category: "CV Pricing & Sources/Uses Capitalization",
      title: "Purchase Discount to NAV (%) = (Reference NAV − CV Purchase Price) / Reference NAV",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compDisc,
      actualValue: repDisc,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Purchase Discount (${fmtPct(repDisc)}) ties to (${fmtMoney(refNav, currency)} − ${fmtMoney(cvPrice, currency)}) / ${fmtMoney(refNav, currency)} = ${fmtPct(compDisc)}.`
          : `DISCOUNT-TO-NAV BREAK: Reported (${fmtPct(repDisc)}) vs computed ${fmtPct(compDisc)}.`,
      refs: [f.purchaseDiscountPct!.ref, f.referenceNav!.ref, f.cvPurchasePrice!.ref],
    });
  }
  const worstDisc = repDisc !== undefined && compDisc !== undefined ? Math.max(repDisc, compDisc) : (compDisc ?? repDisc);
  if (worstDisc !== undefined) {
    const st = worstDisc > 35.0 ? "FAIL" : worstDisc > maxCvDiscountPct ? "WARN" : "PASS";
    checks.push({
      id: "CV-01",
      kind: "CV_PRICING_CAPITALIZATION",
      category: "CV Pricing & Sources/Uses Capitalization",
      title: `CV Purchase Discount Ceiling (<= ${maxCvDiscountPct.toFixed(1)}% / Deep-Discount LPAC Conflict > 35.0%)`,
      status: st,
      expectedValue: maxCvDiscountPct,
      actualValue: worstDisc,
      unit: "PCT",
      detail:
        st === "PASS"
          ? worstDisc < 0
            ? `CV transfer premium (${fmtPct(Math.abs(worstDisc))} above Reference NAV) exceeds par valuation.`
            : `CV transfer discount (${fmtPct(worstDisc)} vs Reference NAV) is within institutional fairness-opinion norms (<= ${fmtPct(maxCvDiscountPct)}).`
          : st === "FAIL"
            ? `DEEP-DISCOUNT LPAC CONFLICT: Transfer discount (${fmtPct(worstDisc)}) exceeds 35.0% — severe selling-LP valuation impairment.`
            : `Elevated Secondary Discount: ${fmtPct(worstDisc)} exceeds ${fmtPct(maxCvDiscountPct)} target cap.`,
      refs: [f.purchaseDiscountPct?.ref, f.referenceNav?.ref, f.cvPurchasePrice?.ref].filter(Boolean) as ContinuationVehicleCellRef[],
    });
  }

  // CV-02A: Total CV Capitalization = New Secondary LP + Rolling LP + GP Rollover + NAV Loan
  const capParts = [
    { v: newLp, r: f.newSecondaryLpCapital?.ref },
    { v: rollLp, r: f.rollingLpEquity?.ref },
    { v: gpRoll, r: f.gpRolloverCapital?.ref },
    { v: navDebt, r: f.navLoanDebt?.ref },
  ].filter((x) => x.v !== undefined);
  if (totCap !== undefined && capParts.length >= 2) {
    const sumCap = capParts.reduce((a, b) => a + b.v!, 0);
    const diff = Math.abs(totCap - sumCap);
    const tol = Math.max(matDollars, Math.abs(sumCap) * 0.005);
    checks.push({
      id: "CV-02A",
      kind: "CV_PRICING_CAPITALIZATION",
      category: "CV Pricing & Sources/Uses Capitalization",
      title: "Total CV Capitalization = New Secondary LP + Rolling LP + GP Rollover + NAV Loan",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: sumCap,
      actualValue: totCap,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total CV Capitalization (${fmtMoney(totCap, currency)}) ties to sum of funding sources (${fmtMoney(sumCap, currency)}).`
          : `CV SOURCES BREAK: Reported Capitalization (${fmtMoney(totCap, currency)}) vs sum of sources (${fmtMoney(sumCap, currency)}).`,
      refs: [f.totalCvCapitalization!.ref, ...capParts.map((x) => x.r!).filter(Boolean)],
    });
  }

  // CV-03A / CV-03: GP Rollover % of Crystallized Carry (ILPA GP-Led Alignment Standard)
  const rawGpRollPct = gpRoll !== undefined && crystCarry !== undefined && crystCarry > 0 ? (gpRoll / crystCarry) * 100 : undefined;
  const compGpRollPct = rawGpRollPct !== undefined && Number.isFinite(rawGpRollPct) ? rawGpRollPct : undefined;
  if (repGpRollPct !== undefined && compGpRollPct !== undefined) {
    const diff = Math.abs(repGpRollPct - compGpRollPct);
    checks.push({
      id: "CV-03A",
      kind: "CV_GP_LP_ALIGNMENT",
      category: "ILPA GP Alignment & LP Election Split",
      title: "GP Rollover (%) = GP Rollover Capital / Crystallized Carry",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compGpRollPct,
      actualValue: repGpRollPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `GP Rollover (${fmtPct(repGpRollPct)}) ties to ${fmtMoney(gpRoll, currency)} / ${fmtMoney(crystCarry, currency)} = ${fmtPct(compGpRollPct)}.`
          : `GP ROLLOVER BREAK: Reported (${fmtPct(repGpRollPct)}) vs computed ${fmtPct(compGpRollPct)}.`,
      refs: [f.gpRolloverPct!.ref, f.gpRolloverCapital!.ref, f.crystallizedCarry!.ref],
    });
  }
  const worstGpRollPct = repGpRollPct !== undefined && compGpRollPct !== undefined ? Math.min(repGpRollPct, compGpRollPct) : (compGpRollPct ?? repGpRollPct);
  if (worstGpRollPct !== undefined) {
    const st = worstGpRollPct < 50.0 ? "FAIL" : worstGpRollPct < minGpRolloverPct ? "WARN" : "PASS";
    checks.push({
      id: "CV-03",
      kind: "CV_GP_LP_ALIGNMENT",
      category: "ILPA GP Alignment & LP Election Split",
      title: `ILPA GP Carry Rollover Floor (>= ${minGpRolloverPct.toFixed(1)}% / Alignment Breach < 50.0%)`,
      status: st,
      expectedValue: minGpRolloverPct,
      actualValue: worstGpRollPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `GP rolls ${fmtPct(worstGpRollPct)} of crystallized carry into the CV — strong ILPA alignment (>= ${fmtPct(minGpRolloverPct)}).`
          : st === "FAIL"
            ? `ILPA GP ALIGNMENT BREACH: GP rolls only ${fmtPct(worstGpRollPct)} (< 50.0%) of crystallized carry — excessive cash-out conflict.`
            : `Sub-Target GP Rollover: ${fmtPct(worstGpRollPct)} is below ${fmtPct(minGpRolloverPct)} ILPA alignment standard.`,
      refs: [f.gpRolloverPct?.ref, f.gpRolloverCapital?.ref, f.crystallizedCarry?.ref].filter(Boolean) as ContinuationVehicleCellRef[],
    });
  }

  // CV-04A: LP Liquidity Election (%) + Status-Quo Rollover (%) = 100.0%
  if (lpLiqPct !== undefined && lpRollPct !== undefined) {
    const sumElect = lpLiqPct + lpRollPct;
    const diff = Math.abs(sumElect - 100.0);
    checks.push({
      id: "CV-04A",
      kind: "CV_GP_LP_ALIGNMENT",
      category: "ILPA GP Alignment & LP Election Split",
      title: "LP Election Reconciliation: Liquidity Election (%) + Status-Quo Rollover (%) = 100%",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: 100.0,
      actualValue: sumElect,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `LP elections sum cleanly to ${fmtPct(sumElect)} (Liquidity ${fmtPct(lpLiqPct)} + Status-Quo Roll ${fmtPct(lpRollPct)}).`
          : `LP ELECTION BREAK: Liquidity (${fmtPct(lpLiqPct)}) + Status-Quo Roll (${fmtPct(lpRollPct)}) = ${fmtPct(sumElect)} != 100.00%.`,
      refs: [f.lpLiquidityElectionPct!.ref, f.lpStatusQuoRollPct!.ref],
    });
  }

  // CV-05A / CV-05 / CV-05B: NAV-Loan LTV & Interest Coverage
  const ltvBase = cvPrice ?? refNav;
  const ltvBaseRef = f.cvPurchasePrice?.ref ?? f.referenceNav?.ref;
  const rawLtv = navDebt !== undefined && ltvBase !== undefined && ltvBase > 0 ? (navDebt / ltvBase) * 100 : undefined;
  const compLtv = rawLtv !== undefined && Number.isFinite(rawLtv) ? rawLtv : undefined;
  if (repLtv !== undefined && compLtv !== undefined) {
    const diff = Math.abs(repLtv - compLtv);
    checks.push({
      id: "CV-05A",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: "NAV-Loan LTV (%) = NAV-Loan Debt / CV Asset Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compLtv,
      actualValue: repLtv,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `NAV-Loan LTV (${fmtPct(repLtv)}) ties to ${fmtMoney(navDebt, currency)} / ${fmtMoney(ltvBase, currency)} = ${fmtPct(compLtv)}.`
          : `NAV-LOAN LTV BREAK: Reported (${fmtPct(repLtv)}) vs computed ${fmtPct(compLtv)}.`,
      refs: [f.navLoanLtvPct!.ref, f.navLoanDebt!.ref, ltvBaseRef!].filter(Boolean) as ContinuationVehicleCellRef[],
    });
  }
  const worstLtv = repLtv !== undefined && compLtv !== undefined ? Math.max(repLtv, compLtv) : (compLtv ?? repLtv);
  if (worstLtv !== undefined) {
    const st = worstLtv > 40.0 ? "FAIL" : worstLtv > maxNavLtvPct ? "WARN" : "PASS";
    checks.push({
      id: "CV-05",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: `NAV-Loan LTV Ceiling (<= ${maxNavLtvPct.toFixed(1)}% / Margin-Call Breach > 40.0%)`,
      status: st,
      expectedValue: maxNavLtvPct,
      actualValue: worstLtv,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `NAV-Loan LTV (${fmtPct(worstLtv)}) is comfortably within institutional fund-finance cap (<= ${fmtPct(maxNavLtvPct)}).`
          : st === "FAIL"
            ? `NAV-LOAN LTV BREACH: Leverage (${fmtPct(worstLtv)}) exceeds 40.0% hard cash-sweep / margin-call trigger.`
            : `Elevated NAV-Loan LTV: ${fmtPct(worstLtv)} exceeds ${fmtPct(maxNavLtvPct)} target cap.`,
      refs: [f.navLoanLtvPct?.ref, f.navLoanDebt?.ref, ltvBaseRef].filter(Boolean) as ContinuationVehicleCellRef[],
    });
  }

  // RT176-04: Never leak spoofed positive navLoanCoverageX when interest=0 or cashFlow<=0, and always emit CV-05C FAIL!
  const rawCov = cvCf !== undefined && navInt !== undefined && navInt > 0 ? cvCf / navInt : undefined;
  const compCov = rawCov !== undefined && Number.isFinite(rawCov) ? rawCov : undefined;
  const zeroIntWithNavDebt = navDebt !== undefined && navDebt > 0 && navInt !== undefined && navInt === 0;
  const negCfWithNavDebt = cvCf !== undefined && cvCf <= 0 && navDebt !== undefined && navDebt > 0;
  const worstCov = zeroIntWithNavDebt
    ? 0
    : negCfWithNavDebt
      ? compCov !== undefined && compCov < 0
        ? compCov
        : 0
      : repCov !== undefined && compCov !== undefined
        ? Math.min(repCov, compCov)
        : (compCov ?? repCov);
  if (zeroIntWithNavDebt && repCov !== undefined) {
    checks.push({
      id: "CV-05C",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: "NAV-Loan Coverage (x) = Available Portfolio Cash Flow / Annual NAV Interest",
      status: "FAIL",
      expectedValue: 0,
      actualValue: repCov,
      unit: "MULT",
      detail: `NAV-LOAN COVERAGE BREAK: Reported (${fmtMult(repCov)}) cannot be validated because Annual NAV Interest is $0 while NAV-Loan Debt is ${fmtMoney(navDebt, currency)}.`,
      refs: [f.navLoanCoverageX!.ref, f.navLoanAnnualInterest!.ref, f.navLoanDebt!.ref],
    });
  } else if (negCfWithNavDebt && repCov !== undefined && repCov > 0) {
    checks.push({
      id: "CV-05C",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: "NAV-Loan Coverage (x) = Available Portfolio Cash Flow / Annual NAV Interest",
      status: "FAIL",
      expectedValue: compCov ?? 0,
      actualValue: repCov,
      unit: "MULT",
      detail: `NAV-LOAN COVERAGE BREAK: Reported positive coverage (${fmtMult(repCov)}) contradicts negative/zero portfolio cash flow (${fmtMoney(cvCf, currency)}).`,
      refs: [f.navLoanCoverageX!.ref, f.cvCashFlowAvailable!.ref, f.navLoanDebt!.ref],
    });
  } else if (repCov !== undefined && compCov !== undefined) {
    const diff = Math.abs(repCov - compCov);
    checks.push({
      id: "CV-05C",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: "NAV-Loan Coverage (x) = Available Portfolio Cash Flow / Annual NAV Interest",
      status: diff <= 0.08 ? "PASS" : "FAIL",
      expectedValue: compCov,
      actualValue: repCov,
      unit: "MULT",
      detail:
        diff <= 0.08
          ? `NAV-Loan Coverage (${fmtMult(repCov)}) ties to ${fmtMoney(cvCf, currency)} / ${fmtMoney(navInt, currency)} = ${fmtMult(compCov)}.`
          : `NAV-LOAN COVERAGE BREAK: Reported (${fmtMult(repCov)}) vs computed ${fmtMult(compCov)}.`,
      refs: [f.navLoanCoverageX!.ref, f.cvCashFlowAvailable!.ref, f.navLoanAnnualInterest!.ref],
    });
  }
  if (zeroIntWithNavDebt) {
    checks.push({
      id: "CV-05B",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: "NAV-Loan Interest Coverage Floor (>= 2.00x / Cash-Trap Breach < 1.25x)",
      status: "FAIL",
      expectedValue: 2.0,
      actualValue: 0,
      unit: "MULT",
      detail: `ZERO NAV INTEREST WITH OUTSTANDING NAV LOAN: Annual Interest is $0 while NAV-Loan Debt is ${fmtMoney(navDebt, currency)}.`,
      refs: [f.navLoanAnnualInterest!.ref, f.navLoanDebt!.ref],
    });
  } else if (negCfWithNavDebt) {
    checks.push({
      id: "CV-05B",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: "NAV-Loan Interest Coverage Floor (>= 2.00x / Cash-Trap Breach < 1.25x)",
      status: "FAIL",
      expectedValue: 2.0,
      actualValue: compCov ?? 0,
      unit: "MULT",
      detail: `NEGATIVE/ZERO PORTFOLIO CASH FLOW WITH NAV LOAN: Distributable cash flow (${fmtMoney(cvCf, currency)}) cannot service ${fmtMoney(navDebt, currency)} NAV facility.`,
      refs: [f.cvCashFlowAvailable!.ref, f.navLoanDebt!.ref],
    });
  } else if (worstCov !== undefined) {
    const st = worstCov < 1.25 ? "FAIL" : worstCov < 2.0 ? "WARN" : "PASS";
    checks.push({
      id: "CV-05B",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: "NAV-Loan Interest Coverage Floor (>= 2.00x / Cash-Trap Breach < 1.25x)",
      status: st,
      expectedValue: 2.0,
      actualValue: worstCov,
      unit: "MULT",
      detail:
        st === "PASS"
          ? `NAV-Loan Coverage (${fmtMult(worstCov)}) provides strong distribution buffer (>= 2.00x).`
          : st === "FAIL"
            ? `NAV-LOAN COVERAGE BREACH: Interest coverage (${fmtMult(worstCov)}) fell below 1.25x PIK/cash-trap trigger.`
            : `Tight NAV-Loan Coverage: ${fmtMult(worstCov)} is below 2.00x target cushion.`,
      refs: [f.navLoanCoverageX?.ref, f.cvCashFlowAvailable?.ref, f.navLoanAnnualInterest?.ref].filter(Boolean) as ContinuationVehicleCellRef[],
    });
  }

  // CV-06A / CV-06B: Preferred Return Hurdle & Base Carry Rate
  if (prefHurdle !== undefined) {
    const st = prefHurdle < 6.0 ? "FAIL" : prefHurdle < 8.0 ? "WARN" : "PASS";
    checks.push({
      id: "CV-06A",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: "LP Preferred Return Hurdle Floor (>= 8.0% / Sub-Market Hurdle < 6.0%)",
      status: st,
      expectedValue: 8.0,
      actualValue: prefHurdle,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Preferred Return Hurdle (${fmtPct(prefHurdle)}) aligns with institutional CV waterfall standards (>= 8.0%).`
          : st === "FAIL"
            ? `SUB-MARKET HURDLE BREACH: Preferred Return (${fmtPct(prefHurdle)}) is below 6.0% minimum LP protection.`
            : `Below-8% Hurdle: Preferred Return (${fmtPct(prefHurdle)}) is below standard 8.0% institutional pref.`,
      refs: [f.prefReturnHurdlePct!.ref],
    });
  }
  if (cvCarry !== undefined) {
    const st = cvCarry > 25.0 ? "FAIL" : cvCarry > maxCvCarryPct ? "WARN" : "PASS";
    checks.push({
      id: "CV-06B",
      kind: "CV_NAV_LOAN_WATERFALL",
      category: "NAV-Loan Credit & Carry Waterfall Terms",
      title: `CV Base Carried Interest Cap (<= ${maxCvCarryPct.toFixed(1)}% / Fee-Stacking Breach > 25.0%)`,
      status: st,
      expectedValue: maxCvCarryPct,
      actualValue: cvCarry,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `CV Base Carry (${fmtPct(cvCarry)}) is within institutional GP-led secondary norms (<= ${fmtPct(maxCvCarryPct)}).`
          : st === "FAIL"
            ? `EXCESSIVE CARRY BREACH: CV Carry (${fmtPct(cvCarry)}) exceeds 25.0% hard cap.`
            : `Elevated CV Carry: ${fmtPct(cvCarry)} exceeds ${fmtPct(maxCvCarryPct)} target cap.`,
      refs: [f.cvCarryRatePct!.ref],
    });
  }

  // CV-07A / CV-07B: Portfolio Company Transfer Schedule Tie-Out & Single-Asset Concentration
  let scheduleSumTransferVal: number | undefined;
  let maxAssetSharePct: number | undefined;

  if (assets.length > 0) {
    const groups = new Map<number, CvPortfolioAssetRow[]>();
    for (const a of assets) {
      const k = a.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(a);
      groups.set(k, arr);
    }
    const gList = [...groups.values()];

    const targetVal = cvPrice ?? refNav;
    const targetRef = f.cvPurchasePrice?.ref ?? f.referenceNav?.ref;
    const targetLbl = cvPrice !== undefined ? "CV Purchase Price" : "Reference NAV";

    if (targetVal !== undefined && targetRef) {
      let bestSum = 0;
      let bestDiff = Infinity;
      let bestGrp = gList[0]!;
      for (const grp of gList) {
        const s = grp.reduce((acc, x) => acc + (x.cvTransferValue ?? 0), 0);
        const d = Math.abs(s - targetVal);
        if (d < bestDiff) {
          bestDiff = d;
          bestSum = s;
          bestGrp = grp;
        }
      }
      scheduleSumTransferVal = bestSum;
      if (targetVal > 0 && bestSum / targetVal > 1e4) {
        warnings.push(
          `Asset transfer schedule sum (${fmtMoney(bestSum, currency)}) is >10,000x ${targetLbl} (${fmtMoney(targetVal, currency)}) — check whether the asset tab is in actual dollars while the summary sheet is in $M.`,
        );
      }
      const tol = Math.max(matDollars, Math.abs(targetVal) * 0.005);
      checks.push({
        id: "CV-07A",
        kind: "CV_ASSET_SCHEDULE",
        category: "Underlying Portfolio Company Schedule",
        title: `Portfolio Company Schedule Sum Transfer Value = Reported ${targetLbl}`,
        status: bestDiff <= tol ? "PASS" : "FAIL",
        expectedValue: targetVal,
        actualValue: bestSum,
        unit: "MONEY",
        detail:
          bestDiff <= tol
            ? `${bestGrp.length} portfolio asset(s) sum to ${fmtMoney(bestSum, currency)}, tying to ${targetLbl} (${fmtMoney(targetVal, currency)}).`
            : `CV ASSET SCHEDULE BREAK: Sum of ${bestGrp.length} asset(s) (${fmtMoney(bestSum, currency)}) vs ${targetLbl} (${fmtMoney(targetVal, currency)}).`,
        refs: [targetRef, ...bestGrp.slice(0, 4).map((x) => x.valRef).filter(Boolean) as ContinuationVehicleCellRef[]],
      });
      // RT176-05: Also tie out Asset Schedule Sum Reference NAV vs Reported Reference NAV (CV-07C)
      const navRows = bestGrp.filter((x) => x.referenceNav !== undefined);
      if (refNav !== undefined && navRows.length > 0) {
        const sumNav = navRows.reduce((acc, x) => acc + (x.referenceNav ?? 0), 0);
        const navDiff = Math.abs(sumNav - refNav);
        const navTol = Math.max(matDollars, Math.abs(refNav) * 0.005);
        checks.push({
          id: "CV-07C",
          kind: "CV_ASSET_SCHEDULE",
          category: "Underlying Portfolio Company Schedule",
          title: "Portfolio Company Schedule Sum Reference NAV = Reported Reference NAV",
          status: navDiff <= navTol ? "PASS" : "FAIL",
          expectedValue: refNav,
          actualValue: sumNav,
          unit: "MONEY",
          detail:
            navDiff <= navTol
              ? `${navRows.length} portfolio asset(s) sum to ${fmtMoney(sumNav, currency)} Reference NAV, tying to Reported Reference NAV (${fmtMoney(refNav, currency)}).`
              : `REFERENCE NAV SCHEDULE BREAK: Sum of ${navRows.length} asset(s) (${fmtMoney(sumNav, currency)}) vs Reported Reference NAV (${fmtMoney(refNav, currency)}).`,
          refs: [f.referenceNav!.ref, ...navRows.slice(0, 4).map((x) => x.navRef ?? x.valRef).filter(Boolean) as ContinuationVehicleCellRef[]],
        });
      }
    } else {
      scheduleSumTransferVal = gList[0]!.reduce((acc, x) => acc + (x.cvTransferValue ?? 0), 0);
    }

    // Single-Asset Concentration (including 100% single-asset concentration!)
    let worstShare = -1;
    let worstName = "";
    let worstRefs: ContinuationVehicleCellRef[] = [];
    for (const grp of gList) {
      const denom = targetVal && targetVal > 0 ? targetVal : grp.reduce((acc, x) => acc + (x.cvTransferValue ?? 0), 0);
      if (denom <= 0) continue;
      const byAsset = new Map<string, { display: string; amt: number; refs: ContinuationVehicleCellRef[] }>();
      for (const a of grp) {
        const amt = a.cvTransferValue ?? 0;
        const disp = a.assetName.trim();
        if (!disp || amt <= 0 || /^(?:[-—–]+|n\/a|na|tbd|none|other|all\s+other|misc(?:ellaneous)?|unknown|various|multiple)$/i.test(disp)) continue;
        const key = disp.toLowerCase();
        const cur = byAsset.get(key) ?? { display: disp, amt: 0, refs: [] };
        cur.amt += amt;
        if (a.valRef && cur.refs.length < 4) cur.refs.push(a.valRef);
        byAsset.set(key, cur);
      }
      if (byAsset.size >= 1) {
        for (const e of byAsset.values()) {
          const sh = (e.amt / denom) * 100;
          if (sh > worstShare) {
            worstShare = sh;
            worstName = e.display;
            worstRefs = e.refs;
          }
        }
      }
    }
    if (worstName && worstShare >= 0) {
      maxAssetSharePct = worstShare;
      const st = maxAssetSharePct > 55.0 ? "FAIL" : maxAssetSharePct > 35.0 ? "WARN" : "PASS";
      checks.push({
        id: "CV-07B",
        kind: "CV_ASSET_SCHEDULE",
        category: "Underlying Portfolio Company Schedule",
        title: "Single-Portfolio-Company Concentration Cap (<= 35.0% / Concentrated CV > 55.0%)",
        status: st,
        expectedValue: 35.0,
        actualValue: maxAssetSharePct,
        unit: "PCT",
        detail:
          st === "PASS"
            ? `Largest portfolio company (${worstName}: ${fmtPct(maxAssetSharePct)}) is well diversified (<= 35.0%).`
            : st === "FAIL"
              ? `SINGLE-ASSET CONCENTRATION RISK: ${worstName} represents ${fmtPct(maxAssetSharePct)} (> 55.0%) of CV transfer value.`
              : `Elevated Single-Asset Concentration: ${worstName} is ${fmtPct(maxAssetSharePct)} (> 35.0% target cap).`,
        refs: worstRefs,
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
      metrics: { assetCount: assets.length, cvScore: 0, cvGrade: "N/A" },
      assets,
      checks: [],
      warnings: ["Detected Continuation-Vehicle keywords, but insufficient numeric metrics to evaluate CV proofs."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let score = 100 - failCount * 15 - warningCount * 5;
  if (formulaErrors.length > 0 || negItems.length > 0) score = Math.min(score, 40);
  if (checks.some((c) => (c.id === "CV-02A" || c.id === "CV-03" || c.id === "CV-05" || c.id === "CV-05B") && c.status === "FAIL")) {
    score = Math.min(score, 55);
  }
  score = Math.max(0, Math.min(100, Math.round(score)));
  const cvGrade: ContinuationVehicleMetrics["cvGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: ContinuationVehicleReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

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
      referenceNav: refNav,
      cvPurchasePrice: cvPrice,
      purchaseDiscountPct: worstDisc,
      newSecondaryLpCapital: newLp,
      rollingLpEquity: rollLp,
      gpRolloverCapital: gpRoll,
      navLoanDebt: navDebt,
      totalCvCapitalization: totCap,
      crystallizedCarry: crystCarry,
      gpRolloverPct: worstGpRollPct,
      lpLiquidityElectionPct: lpLiqPct,
      lpStatusQuoRollPct: lpRollPct,
      navLoanLtvPct: worstLtv,
      navLoanAnnualInterest: navInt,
      cvCashFlowAvailable: cvCf,
      navLoanCoverageX: worstCov,
      prefReturnHurdlePct: prefHurdle,
      cvCarryRatePct: cvCarry,
      assetCount: assets.length,
      scheduleSumTransferVal,
      maxAssetSharePct,
      cvScore: score,
      cvGrade,
    },
    assets,
    checks,
    warnings,
  };
}

function escapeMd(s: string): string {
  // RT176-11: Normalize \r?\n|\r to space, strip lone surrogates & control/BiDi chars, escape backslash BEFORE pipe/brackets!
  return s
    .replace(/\r?\n|\r/g, " ")
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\\|[\]<>`]/g, (ch) => `\\${ch}`);
}

export function renderContinuationVehicleMarkdown(report: ContinuationVehicleReport, engagement?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Venture-Secondaries, GP-Led Continuation-Vehicle (CV) & NAV-Loan Audit (v${report.version})`,
    "",
    `- **Continuation Vehicle / Sponsor:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} | **Currency:** ${escapeMd(ccy)}`,
    `- **Integrity Score:** **${m.cvScore}/100 (${m.cvGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## CV Pricing, GP Alignment & NAV-Loan Metrics",
    `- **Reference NAV / CV Purchase Price / Discount:** ${fmtMoney(m.referenceNav, ccy)} | ${fmtMoney(m.cvPurchasePrice, ccy)} | Discount ${fmtPct(m.purchaseDiscountPct)}`,
    `- **Capitalization / GP Rollover / LP Elections:** Cap ${fmtMoney(m.totalCvCapitalization, ccy)} | GP Roll ${fmtPct(m.gpRolloverPct)} | LP Liq ${fmtPct(m.lpLiquidityElectionPct)} / Roll ${fmtPct(m.lpStatusQuoRollPct)}`,
    `- **NAV-Loan Credit & Waterfall:** LTV ${fmtPct(m.navLoanLtvPct)} | Coverage ${fmtMult(m.navLoanCoverageX)} | Pref Hurdle ${fmtPct(m.prefReturnHurdlePct)} | Carry ${fmtPct(m.cvCarryRatePct)}`,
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

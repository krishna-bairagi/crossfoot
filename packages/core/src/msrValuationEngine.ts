import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface MsrValuationAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum MSR Financing Facility Advance Rate (% of MSR Fair Value). Default 70.0% (Hard margin-call breach > 85.0%). */
  maxAdvanceRatePct?: number;
  /** Maximum 60+ Day Serious Delinquency Rate (%). Default 4.0% (Hard FAIL > 8.0%). */
  maxDq60Pct?: number;
  /** Maximum Annualized Constant Prepayment Rate (CPR %). Default 25.0% (Burnout / rapid runoff watch). */
  maxCprPct?: number;
  /** Minimum Agency Tangible Net Worth / Total Assets Ratio (%). Default 6.0% (FHFA / Fannie / Freddie eligibility floor). */
  minNetWorthRatioPct?: number;
  currency?: string;
}

export type MsrValuationCheckKind =
  | "MSR_UPB_VALUATION"
  | "MSR_ECONOMICS_NOI"
  | "MSR_ROLLFORWARD_FINANCING"
  | "MSR_AGENCY_COVENANTS"
  | "MSR_PREPAY_HEDGE"
  | "MSR_COHORT_SCHEDULE"
  | "MSR_FORMULA_INTEGRITY";

export interface MsrValuationCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface MsrValuationCheck {
  id: string;
  kind: MsrValuationCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "BPS" | "MULT" | "PER_LOAN" | "COUNT";
  detail: string;
  refs: MsrValuationCellRef[];
}

export interface MsrAgencyCohort {
  agency: string;
  upb?: number;
  loanCount?: number;
  wacPct?: number;
  netServicingFeeBps?: number;
  cprPct?: number;
  pricePctUpb?: number;
  multipleX?: number;
  fairValue?: number;
  tableIdx?: number;
  ref?: MsrValuationCellRef;
  upbRef?: MsrValuationCellRef;
  fvRef?: MsrValuationCellRef;
}

export interface MsrValuationMetrics {
  totalUpb?: number;
  agencyUpb?: number;
  nonAgencyUpb?: number;
  loanCount?: number;
  msrFairValue?: number;
  msrPricePctUpb?: number;
  grossServicingFeeBps?: number;
  gFeeOrExcessBps?: number;
  netServicingFeeBps?: number;
  msrMultipleX?: number;
  annualServicingFeeRev?: number;
  ancillaryFeeRev?: number;
  avgEscrowBalance?: number;
  escrowEarningsRatePct?: number;
  escrowFloatIncome?: number;
  totalServicingRevenue?: number;
  costPerLoan?: number;
  directServicingCost?: number;
  netServicingNoi?: number;
  begMsrFairValue?: number;
  msrAdditions?: number;
  msrRunoffAmort?: number;
  msrValuationAdj?: number;
  msrBulkSales?: number;
  drawnMsrDebt?: number;
  advanceRatePct?: number;
  servicingAdvances?: number;
  advanceFacilityCapacity?: number;
  tangibleNetWorth?: number;
  unrestrictedLiquidity?: number;
  totalAssets?: number;
  netWorthRatioPct?: number;
  wacPct?: number;
  pmmsRatePct?: number;
  cprPct?: number;
  discountRatePct?: number;
  dq60Pct?: number;
  msrDv01?: number;
  hedgeDv01?: number;
  netDv01?: number;
  hedgeRatioPct?: number;
  cohortCount: number;
  cohortSumUpb?: number;
  cohortSumFairValue?: number;
  msrScore: number;
  msrGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface MsrValuationReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: MsrValuationMetrics;
  cohorts: MsrAgencyCohort[];
  checks: MsrValuationCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: MsrValuationCellRef;
  rawText?: string;
}

const MSR_ANCHOR_PATTERNS: RegExp[] = [
  /\bmortgage[\s-]+servicing\s+rights?\b|\bmsr\s+(?:valuation|fair\s+value|portfolio|multiple|financing|advance|price)\b/i,
  /\bunpaid\s+principal\s+balance\b|\b(?:total|agency|servicing|msr|portfolio)\s+(?:servicing\s+|msr\s+)?upb\b/i,
  /\b(?:gross|net)\s+servicing\s+fee\b/i,
  /\bescrow\s+float\b|\baverage\s+escrow\s+balance\b|\bearnings\s+credit\s+rate\b/i,
  /\bcost[\s-]+to[\s-]+service\b|\bcost\s+per\s+loan\b/i,
  /\bservicing\s+advances?\b|\bmsr\s+financing\s+facility\b|\bmsr\s+advance\s+rate\b/i,
  /\bfhfa\b|\bfannie\s+mae\b|\bfreddie\s+mac\b|\bginnie\s+mae\b/i,
  /\bmsr\s+multiple\b|\bmsr\s+dv01\b|\bnet\s+servicing\s+(?:noi|income)\b/i,
  /\bconstant\s+prepayment\s+rate\b|\bcpr\b/i,
];

const NON_MSR_EXCLUSION_PATTERNS: RegExp[] = [
  /\bautocall(?:able)?\b|\bequity[\s-]+linked\s+note|\bknock[\s-]+in\s+barrier\b/i,
  /\btimberland\b|\btimo\b|\bstanding\s+timber\b|\bstumpage\b/i,
  /\bcatastrophe\s+bond\b|\bcat\s+bond\b|\battachment\s+point\b/i,
  /\bstudent\s+loan\b|\bffelp\b|\bspecial\s+allowance\s+payment\b/i,
  /\bcredit\s+card\s+master\s+trust\b|\bmonthly\s+payment\s+rate\b/i,
  /\bwhole\s+business\s+securit|\bsystemwide\s+sales\b/i,
  /\bsaas\s+arr\b|\bnet\s+dollar\s+retention\b|\bltv\s*\/\s*cac\b/i,
  /\bproof[\s-]+of[\s-]+reserves\b|\bmerkle\s+root\b/i,
];

function colToLetter(col: number): string {
  let c = col;
  let s = "";
  while (c > 0) {
    const rem = (c - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s || "A";
}

function escapeMd(s: string): string {
  return s
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\|/g, "\\|")
    .replace(/\r?\n/g, " ")
    .trim();
}

function ccySymbol(ccy: string): string {
  switch (ccy) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "CHF": return "CHF ";
    default: return `${ccy} `;
  }
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  const neg = v < 0;
  const a = Math.abs(v);
  const body =
    a >= 1e12 ? `${(a / 1e12).toFixed(2)}T`
    : a >= 1e9 ? `${(a / 1e9).toFixed(2)}B`
    : a >= 1e6 ? `${(a / 1e6).toFixed(2)}M`
    : a >= 1e3 ? `${(a / 1e3).toFixed(2)}K`
    : a.toFixed(2);
  return `${neg ? "-" : ""}${sym}${body}`;
}

function fmtPct(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(2)}%`;
}

function fmtBps(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(1)} bps`;
}

function fmtMult(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(2)}x`;
}

function detectCurrency(text: string, fallback = "USD"): string {
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bNZD\b|NZ\$/.test(text)) return "NZD";
  if (/\bHKD\b|HK\$/.test(text)) return "HKD";
  if (/\bSGD\b|S\$/.test(text)) return "SGD";
  if (/\bCAD\b|C\$/.test(text)) return "CAD";
  if (/\bAUD\b|A\$/.test(text)) return "AUD";
  const isoMatch = text.match(/\b(SEK|NOK|DKK|CNY|INR|KRW|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/);
  if (isoMatch) return isoMatch[1]!;
  if (/\bUSD\b|\$/.test(text)) return "USD";
  return fallback;
}

function isWorkbook(src: XlsxWorkbookModel | PdfExtractionResult): src is XlsxWorkbookModel {
  return "sheets" in src && Array.isArray((src as XlsxWorkbookModel).sheets);
}

function parseCellRawString(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  return v === null || v === undefined ? "" : String(v).trim();
}

function getNumericCellMeta(cell: XlsxCellModel | undefined): { value: number; isBps: boolean; inlineSuffixScaled: boolean } | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, isBps: Boolean(cell.isBpsFmt), inlineSuffixScaled: Boolean(cell.inlineSuffixScaled) };
  }
  if (typeof v === "string") {
    const cleaned = v.trim();
    if (!cleaned || /^[-—–]+$|^(?:n\/a|na|tbd|none)$/i.test(cleaned)) return undefined;
    const mMult = cleaned.match(/^([+-]?\d+(?:\.\d+)?)\s*x$/i);
    if (mMult) return { value: Number(mMult[1]), isBps: false, inlineSuffixScaled: false };
    const p = parseFinancialNumber(cleaned);
    if (p) {
      return {
        value: Number(p.valueMicro) / 1_000_000,
        isBps: p.isBps,
        inlineSuffixScaled: p.scaleMultiplier > 1n,
      };
    }
  }
  return undefined;
}

function isExcelNumericPercentFormat(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v !== "number") return false;
  return Boolean(cell.isPercentFmt || (cell.numFmt && /%/.test(cell.numFmt)));
}

function isLiteralPercentString(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  return typeof v === "string" && /%\s*$/.test(v.trim());
}

function detectSheetScale(sheet: XlsxSheetModel): number {
  const maxR = Math.min(sheet.rowCount, 6);
  const maxC = Math.min(sheet.colCount, 6);
  const checkText = (txt: string): number | undefined => {
    const clean = txt.trim();
    if (!clean || clean.length > 140) return undefined;
    if (/\b(?:thousands?|millions?|billions?)\s+of\s+(?:loans?|borrowers?|units?)\b/i.test(clean)) return undefined;
    const detected = detectScaleBanner(clean);
    if (detected && detected > 1n) return Number(detected);
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|hkd|sgd|chf|jpy|inr|krw|sek|nok|dkk|cny|zar|brl|mxn|twd|pln|aed|sar)?\s*(?:in\s+)?(?:billions?|bn|b)\s*\)/i.test(clean)) return 1_000_000_000;
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|hkd|sgd|chf|jpy|inr|krw|sek|nok|dkk|cny|zar|brl|mxn|twd|pln|aed|sar)?\s*(?:in\s+)?(?:millions?|mm|m)\s*\)/i.test(clean)) return 1_000_000;
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|hkd|sgd|chf|jpy|inr|krw|sek|nok|dkk|cny|zar|brl|mxn|twd|pln|aed|sar)?\s*(?:in\s+)?(?:thousands?|000s?|k)\s*\)/i.test(clean)) return 1_000;
    return undefined;
  };
  for (let r = 1; r <= maxR; r++) {
    // RT168-12: Never latch sheet-wide scale from a single metric row (e.g. "MSR DV01 ($K)" or "Total Servicing UPB ($B)")!
    const colA = parseCellRawString(sheet.cells.get(`A${r}`));
    if (colA && matchMsrField(colA) !== null) continue;
    for (let c = 1; c <= maxC; c++) {
      const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      const sc = checkText(s);
      if (sc) return sc;
    }
  }
  return 1;
}

function detectLabelScale(label: string): number | undefined {
  const ccyTok = `(?:(?:us|ca|au|nz|hk|s)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|hkd|sgd|chf|jpy|inr|krw|sek|nok|dkk|cny|zar|brl|mxn|twd|pln|aed|sar)`;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:${ccyTok}\\s*)?(?:billions?|bn|b)\\s*\\)|\\b(?:in\\s+billions?)\\b`, "i").test(label)) {
    return 1_000_000_000;
  }
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:${ccyTok}\\s*)?(?:millions?|mm|m)\\s*\\)|\\b(?:in\\s+millions?)\\b`, "i").test(label)) {
    return 1_000_000;
  }
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:${ccyTok}\\s*)?(?:thousands?|000s?|k)\\s*\\)|\\b(?:in\\s+thousands?)\\b`, "i").test(label)) {
    return 1_000;
  }
  if (new RegExp(`\\(\\s*${ccyTok}\\s*\\)`, "i").test(label)) {
    return 1;
  }
  return undefined;
}

function scaleMoneyValue(val: number, label: string, rawText: string, sheetScale: number, inlineSuffixScaled: boolean): number {
  if (inlineSuffixScaled) return val;
  if (/(?:[0-9]\s*(?:bn?|mm?|k|t)\b|\b(?:billion|million|thousand)\b)/i.test(rawText)) return val;
  const lblScale = detectLabelScale(label);
  const scale = lblScale ?? sheetScale;
  if (scale <= 1) return val;
  if (Math.abs(val) >= 1e9 && scale >= 1_000_000) return val;
  return val * scale;
}

type FieldKey =
  | "totalUpb"
  | "agencyUpb"
  | "nonAgencyUpb"
  | "loanCount"
  | "msrFairValue"
  | "msrPricePctUpb"
  | "grossServicingFeeBps"
  | "gFeeOrExcessBps"
  | "netServicingFeeBps"
  | "msrMultipleX"
  | "annualServicingFeeRev"
  | "ancillaryFeeRev"
  | "avgEscrowBalance"
  | "escrowEarningsRatePct"
  | "escrowFloatIncome"
  | "totalServicingRevenue"
  | "costPerLoan"
  | "directServicingCost"
  | "netServicingNoi"
  | "begMsrFairValue"
  | "msrAdditions"
  | "msrRunoffAmort"
  | "msrValuationAdj"
  | "msrBulkSales"
  | "drawnMsrDebt"
  | "advanceRatePct"
  | "servicingAdvances"
  | "advanceFacilityCapacity"
  | "tangibleNetWorth"
  | "unrestrictedLiquidity"
  | "totalAssets"
  | "netWorthRatioPct"
  | "wacPct"
  | "pmmsRatePct"
  | "cprPct"
  | "discountRatePct"
  | "dq60Pct"
  | "msrDv01"
  | "hedgeDv01"
  | "netDv01"
  | "hedgeRatioPct";

const MONEY_KEYS = new Set<FieldKey>([
  "totalUpb",
  "agencyUpb",
  "nonAgencyUpb",
  "msrFairValue",
  "annualServicingFeeRev",
  "ancillaryFeeRev",
  "avgEscrowBalance",
  "escrowFloatIncome",
  "totalServicingRevenue",
  "directServicingCost",
  "netServicingNoi",
  "begMsrFairValue",
  "msrAdditions",
  "msrRunoffAmort",
  "msrValuationAdj",
  "msrBulkSales",
  "drawnMsrDebt",
  "servicingAdvances",
  "advanceFacilityCapacity",
  "tangibleNetWorth",
  "unrestrictedLiquidity",
  "totalAssets",
  "msrDv01",
  "hedgeDv01",
  "netDv01",
]);

const PCT_KEYS = new Set<FieldKey>([
  "msrPricePctUpb",
  "escrowEarningsRatePct",
  "advanceRatePct",
  "netWorthRatioPct",
  "wacPct",
  "pmmsRatePct",
  "cprPct",
  "discountRatePct",
  "dq60Pct",
  "hedgeRatioPct",
]);

const BPS_KEYS = new Set<FieldKey>(["grossServicingFeeBps", "gFeeOrExcessBps", "netServicingFeeBps"]);

function matchMsrField(label: string): { key: FieldKey; isBpsHint?: boolean; feeBasis?: "gross" | "net" | "unspecified" } | null {
  const l = label.toLowerCase().replace(/\s+/g, " ").trim();
  if (!l || l.length > 140) return null;
  // RT168-04: Match Servicing Advance Facility Limit BEFORE policy-cap `\blimit\b` filter!
  if (/\bservicing\s+advance\s+facility\s+(?:capacity|limit|commitment)\b/i.test(l)) return { key: "advanceFacilityCapacity" };
  if (/\b(?:minimum|min|maximum|max|target|covenant|ceiling|hurdle|limit|policy\s+cap|required)\b/i.test(l)) {
    return null;
  }

  const hasMoneyHint =
    /\b(?:amount|dollars?|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:in\s+)?(?:(?:us|ca|au|nz|hk|s)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|hkd|sgd|chf|jpy|inr|krw)\s*(?:mm?|bn?|k|millions?|thousands?|billions?)?\s*\)/i.test(l);
  const hasPctOrBps = /%|\b(?:pct|percent|bps|basis\s+points?|ratio|rate)\b/i.test(l);

  // UPB & Loan Count
  if (/\b(?:non[\s-]+agency|private[\s-]+label|jumbo|subserviced)\s+(?:msr\s+)?upb\b/i.test(l) && !hasPctOrBps) return { key: "nonAgencyUpb" };
  if (/\b(?:agency|gse|fnma|fhlmc|gnma|owned)\s+(?:msr\s+)?upb\b/i.test(l) && !hasPctOrBps) return { key: "agencyUpb" };
  if (/\b(?:total\s+(?:servicing\s+|msr\s+)?upb|total\s+unpaid\s+principal\s+balance|unpaid\s+principal\s+balance|portfolio\s+upb|ending\s+upb)\b/i.test(l) && !hasPctOrBps) {
    return { key: "totalUpb" };
  }
  // RT168-11: Guard loanCount from monetary/reserve rows!
  if (
    (/\b(?:total\s+)?(?:serviced\s+)?loan\s+count\b|\bnumber\s+of\s+(?:serviced\s+)?loans?\b/i.test(l)) &&
    !hasPctOrBps &&
    !hasMoneyHint &&
    !/\b(?:reserve|growth|change|impact|penalty|collateral|credit|reimbursement)\b/i.test(l)
  ) {
    return { key: "loanCount" };
  }

  // Roll-Forward components BEFORE generic fair value (RT168-11: require MSR/servicing context on generic originations/amortization/dispositions/valuation adj!)
  if (/\b(?:beginning|opening)\s+(?:msr\s+)?fair\s+value\b|\bbeginning\s+msr\b/i.test(l)) return { key: "begMsrFairValue" };
  if (/\b(?:msr\s+(?:additions?|originations?|acquisitions?)|new\s+msr\s+capitalized|capitalized\s+msr\s+additions?)\b/i.test(l) && !hasPctOrBps) return { key: "msrAdditions" };
  if (/\b(?:msr\s+(?:runoff|amortization)|(?:scheduled|prepayment)\s+(?:msr\s+)?runoff)\b/i.test(l) && !hasPctOrBps) return { key: "msrRunoffAmort" };
  if (/\b(?:msr\s+(?:valuation\s+adj(?:ustment)?|mark[\s-]+to[\s-]+market\s+adj(?:ustment)?|fair\s+value\s+(?:change|mark|adj)))\b/i.test(l) && !hasPctOrBps) {
    return { key: "msrValuationAdj" };
  }
  if (/\b(?:msr\s+(?:bulk\s+sales?|sales?|dispositions?)|bulk\s+msr\s+sales?)\b/i.test(l) && !hasPctOrBps) return { key: "msrBulkSales" };
  if (/\b(?:ending\s+|total\s+)?msr\s+(?:fair\s+value|carrying\s+value|valuation|market\s+value)\b/i.test(l) && !hasPctOrBps) {
    return { key: "msrFairValue" };
  }

  // Price % UPB, Multiple, Servicing Fee bps
  if (/\bmsr\s+(?:market\s+)?price\b|\bprice\s*\(?\s*%\s*(?:of\s+)?upb\b|\bvaluation\s*\(?\s*%\s*(?:of\s+)?upb\b/i.test(l) && !hasMoneyHint) {
    return { key: "msrPricePctUpb", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\bmsr\s+(?:valuation\s+)?multiple\b|\bservicing\s+multiple\b/i.test(l) && !hasMoneyHint) return { key: "msrMultipleX" };
  if (/\bgross\s+(?:weighted[\s-]+average\s+)?servicing\s+fee\b/i.test(l) && !hasMoneyHint) {
    return { key: "grossServicingFeeBps", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\b(?:g[\s-]+fee|guarantee\s+fee|excess\s+(?:servicing\s+)?strip|subservicing\s+fee\s+strip)\b/i.test(l) && !hasMoneyHint) {
    return { key: "gFeeOrExcessBps", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\bnet\s+(?:weighted[\s-]+average\s+)?servicing\s+fee\b|\bweighted[\s-]+average\s+servicing\s+fee\b/i.test(l) && !hasMoneyHint) {
    return { key: "netServicingFeeBps", isBpsHint: /\bbps\b/i.test(l) };
  }

  // Economics & Escrow Float & Cost-to-Service (RT168-03: track gross vs net basis explicitly!)
  if (/\b(?:annual(?:ized)?\s+)?(?:(?:gross|net)\s+)?servicing\s+fee\s+(?:revenue|income)\b/i.test(l)) {
    const feeBasis = /\bnet\s+servicing\s+fee/i.test(l) ? "net" : /\bgross\s+servicing\s+fee/i.test(l) ? "gross" : "unspecified";
    return { key: "annualServicingFeeRev", feeBasis };
  }
  if (/\b(?:ancillary|late\s+fee|modification)\s+(?:fee\s+)?(?:revenue|income)\b/i.test(l)) return { key: "ancillaryFeeRev" };
  if (/\b(?:average\s+)?escrow\s+(?:deposit\s+)?balance\b|\bcustodial\s+(?:escrow\s+)?balance\b/i.test(l)) return { key: "avgEscrowBalance" };
  if (/\b(?:escrow\s+)?(?:earnings\s+credit\s+rate|ecr|float\s+yield|escrow\s+yield)\b/i.test(l) && !hasMoneyHint) {
    return { key: "escrowEarningsRatePct", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\bescrow\s+float\s+(?:income|revenue)\b/i.test(l)) return { key: "escrowFloatIncome" };
  if (/\btotal\s+servicing\s+(?:revenue|income)\b/i.test(l)) return { key: "totalServicingRevenue" };
  if (/\b(?:direct\s+)?cost[\s-]+to[\s-]+service\b|\bcost\s+per\s+loan\b/i.test(l)) return { key: "costPerLoan" };
  if (/\b(?:total\s+)?direct\s+servicing\s+(?:cost|expense)s?\b/i.test(l)) return { key: "directServicingCost" };
  if (/\bnet\s+servicing\s+(?:noi|income|operating\s+income|cash\s+flow)\b/i.test(l)) return { key: "netServicingNoi" };

  // Financing, Advances & Agency Covenants
  if (/\b(?:drawn\s+)?msr\s+(?:financing\s+)?(?:debt|facility\s+balance|borrowings?|note\s+balance)\b/i.test(l) && !hasPctOrBps) {
    return { key: "drawnMsrDebt" };
  }
  if (/\b(?:msr\s+)?(?:financing\s+)?advance\s+rate\b|\bmsr\s+ltv\b/i.test(l) && !hasMoneyHint) return { key: "advanceRatePct" };
  if (/\bservicing\s+advance\s+facility\s+(?:capacity|limit|commitment)\b/i.test(l)) return { key: "advanceFacilityCapacity" };
  if (/\b(?:total\s+)?servicing\s+advances?\b/i.test(l) && !hasPctOrBps) return { key: "servicingAdvances" };
  if (/\b(?:tangible\s+)?net\s+worth\s*(?:\(\s*%\s*\)|%|ratio)\b|\btnw\s*\/\s*total\s+assets\b/i.test(l) && !hasMoneyHint) {
    return { key: "netWorthRatioPct" };
  }
  if (/\b(?:adjusted\s+)?tangible\s+net\s+worth\b|\bagency\s+net\s+worth\b/i.test(l) && !hasPctOrBps) return { key: "tangibleNetWorth" };
  if (/\b(?:unrestricted\s+|agency\s+)?liquidity\b|\bunrestricted\s+cash\b/i.test(l) && !hasPctOrBps) return { key: "unrestrictedLiquidity" };
  if (/\btotal\s+assets\b/i.test(l) && !hasPctOrBps) return { key: "totalAssets" };

  // Prepayment, Rates, Delinquency & DV01 Hedging
  if (/\b(?:weighted[\s-]+average\s+coupon|portfolio\s+wac|\bwac\b)\b/i.test(l) && !hasMoneyHint) return { key: "wacPct" };
  if (/\b(?:primary\s+mortgage\s+rate|pmms\s+rate|current\s+30y\s+mortgage\s+rate|market\s+mortgage\s+rate)\b/i.test(l) && !hasMoneyHint) {
    return { key: "pmmsRatePct" };
  }
  if (/\b(?:constant\s+prepayment\s+rate|annualized\s+cpr|lifetime\s+cpr|expected\s+cpr|\bcpr\b)\b/i.test(l) && !hasMoneyHint) {
    return { key: "cprPct" };
  }
  if (/\b(?:msr\s+)?(?:discount\s+rate|oas\s+discount\s+rate|valuation\s+discount\s+rate)\b/i.test(l) && !hasMoneyHint) {
    return { key: "discountRatePct" };
  }
  if (/\b(?:60\+|90\+|serious)\s*(?:day(?:s)?\s+)?delinquenc(?:y|ies)\b/i.test(l) && !hasMoneyHint) return { key: "dq60Pct" };
  if (/\b(?:net\s+)?(?:portfolio\s+|interest[\s-]+rate\s+)?hedge\s+ratio\b/i.test(l) && !hasMoneyHint) return { key: "hedgeRatioPct" };
  if (/\bmsr\s+dv01\b|\bportfolio\s+msr\s+dv01\b/i.test(l)) return { key: "msrDv01" };
  if (/\b(?:swap|swaption|tba|rate)?\s*hedge\s+dv01\b/i.test(l)) return { key: "hedgeDv01" };
  if (/\bnet\s+(?:portfolio\s+)?dv01\b/i.test(l)) return { key: "netDv01" };

  return null;
}

function normalizePctValue(
  rawNum: number,
  isExcelNumericPctFmt: boolean,
  isLiteralPctStr: boolean,
  isBps: boolean,
  sheetUsesDecimalRatios: boolean,
): number {
  if (isBps) return rawNum / 100;
  if (isLiteralPctStr) return rawNum;
  if (isExcelNumericPctFmt) return rawNum * 100;
  if (sheetUsesDecimalRatios && Math.abs(rawNum) <= 2.5) return rawNum * 100;
  return rawNum;
}

function normalizeFeeBps(
  rawNum: number,
  isExcelNumericPctFmt: boolean,
  isLiteralPctStr: boolean,
  isBps: boolean,
  warnings?: string[],
): number {
  if (isBps) return rawNum;
  if (isLiteralPctStr) return rawNum * 100;
  if (isExcelNumericPctFmt) return rawNum * 10_000;
  if (rawNum > 0 && rawNum < 0.05) {
    warnings?.push(`Servicing fee (${rawNum}) had no % or bps unit; inferred decimal rate -> ${(rawNum * 10_000).toFixed(1)} bps.`);
    return rawNum * 10_000;
  }
  if (rawNum >= 0.05 && rawNum < 5) {
    warnings?.push(`Servicing fee (${rawNum}) had no % or bps unit; inferred percentage rate -> ${(rawNum * 100).toFixed(1)} bps.`);
    return rawNum * 100;
  }
  return rawNum;
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: MsrValuationAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  cohorts: MsrAgencyCohort[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: MsrValuationCellRef[];
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const cohorts: MsrAgencyCohort[] = [];
  const formulaErrors: MsrValuationCellRef[] = [];
  const warnings: string[] = [];
  let staleCount = 0;
  let allText = `${wb.fileName} `;
  let periodLabel = "Current";
  let currency = opts.currency ?? "";

  let hiddenSkipped = 0;
  for (const sheet of wb.sheets) {
    if (sheet.hidden) {
      hiddenSkipped++;
      continue;
    }
    allText += `${sheet.name} `;
    for (const cell of sheet.cells.values()) {
      const s = parseCellRawString(cell);
      if (s && s.length < 200) allText += `${s} `;
    }
  }
  if (hiddenSkipped > 0) {
    warnings.push(`Skipped ${hiddenSkipped} hidden workbook sheet${hiddenSkipped === 1 ? "" : "s"} from MSR Valuation extraction.`);
  }
  const anchorHits = MSR_ANCHOR_PATTERNS.filter((re) => re.test(allText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  const hasExclusionSignal = NON_MSR_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 3;
  if (!currency) currency = detectCurrency(allText, "USD");

  const seenCohortSigs = new Set<string>();
  let tblIdx = 0;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    const sheetScale = detectSheetScale(sheet);
    const maxR = sheet.rowCount;
    const maxC = sheet.colCount;

    for (const cell of sheet.cells.values()) {
      const errVal = cell.evaluatedValue ?? cell.cachedValue;
      const isErrStr = typeof errVal === "string" && /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA)$/.test(errVal);
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || isErrStr) {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, label: String(errVal ?? "ERROR"), sourceKind: "xlsx" });
      }
      if (cell.staleCheckStatus === "STALE_CACHE") staleCount++;
    }

    // Two-pass decimal-ratio convention detection on this sheet
    let decVotes = 0;
    let wholeVotes = 0;
    for (let r = 1; r <= maxR; r++) {
      const lbl = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!lbl) continue;
      const m = matchMsrField(lbl);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta || meta.isBps) continue;
        if (isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        if (m.key === "advanceRatePct" || m.key === "hedgeRatioPct" || m.key === "cprPct" || m.key === "discountRatePct") {
          if (meta.value > 0 && meta.value <= 1.5) decVotes += 2;
          else if (meta.value >= 3 && meta.value <= 200) wholeVotes += 2;
        } else {
          if (meta.value > 0 && meta.value < 0.25) decVotes++;
          else if (meta.value >= 0.5 && meta.value <= 100) wholeVotes++;
        }
        break;
      }
    }
    const sheetUsesDecimalRatios = decVotes > wholeVotes && decVotes > 0;

    for (let r = 1; r <= Math.min(3, maxR); r++) {
      for (let c = 2; c <= Math.min(6, maxC); c++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (/^(?:Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\d|Current|Valuation)$/i.test(s)) {
          periodLabel = s;
          break;
        }
      }
    }

    // Pass 1: Key-Value extraction
    for (let r = 1; r <= maxR; r++) {
      const label = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!label) continue;
      const matched = matchMsrField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const meta = getNumericCellMeta(cell);
        if (!meta) continue;
        // RT168-11: Skip bare title-row calendar years (e.g. ["Apex MSR Valuation", 2026]) from hijacking msrFairValue!
        if (r === 1 && matched.key === "msrFairValue" && Number.isInteger(meta.value) && meta.value >= 1900 && meta.value <= 2100 && !detectLabelScale(label) && !meta.inlineSuffixScaled) {
          continue;
        }

        const excelPct = isExcelNumericPercentFormat(cell);
        const litPct = isLiteralPercentString(cell);
        const isBps = Boolean(matched.isBpsHint || meta.isBps || /\bbps\b/i.test(rawText));
        let val = meta.value;
        if (MONEY_KEYS.has(matched.key)) {
          val = scaleMoneyValue(val, label, rawText, sheetScale, meta.inlineSuffixScaled);
        } else if (PCT_KEYS.has(matched.key)) {
          val = normalizePctValue(val, excelPct, litPct, isBps, sheetUsesDecimalRatios);
        } else if (BPS_KEYS.has(matched.key)) {
          val = normalizeFeeBps(val, excelPct, litPct, isBps, warnings);
        }

        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText: matched.feeBasis ? `${matched.feeBasis}:${rawText}` : rawText,
        };
        break;
      }
    }

    // Pass 2: Agency / Product Cohort Schedule
    for (let r = 1; r <= maxR; r++) {
      let agencyCol = -1;
      let upbCol = -1;
      let loansCol = -1;
      let wacCol = -1;
      let feeCol = -1;
      let cprCol = -1;
      let priceCol = -1;
      let multCol = -1;
      let fvCol = -1;
      let upbHdr = "";
      let fvHdr = "";

      for (let c = 1; c <= Math.min(maxC, 14); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        // RT168-05: Match "Agency / Cohort" header emitted by crossfoot exporter as well as standard labels!
        if (agencyCol < 0 && /^(?:agency\s*\/\s*cohort|agency|investor|cohort|product|investor\s+type|pool|vintage)$/i.test(h)) agencyCol = c;
        else if (upbCol < 0 && /\b(?:upb|unpaid\s+principal)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          upbCol = c;
          upbHdr = h;
        } else if (loansCol < 0 && /\b(?:loans?|loan\s+count)\b/i.test(h)) loansCol = c;
        else if (wacCol < 0 && /\bwac\b/i.test(h)) wacCol = c;
        else if (feeCol < 0 && /\b(?:servicing\s+fee|net\s+fee|fee\s*\(bps\))\b/i.test(h)) feeCol = c;
        else if (cprCol < 0 && /\bcpr\b/i.test(h)) cprCol = c;
        else if (priceCol < 0 && /\b(?:price|%\s*upb)\b/i.test(h)) priceCol = c;
        else if (multCol < 0 && /\b(?:multiple|mult)\b/i.test(h)) multCol = c;
        else if (fvCol < 0 && /\b(?:fair\s+value|msr\s+value|market\s+value)\b/i.test(h)) {
          fvCol = c;
          fvHdr = h;
        }
      }

      if (agencyCol > 0 && upbCol > 0 && fvCol > 0) {
        // RT168-08: Per-column decimal-ratio vote so dedicated cohort sheets without Col A key-values scale 0.0145 -> 1.45% cleanly!
        const colUsesDec = (colIdx: number, upperBound: number): boolean => {
          if (colIdx <= 0) return sheetUsesDecimalRatios;
          let dV = 0;
          let wV = 0;
          for (let rr = r + 1; rr <= maxR; rr++) {
            const ag = parseCellRawString(sheet.cells.get(`${colToLetter(agencyCol)}${rr}`));
            if (!ag || /^(?:total|weighted|portfolio\s+total|consolidated|sum)\b/i.test(ag)) break;
            const cCell = sheet.cells.get(`${colToLetter(colIdx)}${rr}`);
            const cm = getNumericCellMeta(cCell);
            if (!cm || cm.isBps || isExcelNumericPercentFormat(cCell) || isLiteralPercentString(cCell)) continue;
            if (cm.value > 0 && cm.value <= upperBound) dV++;
            else if (cm.value >= 1.0 && cm.value <= 100) wV++;
          }
          return dV > 0 ? dV >= wV : sheetUsesDecimalRatios;
        };
        const wacDec = colUsesDec(wacCol, 0.25);
        const cprDec = colUsesDec(cprCol, 0.8);
        const priceDec = colUsesDec(priceCol, 0.2);

        const parsed: MsrAgencyCohort[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const ag = parseCellRawString(sheet.cells.get(`${colToLetter(agencyCol)}${rr}`));
          if (!ag || /^(?:total|weighted|portfolio\s+total|consolidated|sum)\b/i.test(ag)) break;
          const upbAddr = `${colToLetter(upbCol)}${rr}`;
          const fvAddr = `${colToLetter(fvCol)}${rr}`;
          const upbCell = sheet.cells.get(upbAddr);
          const fvCell = sheet.cells.get(fvAddr);
          const upbMeta = getNumericCellMeta(upbCell);
          const fvMeta = getNumericCellMeta(fvCell);
          if (!upbMeta || !fvMeta) continue;

          const upb = scaleMoneyValue(upbMeta.value, upbHdr, parseCellRawString(upbCell), sheetScale, upbMeta.inlineSuffixScaled);
          const fv = scaleMoneyValue(fvMeta.value, fvHdr, parseCellRawString(fvCell), sheetScale, fvMeta.inlineSuffixScaled);
          const loans = loansCol > 0 ? getNumericCellMeta(sheet.cells.get(`${colToLetter(loansCol)}${rr}`))?.value : undefined;

          let wacPct: number | undefined;
          if (wacCol > 0) {
            const wc = sheet.cells.get(`${colToLetter(wacCol)}${rr}`);
            const wm = getNumericCellMeta(wc);
            if (wm) wacPct = normalizePctValue(wm.value, isExcelNumericPercentFormat(wc), isLiteralPercentString(wc), wm.isBps, wacDec);
          }
          let netFeeBps: number | undefined;
          if (feeCol > 0) {
            const fc = sheet.cells.get(`${colToLetter(feeCol)}${rr}`);
            const fm = getNumericCellMeta(fc);
            if (fm) netFeeBps = normalizeFeeBps(fm.value, isExcelNumericPercentFormat(fc), isLiteralPercentString(fc), fm.isBps || /\bbps\b/i.test(parseCellRawString(sheet.cells.get(`${colToLetter(feeCol)}${r}`))), warnings);
          }
          let cprPct: number | undefined;
          if (cprCol > 0) {
            const cc = sheet.cells.get(`${colToLetter(cprCol)}${rr}`);
            const cm = getNumericCellMeta(cc);
            if (cm) cprPct = normalizePctValue(cm.value, isExcelNumericPercentFormat(cc), isLiteralPercentString(cc), cm.isBps, cprDec);
          }
          let pricePct: number | undefined;
          if (priceCol > 0) {
            const pc = sheet.cells.get(`${colToLetter(priceCol)}${rr}`);
            const pm = getNumericCellMeta(pc);
            if (pm) pricePct = normalizePctValue(pm.value, isExcelNumericPercentFormat(pc), isLiteralPercentString(pc), pm.isBps, priceDec);
          }
          const multX = multCol > 0 ? getNumericCellMeta(sheet.cells.get(`${colToLetter(multCol)}${rr}`))?.value : undefined;

          parsed.push({
            agency: ag,
            upb,
            loanCount: loans,
            wacPct,
            netServicingFeeBps: netFeeBps,
            cprPct,
            pricePctUpb: pricePct,
            multipleX: multX,
            fairValue: fv,
            tableIdx: tblIdx,
            ref: { sheet: sheet.name, address: fvAddr, label: `${ag} MSR Fair Value`, sourceKind: "xlsx" },
            upbRef: { sheet: sheet.name, address: upbAddr, label: `${ag} UPB`, sourceKind: "xlsx" },
            fvRef: { sheet: sheet.name, address: fvAddr, label: `${ag} Fair Value`, sourceKind: "xlsx" },
          });
        }
        if (parsed.length > 0) {
          const sig = parsed.map((x) => `${x.agency.toLowerCase()}:${Math.round(x.upb ?? 0)}:${Math.round(x.fairValue ?? 0)}`).sort().join("|");
          if (!seenCohortSigs.has(sig)) {
            seenCohortSigs.add(sig);
            cohorts.push(...parsed);
            tblIdx++;
          } else {
            warnings.push(`Skipped duplicate MSR agency cohort schedule on sheet '${sheet.name}' (already extracted).`);
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }
  return { fields, cohorts, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: MsrValuationAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  cohorts: MsrAgencyCohort[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: MsrValuationCellRef[];
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const cohorts: MsrAgencyCohort[] = [];
  const warnings: string[] = [];
  let allText = `${pdf.fileName} `;
  let currency = opts.currency ?? "";

  for (const t of pdf.tables) {
    allText += `${t.title ?? ""} ${t.bannerText ?? ""} ${t.headers.join(" ")} `;
    for (const r of t.rows) allText += `${r.label} ${r.cells.map((c) => c.rawText).join(" ")} `;
  }
  for (const nc of pdf.narrativeClaims) {
    allText += `${nc.label} ${nc.contextSnippet} ${nc.rawText} `;
  }
  const anchorHits = MSR_ANCHOR_PATTERNS.filter((re) => re.test(allText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  const hasExclusionSignal = NON_MSR_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 3;
  if (!currency) currency = detectCurrency(allText, "USD");

  const seenPdfCohortSigs = new Set<string>();
  let pdfTblIdx = 0;

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = t.bannerScale > 1n ? Number(t.bannerScale) : 1;
    const headers = t.headers.map((h) => h.trim());
    const upbCol = headers.findIndex((h) => /\b(?:upb|unpaid\s+principal)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const fvCol = headers.findIndex((h) => /\b(?:fair\s+value|msr\s+value|market\s+value)\b/i.test(h));
    const loansCol = headers.findIndex((h) => /\b(?:loans?|loan\s+count)\b/i.test(h));
    const wacCol = headers.findIndex((h) => /\bwac\b/i.test(h));
    const feeCol = headers.findIndex((h) => /\b(?:servicing\s+fee|net\s+fee|fee\s*\(bps\))\b/i.test(h));
    const cprCol = headers.findIndex((h) => /\bcpr\b/i.test(h));
    const priceCol = headers.findIndex((h) => /\b(?:price|%\s*upb)\b/i.test(h));
    const multCol = headers.findIndex((h) => /\b(?:multiple|mult)\b/i.test(h));

    if (upbCol >= 0 && fvCol >= 0) {
      // RT168-08: Detect decimal convention per PDF cohort column & extract ALL cohort columns!
      const pdfColDec = (cIdx: number, bound: number): boolean => {
        if (cIdx < 0) return false;
        let dV = 0;
        let wV = 0;
        for (const r of t.rows) {
          const cell = r.cells.find((x) => x.colIndex === cIdx);
          if (!cell || cell.parsed.isPercent || cell.parsed.isBps) continue;
          const v = Number((cell.scaleSource === "banner" ? cell.parsed.displayedValueMicro : cell.parsed.valueMicro)) / 1_000_000;
          if (v > 0 && v <= bound) dV++;
          else if (v >= 1.0 && v <= 100) wV++;
        }
        return dV > 0 && dV >= wV;
      };
      const wacDec = pdfColDec(wacCol, 0.25);
      const cprDec = pdfColDec(cprCol, 0.8);
      const priceDec = pdfColDec(priceCol, 0.2);

      const parsedPdfCohorts: MsrAgencyCohort[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || /^(?:total|weighted|portfolio\s+total|consolidated|sum)\b/i.test(lbl)) continue;
        const byCol = new Map(row.cells.map((c) => [c.colIndex, c]));
        const uc = byCol.get(upbCol);
        const fc = byCol.get(fvCol);
        if (!uc || !fc) continue;
        // RT168-09: Respect explicit header scale override (e.g. ($K)/($B)) even under a $M PDF table banner!
        const upbHdrScale = detectLabelScale(headers[upbCol]!);
        const fvHdrScale = detectLabelScale(headers[fvCol]!);
        let upb =
          uc.scaleSource === "banner" && upbHdrScale !== undefined && upbHdrScale !== tblScale
            ? (Number(uc.parsed.displayedValueMicro) / 1_000_000) * upbHdrScale
            : Number(uc.parsed.valueMicro) / 1_000_000;
        let fv =
          fc.scaleSource === "banner" && fvHdrScale !== undefined && fvHdrScale !== tblScale
            ? (Number(fc.parsed.displayedValueMicro) / 1_000_000) * fvHdrScale
            : Number(fc.parsed.valueMicro) / 1_000_000;
        if (uc.parsed.scaleMultiplier <= 1n) upb = scaleMoneyValue(upb, headers[upbCol]!, uc.rawText, tblScale, false);
        if (fc.parsed.scaleMultiplier <= 1n) fv = scaleMoneyValue(fv, headers[fvCol]!, fc.rawText, tblScale, false);

        const loanCount =
          loansCol >= 0 && byCol.has(loansCol)
            ? Number((byCol.get(loansCol)!.scaleSource === "banner" ? byCol.get(loansCol)!.parsed.displayedValueMicro : byCol.get(loansCol)!.parsed.valueMicro)) / 1_000_000
            : undefined;
        let wacPct: number | undefined;
        if (wacCol >= 0 && byCol.has(wacCol)) {
          const wc = byCol.get(wacCol)!;
          const rawW = Number((wc.scaleSource === "banner" ? wc.parsed.displayedValueMicro : wc.parsed.valueMicro)) / 1_000_000;
          wacPct = normalizePctValue(rawW, false, wc.parsed.isPercent, wc.parsed.isBps, wacDec);
        }
        let feeBps: number | undefined;
        if (feeCol >= 0 && byCol.has(feeCol)) {
          const fcc = byCol.get(feeCol)!;
          const rawF = Number((fcc.scaleSource === "banner" ? fcc.parsed.displayedValueMicro : fcc.parsed.valueMicro)) / 1_000_000;
          feeBps = normalizeFeeBps(rawF, false, fcc.parsed.isPercent, fcc.parsed.isBps || /\bbps\b/i.test(headers[feeCol]!), warnings);
        }
        let cprPct: number | undefined;
        if (cprCol >= 0 && byCol.has(cprCol)) {
          const cc = byCol.get(cprCol)!;
          const rawC = Number((cc.scaleSource === "banner" ? cc.parsed.displayedValueMicro : cc.parsed.valueMicro)) / 1_000_000;
          cprPct = normalizePctValue(rawC, false, cc.parsed.isPercent, cc.parsed.isBps, cprDec);
        }
        let pricePctUpb: number | undefined;
        if (priceCol >= 0 && byCol.has(priceCol)) {
          const pc = byCol.get(priceCol)!;
          const rawP = Number((pc.scaleSource === "banner" ? pc.parsed.displayedValueMicro : pc.parsed.valueMicro)) / 1_000_000;
          pricePctUpb = normalizePctValue(rawP, false, pc.parsed.isPercent, pc.parsed.isBps, priceDec);
        }
        const multipleX =
          multCol >= 0 && byCol.has(multCol)
            ? Number((byCol.get(multCol)!.scaleSource === "banner" ? byCol.get(multCol)!.parsed.displayedValueMicro : byCol.get(multCol)!.parsed.valueMicro)) / 1_000_000
            : undefined;

        parsedPdfCohorts.push({
          agency: lbl,
          upb,
          loanCount,
          wacPct,
          netServicingFeeBps: feeBps,
          cprPct,
          pricePctUpb,
          multipleX,
          fairValue: fv,
          tableIdx: pdfTblIdx,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${fvCol + 1}`, label: `${lbl} MSR Fair Value`, sourceKind: "pdf" },
          upbRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${upbCol + 1}`, label: `${lbl} UPB`, sourceKind: "pdf" },
          fvRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${fvCol + 1}`, label: `${lbl} Fair Value`, sourceKind: "pdf" },
        });
      }
      if (parsedPdfCohorts.length > 0) {
        const sig = parsedPdfCohorts.map((x) => `${x.agency.toLowerCase()}:${Math.round(x.upb ?? 0)}:${Math.round(x.fairValue ?? 0)}`).sort().join("|");
        if (!seenPdfCohortSigs.has(sig)) {
          seenPdfCohortSigs.add(sig);
          cohorts.push(...parsedPdfCohorts);
          pdfTblIdx++;
        } else {
          warnings.push(`Skipped duplicate MSR agency cohort schedule on PDF p.${t.page} (already extracted).`);
        }
      }
      continue;
    }

    // RT168-08: Two-pass decimal-ratio convention vote on PDF key-value table!
    let pdfDecVotes = 0;
    let pdfWholeVotes = 0;
    for (const row of t.rows) {
      const m = matchMsrField(row.label);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const cand = row.cells[0];
      if (!cand || cand.parsed.isPercent || cand.parsed.isBps) continue;
      const rawV = Number((cand.scaleSource === "banner" ? cand.parsed.displayedValueMicro : cand.parsed.valueMicro)) / 1_000_000;
      if (rawV > 0 && rawV <= 0.25) pdfDecVotes++;
      else if (rawV >= 0.5 && rawV <= 100) pdfWholeVotes++;
    }
    const pdfTblUsesDec = pdfDecVotes > 0 && pdfDecVotes >= pdfWholeVotes;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const matched = matchMsrField(row.label);
      if (!matched || fields[matched.key]) continue;
      const isNonMoney = !MONEY_KEYS.has(matched.key);
      // RT168-07: Allow currency-prefixed costPerLoan ("$180.00") while still protecting ratio rows from dollar columns!
      const cand = row.cells.find(
        (c) => !(isNonMoney && matched.key !== "costPerLoan" && c.parsed.currency && !c.parsed.isPercent && !c.parsed.isBps),
      );
      if (!cand) continue;
      const explicitLblScale = MONEY_KEYS.has(matched.key) ? detectLabelScale(row.label) : undefined;
      let v: number;
      if (MONEY_KEYS.has(matched.key) && cand.scaleSource === "banner" && explicitLblScale !== undefined && explicitLblScale !== tblScale) {
        // RT168-09: Re-scale mixed-unit PDF rows (e.g. "MSR DV01 ($K)" under a $M banner) using explicit label scale!
        v = (Number(cand.parsed.displayedValueMicro) / 1_000_000) * explicitLblScale;
      } else {
        v = Number((isNonMoney && cand.scaleSource === "banner" ? cand.parsed.displayedValueMicro : cand.parsed.valueMicro)) / 1_000_000;
      }
      const isBps = Boolean(matched.isBpsHint || cand.parsed.isBps || /\bbps\b/i.test(cand.rawText));
      if (MONEY_KEYS.has(matched.key)) {
        if (cand.parsed.scaleMultiplier <= 1n) v = scaleMoneyValue(v, row.label, cand.rawText, tblScale, false);
      } else if (PCT_KEYS.has(matched.key)) {
        v = normalizePctValue(v, false, cand.parsed.isPercent, isBps, pdfTblUsesDec);
      } else if (BPS_KEYS.has(matched.key)) {
        v = normalizeFeeBps(v, false, cand.parsed.isPercent, isBps, warnings);
      }
      fields[matched.key] = {
        value: v,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cand.colIndex + 1}`, label: row.label, sourceKind: "pdf" },
        rawText: matched.feeBasis ? `${matched.feeBasis}:${cand.rawText}` : cand.rawText,
      };
    }
  }

  for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
    const nc = pdf.narrativeClaims[ni]!;
    const matched = matchMsrField(nc.label);
    if (!matched || fields[matched.key]) continue;
    const isNonMoney = !MONEY_KEYS.has(matched.key);
    if (isNonMoney && matched.key !== "costPerLoan" && nc.parsed.currency && !nc.parsed.isPercent && !nc.parsed.isBps) continue;
    let v = Number(nc.parsed.valueMicro) / 1_000_000;
    const isBps = Boolean(matched.isBpsHint || nc.parsed.isBps || /\bbps\b/i.test(nc.rawText));
    if (PCT_KEYS.has(matched.key)) v = normalizePctValue(v, false, nc.parsed.isPercent, isBps, false);
    else if (BPS_KEYS.has(matched.key)) v = normalizeFeeBps(v, false, nc.parsed.isPercent, isBps, warnings);
    fields[matched.key] = {
      value: v,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim-${ni + 1}`, label: nc.label, sourceKind: "pdf" },
      rawText: matched.feeBasis ? `${matched.feeBasis}:${nc.rawText}` : nc.rawText,
    };
  }

  return { fields, cohorts, currency, periodLabel: "Current", hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

export function runMsrValuationAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: MsrValuationAuditOptions = {},
): MsrValuationReport {
  const finiteOpt = (v: number | undefined, def: number): number => (v !== undefined && Number.isFinite(v) ? v : def);
  const hasExplicitMat = opts.materialityDollars !== undefined && Number.isFinite(opts.materialityDollars);
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 50_000));
  const pctTol = Math.max(0.01, finiteOpt(opts.pctTolerance, 0.15));
  // RT168-24: Align bounds strictly with hard FAIL caps (DQ60 <= 8.0%, Net Worth Ratio >= 6.0%)!
  const maxAdvanceRatePct = Math.max(10, Math.min(85, finiteOpt(opts.maxAdvanceRatePct, 70.0)));
  const maxDq60Pct = Math.max(0.5, Math.min(8.0, finiteOpt(opts.maxDq60Pct, 4.0)));
  const maxCprPct = Math.max(5, Math.min(60, finiteOpt(opts.maxCprPct, 25.0)));
  const minNetWorthRatioPct = Math.max(6.0, Math.min(30, finiteOpt(opts.minNetWorthRatioPct, 6.0)));

  const extracted = isWorkbook(source) ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, cohorts, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = extracted;
  const sourceName = source.fileName;
  const checks: MsrValuationCheck[] = [];

  if (!hasDomainAnchor || hasExclusionSignal || (Object.keys(f).length < 3 && cohorts.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { cohortCount: cohorts.length, msrScore: 0, msrGrade: "N/A" },
      cohorts,
      checks: [],
      warnings: [
        ...warnings,
        hasExclusionSignal
          ? "Workbook belongs to a non-MSR domain (strict exclusion active)."
          : "No Mortgage-Servicing Rights (MSR) valuation or agency servicing schedule detected.",
      ],
    };
  }

  // MSR-ERR: Formula Error Integrity Gate
  if (formulaErrors.length > 0) {
    checks.push({
      id: "MSR-ERR",
      kind: "MSR_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors on MSR Valuation Sheets",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `${formulaErrors.length} formula error cell${formulaErrors.length === 1 ? "" : "s"} detected (${formulaErrors.slice(0, 5).map((r) => `${r.sheet}!${r.address}:${r.label}`).join(", ")}).`,
      refs: formulaErrors.slice(0, 10),
    });
  }

  const totalUpb = f.totalUpb?.value;
  const agencyUpb = f.agencyUpb?.value;
  const nonAgencyUpb = f.nonAgencyUpb?.value;
  const loanCount = f.loanCount?.value;
  const msrFv = f.msrFairValue?.value;
  const pricePct = f.msrPricePctUpb?.value;
  const grossFeeBps = f.grossServicingFeeBps?.value;
  const gFeeBps = f.gFeeOrExcessBps?.value;
  const netFeeBps = f.netServicingFeeBps?.value;
  const repMult = f.msrMultipleX?.value;
  const annFeeRev = f.annualServicingFeeRev?.value;
  const ancRev = f.ancillaryFeeRev?.value;
  const avgEscrow = f.avgEscrowBalance?.value;
  const ecrPct = f.escrowEarningsRatePct?.value;
  const floatInc = f.escrowFloatIncome?.value;
  const totRev = f.totalServicingRevenue?.value;
  const costPerLoan = f.costPerLoan?.value;
  const directCost = f.directServicingCost?.value;
  const noi = f.netServicingNoi?.value;
  const begFv = f.begMsrFairValue?.value;
  const additions = f.msrAdditions?.value;
  const runoff = f.msrRunoffAmort?.value;
  const valAdj = f.msrValuationAdj?.value;
  const bulkSales = f.msrBulkSales?.value;
  const drawnDebt = f.drawnMsrDebt?.value;
  const repAdvRate = f.advanceRatePct?.value;
  const servAdv = f.servicingAdvances?.value;
  const advCap = f.advanceFacilityCapacity?.value;
  const tnw = f.tangibleNetWorth?.value;
  const liq = f.unrestrictedLiquidity?.value;
  const totAssets = f.totalAssets?.value;
  const repNwRatio = f.netWorthRatioPct?.value;
  const wac = f.wacPct?.value;
  const pmms = f.pmmsRatePct?.value;
  const cpr = f.cprPct?.value;
  const discRate = f.discountRatePct?.value;
  const dq60 = f.dq60Pct?.value;
  const msrDv01 = f.msrDv01?.value;
  const hedgeDv01 = f.hedgeDv01?.value;
  const netDv01 = f.netDv01?.value;
  const repHedgeRatio = f.hedgeRatioPct?.value;

  // MSR-NEG: Non-negative sanity guards (RT168-10: cover begMsrFairValue, msrAdditions, ancillary, float, totalRev & all cohort fields!)
  const negItems: Array<{ name: string; val: number; ref: MsrValuationCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Total UPB", f.totalUpb, true],
    ["Agency UPB", f.agencyUpb, false],
    ["Non-Agency UPB", f.nonAgencyUpb, false],
    ["Loan Count", f.loanCount, true],
    ["Beginning MSR Fair Value", f.begMsrFairValue, false],
    ["MSR Additions", f.msrAdditions, false],
    ["MSR Fair Value", f.msrFairValue, false],
    ["MSR Price (% UPB)", f.msrPricePctUpb, false],
    ["Gross Servicing Fee (bps)", f.grossServicingFeeBps, false],
    ["G-Fee / Excess Strip (bps)", f.gFeeOrExcessBps, false],
    ["Net Servicing Fee (bps)", f.netServicingFeeBps, true],
    ["MSR Multiple (x)", f.msrMultipleX, false],
    ["Annual Servicing Fee Revenue", f.annualServicingFeeRev, false],
    ["Ancillary Fee Revenue", f.ancillaryFeeRev, false],
    ["Average Escrow Balance", f.avgEscrowBalance, false],
    ["Escrow Earnings Rate (%)", f.escrowEarningsRatePct, false],
    ["Escrow Float Income", f.escrowFloatIncome, false],
    ["Total Servicing Revenue", f.totalServicingRevenue, false],
    ["Cost per Loan", f.costPerLoan, false],
    ["Direct Servicing Cost", f.directServicingCost, false],
    ["Drawn MSR Debt", f.drawnMsrDebt, false],
    ["MSR Advance Rate (%)", f.advanceRatePct, false],
    ["Servicing Advances", f.servicingAdvances, false],
    ["Advance Facility Capacity", f.advanceFacilityCapacity, false],
    ["Unrestricted Liquidity", f.unrestrictedLiquidity, false],
    ["Total Assets", f.totalAssets, true],
    ["WAC (%)", f.wacPct, false],
    ["PMMS Mortgage Rate (%)", f.pmmsRatePct, false],
    ["CPR (%)", f.cprPct, false],
    ["Discount Rate (%)", f.discountRatePct, true],
    ["60+ Day Delinquency (%)", f.dq60Pct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (strictPos ? fld.value <= 0 : fld.value < 0)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const co of cohorts) {
    const cRef = co.ref ?? co.fvRef ?? co.upbRef;
    if (co.upb !== undefined && co.upb <= 0 && co.upbRef) negItems.push({ name: `${co.agency} UPB`, val: co.upb, ref: co.upbRef });
    if (co.fairValue !== undefined && co.fairValue < 0 && co.fvRef) negItems.push({ name: `${co.agency} Fair Value`, val: co.fairValue, ref: co.fvRef });
    if (co.loanCount !== undefined && co.loanCount <= 0 && cRef) negItems.push({ name: `${co.agency} Loan Count`, val: co.loanCount, ref: cRef });
    if (co.wacPct !== undefined && co.wacPct < 0 && cRef) negItems.push({ name: `${co.agency} WAC`, val: co.wacPct, ref: cRef });
    if (co.netServicingFeeBps !== undefined && co.netServicingFeeBps <= 0 && cRef) negItems.push({ name: `${co.agency} Net Fee`, val: co.netServicingFeeBps, ref: cRef });
    if (co.cprPct !== undefined && co.cprPct < 0 && cRef) negItems.push({ name: `${co.agency} CPR`, val: co.cprPct, ref: cRef });
    if (co.pricePctUpb !== undefined && co.pricePctUpb < 0 && cRef) negItems.push({ name: `${co.agency} Price % UPB`, val: co.pricePctUpb, ref: cRef });
    if (co.multipleX !== undefined && co.multipleX < 0 && cRef) negItems.push({ name: `${co.agency} Multiple`, val: co.multipleX, ref: cRef });
  }
  if (negItems.length > 0) {
    checks.push({
      id: "MSR-NEG",
      kind: "MSR_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative UPB, Servicing Fees, Loan Count, Escrow, Advances & CPR Bounds",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/zero values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // MSR-01: Total UPB = Agency UPB + Non-Agency UPB
  if (totalUpb !== undefined && agencyUpb !== undefined && nonAgencyUpb !== undefined) {
    const expUpb = agencyUpb + nonAgencyUpb;
    const diff = Math.abs(totalUpb - expUpb);
    const tol = Math.max(matDollars, totalUpb * 0.001);
    checks.push({
      id: "MSR-01",
      kind: "MSR_UPB_VALUATION",
      category: "UPB & MSR Valuation",
      title: "Total Servicing UPB = Agency UPB + Non-Agency UPB",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expUpb,
      actualValue: totalUpb,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total UPB (${fmtMoney(totalUpb, currency)}) ties to Agency (${fmtMoney(agencyUpb, currency)}) + Non-Agency (${fmtMoney(nonAgencyUpb, currency)}).`
          : `Total UPB (${fmtMoney(totalUpb, currency)}) breaks vs Agency + Non-Agency (${fmtMoney(expUpb, currency)}, Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.totalUpb!.ref, f.agencyUpb!.ref, f.nonAgencyUpb!.ref],
    });
  }

  // MSR-02A & MSR-02B: MSR Fair Value = Total UPB × Price (% UPB) AND MSR Multiple = Price (% UPB) / Net Servicing Fee (%)
  if (totalUpb !== undefined && msrFv !== undefined && pricePct !== undefined) {
    const expFv = totalUpb * (pricePct / 100);
    const diff = Math.abs(msrFv - expFv);
    const tol = Math.max(matDollars, msrFv * 0.005);
    checks.push({
      id: "MSR-02A",
      kind: "MSR_UPB_VALUATION",
      category: "UPB & MSR Valuation",
      title: "MSR Fair Value = Total UPB × MSR Market Price (% of UPB)",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expFv,
      actualValue: msrFv,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `MSR Fair Value (${fmtMoney(msrFv, currency)}) ties to ${fmtMoney(totalUpb, currency)} × ${fmtPct(pricePct)} = ${fmtMoney(expFv, currency)}.`
          : `MSR Fair Value (${fmtMoney(msrFv, currency)}) breaks vs ${fmtMoney(totalUpb, currency)} × ${fmtPct(pricePct)} = ${fmtMoney(expFv, currency)}.`,
      refs: [f.msrFairValue!.ref, f.totalUpb!.ref, f.msrPricePctUpb!.ref],
    });
  }

  const effPricePct = pricePct ?? (totalUpb && totalUpb > 0 && msrFv !== undefined ? (msrFv / totalUpb) * 100 : undefined);
  const usedGrossFallbackForNet = netFeeBps === undefined && gFeeBps === undefined && grossFeeBps !== undefined;
  if (usedGrossFallbackForNet) {
    warnings.push("Net Servicing Fee not reported; MSR Multiple / Revenue proofs referenced Gross Servicing Fee as proxy.");
  }
  const effNetFeeBps = netFeeBps ?? (grossFeeBps !== undefined && gFeeBps !== undefined ? grossFeeBps - gFeeBps : grossFeeBps);
  const compMult = effPricePct !== undefined && effNetFeeBps !== undefined && effNetFeeBps > 0 ? (effPricePct * 100) / effNetFeeBps : undefined;
  if (repMult !== undefined && compMult !== undefined) {
    const diff = Math.abs(repMult - compMult);
    const multRefs = [
      f.msrMultipleX!.ref,
      f.msrPricePctUpb?.ref ?? f.msrFairValue?.ref,
      pricePct === undefined ? f.totalUpb?.ref : undefined,
      f.netServicingFeeBps?.ref ?? f.grossServicingFeeBps?.ref,
      netFeeBps === undefined ? f.gFeeOrExcessBps?.ref : undefined,
    ].filter(Boolean) as MsrValuationCellRef[];
    checks.push({
      id: "MSR-02B",
      kind: "MSR_UPB_VALUATION",
      category: "UPB & MSR Valuation",
      title: "MSR Multiple (x) = Market Price (% of UPB) / Net Servicing Fee (%)",
      status: diff <= 0.08 ? "PASS" : "FAIL",
      expectedValue: compMult,
      actualValue: repMult,
      unit: "MULT",
      detail:
        diff <= 0.08
          ? `MSR Multiple (${fmtMult(repMult)}) reconciles to ${fmtPct(effPricePct)} / ${fmtBps(effNetFeeBps)} = ${fmtMult(compMult)}.`
          : `MSR Multiple (${fmtMult(repMult)}) breaks vs implied ${fmtMult(compMult)} (${fmtPct(effPricePct)} / ${fmtBps(effNetFeeBps)}).`,
      refs: multRefs,
    });
  }

  // MSR-03: Net Servicing Fee (bps) = Gross Servicing Fee (bps) − G-Fee / Excess Strip (bps)
  if (grossFeeBps !== undefined && gFeeBps !== undefined && netFeeBps !== undefined) {
    const expNet = grossFeeBps - gFeeBps;
    const diff = Math.abs(netFeeBps - expNet);
    checks.push({
      id: "MSR-03",
      kind: "MSR_ECONOMICS_NOI",
      category: "Servicing Economics, Escrow Float & NOI",
      title: "Net Servicing Fee (bps) = Gross Servicing Fee − G-Fee / Excess Strip",
      status: diff <= 0.5 ? "PASS" : "FAIL",
      expectedValue: expNet,
      actualValue: netFeeBps,
      unit: "BPS",
      detail:
        diff <= 0.5
          ? `Net Servicing Fee (${fmtBps(netFeeBps)}) ties to Gross (${fmtBps(grossFeeBps)}) − Strip (${fmtBps(gFeeBps)}).`
          : `Net Servicing Fee (${fmtBps(netFeeBps)}) breaks vs Gross (${fmtBps(grossFeeBps)}) − Strip (${fmtBps(gFeeBps)}) = ${fmtBps(expNet)}.`,
      refs: [f.netServicingFeeBps!.ref, f.grossServicingFeeBps!.ref, f.gFeeOrExcessBps!.ref],
    });
  }

  // MSR-04: Annual Servicing Fee Revenue = Total UPB × Servicing Fee Rate (RT168-03: enforce strict Gross vs Net basis!)
  if (totalUpb !== undefined && annFeeRev !== undefined && (effNetFeeBps !== undefined || grossFeeBps !== undefined)) {
    const rawRevTag = f.annualServicingFeeRev?.rawText ?? "";
    const feeBasis = rawRevTag.startsWith("net:") ? "net" : rawRevTag.startsWith("gross:") ? "gross" : "unspecified";
    const expNetRev = effNetFeeBps !== undefined ? totalUpb * (effNetFeeBps / 10_000) : undefined;
    const expGrossRev = grossFeeBps !== undefined ? totalUpb * (grossFeeBps / 10_000) : undefined;
    let bestExp: number;
    let basisUsed: "Net" | "Gross";
    let feeRef: MsrValuationCellRef | undefined;
    if (feeBasis === "net" && expNetRev !== undefined) {
      bestExp = expNetRev;
      basisUsed = "Net";
      feeRef = f.netServicingFeeBps?.ref ?? f.grossServicingFeeBps?.ref;
    } else if (feeBasis === "gross" && expGrossRev !== undefined) {
      bestExp = expGrossRev;
      basisUsed = "Gross";
      feeRef = f.grossServicingFeeBps?.ref;
    } else if (expNetRev !== undefined && expGrossRev !== undefined) {
      const diffNet = Math.abs(annFeeRev - expNetRev);
      const diffGross = Math.abs(annFeeRev - expGrossRev);
      if (diffNet <= diffGross) {
        bestExp = expNetRev;
        basisUsed = "Net";
        feeRef = f.netServicingFeeBps?.ref ?? f.grossServicingFeeBps?.ref;
      } else {
        bestExp = expGrossRev;
        basisUsed = "Gross";
        feeRef = f.grossServicingFeeBps?.ref;
        warnings.push("Annual Servicing Fee Revenue matched Gross Servicing Fee (before G-Fee / excess strip) rather than Net Servicing Fee.");
      }
    } else if (expNetRev !== undefined) {
      bestExp = expNetRev;
      basisUsed = "Net";
      feeRef = f.netServicingFeeBps?.ref ?? f.grossServicingFeeBps?.ref;
    } else {
      bestExp = expGrossRev!;
      basisUsed = "Gross";
      feeRef = f.grossServicingFeeBps?.ref;
    }
    const bestDiff = Math.abs(annFeeRev - bestExp);
    const tol = Math.max(matDollars, bestExp * 0.015);
    checks.push({
      id: "MSR-04",
      kind: "MSR_ECONOMICS_NOI",
      category: "Servicing Economics, Escrow Float & NOI",
      title: `Annualized Servicing Fee Revenue = Total UPB × ${basisUsed} Servicing Fee Rate`,
      status: bestDiff <= tol ? "PASS" : "FAIL",
      expectedValue: bestExp,
      actualValue: annFeeRev,
      unit: "MONEY",
      detail:
        bestDiff <= tol
          ? `Annual Servicing Fee Revenue (${fmtMoney(annFeeRev, currency)}) ties to UPB × ${basisUsed} Fee Rate (${fmtMoney(bestExp, currency)}).`
          : `Annual Servicing Fee Revenue (${fmtMoney(annFeeRev, currency)}) breaks vs UPB × ${basisUsed} Fee Rate (${fmtMoney(bestExp, currency)}, Δ ${fmtMoney(bestDiff, currency)}).`,
      refs: [f.annualServicingFeeRev!.ref, f.totalUpb!.ref, feeRef].filter(Boolean) as MsrValuationCellRef[],
    });
  }

  // MSR-05: Escrow Float Income = Average Escrow Balance × Earnings Credit Rate
  if (avgEscrow !== undefined && ecrPct !== undefined && floatInc !== undefined) {
    const expFloat = avgEscrow * (ecrPct / 100);
    const diff = Math.abs(floatInc - expFloat);
    const tol = Math.max(matDollars, expFloat * 0.015);
    checks.push({
      id: "MSR-05",
      kind: "MSR_ECONOMICS_NOI",
      category: "Servicing Economics, Escrow Float & NOI",
      title: "Escrow Float Income = Average Escrow Balance × Earnings Credit Rate (ECR)",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expFloat,
      actualValue: floatInc,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Escrow Float Income (${fmtMoney(floatInc, currency)}) ties to ${fmtMoney(avgEscrow, currency)} × ${fmtPct(ecrPct)} = ${fmtMoney(expFloat, currency)}.`
          : `Escrow Float Income (${fmtMoney(floatInc, currency)}) breaks vs ${fmtMoney(avgEscrow, currency)} × ${fmtPct(ecrPct)} = ${fmtMoney(expFloat, currency)}.`,
      refs: [f.escrowFloatIncome!.ref, f.avgEscrowBalance!.ref, f.escrowEarningsRatePct!.ref],
    });
  }

  // MSR-06: Direct Servicing Cost = Loan Count × Cost-to-Service per Loan
  if (loanCount !== undefined && costPerLoan !== undefined && directCost !== undefined) {
    const expCost = loanCount * costPerLoan;
    const diff = Math.abs(directCost - expCost);
    const tol = Math.max(matDollars, expCost * 0.01);
    checks.push({
      id: "MSR-06",
      kind: "MSR_ECONOMICS_NOI",
      category: "Servicing Economics, Escrow Float & NOI",
      title: "Direct Servicing Cost = Serviced Loan Count × Cost-to-Service per Loan",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expCost,
      actualValue: directCost,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Direct Servicing Cost (${fmtMoney(directCost, currency)}) ties to ${loanCount.toLocaleString("en-US")} loans × ${ccySymbol(currency)}${costPerLoan.toFixed(2)}/loan = ${fmtMoney(expCost, currency)}.`
          : `Direct Servicing Cost (${fmtMoney(directCost, currency)}) breaks vs ${loanCount.toLocaleString("en-US")} × ${ccySymbol(currency)}${costPerLoan.toFixed(2)} = ${fmtMoney(expCost, currency)}.`,
      refs: [f.directServicingCost!.ref, f.loanCount!.ref, f.costPerLoan!.ref],
    });
  }

  // MSR-07: Total Servicing Revenue & Net Servicing NOI Bridge
  if (annFeeRev !== undefined && totRev !== undefined && (floatInc !== undefined || ancRev !== undefined)) {
    const expTotRev = annFeeRev + (ancRev ?? 0) + (floatInc ?? 0);
    const diff = Math.abs(totRev - expTotRev);
    const tol = Math.max(matDollars, expTotRev * 0.01);
    checks.push({
      id: "MSR-07A",
      kind: "MSR_ECONOMICS_NOI",
      category: "Servicing Economics, Escrow Float & NOI",
      title: "Total Servicing Revenue = Servicing Fees + Ancillary Fees + Escrow Float Income",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expTotRev,
      actualValue: totRev,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total Servicing Revenue (${fmtMoney(totRev, currency)}) ties to Fees + Ancillary + Float (${fmtMoney(expTotRev, currency)}).`
          : `Total Servicing Revenue (${fmtMoney(totRev, currency)}) breaks vs component sum (${fmtMoney(expTotRev, currency)}, Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.totalServicingRevenue!.ref, f.annualServicingFeeRev!.ref, f.ancillaryFeeRev?.ref, f.escrowFloatIncome?.ref].filter(Boolean) as MsrValuationCellRef[],
    });
  }
  if (totRev !== undefined && directCost !== undefined && noi !== undefined) {
    const expNoi = totRev - directCost;
    const diff = Math.abs(noi - expNoi);
    const tol = Math.max(matDollars, Math.abs(expNoi) * 0.01);
    checks.push({
      id: "MSR-07B",
      kind: "MSR_ECONOMICS_NOI",
      category: "Servicing Economics, Escrow Float & NOI",
      title: "Net Servicing NOI = Total Servicing Revenue − Direct Servicing Cost",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expNoi,
      actualValue: noi,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Net Servicing NOI (${fmtMoney(noi, currency)}) ties to Revenue (${fmtMoney(totRev, currency)}) − Direct Cost (${fmtMoney(directCost, currency)}).`
          : `Net Servicing NOI (${fmtMoney(noi, currency)}) breaks vs Revenue − Cost = ${fmtMoney(expNoi, currency)} (Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.netServicingNoi!.ref, f.totalServicingRevenue!.ref, f.directServicingCost!.ref],
    });
  }

  // MSR-08: ASC 860-50 MSR Fair Value Roll-Forward (RT168-10: emit note if runoff/sales entered negative)
  if (begFv !== undefined && msrFv !== undefined && (additions !== undefined || runoff !== undefined || valAdj !== undefined || bulkSales !== undefined)) {
    if ((runoff !== undefined && runoff < 0) || (bulkSales !== undefined && bulkSales < 0)) {
      warnings.push("MSR Runoff Amortization / Bulk Sales entered as negative outflow; normalized as outflow subtraction in ASC 860-50 roll-forward.");
    }
    const signedRunoff = runoff !== undefined ? -Math.abs(runoff) : 0;
    const signedSales = bulkSales !== undefined ? -Math.abs(bulkSales) : 0;
    const expEnd = begFv + (additions ?? 0) + signedRunoff + (valAdj ?? 0) + signedSales;
    const diff = Math.abs(msrFv - expEnd);
    const tol = Math.max(matDollars, Math.abs(msrFv) * 0.005);
    checks.push({
      id: "MSR-08",
      kind: "MSR_ROLLFORWARD_FINANCING",
      category: "Fair Value Roll-Forward & MSR Financing",
      title: "ASC 860-50 MSR Fair Value Roll-Forward (Beg + Additions − Runoff + Valuation Adj − Sales = End)",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expEnd,
      actualValue: msrFv,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Ending MSR Fair Value (${fmtMoney(msrFv, currency)}) reconciles to roll-forward (${fmtMoney(expEnd, currency)}).`
          : `ASC 860-50 ROLL-FORWARD BREAK: Ending MSR Fair Value (${fmtMoney(msrFv, currency)}) vs implied ${fmtMoney(expEnd, currency)} (Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.begMsrFairValue!.ref, f.msrAdditions?.ref, f.msrRunoffAmort?.ref, f.msrValuationAdj?.ref, f.msrBulkSales?.ref, f.msrFairValue!.ref].filter(Boolean) as MsrValuationCellRef[],
    });
  }

  // MSR-09: MSR Financing Facility Advance Rate (Reconciliation + Conservative Worst-Of Ceiling)
  const compAdvRate = drawnDebt !== undefined && msrFv !== undefined && msrFv > 0 ? (drawnDebt / msrFv) * 100 : undefined;
  if (repAdvRate !== undefined && compAdvRate !== undefined) {
    const diff = Math.abs(repAdvRate - compAdvRate);
    checks.push({
      id: "MSR-09A",
      kind: "MSR_ROLLFORWARD_FINANCING",
      category: "Fair Value Roll-Forward & MSR Financing",
      title: "MSR Advance Rate % = Drawn MSR Financing Debt / MSR Fair Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compAdvRate,
      actualValue: repAdvRate,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reported MSR Advance Rate (${fmtPct(repAdvRate)}) ties to ${fmtMoney(drawnDebt, currency)} / ${fmtMoney(msrFv, currency)} = ${fmtPct(compAdvRate)}.`
          : `MSR ADVANCE RATE BREAK: Reported (${fmtPct(repAdvRate)}) vs computed ${fmtPct(compAdvRate)} (Δ ${diff.toFixed(2)}pp).`,
      refs: [f.advanceRatePct!.ref, f.drawnMsrDebt!.ref, f.msrFairValue!.ref],
    });
  }
  const worstAdvRate =
    repAdvRate !== undefined && compAdvRate !== undefined ? Math.max(repAdvRate, compAdvRate) : (compAdvRate ?? repAdvRate);
  if (worstAdvRate !== undefined) {
    const advSt = worstAdvRate > 85.0 ? "FAIL" : worstAdvRate > maxAdvanceRatePct ? "WARN" : "PASS";
    checks.push({
      id: "MSR-09",
      kind: "MSR_ROLLFORWARD_FINANCING",
      category: "Fair Value Roll-Forward & MSR Financing",
      title: `MSR Financing Facility Advance Rate Ceiling (<= ${maxAdvanceRatePct.toFixed(1)}% / Margin-Call Breach > 85.0%)`,
      status: advSt,
      expectedValue: maxAdvanceRatePct,
      actualValue: worstAdvRate,
      unit: "PCT",
      detail:
        advSt === "PASS"
          ? `MSR Advance Rate (${fmtPct(worstAdvRate)}) is within facility borrowing-base ceiling (${fmtPct(maxAdvanceRatePct)}).`
          : advSt === "FAIL"
            ? `MARGIN-CALL BREACH: MSR Advance Rate (${fmtPct(worstAdvRate)}) exceeds 85.0% hard financing cap.`
            : `Elevated MSR Leverage: Advance Rate (${fmtPct(worstAdvRate)}) exceeds target ceiling (${fmtPct(maxAdvanceRatePct)}).`,
      refs: [f.advanceRatePct?.ref, f.drawnMsrDebt?.ref, f.msrFairValue?.ref].filter(Boolean) as MsrValuationCellRef[],
    });
  }

  // MSR-10: FHFA / Fannie Mae / Freddie Mac Agency Seller-Servicer Eligibility Covenants (RT168-01 + RT168-06!)
  const agencyBaseUpb = agencyUpb ?? totalUpb;
  if (agencyUpb === undefined && totalUpb !== undefined && (tnw !== undefined || liq !== undefined)) {
    warnings.push("Agency UPB not reported separately; FHFA minimum net worth & liquidity floors evaluated against Total UPB proxy.");
  }
  if (tnw !== undefined && agencyBaseUpb !== undefined) {
    const isUsd = currency === "USD";
    const fixedFloor = isUsd ? 2_500_000 : 0;
    if (!isUsd) {
      warnings.push(`Non-USD portfolio (${currency}): US FHFA $2.5M fixed net-worth floor omitted; applied 25 bps proportional UPB floor.`);
    }
    const reqTnw = fixedFloor + 0.0025 * agencyBaseUpb;
    const tnwOk = tnw >= reqTnw - matDollars;
    checks.push({
      id: "MSR-10A",
      kind: "MSR_AGENCY_COVENANTS",
      category: "FHFA / GSE Agency Eligibility Covenants",
      title: isUsd ? "FHFA Minimum Net Worth Floor (>= $2.5M + 25 bps × Agency UPB)" : `Proportional Servicer Net Worth Floor (>= 25 bps × UPB, ${currency})`,
      status: tnwOk ? "PASS" : "FAIL",
      expectedValue: reqTnw,
      actualValue: tnw,
      unit: "MONEY",
      detail: tnwOk
        ? `Tangible Net Worth (${fmtMoney(tnw, currency)}) exceeds minimum net worth floor (${fmtMoney(reqTnw, currency)}).`
        : `NET WORTH FLOOR BREACH: Tangible Net Worth (${fmtMoney(tnw, currency)}) is below required ${fmtMoney(reqTnw, currency)}${isUsd ? " ($2.5M + 25 bps UPB)" : " (25 bps UPB)"}.`,
      refs: [f.tangibleNetWorth!.ref, (f.agencyUpb ?? f.totalUpb)!.ref],
    });
  }
  if (liq !== undefined && agencyBaseUpb !== undefined) {
    const reqLiq = 0.00035 * agencyBaseUpb;
    const liqOk = liq >= reqLiq - matDollars;
    checks.push({
      id: "MSR-10B",
      kind: "MSR_AGENCY_COVENANTS",
      category: "FHFA / GSE Agency Eligibility Covenants",
      title: "FHFA Minimum Liquidity Floor (>= 3.5 bps × Agency UPB)",
      status: liqOk ? "PASS" : "FAIL",
      expectedValue: reqLiq,
      actualValue: liq,
      unit: "MONEY",
      detail: liqOk
        ? `Unrestricted Liquidity (${fmtMoney(liq, currency)}) exceeds FHFA 3.5 bps floor (${fmtMoney(reqLiq, currency)}).`
        : `FHFA LIQUIDITY BREACH: Unrestricted Liquidity (${fmtMoney(liq, currency)}) is below required ${fmtMoney(reqLiq, currency)}.`,
      refs: [f.unrestrictedLiquidity!.ref, (f.agencyUpb ?? f.totalUpb)!.ref],
    });
  }
  const compNwRatio = tnw !== undefined && totAssets !== undefined && totAssets > 0 ? (tnw / totAssets) * 100 : undefined;
  // RT168-01: Reconcile reported vs computed Tangible Net Worth Ratio to prevent fraud masking!
  if (repNwRatio !== undefined && compNwRatio !== undefined) {
    const diff = Math.abs(repNwRatio - compNwRatio);
    checks.push({
      id: "MSR-10D",
      kind: "MSR_AGENCY_COVENANTS",
      category: "FHFA / GSE Agency Eligibility Covenants",
      title: "Tangible Net Worth Ratio % = Tangible Net Worth / Total Assets",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compNwRatio,
      actualValue: repNwRatio,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reported TNW Ratio (${fmtPct(repNwRatio)}) ties to ${fmtMoney(tnw, currency)} / ${fmtMoney(totAssets, currency)} = ${fmtPct(compNwRatio)}.`
          : `TNW RATIO BREAK: Reported (${fmtPct(repNwRatio)}) vs computed ${fmtPct(compNwRatio)} (Δ ${diff.toFixed(2)}pp).`,
      refs: [f.netWorthRatioPct!.ref, f.tangibleNetWorth!.ref, f.totalAssets!.ref],
    });
  }
  const worstNwRatio =
    repNwRatio !== undefined && compNwRatio !== undefined ? Math.min(repNwRatio, compNwRatio) : (compNwRatio ?? repNwRatio);
  if (worstNwRatio !== undefined) {
    const nwSt = worstNwRatio < 6.0 ? "FAIL" : worstNwRatio < minNetWorthRatioPct ? "WARN" : "PASS";
    checks.push({
      id: "MSR-10C",
      kind: "MSR_AGENCY_COVENANTS",
      category: "FHFA / GSE Agency Eligibility Covenants",
      title: `FHFA Capital Ratio Floor (TNW / Total Assets >= ${minNetWorthRatioPct.toFixed(1)}% / Hard Floor 6.0%)`,
      status: nwSt,
      expectedValue: minNetWorthRatioPct,
      actualValue: worstNwRatio,
      unit: "PCT",
      detail:
        nwSt === "PASS"
          ? `Tangible Net Worth Ratio (${fmtPct(worstNwRatio)}) exceeds FHFA capital ratio floor (${fmtPct(minNetWorthRatioPct)}).`
          : nwSt === "FAIL"
            ? `FHFA CAPITAL RATIO BREACH: TNW / Total Assets (${fmtPct(worstNwRatio)}) is below mandatory 6.00% GSE floor.`
            : `Tight Capital Cushion: TNW / Total Assets (${fmtPct(worstNwRatio)}) is below target (${fmtPct(minNetWorthRatioPct)}).`,
      refs: [f.netWorthRatioPct?.ref, f.tangibleNetWorth?.ref, f.totalAssets?.ref].filter(Boolean) as MsrValuationCellRef[],
    });
  }

  // MSR-11: Prepayment Speed (CPR) & Refinancing Incentive Consistency
  if (cpr !== undefined) {
    const inTheMoneyBps = wac !== undefined && pmms !== undefined ? (wac - pmms) * 100 : undefined;
    const unrealisticLowCpr = inTheMoneyBps !== undefined && inTheMoneyBps >= 100 && cpr < 8.0;
    const cprSt = cpr > 100 ? "FAIL" : unrealisticLowCpr || cpr > maxCprPct ? "WARN" : "PASS";
    checks.push({
      id: "MSR-11",
      kind: "MSR_PREPAY_HEDGE",
      category: "Prepayment (CPR), Delinquency & DV01 Hedging",
      title: `Prepayment Speed (CPR) Realism & Refi Incentive Consistency (<= ${maxCprPct.toFixed(1)}%)`,
      status: cprSt,
      expectedValue: maxCprPct,
      actualValue: cpr,
      unit: "PCT",
      detail:
        cprSt === "PASS"
          ? `Modeled CPR (${fmtPct(cpr)}) is realistic${inTheMoneyBps !== undefined ? ` given refi incentive ${inTheMoneyBps >= 0 ? "+" : ""}${inTheMoneyBps.toFixed(0)} bps (WAC ${fmtPct(wac)} vs PMMS ${fmtPct(pmms)})` : ""}.`
          : unrealisticLowCpr
            ? `OPTIMISTIC PREPAYMENT RISK: Portfolio is +${inTheMoneyBps!.toFixed(0)} bps in-the-money (WAC ${fmtPct(wac)} vs PMMS ${fmtPct(pmms)}) yet modeled CPR is only ${fmtPct(cpr)}.`
            : cpr > 100
              ? `Invalid CPR (${fmtPct(cpr)} > 100%).`
              : `Elevated Prepayment Speed: CPR (${fmtPct(cpr)}) exceeds runoff watch ceiling (${fmtPct(maxCprPct)}).`,
      refs: [f.cprPct!.ref, f.wacPct?.ref, f.pmmsRatePct?.ref].filter(Boolean) as MsrValuationCellRef[],
    });
  }

  // MSR-12: Interest-Rate DV01 Hedge Reconciliation & Coverage Ratio (RT168-02 + RT168-13!)
  if (msrDv01 !== undefined && hedgeDv01 !== undefined && netDv01 !== undefined) {
    const expNetDv01 = msrDv01 + hedgeDv01;
    const diff = Math.abs(netDv01 - expNetDv01);
    const tol = hasExplicitMat ? Math.max(matDollars, Math.abs(msrDv01) * 0.01) : Math.max(1000, Math.abs(msrDv01) * 0.01);
    checks.push({
      id: "MSR-12A",
      kind: "MSR_PREPAY_HEDGE",
      category: "Prepayment (CPR), Delinquency & DV01 Hedging",
      title: "Net Portfolio DV01 = MSR DV01 + Interest-Rate Hedge DV01",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expNetDv01,
      actualValue: netDv01,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Net DV01 (${fmtMoney(netDv01, currency)}) ties to MSR DV01 (${fmtMoney(msrDv01, currency)}) + Hedge DV01 (${fmtMoney(hedgeDv01, currency)}).`
          : `DV01 RECONCILIATION BREAK: Net DV01 (${fmtMoney(netDv01, currency)}) vs MSR + Hedge = ${fmtMoney(expNetDv01, currency)}.`,
      refs: [f.netDv01!.ref, f.msrDv01!.ref, f.hedgeDv01!.ref],
    });
  }
  const compHedgeRatio =
    msrDv01 !== undefined && hedgeDv01 !== undefined && Math.abs(msrDv01) > 0
      ? (msrDv01 * hedgeDv01 < 0 ? Math.abs(hedgeDv01) / Math.abs(msrDv01) : -Math.abs(hedgeDv01) / Math.abs(msrDv01)) * 100
      : undefined;
  // RT168-02: Reconcile reported vs computed Hedge Ratio to prevent fraud masking!
  if (repHedgeRatio !== undefined && compHedgeRatio !== undefined) {
    const diff = Math.abs(repHedgeRatio - compHedgeRatio);
    checks.push({
      id: "MSR-12C",
      kind: "MSR_PREPAY_HEDGE",
      category: "Prepayment (CPR), Delinquency & DV01 Hedging",
      title: "Reported MSR Hedge Ratio % Ties to Computed |Hedge DV01| / |MSR DV01|",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compHedgeRatio,
      actualValue: repHedgeRatio,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reported Hedge Ratio (${fmtPct(repHedgeRatio)}) ties to computed ${fmtPct(compHedgeRatio)}.`
          : `HEDGE RATIO BREAK: Reported (${fmtPct(repHedgeRatio)}) vs computed ${fmtPct(compHedgeRatio)} (Δ ${diff.toFixed(2)}pp).`,
      refs: [f.hedgeRatioPct!.ref, f.msrDv01!.ref, f.hedgeDv01!.ref],
    });
  }
  const effHedgeRatio = compHedgeRatio ?? repHedgeRatio;
  if (effHedgeRatio !== undefined) {
    const hrSt = effHedgeRatio < 0 || effHedgeRatio > 150 ? "FAIL" : effHedgeRatio < 70 || effHedgeRatio > 115 ? "WARN" : "PASS";
    checks.push({
      id: "MSR-12B",
      kind: "MSR_PREPAY_HEDGE",
      category: "Prepayment (CPR), Delinquency & DV01 Hedging",
      title: "MSR Interest-Rate Hedge Ratio Corridor (70% – 115% of MSR DV01)",
      status: hrSt,
      expectedValue: 100,
      actualValue: effHedgeRatio,
      unit: "PCT",
      detail:
        hrSt === "PASS"
          ? `MSR DV01 Hedge Ratio (${fmtPct(effHedgeRatio)}) sits cleanly inside institutional corridor (70%–115%).`
          : hrSt === "FAIL"
            ? `CRITICAL HEDGE MISALIGNMENT: Hedge Ratio (${fmtPct(effHedgeRatio)}) amplifies rate risk or severely over-hedges MSR duration.`
            : `Hedge Ratio Drift: ${fmtPct(effHedgeRatio)} is outside institutional target corridor (70%–115%).`,
      refs: [f.hedgeRatioPct?.ref, f.msrDv01?.ref, f.hedgeDv01?.ref].filter(Boolean) as MsrValuationCellRef[],
    });
  }

  // MSR-13: 60+ Day Delinquency & Servicing-Advance Facility Coverage
  if (dq60 !== undefined) {
    const dqSt = dq60 > 8.0 ? "FAIL" : dq60 > maxDq60Pct ? "WARN" : "PASS";
    checks.push({
      id: "MSR-13A",
      kind: "MSR_PREPAY_HEDGE",
      category: "Prepayment (CPR), Delinquency & DV01 Hedging",
      title: `60+ Day Serious Delinquency Ceiling (<= ${maxDq60Pct.toFixed(1)}% / Distress > 8.0%)`,
      status: dqSt,
      expectedValue: maxDq60Pct,
      actualValue: dq60,
      unit: "PCT",
      detail:
        dqSt === "PASS"
          ? `60+ Day Delinquency (${fmtPct(dq60)}) is within institutional servicing ceiling (${fmtPct(maxDq60Pct)}).`
          : dqSt === "FAIL"
            ? `SEVERE DELINQUENCY STRESS: 60+ Day Delinquency (${fmtPct(dq60)}) exceeds 8.00% advance-liquidity stress threshold.`
            : `Elevated Delinquency: 60+ Day Delinquency (${fmtPct(dq60)}) exceeds ${fmtPct(maxDq60Pct)}.`,
      refs: [f.dq60Pct!.ref],
    });
  }
  if (servAdv !== undefined && advCap !== undefined) {
    const covOk = advCap >= servAdv - matDollars;
    checks.push({
      id: "MSR-13B",
      kind: "MSR_ROLLFORWARD_FINANCING",
      category: "Fair Value Roll-Forward & MSR Financing",
      title: "Servicing Advance Facility Capacity >= Total Outstanding Servicing Advances",
      status: covOk ? "PASS" : "FAIL",
      expectedValue: servAdv,
      actualValue: advCap,
      unit: "MONEY",
      detail: covOk
        ? `Advance Facility Capacity (${fmtMoney(advCap, currency)}) covers Outstanding Advances (${fmtMoney(servAdv, currency)}) with ${fmtMoney(advCap - servAdv, currency)} headroom.`
        : `ADVANCE CAPACITY DEFICIT: Outstanding Advances (${fmtMoney(servAdv, currency)}) exceed Facility Capacity (${fmtMoney(advCap, currency)}).`,
      refs: [f.advanceFacilityCapacity!.ref, f.servicingAdvances!.ref],
    });
  }

  // MSR-14: Multi-Agency Cohort Schedule Reconciliation (RT168-05: group per tableIdx + per-cohort UPB×Price=FV + Loan Count sum!)
  let cohortSumUpb: number | undefined;
  let cohortSumFv: number | undefined;
  if (cohorts.length > 0) {
    const groups = new Map<number, MsrAgencyCohort[]>();
    for (const c of cohorts) {
      const k = c.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(c);
      groups.set(k, arr);
    }
    const groupList = [...groups.values()];
    cohortSumUpb = groupList[0]!.reduce((a, c) => a + (c.upb ?? 0), 0);
    cohortSumFv = groupList[0]!.reduce((a, c) => a + (c.fairValue ?? 0), 0);

    if (totalUpb !== undefined) {
      const brokenUpbGroups: string[] = [];
      let worstActual = cohortSumUpb;
      for (let gi = 0; gi < groupList.length; gi++) {
        const gSum = groupList[gi]!.reduce((a, c) => a + (c.upb ?? 0), 0);
        const diff = Math.abs(gSum - totalUpb);
        const tol = Math.max(matDollars, totalUpb * 0.005);
        if (diff > tol) {
          brokenUpbGroups.push(`Schedule ${gi + 1}: ${fmtMoney(gSum, currency)}`);
          worstActual = gSum;
        }
      }
      checks.push({
        id: "MSR-14A",
        kind: "MSR_COHORT_SCHEDULE",
        category: "Agency Cohort Schedule",
        title: "Sum of Agency Cohort UPBs Ties to Total Servicing UPB",
        status: brokenUpbGroups.length === 0 ? "PASS" : "FAIL",
        expectedValue: totalUpb,
        actualValue: worstActual,
        unit: "MONEY",
        detail:
          brokenUpbGroups.length === 0
            ? `All ${groupList.length} cohort schedule${groupList.length === 1 ? "" : "s"} (${cohorts.length} rows) tie to Total UPB (${fmtMoney(totalUpb, currency)}).`
            : `COHORT UPB MISMATCH: ${brokenUpbGroups.join("; ")} vs Total UPB (${fmtMoney(totalUpb, currency)}).`,
        refs: [f.totalUpb!.ref, ...cohorts.slice(0, 6).map((c) => c.upbRef!).filter(Boolean)],
      });
    }
    if (msrFv !== undefined) {
      const brokenFvGroups: string[] = [];
      let worstActual = cohortSumFv;
      for (let gi = 0; gi < groupList.length; gi++) {
        const gSum = groupList[gi]!.reduce((a, c) => a + (c.fairValue ?? 0), 0);
        const diff = Math.abs(gSum - msrFv);
        const tol = Math.max(matDollars, msrFv * 0.005);
        if (diff > tol) {
          brokenFvGroups.push(`Schedule ${gi + 1}: ${fmtMoney(gSum, currency)}`);
          worstActual = gSum;
        }
      }
      checks.push({
        id: "MSR-14B",
        kind: "MSR_COHORT_SCHEDULE",
        category: "Agency Cohort Schedule",
        title: "Sum of Agency Cohort Fair Values Ties to Total MSR Fair Value",
        status: brokenFvGroups.length === 0 ? "PASS" : "FAIL",
        expectedValue: msrFv,
        actualValue: worstActual,
        unit: "MONEY",
        detail:
          brokenFvGroups.length === 0
            ? `All ${groupList.length} cohort schedule${groupList.length === 1 ? "" : "s"} tie to Total MSR Fair Value (${fmtMoney(msrFv, currency)}).`
            : `COHORT FAIR VALUE MISMATCH: ${brokenFvGroups.join("; ")} vs Total MSR Fair Value (${fmtMoney(msrFv, currency)}).`,
        refs: [f.msrFairValue!.ref, ...cohorts.slice(0, 6).map((c) => c.fvRef!).filter(Boolean)],
      });
    }

    // RT168-05: Per-cohort UPB × Price (% UPB) = Fair Value arithmetic check!
    const pricedCohorts = cohorts.filter((c) => c.upb !== undefined && c.pricePctUpb !== undefined && c.fairValue !== undefined);
    if (pricedCohorts.length > 0) {
      const brokenCohorts: Array<{ agency: string; exp: number; act: number; ref?: MsrValuationCellRef }> = [];
      for (const co of pricedCohorts) {
        const expFv = co.upb! * (co.pricePctUpb! / 100);
        const diff = Math.abs(co.fairValue! - expFv);
        const tol = Math.max(matDollars, Math.abs(co.fairValue!) * 0.01);
        if (diff > tol) brokenCohorts.push({ agency: co.agency, exp: expFv, act: co.fairValue!, ref: co.fvRef ?? co.ref });
      }
      checks.push({
        id: "MSR-14C",
        kind: "MSR_COHORT_SCHEDULE",
        category: "Agency Cohort Schedule",
        title: "Per-Cohort MSR Fair Value = Cohort UPB × Cohort Price (% UPB)",
        status: brokenCohorts.length === 0 ? "PASS" : "FAIL",
        expectedValue: 0,
        actualValue: brokenCohorts.length,
        unit: "COUNT",
        detail:
          brokenCohorts.length === 0
            ? `All ${pricedCohorts.length} priced cohorts reconcile to Cohort UPB × Price (% UPB).`
            : `PER-COHORT VALUATION BREAK on ${brokenCohorts.map((b) => `${b.agency} (actual ${fmtMoney(b.act, currency)} vs ${fmtMoney(b.exp, currency)})`).join("; ")}.`,
        refs: brokenCohorts.length > 0
          ? (brokenCohorts.slice(0, 6).map((b) => b.ref).filter(Boolean) as MsrValuationCellRef[])
          : (pricedCohorts.slice(0, 4).map((c) => c.fvRef ?? c.ref).filter(Boolean) as MsrValuationCellRef[]),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  if (totalChecks === 0) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { totalUpb, msrFairValue: msrFv, cohortCount: cohorts.length, msrScore: 0, msrGrade: "N/A" },
      cohorts,
      checks: [],
      warnings: [...warnings, "Insufficient paired Mortgage-Servicing Rights (MSR) metrics to execute deterministic proofs."],
    };
  }

  let score = Math.round(((passCount + 0.5 * warningCount) / totalChecks) * 100);
  const hasCriticalBreach = checks.some(
    (c) =>
      (c.id === "MSR-01" ||
        c.id === "MSR-02A" ||
        c.id === "MSR-08" ||
        c.id === "MSR-09A" ||
        c.id === "MSR-09" ||
        c.id === "MSR-10A" ||
        c.id === "MSR-10B" ||
        c.id === "MSR-10C" ||
        c.id === "MSR-10D" ||
        c.id === "MSR-12A" ||
        c.id === "MSR-12B" ||
        c.id === "MSR-12C" ||
        c.id === "MSR-13A" ||
        c.id === "MSR-13B" ||
        c.id === "MSR-14A" ||
        c.id === "MSR-14B" ||
        c.id === "MSR-14C" ||
        c.id === "MSR-NEG" ||
        c.id === "MSR-ERR") &&
      c.status === "FAIL",
  );
  if (hasCriticalBreach) score = Math.min(score, 40);
  // RT168-13: A FAIL report can NEVER receive grade A+ (cap <= 94)!
  if (failCount > 0 && score >= 95) score = 94;
  score = Math.max(0, Math.min(100, score));

  const grade: MsrValuationMetrics["msrGrade"] =
    score >= 95 ? "A+" : score >= 90 ? "A" : score >= 80 ? "B" : score >= 70 ? "C" : score >= 60 ? "D" : "F";
  const overallStatus: MsrValuationReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  return {
    version: CROSSFOOT_VERSION,
    sourceName,
    periodLabel,
    currency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      totalUpb,
      agencyUpb,
      nonAgencyUpb,
      loanCount,
      msrFairValue: msrFv,
      msrPricePctUpb: effPricePct,
      grossServicingFeeBps: grossFeeBps,
      gFeeOrExcessBps: gFeeBps,
      netServicingFeeBps: effNetFeeBps,
      msrMultipleX: repMult ?? compMult,
      annualServicingFeeRev: annFeeRev,
      ancillaryFeeRev: ancRev,
      avgEscrowBalance: avgEscrow,
      escrowEarningsRatePct: ecrPct,
      escrowFloatIncome: floatInc,
      totalServicingRevenue: totRev,
      costPerLoan,
      directServicingCost: directCost,
      netServicingNoi: noi,
      begMsrFairValue: begFv,
      msrAdditions: additions,
      msrRunoffAmort: runoff,
      msrValuationAdj: valAdj,
      msrBulkSales: bulkSales,
      drawnMsrDebt: drawnDebt,
      advanceRatePct: worstAdvRate,
      servicingAdvances: servAdv,
      advanceFacilityCapacity: advCap,
      tangibleNetWorth: tnw,
      unrestrictedLiquidity: liq,
      totalAssets: totAssets,
      netWorthRatioPct: worstNwRatio,
      wacPct: wac,
      pmmsRatePct: pmms,
      cprPct: cpr,
      discountRatePct: discRate,
      dq60Pct: dq60,
      msrDv01,
      hedgeDv01,
      netDv01,
      hedgeRatioPct: effHedgeRatio,
      cohortCount: cohorts.length,
      cohortSumUpb,
      cohortSumFairValue: cohortSumFv,
      msrScore: score,
      msrGrade: grade,
    },
    cohorts,
    checks,
    warnings,
  };
}

export function renderMsrValuationMarkdown(
  report: MsrValuationReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = report.currency;
  const clientLine = engagement?.clientName ? escapeMd(engagement.clientName) : escapeMd(report.sourceName);
  const periodLine = engagement?.engagementPeriod ? escapeMd(engagement.engagementPeriod) : escapeMd(report.periodLabel);
  const prepLine =
    engagement?.preparedBy || engagement?.reviewer
      ? `- **Prepared By / Reviewer:** ${escapeMd(engagement?.preparedBy || "—")} / ${escapeMd(engagement?.reviewer || "—")}`
      : null;

  const lines: string[] = [
    `# Crossfoot Institutional Mortgage-Servicing Rights (MSR) Valuation & Agency Covenant Audit (v${report.version})`,
    "",
    `- **MSR Servicer / Portfolio:** ${clientLine}`,
    `- **Period:** ${periodLine} | **Currency:** ${escapeMd(ccy)}`,
    ...(prepLine ? [prepLine] : []),
    `- **Integrity Score:** **${m.msrScore}/100 (${m.msrGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive MSR Valuation, Servicing NOI & Agency Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Total Servicing UPB | ${fmtMoney(m.totalUpb, ccy)} | MSR Fair Value | ${fmtMoney(m.msrFairValue, ccy)} (${fmtPct(m.msrPricePctUpb)}) |`,
    `| Net Servicing Fee / Multiple | ${fmtBps(m.netServicingFeeBps)} / ${fmtMult(m.msrMultipleX)} | Loan Count / Cost per Loan | ${m.loanCount !== undefined ? m.loanCount.toLocaleString("en-US") : "—"} / ${m.costPerLoan !== undefined ? `${ccySymbol(ccy)}${m.costPerLoan.toFixed(2)}` : "—"} |`,
    `| Total Servicing Revenue / NOI | ${fmtMoney(m.totalServicingRevenue, ccy)} / ${fmtMoney(m.netServicingNoi, ccy)} | Escrow Float Income | ${fmtMoney(m.escrowFloatIncome, ccy)} |`,
    `| Drawn MSR Debt / Advance Rate | ${fmtMoney(m.drawnMsrDebt, ccy)} / ${fmtPct(m.advanceRatePct)} | Tangible Net Worth / Ratio | ${fmtMoney(m.tangibleNetWorth, ccy)} (${fmtPct(m.netWorthRatioPct)}) |`,
    `| WAC / PMMS / CPR | ${fmtPct(m.wacPct)} / ${fmtPct(m.pmmsRatePct)} / ${fmtPct(m.cprPct)} | 60+ Day DQ / Hedge Ratio | ${fmtPct(m.dq60Pct)} / ${fmtPct(m.hedgeRatioPct)} |`,
    "",
  ];

  if (report.checks.length > 0) {
    lines.push("## Deterministic Proof Ledger");
    lines.push("| ID | Category | Proof | Status | Detail |");
    lines.push("|---|---|---|---|---|");
    for (const c of report.checks) {
      lines.push(`| ${escapeMd(c.id)} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | **${c.status}** | ${escapeMd(c.detail)} |`);
    }
    lines.push("");
  }

  if (report.cohorts.length > 0) {
    lines.push("## Agency / Product MSR Cohort Schedule");
    lines.push("| Agency / Cohort | UPB | Net Fee | CPR | Price (% UPB) | MSR Fair Value |");
    lines.push("|---|---:|---:|---:|---:|---:|");
    for (const co of report.cohorts) {
      lines.push(
        `| ${escapeMd(co.agency)} | ${fmtMoney(co.upb, ccy)} | ${fmtBps(co.netServicingFeeBps)} | ${fmtPct(co.cprPct)} | ${fmtPct(co.pricePctUpb)} | ${fmtMoney(co.fairValue, ccy)} |`,
      );
    }
    lines.push("");
  }

  if (report.warnings.length > 0) {
    lines.push("## Warnings");
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
    lines.push("");
  }

  return lines.join("\n");
}

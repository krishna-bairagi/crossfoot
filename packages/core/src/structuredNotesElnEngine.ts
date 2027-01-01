import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface StructuredNotesElnAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum distribution / structuring upfront fee (%). Default 3.50% (FINRA / MiFID II suitability). > 6.0% FAIL. */
  maxUpfrontFeePct?: number;
  /** Minimum SEC Item 402 / PRIIPs Estimated Initial Value (% of Par). Default 92.0%. */
  minEstimatedInitialValuePct?: number;
  /** Maximum Issuer 5Y CDS Spread (bps). Default 150 bps (> 300 bps FAIL). */
  maxIssuerCdsBps?: number;
  /** Maximum Knock-In (KI) Put Barrier (% of Initial). Default 85.0%. */
  maxKiBarrierPct?: number;
  currency?: string;
}

export type StructuredNotesElnCheckKind =
  | "ELN_STRUCTURE_FLOOR"
  | "ELN_BARRIER_HIERARCHY"
  | "ELN_PAYOFF_COUPON"
  | "ELN_ISSUER_CREDIT"
  | "ELN_BASKET_SCHEDULE"
  | "ELN_FORMULA_INTEGRITY";

export interface StructuredNotesElnCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface StructuredNotesElnCheck {
  id: string;
  kind: StructuredNotesElnCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "BPS" | "MONTHS" | "NUM" | "COUNT";
  detail: string;
  refs: StructuredNotesElnCellRef[];
}

export interface StructuredNoteUnderlying {
  ticker: string;
  assetName?: string;
  initialFixing?: number;
  currentPrice?: number;
  reportedPerfPct?: number;
  computedPerfPct?: number;
  kiBarrierLevel?: number;
  distanceToKiPct?: number;
  tableIdx?: number;
  ref?: StructuredNotesElnCellRef;
  initRef?: StructuredNotesElnCellRef;
  currRef?: StructuredNotesElnCellRef;
  perfRef?: StructuredNotesElnCellRef;
}

export interface StructuredNotesElnMetrics {
  principalNotional?: number;
  issuePricePct?: number;
  zcbBondFloorPct?: number;
  embeddedOptionValuePct?: number;
  upfrontFeePct?: number;
  hedgingCostPct?: number;
  estimatedInitialValuePct?: number;
  currentDirtyPricePct?: number;
  currentMtmValue?: number;
  autocallBarrierPct?: number;
  couponBarrierPct?: number;
  knockInBarrierPct?: number;
  downsideBufferPct?: number;
  principalProtectionPct?: number;
  periodicCouponPct?: number;
  observationFreqPerYear?: number;
  annualizedCouponPct?: number;
  riskFreeRatePct?: number;
  issuerCdsBps?: number;
  worstOfPerfPct?: number;
  impliedRedemptionPct?: number;
  tenorMonths?: number;
  nonCallMonths?: number;
  impliedVolPct?: number;
  noteDelta?: number;
  underlyingCount: number;
  basketMinPerfPct?: number;
  worstOfTicker?: string;
  kiBreachedCount: number;
  elnScore: number;
  elnGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface StructuredNotesElnReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: StructuredNotesElnMetrics;
  underlyings: StructuredNoteUnderlying[];
  checks: StructuredNotesElnCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: StructuredNotesElnCellRef;
  rawText?: string;
}

const ELN_ANCHOR_PATTERNS: RegExp[] = [
  /\bautocall(?:able)?\b/i,
  /\bequity[\s-]+linked\s+note/i,
  /\bbarrier\s+reverse\s+convertible\b/i,
  /\bprincipal[\s-]+protected\s+note\b/i,
  /\bstructured\s+(?:note|product)s?\b/i,
  /\bknock[\s-]+in\s+(?:barrier|put|level)\b/i,
  /\bcoupon\s+barrier\b/i,
  /\bautocall\s+barrier\b/i,
  /\bworst[\s-]+of\s+(?:underlying|basket|performance|return)\b/i,
  /\bzero[\s-]+coupon\s+bond\s+floor\b|\bzcb\s+(?:bond\s+)?floor\b/i,
  /\bembedded\s+option\s+value\b/i,
  /\bestimated\s+initial\s+value\b/i,
  /\bmemory\s+coupon\b|\bphoenix\s+autocall\b/i,
  /\bki\s+barrier\b/i,
];

const NON_ELN_EXCLUSION_PATTERNS: RegExp[] = [
  /\btimberland\b|\btimo\b|\bstanding\s+timber\b|\bstumpage\b/i,
  /\bcatastrophe\s+bond\b|\bcat\s+bond\b|\battachment\s+point\b|\bexhaustion\s+point\b/i,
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

function currencyPrefix(ccy: string): string {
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
    case "CHF": return "CHF ";
    default: return `${ccy.toUpperCase()} `;
  }
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = currencyPrefix(ccy);
  const neg = v < 0;
  const a = Math.abs(v);
  const body =
    a >= 1_000_000_000 ? `${(a / 1_000_000_000).toFixed(2)}B`
      : a >= 1_000_000 ? `${(a / 1_000_000).toFixed(2)}M`
        : a >= 1_000 ? `${(a / 1_000).toFixed(2)}K`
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

function fmtMonths(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return Number.isInteger(v) ? `${v}m` : `${v.toFixed(1)}m`;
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
  if (/\b(?:SEK|NOK|DKK|CNY|INR|KRW|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/.test(text)) {
    const m = text.match(/\b(SEK|NOK|DKK|CNY|INR|KRW|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/);
    if (m) return m[1]!;
  }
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

function getNumericCellMeta(cell: XlsxCellModel | undefined, isDurationHint = false): { value: number; isBps: boolean } | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return { value: v, isBps: Boolean(cell.isBpsFmt) };
  if (typeof v === "string") {
    const cleaned = v.trim();
    if (!cleaned || /^[-—–]+$|^(?:n\/a|na|tbd|none)$/i.test(cleaned)) return undefined;
    // RT167-01: Parse explicit duration suffixes (e.g. "6m", "12M", "3Y") BEFORE parseFinancialNumber so "6m" never scales to 6,000,000!
    const mYr = cleaned.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:y|yr|yrs|years?)$/i);
    if (mYr) return { value: Number(mYr[1]) * 12, isBps: false };
    if (isDurationHint) {
      const mMo = cleaned.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:m|mo|mos|months?)$/i);
      if (mMo) return { value: Number(mMo[1]), isBps: false };
    }
    const p = parseFinancialNumber(cleaned);
    if (p) return { value: Number(p.valueMicro) / 1_000_000, isBps: p.isBps };
    const mMo = cleaned.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:m|mo|mos|months?)$/i);
    if (mMo) return { value: Number(mMo[1]), isBps: false };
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
    if (!clean || clean.length > 96) return undefined;
    if (/\b(?:thousands?|millions?|billions?)\s+of\b/i.test(clean)) return undefined;
    const detected = detectScaleBanner(clean);
    if (detected > 1n) return Number(detected);
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|\bin\s+(?:billions?|\$b|€b|£b|¥b)\b/i.test(clean)) return 1_000_000_000;
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)\s*(?:in\s+)?(?:millions?|mm|m)\s*\)|\bin\s+(?:millions?|\$m|\$mm|€m|£m|¥m)\b/i.test(clean)) return 1_000_000;
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)\s*(?:in\s+)?(?:thousands?|000s?|'000s?|k)\s*\)|\bin\s+(?:thousands?|'000s?|\$k|€k|£k|¥k)\b/i.test(clean)) return 1_000;
    return undefined;
  };
  const nameHit = checkText(sheet.name);
  if (nameHit !== undefined) return nameHit;
  for (let r = 1; r <= maxR; r++) {
    let rowJoined = "";
    for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
      const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (s) rowJoined += `${s} `;
    }
    if (/\b(?:ticker|underlying)\b/i.test(rowJoined) && /\b(?:initial|strike|fixing)\b/i.test(rowJoined)) continue;
    for (let c = 1; c <= maxC; c++) {
      const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (!s) continue;
      const hit = checkText(s);
      if (hit !== undefined) return hit;
    }
  }
  return 1;
}

function hasExplicitInlineSuffix(rawVal: string): boolean {
  if (!rawVal) return false;
  const cleaned = rawVal.trim().replace(/[¹²³⁴⁵⁶⁷⁸⁹⁰*†‡]+$/g, "").trim();
  const unwrapped = cleaned.startsWith("(") && cleaned.endsWith(")") ? cleaned.slice(1, -1).trim() : cleaned;
  if (/(?:mm|[kmbt])$/i.test(unwrapped)) return true;
  const parsed = parseFinancialNumber(cleaned);
  return Boolean(parsed && parsed.scaleMultiplier > 1n);
}

function scaleMoneyValue(rawNum: number, label: string, rawText: string, sheetScale: number): number {
  if (hasExplicitInlineSuffix(rawText)) return rawNum;
  let effScale = sheetScale;
  if (/\(\s*(?:(?:us|ca|au|nz)?[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|\(\s*in\s+billions?\s*\)/i.test(label)) effScale = 1_000_000_000;
  else if (/\(\s*(?:(?:us|ca|au|nz)?[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*(?:in\s+)?(?:millions?|mm|m)\s*\)|\(\s*in\s+millions?\s*\)/i.test(label)) effScale = 1_000_000;
  else if (/\(\s*(?:(?:us|ca|au|nz)?[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*(?:in\s+)?(?:thousands?|000s?|'000s?|k)\s*\)|\(\s*in\s+thousands?\s*\)/i.test(label)) effScale = 1_000;
  else if (/\(\s*(?:exact|dollars?|full\s+dollars?|actuals?|[$€£¥]|usd|eur|gbp|cad|aud|chf|jpy)\s*\)/i.test(label)) effScale = 1;
  if (effScale >= 1_000_000 && Math.abs(rawNum) >= 1_000_000) return rawNum;
  return rawNum * effScale;
}

type FieldKey =
  | "principalNotional"
  | "issuePricePct"
  | "zcbBondFloorPct"
  | "embeddedOptionValuePct"
  | "upfrontFeePct"
  | "hedgingCostPct"
  | "estimatedInitialValuePct"
  | "currentDirtyPricePct"
  | "currentMtmValue"
  | "autocallBarrierPct"
  | "couponBarrierPct"
  | "knockInBarrierPct"
  | "downsideBufferPct"
  | "principalProtectionPct"
  | "periodicCouponPct"
  | "observationFreqPerYear"
  | "annualizedCouponPct"
  | "riskFreeRatePct"
  | "issuerCdsBps"
  | "worstOfPerfPct"
  | "impliedRedemptionPct"
  | "tenorMonths"
  | "nonCallMonths"
  | "impliedVolPct"
  | "noteDelta";

const MONEY_KEYS = new Set<FieldKey>(["principalNotional", "currentMtmValue"]);

const PCT_KEYS = new Set<FieldKey>([
  "issuePricePct",
  "zcbBondFloorPct",
  "embeddedOptionValuePct",
  "upfrontFeePct",
  "hedgingCostPct",
  "estimatedInitialValuePct",
  "currentDirtyPricePct",
  "autocallBarrierPct",
  "couponBarrierPct",
  "knockInBarrierPct",
  "downsideBufferPct",
  "principalProtectionPct",
  "periodicCouponPct",
  "annualizedCouponPct",
  "riskFreeRatePct",
  "worstOfPerfPct",
  "impliedRedemptionPct",
  "impliedVolPct",
]);

function matchElnField(label: string): { key: FieldKey; isBpsHint?: boolean } | null {
  const l = label.toLowerCase().replace(/\s+/g, " ").trim();
  if (!l || l.length > 140) return null;
  if (/\b(?:minimum|min|maximum|max|target|covenant|ceiling|hurdle|limit|policy\s+cap)\b/i.test(l)) {
    return null;
  }

  const hasMoneyHint =
    /\b(?:amount|dollars?|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:in\s+)?(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|cad|aud|nzd|hkd|sgd|chf|jpy)\s*(?:mm?|bn?|k|millions?|thousands?|billions?)?\s*\)/i.test(l);

  // Notional & MtM Value
  if (/\b(?:principal\s+notional|aggregate\s+principal|note\s+notional|notional\s+amount|issue\s+size|total\s+notional)\b/i.test(l)) {
    return { key: "principalNotional" };
  }
  if (/\b(?:current\s+)?(?:mark[\s-]+to[\s-]+market|mtm|market)\s+(?:value|valuation)\b/i.test(l)) {
    return { key: "currentMtmValue" };
  }

  // Par / ZCB Floor / Option Value / Fees / Estimated Initial Value / Dirty Price
  if (/\b(?:issue\s+price|offering\s+price)\b/i.test(l) && !hasMoneyHint) return { key: "issuePricePct" };
  if (/\b(?:zero[\s-]+coupon\s+bond\s+floor|zcb\s+(?:bond\s+)?floor|bond\s+floor)\b/i.test(l) && !hasMoneyHint) return { key: "zcbBondFloorPct" };
  if (/\b(?:embedded\s+option\s+value|option\s+budget|derivative\s+component)\b/i.test(l) && !hasMoneyHint) return { key: "embeddedOptionValuePct" };
  if (/\b(?:distribution|upfront|structuring|selling|placement)\s+(?:&|and\s+)?(?:structuring\s+)?(?:fee|commission|concession)\b/i.test(l) && !hasMoneyHint) {
    return { key: "upfrontFeePct", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\b(?:hedging\s+(?:&|and\s+)?(?:structuring\s+)?cost|dealer\s+hedging\s+cost)\b/i.test(l) && !hasMoneyHint) {
    return { key: "hedgingCostPct", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\b(?:estimated\s+initial\s+value|sec\s+initial\s+value|fair\s+value\s+at\s+issue)\b/i.test(l) && !hasMoneyHint) {
    return { key: "estimatedInitialValuePct" };
  }
  if (/\b(?:current\s+(?:dirty\s+|clean\s+)?price|secondary\s+bid\s+price|mtm\s+price)\b/i.test(l) && !hasMoneyHint) {
    return { key: "currentDirtyPricePct" };
  }

  // Barriers & Buffer & Principal Protection
  if (/\b(?:autocall|call)\s+(?:barrier|level|trigger)\b/i.test(l) && !hasMoneyHint) return { key: "autocallBarrierPct" };
  if (/\bcoupon\s+(?:barrier|level|trigger)\b/i.test(l) && !hasMoneyHint) return { key: "couponBarrierPct" };
  if (/\b(?:knock[\s-]+in|ki)\s+(?:put\s+)?(?:barrier|level|trigger)\b/i.test(l) && !hasMoneyHint) return { key: "knockInBarrierPct" };
  if (/\b(?:downside\s+buffer|ki\s+buffer|protection\s+buffer|barrier\s+cushion)\b/i.test(l) && !hasMoneyHint) return { key: "downsideBufferPct" };
  if (/\bprincipal\s+protection\b/i.test(l) && !hasMoneyHint) return { key: "principalProtectionPct" };

  // Coupon, Observation Frequency, Funding & CDS
  if (/\b(?:periodic|quarterly|monthly|semi[\s-]+annual)\s+coupon\b/i.test(l) && !hasMoneyHint) return { key: "periodicCouponPct" };
  if (/\b(?:observation\s+frequency|coupon\s+frequency|observations?\s*(?:per|\/)\s*(?:year|yr))\b/i.test(l)) return { key: "observationFreqPerYear" };
  if (/\b(?:annualized\s+coupon|coupon\s+rate\s*(?:\(p\.?a\.?\))?|stated\s+coupon)\b/i.test(l) && !hasMoneyHint) {
    return { key: "annualizedCouponPct", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\b(?:risk[\s-]+free\s+rate|sofr\s+swap\s+rate|treasury\s+yield|usd\s+ois)\b/i.test(l) && !hasMoneyHint) return { key: "riskFreeRatePct" };
  if (/\b(?:issuer\s+)?(?:5y\s+|5[\s-]+year\s+)?(?:cds\s+spread|credit\s+spread|funding\s+spread)\b/i.test(l)) {
    return { key: "issuerCdsBps", isBpsHint: /\bbps\b/i.test(l) };
  }

  // Worst-Of Performance, Implied Redemption, Tenor, Non-Call, Vol, Delta
  if (/\b(?:worst[\s-]+of\s+(?:performance|level|ratio|return)|wof\s+performance)\b/i.test(l) && !hasMoneyHint) return { key: "worstOfPerfPct" };
  if (/\b(?:implied\s+redemption|maturity\s+redemption|expected\s+payoff|redemption\s+payoff)\b/i.test(l) && !hasMoneyHint) return { key: "impliedRedemptionPct" };
  if (/\b(?:non[\s-]+call\s+(?:period|months?)|nc\s+period)\b/i.test(l)) return { key: "nonCallMonths" };
  if (/(?:\b(?:note\s+tenor|total\s+tenor|maturity\s+tenor|original\s+tenor)\b|\btenor\s*\(\s*months?\s*\))/i.test(l)) return { key: "tenorMonths" };
  if (/\b(?:implied\s+vol(?:atility)?|basket\s+vol(?:atility)?)\b/i.test(l) && !hasMoneyHint) return { key: "impliedVolPct" };
  if (/\b(?:note\s+delta|equity\s+delta|portfolio\s+delta)\b/i.test(l)) return { key: "noteDelta" };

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

function normalizeCdsBps(
  rawNum: number,
  isExcelNumericPctFmt: boolean,
  isLiteralPctStr: boolean,
  isBps: boolean,
  warnings?: string[],
): number {
  if (isBps) return rawNum;
  if (isLiteralPctStr) return rawNum * 100;
  if (isExcelNumericPctFmt) return rawNum * 10_000;
  // RT167-12: Emit explicit warning when inferring CDS units from an unformatted value in (0, 10)
  if (rawNum > 0 && rawNum < 0.1) {
    warnings?.push(`Issuer CDS value (${rawNum}) had no % or bps unit; inferred decimal spread -> ${(rawNum * 10_000).toFixed(1)} bps.`);
    return rawNum * 10_000;
  }
  if (rawNum >= 0.1 && rawNum < 10) {
    warnings?.push(`Issuer CDS value (${rawNum}) had no % or bps unit; inferred percentage spread -> ${(rawNum * 100).toFixed(1)} bps.`);
    return rawNum * 100;
  }
  return rawNum;
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: StructuredNotesElnAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  underlyings: StructuredNoteUnderlying[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: StructuredNotesElnCellRef[];
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const underlyings: StructuredNoteUnderlying[] = [];
  const formulaErrors: StructuredNotesElnCellRef[] = [];
  const warnings: string[] = [];
  let staleCount = 0;
  let allText = `${wb.fileName} `;
  let periodLabel = "Current";
  let currency = opts.currency ?? "";

  let hiddenSkipped = 0;
  for (const sheet of wb.sheets) {
    // RT167-07: Skip hidden draft/scratchpad sheets so hidden errors/values never corrupt the active ELN audit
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
    warnings.push(`Skipped ${hiddenSkipped} hidden workbook sheet${hiddenSkipped === 1 ? "" : "s"} from Structured Note / ELN extraction.`);
  }
  const anchorHits = ELN_ANCHOR_PATTERNS.filter((re) => re.test(allText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  const hasExclusionSignal = NON_ELN_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 3;
  if (!currency) currency = detectCurrency(allText, "USD");

  const seenBasketSigs = new Set<string>();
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
      const m = matchElnField(lbl);
      if (!m || !PCT_KEYS.has(m.key) || m.isBpsHint) continue;
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta || meta.isBps) continue;
        if (isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        if (m.key === "issuePricePct" || m.key === "autocallBarrierPct" || m.key === "knockInBarrierPct" || m.key === "zcbBondFloorPct") {
          if (meta.value > 0 && meta.value <= 2.0) decVotes += 2;
          else if (meta.value >= 25 && meta.value <= 200) wholeVotes += 2;
        } else if (m.key === "annualizedCouponPct" || m.key === "upfrontFeePct") {
          if (meta.value > 0 && meta.value < 0.35) decVotes++;
          else if (meta.value >= 1.0 && meta.value <= 40) wholeVotes++;
        }
        break;
      }
    }
    const sheetUsesDecimalRatios = decVotes > wholeVotes && decVotes > 0;

    for (let r = 1; r <= Math.min(3, maxR); r++) {
      for (let c = 2; c <= Math.min(6, maxC); c++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (/^(?:Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\d|Current|Pricing|Trade\s+Date|Valuation)$/i.test(s)) {
          periodLabel = s;
          break;
        }
      }
    }

    // Pass 1: Key-Value extraction
    for (let r = 1; r <= maxR; r++) {
      const label = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!label) continue;
      const matched = matchElnField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const isDur = matched.key === "tenorMonths" || matched.key === "nonCallMonths";
        const meta = getNumericCellMeta(cell, isDur);
        if (!meta) continue;

        const excelPct = isExcelNumericPercentFormat(cell);
        const litPct = isLiteralPercentString(cell);
        const isBps = Boolean(matched.isBpsHint || meta.isBps || /\bbps\b/i.test(rawText));
        let val = meta.value;
        if (MONEY_KEYS.has(matched.key)) {
          val = scaleMoneyValue(val, label, rawText, sheetScale);
        } else if (PCT_KEYS.has(matched.key)) {
          val = normalizePctValue(val, excelPct, litPct, isBps, sheetUsesDecimalRatios);
        } else if (matched.key === "issuerCdsBps") {
          val = normalizeCdsBps(val, excelPct, litPct, isBps, warnings);
        }

        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
        };
        break;
      }
    }

    // Pass 2: Worst-Of Underlying Basket Schedule
    for (let r = 1; r <= maxR; r++) {
      let tickerCol = -1;
      let nameCol = -1;
      let initCol = -1;
      let currCol = -1;
      let perfCol = -1;
      let kiCol = -1;

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (tickerCol < 0 && /^(?:ticker|underlying|symbol|reference\s+asset|index)$/i.test(h)) tickerCol = c;
        else if (nameCol < 0 && /^(?:name|asset\s+name|company|issuer|description)$/i.test(h)) nameCol = c;
        else if (initCol < 0 && /\b(?:initial|strike|fixing|entry)\b/i.test(h) && !/%|\bpct\b/i.test(h)) initCol = c;
        else if (currCol < 0 && /\b(?:current|spot|closing|latest|market)\b/i.test(h) && !/%|\bpct\b/i.test(h)) currCol = c;
        else if (perfCol < 0 && /\b(?:perf|performance|level\s*\(%\)|ratio\s*\(%\)|%\s*of\s*initial)\b/i.test(h)) perfCol = c;
        else if (kiCol < 0 && /\b(?:ki\s+level|knock[\s-]+in\s+level|barrier\s+price)\b/i.test(h)) kiCol = c;
      }

      if (tickerCol > 0 && initCol > 0 && currCol > 0) {
        // Detect perfCol decimal convention independently
        let pDecVotes = 0;
        let pWholeVotes = 0;
        if (perfCol > 0) {
          for (let rr = r + 1; rr <= maxR; rr++) {
            const tk = parseCellRawString(sheet.cells.get(`${colToLetter(tickerCol)}${rr}`));
            if (!tk || /^(?:total|worst[\s-]+of|average|min)\b/i.test(tk)) break;
            const pc = sheet.cells.get(`${colToLetter(perfCol)}${rr}`);
            const pm = getNumericCellMeta(pc);
            if (!pm || isExcelNumericPercentFormat(pc) || isLiteralPercentString(pc)) continue;
            if (pm.value > 0 && pm.value <= 2.5) pDecVotes++;
            else if (pm.value >= 10 && pm.value <= 500) pWholeVotes++;
          }
        }
        const perfColUsesDecimals = pDecVotes > pWholeVotes && pDecVotes > 0;
        const parsed: StructuredNoteUnderlying[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const tk = parseCellRawString(sheet.cells.get(`${colToLetter(tickerCol)}${rr}`));
          if (!tk || /^(?:total|worst[\s-]+of|average|min)\b/i.test(tk)) break;
          const initAddr = `${colToLetter(initCol)}${rr}`;
          const currAddr = `${colToLetter(currCol)}${rr}`;
          const initMeta = getNumericCellMeta(sheet.cells.get(initAddr));
          const currMeta = getNumericCellMeta(sheet.cells.get(currAddr));
          if (!initMeta || !currMeta) continue;
          const initPx = initMeta.value;
          const currPx = currMeta.value;
          const compPerf = initPx > 0 ? (currPx / initPx) * 100 : undefined;

          let repPerf: number | undefined;
          let perfRef: StructuredNotesElnCellRef | undefined;
          if (perfCol > 0) {
            const pAddr = `${colToLetter(perfCol)}${rr}`;
            const pCell = sheet.cells.get(pAddr);
            const pMeta = getNumericCellMeta(pCell);
            if (pMeta) {
              repPerf = normalizePctValue(pMeta.value, isExcelNumericPercentFormat(pCell), isLiteralPercentString(pCell), pMeta.isBps, perfColUsesDecimals);
              perfRef = { sheet: sheet.name, address: pAddr, label: `${tk} Performance`, sourceKind: "xlsx" };
            }
          }
          const kiLevel = kiCol > 0 ? getNumericCellMeta(sheet.cells.get(`${colToLetter(kiCol)}${rr}`))?.value : undefined;
          const assetName = nameCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(nameCol)}${rr}`)) || undefined : undefined;

          parsed.push({
            ticker: tk,
            assetName,
            initialFixing: initPx,
            currentPrice: currPx,
            reportedPerfPct: repPerf,
            computedPerfPct: compPerf,
            kiBarrierLevel: kiLevel,
            tableIdx: tblIdx,
            ref: { sheet: sheet.name, address: currAddr, label: `${tk} Spot`, sourceKind: "xlsx" },
            initRef: { sheet: sheet.name, address: initAddr, label: `${tk} Initial`, sourceKind: "xlsx" },
            currRef: { sheet: sheet.name, address: currAddr, label: `${tk} Current`, sourceKind: "xlsx" },
            perfRef,
          });
        }
        if (parsed.length > 0) {
          const sig = parsed.map((x) => `${x.ticker.toLowerCase()}:${Math.round((x.initialFixing ?? 0) * 100)}:${Math.round((x.currentPrice ?? 0) * 100)}`).sort().join("|");
          if (!seenBasketSigs.has(sig)) {
            seenBasketSigs.add(sig);
            underlyings.push(...parsed);
            tblIdx++;
          } else {
            warnings.push(`Skipped duplicate underlying basket schedule on sheet '${sheet.name}' (already extracted).`);
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Detected ${staleCount} stale cached formula cell(s) on Structured Notes / ELN sheets.`);
  }

  return { fields, underlyings, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: StructuredNotesElnAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  underlyings: StructuredNoteUnderlying[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: StructuredNotesElnCellRef[];
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const underlyings: StructuredNoteUnderlying[] = [];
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
  const anchorHits = ELN_ANCHOR_PATTERNS.filter((re) => re.test(allText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  const hasExclusionSignal = NON_ELN_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 3;
  if (!currency) currency = detectCurrency(allText, "USD");

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = t.bannerScale > 1n ? Number(t.bannerScale) : 1;
    const headers = t.headers.map((h) => h.trim());
    const initCol = headers.findIndex((h) => /\b(?:initial|strike|fixing|entry)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const currCol = headers.findIndex((h) => /\b(?:current|spot|closing|latest)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const perfCol = headers.findIndex((h) => /\b(?:perf|performance|level\s*\(%\)|ratio)\b|%\s*of\s*initial/i.test(h));

    if (initCol >= 0 && currCol >= 0) {
      // RT167-10: Detect decimal-ratio convention on PDF basket performance column
      let pdfDecVotes = 0;
      let pdfWholeVotes = 0;
      if (perfCol >= 0) {
        for (const row of t.rows) {
          const pc = row.cells.find((c) => c.colIndex === perfCol);
          if (!pc || pc.parsed.isPercent || pc.parsed.isBps) continue;
          const rawV = Number((pc.scaleSource === "banner" ? pc.parsed.displayedValueMicro : pc.parsed.valueMicro)) / 1_000_000;
          if (rawV > 0 && rawV <= 2.5) pdfDecVotes++;
          else if (rawV > 5) pdfWholeVotes++;
        }
      }
      const pdfBasketUsesDec = pdfDecVotes > 0 && pdfDecVotes >= pdfWholeVotes;

      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || /^(?:total|worst[\s-]+of|average|min)\b/i.test(lbl)) continue;
        const byCol = new Map(row.cells.map((c) => [c.colIndex, c]));
        const ic = byCol.get(initCol);
        const cc = byCol.get(currCol);
        if (!ic || !cc) continue;
        const initPx = Number((ic.scaleSource === "banner" ? ic.parsed.displayedValueMicro : ic.parsed.valueMicro)) / 1_000_000;
        const currPx = Number((cc.scaleSource === "banner" ? cc.parsed.displayedValueMicro : cc.parsed.valueMicro)) / 1_000_000;
        const compPerf = initPx > 0 ? (currPx / initPx) * 100 : undefined;
        let repPerf: number | undefined;
        let perfRef: StructuredNotesElnCellRef | undefined;
        if (perfCol >= 0 && byCol.has(perfCol)) {
          const pc = byCol.get(perfCol)!;
          const rawP = Number((pc.scaleSource === "banner" ? pc.parsed.displayedValueMicro : pc.parsed.valueMicro)) / 1_000_000;
          repPerf = normalizePctValue(rawP, false, pc.parsed.isPercent, pc.parsed.isBps, pdfBasketUsesDec);
          perfRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${perfCol + 1}`, label: `${lbl} Perf`, sourceKind: "pdf" };
        }
        underlyings.push({
          ticker: lbl,
          initialFixing: initPx,
          currentPrice: currPx,
          reportedPerfPct: repPerf,
          computedPerfPct: compPerf,
          tableIdx: ti,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${currCol + 1}`, label: `${lbl} Spot`, sourceKind: "pdf" },
          initRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${initCol + 1}`, label: `${lbl} Initial`, sourceKind: "pdf" },
          currRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${currCol + 1}`, label: `${lbl} Current`, sourceKind: "pdf" },
          perfRef,
        });
      }
      continue;
    }

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const matched = matchElnField(row.label);
      if (!matched || fields[matched.key]) continue;
      const isNonMoney = !MONEY_KEYS.has(matched.key);
      const cand = row.cells.find((c) => !(isNonMoney && c.parsed.currency && !c.parsed.isPercent && !c.parsed.isBps));
      if (!cand) continue;
      let v = Number((isNonMoney && cand.scaleSource === "banner" ? cand.parsed.displayedValueMicro : cand.parsed.valueMicro)) / 1_000_000;
      const isBps = Boolean(matched.isBpsHint || cand.parsed.isBps || /\bbps\b/i.test(cand.rawText));
      if (MONEY_KEYS.has(matched.key)) {
        if (cand.parsed.scaleMultiplier <= 1n) v = scaleMoneyValue(v, row.label, cand.rawText, tblScale);
      } else if (PCT_KEYS.has(matched.key)) {
        v = normalizePctValue(v, false, cand.parsed.isPercent, isBps, false);
      } else if (matched.key === "issuerCdsBps") {
        v = normalizeCdsBps(v, false, cand.parsed.isPercent, isBps, warnings);
      }
      fields[matched.key] = {
        value: v,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cand.colIndex + 1}`, label: row.label, sourceKind: "pdf" },
        rawText: cand.rawText,
      };
    }
  }

  // RT167-10: Also extract key-value metrics from narrativeClaims (for prose-heavy ELN pricing supplements!)
  for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
    const nc = pdf.narrativeClaims[ni]!;
    const matched = matchElnField(nc.label);
    if (!matched || fields[matched.key]) continue;
    const isNonMoney = !MONEY_KEYS.has(matched.key);
    if (isNonMoney && nc.parsed.currency && !nc.parsed.isPercent && !nc.parsed.isBps) continue;
    let v = Number(nc.parsed.valueMicro) / 1_000_000;
    const isBps = Boolean(matched.isBpsHint || nc.parsed.isBps || /\bbps\b/i.test(nc.rawText));
    if (PCT_KEYS.has(matched.key)) {
      v = normalizePctValue(v, false, nc.parsed.isPercent, isBps, false);
    } else if (matched.key === "issuerCdsBps") {
      v = normalizeCdsBps(v, false, nc.parsed.isPercent, isBps, warnings);
    }
    fields[matched.key] = {
      value: v,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim-${ni + 1}`, label: nc.label, sourceKind: "pdf" },
      rawText: nc.rawText,
    };
  }

  return { fields, underlyings, currency, periodLabel: "Current", hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

export function runStructuredNotesElnAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: StructuredNotesElnAuditOptions = {},
): StructuredNotesElnReport {
  const finiteOpt = (v: number | undefined, def: number): number => (v !== undefined && Number.isFinite(v) ? v : def);
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 25_000));
  const pctTol = Math.max(0.01, finiteOpt(opts.pctTolerance, 0.15));
  // RT167-14: Align engine bounds strictly with CLI bounds (including allowing 0% fee ceiling!)
  const maxUpfrontFeePct = Math.max(0, Math.min(6, finiteOpt(opts.maxUpfrontFeePct, 3.5)));
  const minEstInitValPct = Math.max(80, Math.min(100, finiteOpt(opts.minEstimatedInitialValuePct, 92.0)));
  const maxIssuerCdsBps = Math.max(10, Math.min(300, finiteOpt(opts.maxIssuerCdsBps, 150)));
  const maxKiBarrierPct = Math.max(20, Math.min(100, finiteOpt(opts.maxKiBarrierPct, 85.0)));

  const extracted = isWorkbook(source) ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields, underlyings, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = extracted;
  const sourceName = source.fileName;
  const checks: StructuredNotesElnCheck[] = [];

  if (!hasDomainAnchor || hasExclusionSignal || (Object.keys(fields).length < 3 && underlyings.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { underlyingCount: underlyings.length, kiBreachedCount: 0, elnScore: 0, elnGrade: "N/A" },
      underlyings: [],
      checks: [],
      warnings: [
        ...warnings,
        "No qualifying Institutional Structured Product / Autocallable ELN / Barrier Reverse Convertible schedule detected.",
      ],
    };
  }

  if (formulaErrors.length > 0) {
    checks.push({
      id: "ELN-ERR",
      kind: "ELN_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors on Structured Notes / ELN Sheets",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${formulaErrors.length} formula error cell(s): ${formulaErrors.slice(0, 5).map((r) => `${r.sheet}!${r.address} (${r.label})`).join(", ")}.`,
      refs: formulaErrors.slice(0, 10),
    });
  }

  const f = fields;
  const notional = f.principalNotional?.value;
  const issuePx = f.issuePricePct?.value;
  const zcbFloor = f.zcbBondFloorPct?.value;
  const optVal = f.embeddedOptionValuePct?.value;
  const feePct = f.upfrontFeePct?.value;
  const hedgePct = f.hedgingCostPct?.value;
  const estInitVal = f.estimatedInitialValuePct?.value;
  const dirtyPx = f.currentDirtyPricePct?.value;
  const mtmVal = f.currentMtmValue?.value;
  const acBar = f.autocallBarrierPct?.value;
  const cpnBar = f.couponBarrierPct?.value;
  const kiBar = f.knockInBarrierPct?.value;
  const bufPct = f.downsideBufferPct?.value;
  const prinProt = f.principalProtectionPct?.value;
  const perCpn = f.periodicCouponPct?.value;
  const obsFreq = f.observationFreqPerYear?.value;
  const annCpn = f.annualizedCouponPct?.value;
  const rfRate = f.riskFreeRatePct?.value;
  const cdsBps = f.issuerCdsBps?.value;
  const repWof = f.worstOfPerfPct?.value;
  const repRedemp = f.impliedRedemptionPct?.value;
  const tenorMo = f.tenorMonths?.value;
  const ncMo = f.nonCallMonths?.value;
  const implVol = f.impliedVolPct?.value;
  const delta = f.noteDelta?.value;

  // Non-negative sanity guards (RT167-03: cover hedgingCostPct, embeddedOptionValuePct, periodicCouponPct, obsFreq, buffer, PPN, WOF, redemption & nonCallMonths!)
  const negItems: Array<{ name: string; val: number; ref: StructuredNotesElnCellRef }> = [];
  for (const [label, fld, strictlyPositive] of [
    ["Principal Notional", f.principalNotional, false],
    ["Issue Price (%)", f.issuePricePct, false],
    ["ZCB Bond Floor (%)", f.zcbBondFloorPct, false],
    ["Embedded Option Value (%)", f.embeddedOptionValuePct, false],
    ["Upfront Fee (%)", f.upfrontFeePct, false],
    ["Hedging Cost (%)", f.hedgingCostPct, false],
    ["Estimated Initial Value (%)", f.estimatedInitialValuePct, false],
    ["Current Dirty Price (%)", f.currentDirtyPricePct, false],
    ["Autocall Barrier (%)", f.autocallBarrierPct, false],
    ["Coupon Barrier (%)", f.couponBarrierPct, false],
    ["Knock-In Barrier (%)", f.knockInBarrierPct, false],
    ["Downside Buffer (%)", f.downsideBufferPct, false],
    ["Principal Protection (%)", f.principalProtectionPct, false],
    ["Periodic Coupon (%)", f.periodicCouponPct, false],
    ["Observation Frequency", f.observationFreqPerYear, true],
    ["Annualized Coupon (%)", f.annualizedCouponPct, false],
    ["Issuer 5Y CDS (bps)", f.issuerCdsBps, false],
    ["Worst-Of Performance (%)", f.worstOfPerfPct, false],
    ["Implied Redemption (%)", f.impliedRedemptionPct, false],
    ["Tenor (Months)", f.tenorMonths, true],
    ["Non-Call Period (Months)", f.nonCallMonths, true],
    ["Implied Volatility (%)", f.impliedVolPct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (strictlyPositive ? fld.value <= 0 : fld.value < 0)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const u of underlyings) {
    if (u.initialFixing !== undefined && u.initialFixing <= 0 && u.initRef) {
      negItems.push({ name: `${u.ticker} Initial Fixing`, val: u.initialFixing, ref: u.initRef });
    }
    if (u.currentPrice !== undefined && u.currentPrice < 0 && u.currRef) {
      negItems.push({ name: `${u.ticker} Current Price`, val: u.currentPrice, ref: u.currRef });
    }
  }
  if (negItems.length > 0) {
    checks.push({
      id: "ELN-NEG",
      kind: "ELN_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative Note Structure, Barriers, Fees, CDS & Underlying Prices",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/zero values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // ELN-01: Issue Price = ZCB Bond Floor + Embedded Option Value + Upfront Fee (+ Hedging Cost)
  if (issuePx !== undefined && zcbFloor !== undefined && optVal !== undefined && feePct !== undefined) {
    const expIssue = zcbFloor + optVal + feePct + (hedgePct ?? 0);
    const diff = Math.abs(issuePx - expIssue);
    checks.push({
      id: "ELN-01",
      kind: "ELN_STRUCTURE_FLOOR",
      category: "Note Pricing, Bond Floor & Suitability",
      title: "Issue Price % = Zero-Coupon Bond Floor % + Embedded Option Value % + Fees/Costs %",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: expIssue,
      actualValue: issuePx,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Issue Price (${fmtPct(issuePx)}) ties to ZCB Floor (${fmtPct(zcbFloor)}) + Embedded Option (${fmtPct(optVal)}) + Upfront Fee (${fmtPct(feePct)})${hedgePct ? ` + Hedging (${fmtPct(hedgePct)})` : ""}.`
          : `Issue Price (${fmtPct(issuePx)}) breaks vs ZCB Floor + Option + Fees (${fmtPct(expIssue)}, Δ ${diff.toFixed(2)}pp).`,
      refs: [f.issuePricePct!.ref, f.zcbBondFloorPct!.ref, f.embeddedOptionValuePct!.ref, f.upfrontFeePct!.ref, f.hedgingCostPct?.ref].filter(Boolean) as StructuredNotesElnCellRef[],
    });
  }

  // ELN-02: Distribution / Structuring Upfront Fee Ceiling (FINRA Rule 2111 / MiFID II PRIIPs)
  if (feePct !== undefined) {
    const feeSt = feePct > 6.0 ? "FAIL" : feePct > maxUpfrontFeePct ? "WARN" : "PASS";
    checks.push({
      id: "ELN-02",
      kind: "ELN_STRUCTURE_FLOOR",
      category: "Note Pricing, Bond Floor & Suitability",
      title: `Upfront Distribution / Structuring Fee Ceiling (<= ${maxUpfrontFeePct.toFixed(2)}% / Hard Cap 6.0%)`,
      status: feeSt,
      expectedValue: maxUpfrontFeePct,
      actualValue: feePct,
      unit: "PCT",
      detail:
        feeSt === "PASS"
          ? `Upfront Fee (${fmtPct(feePct)}) is within institutional FINRA/PRIIPs suitability ceiling (${fmtPct(maxUpfrontFeePct)}).`
          : feeSt === "FAIL"
            ? `EXCESSIVE FEE BREACH: Upfront Fee (${fmtPct(feePct)}) exceeds 6.00% hard suitability cap.`
            : `Elevated distribution fee: ${fmtPct(feePct)} exceeds ${fmtPct(maxUpfrontFeePct)} target ceiling.`,
      refs: [f.upfrontFeePct!.ref],
    });
  }

  // ELN-03: Estimated Initial Value Reconciliation & Floor (SEC Item 402 / Pricing Supplement)
  if (estInitVal !== undefined) {
    if (issuePx !== undefined && feePct !== undefined) {
      const expEiv = issuePx - feePct - (hedgePct ?? 0);
      const diff = Math.abs(estInitVal - expEiv);
      checks.push({
        id: "ELN-03A",
        kind: "ELN_STRUCTURE_FLOOR",
        category: "Note Pricing, Bond Floor & Suitability",
        title: "Estimated Initial Value % = Issue Price % − Upfront Fee % (− Hedging Cost %)",
        status: diff <= pctTol ? "PASS" : "FAIL",
        expectedValue: expEiv,
        actualValue: estInitVal,
        unit: "PCT",
        detail:
          diff <= pctTol
            ? `Estimated Initial Value (${fmtPct(estInitVal)}) ties to Issue Price (${fmtPct(issuePx)}) − Fees/Costs = ${fmtPct(expEiv)}.`
            : `Estimated Initial Value (${fmtPct(estInitVal)}) breaks vs implied ${fmtPct(expEiv)} (Δ ${diff.toFixed(2)}pp).`,
        refs: [f.estimatedInitialValuePct!.ref, f.issuePricePct!.ref, f.upfrontFeePct!.ref, f.hedgingCostPct?.ref].filter(Boolean) as StructuredNotesElnCellRef[],
      });
    }
    const eivSt = estInitVal < 85.0 ? "FAIL" : estInitVal < minEstInitValPct ? "WARN" : "PASS";
    checks.push({
      id: "ELN-03",
      kind: "ELN_STRUCTURE_FLOOR",
      category: "Note Pricing, Bond Floor & Suitability",
      title: `SEC / PRIIPs Estimated Initial Value Floor (>= ${minEstInitValPct.toFixed(1)}% of Par)`,
      status: eivSt,
      expectedValue: minEstInitValPct,
      actualValue: estInitVal,
      unit: "PCT",
      detail:
        eivSt === "PASS"
          ? `Estimated Initial Value (${fmtPct(estInitVal)}) meets institutional fair-value floor (${fmtPct(minEstInitValPct)}).`
          : eivSt === "FAIL"
            ? `SEVERE INITIAL VALUE DISCOUNT: Estimated Initial Value (${fmtPct(estInitVal)}) is below 85.00% of Par.`
            : `Elevated structuring drag: Estimated Initial Value (${fmtPct(estInitVal)}) is below ${fmtPct(minEstInitValPct)}.`,
      refs: [f.estimatedInitialValuePct!.ref],
    });
  }

  // ELN-04: Mark-to-Market Valuation Identity (Current MtM = Principal Notional * Dirty Price %)
  if (mtmVal !== undefined && notional !== undefined && dirtyPx !== undefined) {
    const expMtm = notional * (dirtyPx / 100);
    const diff = Math.abs(mtmVal - expMtm);
    checks.push({
      id: "ELN-04",
      kind: "ELN_STRUCTURE_FLOOR",
      category: "Note Pricing, Bond Floor & Suitability",
      title: "Mark-to-Market Valuation = Principal Notional × Current Dirty Price %",
      status: diff <= matDollars ? "PASS" : "FAIL",
      expectedValue: expMtm,
      actualValue: mtmVal,
      unit: "MONEY",
      detail:
        diff <= matDollars
          ? `Current MtM Value (${fmtMoney(mtmVal, currency)}) ties to ${fmtMoney(notional, currency)} × ${fmtPct(dirtyPx)} = ${fmtMoney(expMtm, currency)}.`
          : `Current MtM Value (${fmtMoney(mtmVal, currency)}) breaks vs ${fmtMoney(notional, currency)} × ${fmtPct(dirtyPx)} = ${fmtMoney(expMtm, currency)}.`,
      refs: [f.currentMtmValue!.ref, f.principalNotional!.ref, f.currentDirtyPricePct!.ref],
    });
  }

  // ELN-05: Barrier Hierarchy Monotonicity (Autocall >= Coupon >= Knock-In > 0)
  if ((acBar !== undefined && cpnBar !== undefined) || (cpnBar !== undefined && kiBar !== undefined) || (acBar !== undefined && kiBar !== undefined)) {
    const acVsCpn = acBar === undefined || cpnBar === undefined || acBar >= cpnBar - 1e-6;
    const cpnVsKi = cpnBar === undefined || kiBar === undefined || cpnBar >= kiBar - 1e-6;
    const acVsKi = acBar === undefined || kiBar === undefined || acBar >= kiBar - 1e-6;
    const kiPos = kiBar === undefined || kiBar > 0;
    const ok = acVsCpn && cpnVsKi && acVsKi && kiPos;
    checks.push({
      id: "ELN-05",
      kind: "ELN_BARRIER_HIERARCHY",
      category: "Autocall, Coupon & Knock-In Barriers",
      title: "Barrier Level Monotonicity (Autocall Barrier >= Coupon Barrier >= Knock-In Barrier > 0%)",
      status: ok ? "PASS" : "FAIL",
      expectedValue: acBar ?? cpnBar,
      actualValue: kiBar ?? cpnBar,
      unit: "PCT",
      detail: ok
        ? `Barrier hierarchy is structurally monotonic: Autocall ${fmtPct(acBar)} >= Coupon ${fmtPct(cpnBar)} >= Knock-In ${fmtPct(kiBar)}.`
        : `INVERTED BARRIER HIERARCHY: Autocall (${fmtPct(acBar)}) >= Coupon (${fmtPct(cpnBar)}) >= Knock-In (${fmtPct(kiBar)}) is violated.`,
      refs: [f.autocallBarrierPct?.ref, f.couponBarrierPct?.ref, f.knockInBarrierPct?.ref].filter(Boolean) as StructuredNotesElnCellRef[],
    });
  }

  // ELN-06: Downside Buffer Arithmetic & Knock-In Barrier Risk Ceiling
  if (kiBar !== undefined) {
    if (bufPct !== undefined) {
      const expBuf = 100 - kiBar;
      const diff = Math.abs(bufPct - expBuf);
      checks.push({
        id: "ELN-06A",
        kind: "ELN_BARRIER_HIERARCHY",
        category: "Autocall, Coupon & Knock-In Barriers",
        title: "Downside Buffer % = 100% − Knock-In Put Barrier %",
        status: diff <= pctTol ? "PASS" : "FAIL",
        expectedValue: expBuf,
        actualValue: bufPct,
        unit: "PCT",
        detail:
          diff <= pctTol
            ? `Downside Buffer (${fmtPct(bufPct)}) ties to 100.00% − Knock-In Barrier (${fmtPct(kiBar)}) = ${fmtPct(expBuf)}.`
            : `Downside Buffer (${fmtPct(bufPct)}) breaks vs 100.00% − ${fmtPct(kiBar)} = ${fmtPct(expBuf)}.`,
        refs: [f.downsideBufferPct!.ref, f.knockInBarrierPct!.ref],
      });
    }
    // RT167-13: Knock-In Barrier must be strictly in (0, 100]%!
    const kiSt = kiBar <= 0 || kiBar > 100 ? "FAIL" : kiBar > maxKiBarrierPct ? "WARN" : "PASS";
    checks.push({
      id: "ELN-06",
      kind: "ELN_BARRIER_HIERARCHY",
      category: "Autocall, Coupon & Knock-In Barriers",
      title: `Knock-In Put Barrier Risk Ceiling (<= ${maxKiBarrierPct.toFixed(1)}% of Initial)`,
      status: kiSt,
      expectedValue: maxKiBarrierPct,
      actualValue: kiBar,
      unit: "PCT",
      detail:
        kiSt === "PASS"
          ? `Knock-In Barrier (${fmtPct(kiBar)}) provides ${(100 - kiBar).toFixed(2)}% downside cushion (ceiling ${fmtPct(maxKiBarrierPct)}).`
          : kiSt === "FAIL"
            ? `Invalid Knock-In Barrier (${fmtPct(kiBar)} must be strictly in (0%, 100%] of initial fixing).`
            : `Shallow downside buffer: Knock-In Barrier (${fmtPct(kiBar)}) exceeds ${fmtPct(maxKiBarrierPct)}.`,
      refs: [f.knockInBarrierPct!.ref],
    });
  }

  // ELN-07: Principal Protection & Bond Floor Backing
  if (prinProt !== undefined) {
    const ppOk = prinProt >= 0 && prinProt <= 100 && (prinProt < 99.9 || zcbFloor === undefined || zcbFloor >= 70);
    checks.push({
      id: "ELN-07",
      kind: "ELN_BARRIER_HIERARCHY",
      category: "Autocall, Coupon & Knock-In Barriers",
      title: "Principal Protection Bounds (0–100%, and 100% PPN Requires ZCB Bond Floor >= 70%)",
      status: ppOk ? "PASS" : "FAIL",
      expectedValue: 100,
      actualValue: prinProt,
      unit: "PCT",
      detail: ppOk
        ? `Principal Protection (${fmtPct(prinProt)}) is structurally backed${zcbFloor !== undefined ? ` (ZCB Floor ${fmtPct(zcbFloor)})` : ""}.`
        : `Principal Protection (${fmtPct(prinProt)}) violates [0%, 100%] or lacks adequate Zero-Coupon Bond Floor (${fmtPct(zcbFloor)}).`,
      refs: [f.principalProtectionPct!.ref, f.zcbBondFloorPct?.ref].filter(Boolean) as StructuredNotesElnCellRef[],
    });
  }

  // Compute Basket Underlyings First (so Worst-Of proofs cross-check against basket!)
  let basketMinPerf: number | undefined;
  let worstOfTicker: string | undefined;
  let kiBreachedCount = 0;

  if (underlyings.length > 0) {
    const perfBreaks: string[] = [];
    const perfBreakRefs: StructuredNotesElnCellRef[] = [];
    for (const u of underlyings) {
      const p = u.computedPerfPct ?? u.reportedPerfPct;
      if (u.reportedPerfPct !== undefined && u.computedPerfPct !== undefined) {
        if (Math.abs(u.reportedPerfPct - u.computedPerfPct) > pctTol) {
          perfBreaks.push(`${u.ticker} (${fmtPct(u.reportedPerfPct)} vs ${fmtPct(u.computedPerfPct)})`);
          perfBreakRefs.push(...[u.perfRef, u.currRef, u.initRef].filter(Boolean) as StructuredNotesElnCellRef[]);
        }
      }
      if (p !== undefined) {
        if (kiBar !== undefined) {
          u.distanceToKiPct = p - kiBar;
          if (p < kiBar) kiBreachedCount++;
        }
        if (basketMinPerf === undefined || p < basketMinPerf) {
          basketMinPerf = p;
          worstOfTicker = u.ticker;
        }
      }
    }

    // ELN-14: Basket Underlying Performance Arithmetic
    if (underlyings.some((u) => u.reportedPerfPct !== undefined && u.computedPerfPct !== undefined)) {
      checks.push({
        id: "ELN-14",
        kind: "ELN_BASKET_SCHEDULE",
        category: "Worst-Of Underlying Basket",
        title: "Underlying Basket Performance % = Current Spot / Initial Fixing × 100",
        status: perfBreaks.length === 0 ? "PASS" : "FAIL",
        expectedValue: 0,
        actualValue: perfBreaks.length,
        unit: "COUNT",
        detail:
          perfBreaks.length === 0
            ? `All ${underlyings.length} underlying basket performances reconcile to Current Spot / Initial Fixing.`
            : `Basket performance arithmetic break on: ${perfBreaks.join("; ")}.`,
        refs: perfBreakRefs.length > 0 ? perfBreakRefs : underlyings.map((u) => u.ref!).filter(Boolean),
      });
    }

    // ELN-15: Basket Worst-Of Ties to Reported Worst-Of Performance %
    if (repWof !== undefined && basketMinPerf !== undefined) {
      const diff = Math.abs(repWof - basketMinPerf);
      checks.push({
        id: "ELN-15",
        kind: "ELN_BASKET_SCHEDULE",
        category: "Worst-Of Underlying Basket",
        title: "Reported Worst-Of Performance % Ties to Min(Underlying Basket Performances)",
        status: diff <= pctTol ? "PASS" : "FAIL",
        expectedValue: basketMinPerf,
        actualValue: repWof,
        unit: "PCT",
        detail:
          diff <= pctTol
            ? `Reported Worst-Of (${fmtPct(repWof)}) ties to basket laggard ${worstOfTicker} (${fmtPct(basketMinPerf)}).`
            : `WORST-OF MISMATCH: Reported Worst-Of (${fmtPct(repWof)}) breaks vs actual basket minimum ${worstOfTicker} (${fmtPct(basketMinPerf)}).`,
        refs: [f.worstOfPerfPct!.ref, ...underlyings.map((u) => u.perfRef ?? u.ref!).filter(Boolean)],
      });
    }
  }

  // Conservative worst-of (lower of reported vs basket min) so lying never masks a Knock-In breach!
  const effWof =
    repWof !== undefined && basketMinPerf !== undefined ? Math.min(repWof, basketMinPerf) : (repWof ?? basketMinPerf);

  // ELN-09: Knock-In Barrier Breach & Implied Redemption Payoff Proof
  if (effWof !== undefined && kiBar !== undefined) {
    const kiBreached = effWof < kiBar;
    const isFullPpn = prinProt !== undefined && prinProt >= 99.9;
    const expectedPrincipalRedemp = kiBreached && !isFullPpn ? Math.max(prinProt ?? 0, effWof) : 100.0;
    if (repRedemp !== undefined) {
      // Allow either principal-only redemption OR principal + periodic coupon when above coupon barrier
      const aboveCpn = cpnBar !== undefined && effWof >= cpnBar;
      const expWithCpn = aboveCpn && perCpn !== undefined ? expectedPrincipalRedemp + perCpn : expectedPrincipalRedemp;
      const matchesPrin = Math.abs(repRedemp - expectedPrincipalRedemp) <= pctTol;
      const matchesWithCpn = Math.abs(repRedemp - expWithCpn) <= pctTol;
      const ok = matchesPrin || matchesWithCpn;
      checks.push({
        id: "ELN-09A",
        kind: "ELN_PAYOFF_COUPON",
        category: "Coupon Carry, Worst-Of & Redemption Payoff",
        title: "Implied Maturity Redemption Payoff % Reconciles to Worst-Of Barrier Formula",
        status: ok ? "PASS" : "FAIL",
        expectedValue: expectedPrincipalRedemp,
        actualValue: repRedemp,
        unit: "PCT",
        detail: ok
          ? `Implied Redemption (${fmtPct(repRedemp)}) matches barrier payoff formula at Worst-Of ${fmtPct(effWof)} (KI ${fmtPct(kiBar)}).`
          : `PAYOFF MISSTATEMENT: Reported Implied Redemption (${fmtPct(repRedemp)}) violates Knock-In payoff (${fmtPct(expectedPrincipalRedemp)}) at Worst-Of ${fmtPct(effWof)} < KI ${fmtPct(kiBar)}.`,
        refs: [f.impliedRedemptionPct!.ref, f.worstOfPerfPct?.ref, f.knockInBarrierPct!.ref].filter(Boolean) as StructuredNotesElnCellRef[],
      });
    }
    checks.push({
      id: "ELN-09",
      kind: "ELN_PAYOFF_COUPON",
      category: "Coupon Carry, Worst-Of & Redemption Payoff",
      title: "Knock-In Put Barrier Cushion Status (Worst-Of >= Knock-In Barrier)",
      status: kiBreached ? "WARN" : "PASS",
      expectedValue: kiBar,
      actualValue: effWof,
      unit: "PCT",
      detail: kiBreached
        ? `ACTIVE KNOCK-IN BREACH: Worst-Of (${fmtPct(effWof)}) has breached Knock-In Barrier (${fmtPct(kiBar)}) — principal exposed 1:1 to downside.`
        : `Worst-Of (${fmtPct(effWof)}) remains ${(effWof - kiBar).toFixed(2)}pp above Knock-In Barrier (${fmtPct(kiBar)}).`,
      refs: [f.worstOfPerfPct?.ref, f.knockInBarrierPct!.ref].filter(Boolean) as StructuredNotesElnCellRef[],
    });
  }

  // ELN-10: Annualized Coupon Arithmetic & Positive Option-Premium Yield Over Issuer Senior Funding
  if (annCpn !== undefined && perCpn !== undefined && obsFreq !== undefined) {
    const expAnn = perCpn * obsFreq;
    const diff = Math.abs(annCpn - expAnn);
    checks.push({
      id: "ELN-10A",
      kind: "ELN_PAYOFF_COUPON",
      category: "Coupon Carry, Worst-Of & Redemption Payoff",
      title: "Annualized Coupon % = Periodic Coupon % × Observation Frequency",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: expAnn,
      actualValue: annCpn,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Annualized Coupon (${fmtPct(annCpn)}) ties to ${fmtPct(perCpn)} × ${obsFreq}/yr = ${fmtPct(expAnn)}.`
          : `Annualized Coupon (${fmtPct(annCpn)}) breaks vs ${fmtPct(perCpn)} × ${obsFreq}/yr = ${fmtPct(expAnn)}.`,
      refs: [f.annualizedCouponPct!.ref, f.periodicCouponPct!.ref, f.observationFreqPerYear!.ref],
    });
  }
  const effAnnCpn = annCpn ?? (perCpn !== undefined && obsFreq !== undefined ? perCpn * obsFreq : undefined);
  if (effAnnCpn !== undefined && rfRate !== undefined && cdsBps !== undefined) {
    const issuerSeniorFunding = rfRate + cdsBps / 100;
    const ok = effAnnCpn >= issuerSeniorFunding - 0.01;
    checks.push({
      id: "ELN-10",
      kind: "ELN_PAYOFF_COUPON",
      category: "Coupon Carry, Worst-Of & Redemption Payoff",
      title: "Structured Coupon >= Issuer Senior Funding Cost (Risk-Free + Issuer CDS Spread)",
      status: ok ? "PASS" : "FAIL",
      expectedValue: issuerSeniorFunding,
      actualValue: effAnnCpn,
      unit: "PCT",
      detail: ok
        ? `Annualized Coupon (${fmtPct(effAnnCpn)}) exceeds Issuer Senior Funding (${fmtPct(issuerSeniorFunding)} = ${fmtPct(rfRate)} RF + ${fmtBps(cdsBps)} CDS) by ${(effAnnCpn - issuerSeniorFunding).toFixed(2)}pp.`
        : `NEGATIVE OPTION COMPENSATION: Annualized Coupon (${fmtPct(effAnnCpn)}) is BELOW Issuer Senior Funding (${fmtPct(issuerSeniorFunding)}) — investor sells downside put for negative carry!`,
      refs: [f.annualizedCouponPct?.ref, f.riskFreeRatePct!.ref, f.issuerCdsBps!.ref].filter(Boolean) as StructuredNotesElnCellRef[],
    });
  }

  // ELN-11: Issuer Counterparty Credit Risk (5Y CDS Spread Ceiling)
  if (cdsBps !== undefined) {
    const cdsSt = cdsBps > 300 ? "FAIL" : cdsBps > maxIssuerCdsBps ? "WARN" : "PASS";
    checks.push({
      id: "ELN-11",
      kind: "ELN_ISSUER_CREDIT",
      category: "Issuer Credit Risk & Tenor Bounds",
      title: `Issuer Counterparty 5Y CDS Ceiling (<= ${maxIssuerCdsBps.toFixed(0)} bps / Distress > 300 bps)`,
      status: cdsSt,
      expectedValue: maxIssuerCdsBps,
      actualValue: cdsBps,
      unit: "BPS",
      detail:
        cdsSt === "PASS"
          ? `Issuer 5Y CDS (${fmtBps(cdsBps)}) is within investment-grade counterparty limit (${fmtBps(maxIssuerCdsBps)}).`
          : cdsSt === "FAIL"
            ? `ISSUER CREDIT DISTRESS: Issuer 5Y CDS (${fmtBps(cdsBps)}) exceeds 300 bps unsecured note counterparty threshold.`
            : `Elevated counterparty credit risk: Issuer 5Y CDS (${fmtBps(cdsBps)}) exceeds ${fmtBps(maxIssuerCdsBps)}.`,
      refs: [f.issuerCdsBps!.ref],
    });
  }

  // ELN-12: Tenor & Non-Call Period Bounds
  if (tenorMo !== undefined && ncMo !== undefined) {
    const ok = ncMo > 0 && ncMo <= tenorMo && tenorMo <= 180;
    checks.push({
      id: "ELN-12",
      kind: "ELN_ISSUER_CREDIT",
      category: "Issuer Credit Risk & Tenor Bounds",
      title: "Call Schedule Consistency (0 < Non-Call Period <= Total Tenor <= 180 Months)",
      status: ok ? "PASS" : "FAIL",
      expectedValue: tenorMo,
      actualValue: ncMo,
      unit: "MONTHS",
      detail: ok
        ? `Non-Call Period (${ncMo}m) <= Total Tenor (${tenorMo}m) is structurally valid.`
        : `INVALID CALL SCHEDULE: Non-Call (${ncMo}m) vs Total Tenor (${tenorMo}m) violates (0 < NC <= Tenor <= 180m).`,
      refs: [f.nonCallMonths!.ref, f.tenorMonths!.ref],
    });
  }

  // ELN-13: Implied Volatility & Delta Sanity Bounds
  if (implVol !== undefined) {
    const ok = implVol >= 5 && implVol <= 150;
    checks.push({
      id: "ELN-13",
      kind: "ELN_ISSUER_CREDIT",
      category: "Issuer Credit Risk & Tenor Bounds",
      title: "Basket Implied Volatility Plausibility (5%–150% Annualized)",
      status: ok ? "PASS" : "FAIL",
      expectedValue: 150,
      actualValue: implVol,
      unit: "PCT",
      detail: ok
        ? `Implied Volatility (${fmtPct(implVol)}) is within plausible institutional equity vol range [5%, 150%].`
        : `IMPLAUSIBLE VOLATILITY INPUT: ${fmtPct(implVol)} outside [5%, 150%].`,
      refs: [f.impliedVolPct!.ref],
    });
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
      metrics: { principalNotional: notional, underlyingCount: underlyings.length, kiBreachedCount, elnScore: 0, elnGrade: "N/A" },
      underlyings,
      checks: [],
      warnings: [...warnings, "Insufficient paired Structured Note / ELN metrics to execute deterministic proofs."],
    };
  }

  let score = Math.round(((passCount + 0.5 * warningCount) / totalChecks) * 100);
  const hasCriticalBreach = checks.some(
    (c) =>
      (c.id === "ELN-02" ||
        c.id === "ELN-05" ||
        c.id === "ELN-06" ||
        c.id === "ELN-07" ||
        c.id === "ELN-09A" ||
        c.id === "ELN-10" ||
        c.id === "ELN-11" ||
        c.id === "ELN-14" ||
        c.id === "ELN-15" ||
        c.id === "ELN-NEG" ||
        c.id === "ELN-ERR") &&
      c.status === "FAIL",
  );
  if (hasCriticalBreach) score = Math.min(score, 40);
  if (failCount > 0 && score === 100) score = 95;
  score = Math.max(0, Math.min(100, score));

  const grade: StructuredNotesElnMetrics["elnGrade"] =
    score >= 95 ? "A+" : score >= 90 ? "A" : score >= 80 ? "B" : score >= 70 ? "C" : score >= 60 ? "D" : "F";
  const overallStatus: StructuredNotesElnReport["overallStatus"] =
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
      principalNotional: notional,
      issuePricePct: issuePx,
      zcbBondFloorPct: zcbFloor,
      embeddedOptionValuePct: optVal,
      upfrontFeePct: feePct,
      hedgingCostPct: hedgePct,
      estimatedInitialValuePct: estInitVal,
      currentDirtyPricePct: dirtyPx,
      currentMtmValue: mtmVal,
      autocallBarrierPct: acBar,
      couponBarrierPct: cpnBar,
      knockInBarrierPct: kiBar,
      downsideBufferPct: bufPct ?? (kiBar !== undefined ? 100 - kiBar : undefined),
      principalProtectionPct: prinProt,
      periodicCouponPct: perCpn,
      observationFreqPerYear: obsFreq,
      annualizedCouponPct: effAnnCpn,
      riskFreeRatePct: rfRate,
      issuerCdsBps: cdsBps,
      worstOfPerfPct: effWof,
      impliedRedemptionPct: repRedemp,
      tenorMonths: tenorMo,
      nonCallMonths: ncMo,
      impliedVolPct: implVol,
      noteDelta: delta,
      underlyingCount: underlyings.length,
      basketMinPerfPct: basketMinPerf,
      worstOfTicker,
      kiBreachedCount,
      elnScore: score,
      elnGrade: grade,
    },
    underlyings,
    checks,
    warnings,
  };
}

export function renderStructuredNotesElnMarkdown(
  report: StructuredNotesElnReport,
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
    `# Crossfoot Institutional Structured Products, Autocallable ELN & BRC Audit (v${report.version})`,
    "",
    `- **Structured Note / Issuer:** ${clientLine}`,
    `- **Period:** ${periodLine} | **Currency:** ${escapeMd(ccy)}`,
    ...(prepLine ? [prepLine] : []),
    `- **Integrity Score:** **${m.elnScore}/100 (${m.elnGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive Structured Note & Barrier Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Principal Notional | ${fmtMoney(m.principalNotional, ccy)} | Current MtM Value | ${fmtMoney(m.currentMtmValue, ccy)} (${fmtPct(m.currentDirtyPricePct)}) |`,
    `| ZCB Bond Floor / Embedded Option | ${fmtPct(m.zcbBondFloorPct)} / ${fmtPct(m.embeddedOptionValuePct)} | Upfront Fee / Est. Initial Value | ${fmtPct(m.upfrontFeePct)} / ${fmtPct(m.estimatedInitialValuePct)} |`,
    `| Autocall / Coupon / KI Barrier | ${fmtPct(m.autocallBarrierPct)} / ${fmtPct(m.couponBarrierPct)} / ${fmtPct(m.knockInBarrierPct)} | Downside Buffer | ${fmtPct(m.downsideBufferPct)} |`,
    `| Annualized Coupon / Risk-Free | ${fmtPct(m.annualizedCouponPct)} / ${fmtPct(m.riskFreeRatePct)} | Issuer 5Y CDS Spread | ${fmtBps(m.issuerCdsBps)} |`,
    `| Worst-Of Performance | ${fmtPct(m.worstOfPerfPct)}${m.worstOfTicker ? ` (${escapeMd(m.worstOfTicker)})` : ""} | Implied Redemption | ${fmtPct(m.impliedRedemptionPct)} |`,
    `| Tenor / Non-Call | ${fmtMonths(m.tenorMonths)} / ${fmtMonths(m.nonCallMonths)} | Implied Volatility | ${fmtPct(m.impliedVolPct)} |`,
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

  if (report.underlyings.length > 0) {
    lines.push("## Worst-Of Underlying Basket Schedule");
    lines.push("| Ticker | Initial Fixing | Current Spot | Performance | Distance to KI |");
    lines.push("|---|---:|---:|---:|---:|");
    for (const u of report.underlyings) {
      lines.push(
        `| ${escapeMd(u.ticker)} | ${u.initialFixing !== undefined ? u.initialFixing.toFixed(2) : "—"} | ${u.currentPrice !== undefined ? u.currentPrice.toFixed(2) : "—"} | ${fmtPct(u.computedPerfPct ?? u.reportedPerfPct)} | ${u.distanceToKiPct !== undefined ? `${u.distanceToKiPct >= 0 ? "+" : ""}${u.distanceToKiPct.toFixed(2)}pp` : "—"} |`,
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

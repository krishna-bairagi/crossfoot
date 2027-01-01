import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface NaturalCapitalTimoAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum Loan-to-Value ceiling (%). Default 45.0%. (> 75% FAIL). */
  maxLtvPct?: number;
  /** Maximum sustainable harvest-to-biological-growth ratio (%). Default 100.0%. (> 135% FAIL). */
  maxHarvestToGrowthPct?: number;
  /** Minimum Debt Service Coverage Ratio (x). Default 1.50x. (< 1.00x FAIL). */
  minDscr?: number;
  /** Minimum FSC / SFI certified forest share (%). Default 75.0%. */
  minCertifiedPct?: number;
  /** Maximum single-region appraisal concentration (%). Default 60.0%. */
  maxRegionConcentrationPct?: number;
  currency?: string;
}

export type NaturalCapitalTimoCheckKind =
  | "TIMO_LAND_VALUATION"
  | "TIMO_BIOLOGICAL_GROWTH"
  | "TIMO_NOI_RETURNS"
  | "TIMO_ESG_CARBON"
  | "TIMO_TRACT_SCHEDULE"
  | "TIMO_FORMULA_INTEGRITY";

export interface NaturalCapitalTimoCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface NaturalCapitalTimoCheck {
  id: string;
  kind: NaturalCapitalTimoCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULT" | "ACRES" | "TONS" | "PER_ACRE" | "TCO2E_ACRE" | "COUNT";
  detail: string;
  refs: NaturalCapitalTimoCellRef[];
}

export interface NaturalCapitalTract {
  tractName: string;
  region?: string;
  assetType?: string;
  acres?: number;
  appraisedValue?: number;
  valuePerAcre?: number;
  noi?: number;
  certifiedPct?: number;
  tableIdx?: number;
  ref?: NaturalCapitalTimoCellRef;
  acresRef?: NaturalCapitalTimoCellRef;
  noiRef?: NaturalCapitalTimoCellRef;
}

export interface NaturalCapitalTimoMetrics {
  totalManagedAcres?: number;
  productiveAcres?: number;
  conservationAcres?: number;
  hbuAcres?: number;
  totalAppraisedValue?: number;
  standingTimberValue?: number;
  bareLandValue?: number;
  hbuLandValue?: number;
  valuePerAcre?: number;
  cashAndWorkingCapital?: number;
  totalFundDebt?: number;
  netAssetValue?: number;
  ltvPct?: number;
  beginningVolumeTons?: number;
  biologicalGrowthTons?: number;
  harvestedVolumeTons?: number;
  casualtyLossTons?: number;
  endingVolumeTons?: number;
  harvestToGrowthPct?: number;
  biologicalGrowthPct?: number;
  stumpagePricePerTon?: number;
  harvestRevenue?: number;
  carbonEasementRevenue?: number;
  hbuSalesRevenue?: number;
  totalRevenue?: number;
  forestryOpex?: number;
  noi?: number;
  cashYieldPct?: number;
  incomeReturnPct?: number;
  appreciationReturnPct?: number;
  totalReturnPct?: number;
  annualDebtService?: number;
  dscr?: number;
  certifiedAcreagePct?: number;
  annualNetCarbonSequestrationTco2?: number;
  carbonIntensityPerAcre?: number;
  tractCount: number;
  scheduleTotalAcres?: number;
  scheduleTotalValue?: number;
  scheduleTotalNoi?: number;
  maxRegionSharePct?: number;
  timoScore: number;
  timoGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface NaturalCapitalTimoReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: NaturalCapitalTimoMetrics;
  tracts: NaturalCapitalTract[];
  checks: NaturalCapitalTimoCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: NaturalCapitalTimoCellRef;
  rawText?: string;
}

const TIMO_ANCHOR_PATTERNS: RegExp[] = [
  /\btimberland\b/i,
  /\btimo\b/i,
  /\bnatural\s+capital\b/i,
  /\bstanding\s+timber\b/i,
  /\bstumpage\b/i,
  /\bbiological\s+(?:growth|asset|inventory)\b/i,
  /\bsilviculture\b/i,
  /\bmanaged\s+acres?\b|\bproductive\s+(?:timber|crop)?land\b/i,
  /\bhbu\s+(?:real\s+estate|land|acres)\b/i,
  /\bfarmland\s+(?:reit|fund|portfolio|appraisal|value)\b/i,
  /\bfsc\s*\/?\s*sfi\b|\bsfi\s+certified\b|\bfsc\s+certified\b/i,
  /\bncreif\s+(?:timber|farmland)\b/i,
  /\bharvest(?:ed)?\s+volume\b/i,
  /\bconservation\s+easement\b/i,
  /\bbare\s+land\s+value\b/i,
  /\bias\s*41\b/i,
];

const NON_TIMO_EXCLUSION_PATTERNS: RegExp[] = [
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
  let body: string;
  if (a >= 1_000_000_000) body = `${(a / 1_000_000_000).toFixed(2)}B`;
  else if (a >= 1_000_000) body = `${(a / 1_000_000).toFixed(2)}M`;
  else if (a >= 1_000) body = `${(a / 1_000).toFixed(2)}K`;
  else body = a.toFixed(2);
  return `${neg ? "-" : ""}${sym}${body}`;
}

function fmtUnitMoney(v: number | undefined, ccy: string, decimals = 0, suffix = ""): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = currencyPrefix(ccy);
  const neg = v < 0;
  return `${neg ? "-" : ""}${sym}${Math.abs(v).toFixed(decimals)}${suffix}`;
}

function fmtPct(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(2)}%`;
}

function fmtMult(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(2)}x`;
}

function fmtQty(v: number | undefined, unit: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toLocaleString("en-US", { maximumFractionDigits: 0 })} ${unit}`;
}

function detectCurrency(text: string, fallback = "USD"): string {
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCAD\b|C\$/.test(text)) return "CAD";
  if (/\bAUD\b|A\$/.test(text)) return "AUD";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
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

/** RT166-12: Return bps flag alongside parsed number so `"350 bps"` converts to `3.50%` instead of `350%`! */
function getNumericCellMeta(cell: XlsxCellModel | undefined): { value: number; isBps: boolean } | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return { value: v, isBps: Boolean(cell.isBpsFmt) };
  if (typeof v === "string") {
    const cleaned = v.trim();
    if (!cleaned || /^[-—–]+$|^(?:n\/a|na|tbd|none)$/i.test(cleaned)) return undefined;
    const p = parseFinancialNumber(cleaned);
    if (p) return { value: Number(p.valueMicro) / 1_000_000, isBps: p.isBps };
    const mMult = cleaned.match(/^([+-]?\d+(?:\.\d+)?)\s*x$/i);
    if (mMult) {
      const num = Number(mMult[1]);
      if (Number.isFinite(num)) return { value: num, isBps: false };
    }
  }
  return undefined;
}

function getNumericCellVal(cell: XlsxCellModel | undefined): number | undefined {
  return getNumericCellMeta(cell)?.value;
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

/**
 * RT166-05: Reuse `detectScaleBanner` (96-char prose guard + rejects bare `(B)`/`(M)`/`(K)` and
 * prose like `"thousands of tons"`), and skip multi-column tract schedule header rows!
 */
function detectSheetScale(sheet: XlsxSheetModel): number {
  const maxR = Math.min(sheet.rowCount, 6);
  const maxC = Math.min(sheet.colCount, 6);
  const checkText = (txt: string): number | undefined => {
    const clean = txt.trim();
    if (!clean || clean.length > 96) return undefined;
    // Reject prose quantity phrases like "in thousands of tons" / "millions of acres"
    if (/\b(?:thousands?|millions?|billions?)\s+of\b/i.test(clean)) return undefined;
    const detected = detectScaleBanner(clean);
    if (detected > 1n) return Number(detected);
    // Require explicit currency symbol/ISO code OR explicit `in millions/thousands/billions` (NEVER bare `(B)`/`(M)`/`(K)`!)
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|\bin\s+(?:billions?|\$b|€b|£b|¥b)\b/i.test(clean)) return 1_000_000_000;
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)\s*(?:in\s+)?(?:millions?|mm|m)\s*\)|\bin\s+(?:millions?|\$m|\$mm|€m|£m|¥m)\b/i.test(clean)) return 1_000_000;
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)\s*(?:in\s+)?(?:thousands?|000s?|'000s?|k)\s*\)|\bin\s+(?:thousands?|'000s?|\$k|€k|£k|¥k)\b/i.test(clean)) return 1_000;
    return undefined;
  };
  const nameHit = checkText(sheet.name);
  if (nameHit !== undefined) return nameHit;
  for (let r = 1; r <= maxR; r++) {
    // Skip multi-column tract schedule header rows (e.g. Tract | Region | Acres | Appraised Value ($M))
    let rowJoined = "";
    for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
      const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (s) rowJoined += `${s} `;
    }
    if (/\b(?:tract|property|forest)\b/i.test(rowJoined) && /\bacres?\b/i.test(rowJoined)) continue;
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
  // RT166-05: Require currency symbol/ISO OR explicit `in millions/thousands/billions` (NEVER bare `(B)`/`(M)`/`(K)`!), and reset to 1 for explicit `($)`/`(USD)`/`(EUR)`!
  if (/\(\s*(?:(?:us|ca|au|nz)?[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|\(\s*in\s+billions?\s*\)/i.test(label)) effScale = 1_000_000_000;
  else if (/\(\s*(?:(?:us|ca|au|nz)?[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*(?:in\s+)?(?:millions?|mm|m)\s*\)|\(\s*in\s+millions?\s*\)/i.test(label)) effScale = 1_000_000;
  else if (/\(\s*(?:(?:us|ca|au|nz)?[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*(?:in\s+)?(?:thousands?|000s?|'000s?|k)\s*\)|\(\s*in\s+thousands?\s*\)/i.test(label)) effScale = 1_000;
  else if (/\(\s*(?:exact|dollars?|full\s+dollars?|actuals?|[$€£¥]|usd|eur|gbp|cad|aud|chf|jpy)\s*\)/i.test(label)) effScale = 1;
  if (effScale >= 1_000_000 && Math.abs(rawNum) >= 1_000_000) return rawNum;
  return rawNum * effScale;
}

function scaleQuantityValue(rawNum: number, label: string, rawText: string): number {
  if (hasExplicitInlineSuffix(rawText)) return rawNum;
  if (/\(\s*(?:in\s+)?(?:millions?|mm|m)\s*(?:acres?|tons?|tco2e?)?\s*\)/i.test(label)) return rawNum * 1_000_000;
  if (/\(\s*(?:in\s+)?(?:thousands?|000s?|'000s?|k)\s*(?:acres?|tons?|tco2e?)?\s*\)/i.test(label)) return rawNum * 1_000;
  return rawNum;
}

type FieldKey =
  | "totalManagedAcres"
  | "productiveAcres"
  | "conservationAcres"
  | "hbuAcres"
  | "totalAppraisedValue"
  | "standingTimberValue"
  | "bareLandValue"
  | "hbuLandValue"
  | "valuePerAcre"
  | "cashAndWorkingCapital"
  | "totalFundDebt"
  | "netAssetValue"
  | "ltvPct"
  | "beginningVolumeTons"
  | "biologicalGrowthTons"
  | "harvestedVolumeTons"
  | "casualtyLossTons"
  | "endingVolumeTons"
  | "harvestToGrowthPct"
  | "biologicalGrowthPct"
  | "stumpagePricePerTon"
  | "harvestRevenue"
  | "carbonEasementRevenue"
  | "hbuSalesRevenue"
  | "totalRevenue"
  | "forestryOpex"
  | "noi"
  | "cashYieldPct"
  | "incomeReturnPct"
  | "appreciationReturnPct"
  | "totalReturnPct"
  | "annualDebtService"
  | "dscr"
  | "certifiedAcreagePct"
  | "annualNetCarbonSequestrationTco2";

const MONEY_KEYS = new Set<FieldKey>([
  "totalAppraisedValue",
  "standingTimberValue",
  "bareLandValue",
  "hbuLandValue",
  "cashAndWorkingCapital",
  "totalFundDebt",
  "netAssetValue",
  "harvestRevenue",
  "carbonEasementRevenue",
  "hbuSalesRevenue",
  "totalRevenue",
  "forestryOpex",
  "noi",
  "annualDebtService",
]);

const QTY_KEYS = new Set<FieldKey>([
  "totalManagedAcres",
  "productiveAcres",
  "conservationAcres",
  "hbuAcres",
  "beginningVolumeTons",
  "biologicalGrowthTons",
  "harvestedVolumeTons",
  "casualtyLossTons",
  "endingVolumeTons",
  "annualNetCarbonSequestrationTco2",
]);

const PCT_KEYS = new Set<FieldKey>([
  "ltvPct",
  "harvestToGrowthPct",
  "biologicalGrowthPct",
  "cashYieldPct",
  "incomeReturnPct",
  "appreciationReturnPct",
  "totalReturnPct",
  "certifiedAcreagePct",
]);

function matchTimoField(label: string): FieldKey | null {
  const l = label.toLowerCase().replace(/\s+/g, " ").trim();
  if (!l || l.length > 140) return null;
  if (/\b(?:minimum|min|maximum|max|target|covenant|floor|ceiling|hurdle|limit|policy\s+cap)\b/i.test(l)) {
    return null;
  }

  // RT166-02 + RT166-08: Strip "loan-to-value" before checking bare `value` in hasMoneyHint, and tighten all 6 field disambiguations!
  const lNoLtv = l.replace(/\bloan[\s-]+to[\s-]+value\b/gi, "");
  const hasMoneyHint =
    /\b(?:amount|dollars?|value|revenue|opex|expense|cost|debt|nav|noi|swap|notional|mtm|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:(?:us|ca|au)?[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*(?:mm?|bn?|k)\s*\)|\(\s*(?:[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*\)/i.test(lNoLtv);
  const hasPctHint = /%|\b(?:pct|percent|rate|ratio|yield|share|return|margin)\b/i.test(l);

  // Per-acre / per-ton unit economics FIRST (never scaled by $M banner — supports $, €, £, ¥, CAD, AUD, /ac!)
  if (
    /\b(?:value|appraisal|appraised\s+value|price)\s*(?:per|\/)\s*(?:acre|ac)\b|(?:[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*\/\s*(?:acre|ac)\b/i.test(l)
  ) {
    return "valuePerAcre";
  }
  if (
    /\b(?:realized\s+)?stumpage\b/i.test(l) &&
    /\b(?:price|per|\/)\b|\/(?:ton|cord|mbf)/i.test(l) &&
    !/\b(?:revenue|sales?|income|royalt|proceeds|cost|ebitda)\b/i.test(l)
  ) {
    return "stumpagePricePerTon";
  }

  // Acreage conservation
  if (/\b(?:total\s+)?(?:managed|owned|portfolio)\s+acres?\b|\btotal\s+(?:timberland|farmland)\s+acres?\b/i.test(l)) return "totalManagedAcres";
  if (/\bproductive\s+(?:timberland|cropland|forest|land)?\s*acres?\b|\bcommercial\s+timberland\s+acres?\b/i.test(l)) return "productiveAcres";
  if (/\b(?:conservation|riparian|buffer|non[\s-]*productive|protected)\s+(?:land\s+|buffer\s+)?acres?\b/i.test(l)) return "conservationAcres";
  if (/\bhbu\s+(?:real\s+estate\s+|land\s+)?acres?\b|\bhighest\s+and\s+best\s+use\s+acres?\b/i.test(l)) return "hbuAcres";

  // Appraisal GAV / IAS 41 Biological Asset & Bare Land / NAV / Debt / LTV
  if (/\b(?:total\s+)?(?:appraised\s+(?:asset\s+)?value|gross\s+asset\s+value|gav|portfolio\s+appraisal|timberland\s+gav)\b/i.test(l) && !/\b(?:per|\/)\s*(?:acre|ac)\b/i.test(l)) {
    return "totalAppraisedValue";
  }
  if (/\b(?:standing\s+timber|biological\s+asset(?:s)?|merchantable\s+timber)\s+(?:value|fair\s+value|appraisal)\b/i.test(l)) {
    return "standingTimberValue";
  }
  if (/\b(?:bare\s+land|underlying\s+land|farmland\s+land)\s+(?:value|appraisal)\b/i.test(l)) {
    return "bareLandValue";
  }
  if (/\bhbu\s+(?:real\s+estate\s+|land\s+)(?:value|appraisal)\b/i.test(l)) {
    return "hbuLandValue";
  }
  if (/\b(?:cash\s+(?:&|and)\s+working\s+capital|cash\s+(?:&|and)\s+other\s+net\s+assets|fund\s+cash)\b/i.test(l)) {
    return "cashAndWorkingCapital";
  }
  if (
    /\b(?:total\s+)?(?:fund|reit|timberland|farmland|portfolio)?\s*debt\b/i.test(l) &&
    !/\b(?:service|coverage|dscr|cost\s+of\s+debt|debt\s+(?:ratio|yield|maturity|interest|rate|cost|margin)|net\s+debt|to\s+gav)\b/i.test(l) &&
    !hasPctHint
  ) {
    return "totalFundDebt";
  }
  if (/\b(?:net\s+asset\s+value|fund\s+nav|reit\s+nav|total\s+nav)\b/i.test(l) && !/\bper\s+share\b/i.test(l)) {
    return "netAssetValue";
  }
  if (/\b(?:loan[\s-]+to[\s-]+value|ltv|debt[\s-]+to[\s-]+gav)\b/i.test(l) && !/\b(?:amount|dollars?|balance|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:[$€£¥]|usd|eur|gbp)\s*(?:mm?|bn?|k)\s*\)/i.test(l)) {
    return "ltvPct";
  }

  // Biological Inventory Roll-Forward & Harvest Sustainability
  if (/\b(?:beginning|opening)\s+(?:standing\s+)?(?:timber\s+)?(?:volume|inventory|stock)\b/i.test(l)) return "beginningVolumeTons";
  if (/\b(?:ending|closing)\s+(?:standing\s+)?(?:timber\s+)?(?:volume|inventory|stock)\b/i.test(l)) return "endingVolumeTons";
  if (/\b(?:sustainable\s+)?harvest[\s-]+to[\s-]+growth\b|\bharvest\s+sustainability\s+ratio\b/i.test(l) && !hasMoneyHint) return "harvestToGrowthPct";
  if (/\b(?:annual\s+)?biological\s+growth\b/i.test(l)) {
    if (hasPctHint && !/\btons?\b|\bcords?\b|\bvolume\b/i.test(l)) return "biologicalGrowthPct";
    if (hasMoneyHint) return null; // IAS 41 biological fair-value gain ($M), NOT physical tons!
    return "biologicalGrowthTons";
  }
  if (/\b(?:annual\s+)?harvest(?:ed)?\s+(?:volume|tons?|timber\s+volume)\b/i.test(l)) return "harvestedVolumeTons";
  if (/\b(?:casualty|wildfire|fire|storm|beetle)\s+(?:loss|volume|mortality)\b/i.test(l) && !hasMoneyHint) return "casualtyLossTons";

  // Revenues, OpEx, NOI, Cash Yield, Returns, DSCR
  if (/\b(?:timber\s+harvest|stumpage|crop\s+lease|harvest)\s+revenue\b/i.test(l)) return "harvestRevenue";
  if (/\b(?:carbon\s+credit|conservation\s+easement|carbon\s*\/?\s*easement|recreation(?:al)?\s+lease)\s+revenue\b/i.test(l)) return "carbonEasementRevenue";
  if (/\bhbu\s+(?:land\s+)?sales?\s+revenue\b/i.test(l)) return "hbuSalesRevenue";
  if (/\b(?:total\s+(?:natural[\s-]+capital\s+|fund\s+|portfolio\s+|timberland\s+)?revenue|gross\s+revenue)\b/i.test(l)) return "totalRevenue";
  if (/\b(?:silviculture|forestry|property|timberland|operating)\s+(?:&|and)?\s*(?:property\s+)?(?:opex|expenses?|costs?)\b/i.test(l)) return "forestryOpex";
  if (
    /\b(?:net\s+operating\s+income|fund\s+noi|portfolio\s+noi|ebitdda|total\s+noi|\bnoi\b)\b/i.test(l) &&
    !hasPctHint &&
    !/\b(?:per|\/)\s*(?:acre|ac)\b/i.test(l)
  ) {
    return "noi";
  }
  if (/\b(?:cash\s+yield|noi\s+yield|cap\s+rate|capitalization\s+rate|implied\s+cap\s+rate)\b/i.test(l) && !hasMoneyHint) return "cashYieldPct";
  if (/\b(?:ncreif\s+)?income\s+return\b/i.test(l) && !hasMoneyHint) return "incomeReturnPct";
  if (/\b(?:ncreif\s+)?appreciation\s+return\b/i.test(l) && !hasMoneyHint) return "appreciationReturnPct";
  if (/\b(?:ncreif\s+)?total\s+return\b/i.test(l) && !hasMoneyHint) return "totalReturnPct";
  if (/\b(?:annual\s+)?debt\s+service\b/i.test(l) && !/\bcoverage\b|\bratio\b|\bdscr\b/i.test(l)) return "annualDebtService";
  if (/\b(?:debt\s+service\s+coverage|\bdscr\b)\b/i.test(l)) return "dscr";

  // ESG / FSC-SFI Certification & Carbon Stock
  if (/\b(?:fsc|sfi|certified\s+(?:forest|acreage|timberland))\b/i.test(l) && hasPctHint && !hasMoneyHint) return "certifiedAcreagePct";
  if (/\b(?:annual\s+)?(?:net\s+)?carbon\s+sequestration\b|\bnet\s+co2e?\s+sequestered\b/i.test(l) && !/\brevenue\b|\bprice\b/i.test(l)) {
    return "annualNetCarbonSequestrationTco2";
  }

  return null;
}

/** RT166-09 + RT166-12: Raise decimal-ratio cap to 3.0 for harvest-to-growth/LTV (so 1.60 = 160% breach isn't flipped to 1.60%!) & convert explicit bps! */
function normalizePctValue(
  rawNum: number,
  isExcelNumericPctFmt: boolean,
  isLiteralPctStr: boolean,
  isBps: boolean,
  sheetUsesDecimalRatios: boolean,
  key?: FieldKey,
): number {
  if (isBps) return rawNum / 100;
  if (isLiteralPctStr) return rawNum;
  if (isExcelNumericPctFmt) return rawNum * 100;
  if (sheetUsesDecimalRatios) {
    const cap = key === "harvestToGrowthPct" || key === "ltvPct" ? 3.0 : 1.5;
    if (Math.abs(rawNum) <= cap) return rawNum * 100;
  }
  return rawNum;
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: NaturalCapitalTimoAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  tracts: NaturalCapitalTract[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: NaturalCapitalTimoCellRef[];
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const tracts: NaturalCapitalTract[] = [];
  const formulaErrors: NaturalCapitalTimoCellRef[] = [];
  const warnings: string[] = [];
  let staleCount = 0;
  let allText = `${wb.fileName} `;
  let periodLabel = "Current";
  let currency = opts.currency ?? "";

  for (const sheet of wb.sheets) {
    allText += `${sheet.name} `;
    for (const cell of sheet.cells.values()) {
      const s = parseCellRawString(cell);
      if (s && s.length < 200) allText += `${s} `;
    }
  }
  const anchorHits = TIMO_ANCHOR_PATTERNS.filter((re) => re.test(allText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  const hasExclusionSignal = NON_TIMO_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 3;
  if (!currency) currency = detectCurrency(allText, "USD");

  const seenTractSigs = new Set<string>();
  let tblIdx = 0;

  for (const sheet of wb.sheets) {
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
      const k = matchTimoField(lbl);
      if (!k || !PCT_KEYS.has(k)) continue;
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const num = getNumericCellVal(cell);
        if (num === undefined) continue;
        if (isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        if (k === "certifiedAcreagePct" || k === "harvestToGrowthPct") {
          if (num > 0 && num <= 1.5) decVotes += 2;
          else if (num >= 20 && num <= 200) wholeVotes += 2;
        } else if (k === "ltvPct") {
          if (num > 0 && num < 1.0) decVotes++;
          else if (num >= 5 && num <= 100) wholeVotes++;
        } else {
          if (num > 0 && num < 0.25) decVotes++;
          else if (num >= 1.0 && num <= 40) wholeVotes++;
        }
        break;
      }
    }
    const sheetUsesDecimalRatios = decVotes > wholeVotes && decVotes > 0;

    for (let r = 1; r <= Math.min(3, maxR); r++) {
      for (let c = 2; c <= Math.min(6, maxC); c++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (/^(?:Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\d|Current|As\s+of\s+.+|Appraisal)$/i.test(s)) {
          periodLabel = s;
          break;
        }
      }
    }

    // Pass 1: Key-Value extraction
    for (let r = 1; r <= maxR; r++) {
      const label = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!label) continue;
      const key = matchTimoField(label);
      if (!key || fields[key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const meta = getNumericCellMeta(cell);
        if (meta === undefined) continue;
        const rawNum = meta.value;

        let val = rawNum;
        if (MONEY_KEYS.has(key)) {
          val = scaleMoneyValue(rawNum, label, rawText, sheetScale);
        } else if (QTY_KEYS.has(key)) {
          val = scaleQuantityValue(rawNum, label, rawText);
        } else if (PCT_KEYS.has(key)) {
          val = normalizePctValue(rawNum, isExcelNumericPercentFormat(cell), isLiteralPercentString(cell), meta.isBps, sheetUsesDecimalRatios, key);
        }

        fields[key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
        };
        break;
      }
    }

    // Pass 2: Multi-Region Tract / Forest Property Schedule
    for (let r = 1; r <= maxR; r++) {
      let tractCol = -1;
      let regionCol = -1;
      let typeCol = -1;
      let acresCol = -1;
      let acresHeader = "";
      let valCol = -1;
      let valHeader = "";
      let noiCol = -1;
      let noiHeader = "";
      let certCol = -1;

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (tractCol < 0 && /^(?:tract|property|forest|estate|parcel|fund\s+property|timberland\s+tract|farmland\s+tract)$/i.test(h)) tractCol = c;
        else if (regionCol < 0 && /^(?:region|geography|basin|market|state|country)$/i.test(h)) regionCol = c;
        else if (typeCol < 0 && /^(?:asset\s+type|species|crop|type|class)$/i.test(h)) typeCol = c;
        else if (acresCol < 0 && /\bacres?\b/i.test(h) && !/\bper\s+acre\b/i.test(h)) {
          acresCol = c;
          acresHeader = h;
        } else if (valCol < 0 && /\b(?:appraised\s+value|gav|fair\s+value|market\s+value|value)\b/i.test(h) && !/\bper\s+acre\b/i.test(h)) {
          valCol = c;
          valHeader = h;
        } else if (noiCol < 0 && /\b(?:noi|net\s+operating\s+income|ebitdda)\b/i.test(h)) {
          noiCol = c;
          noiHeader = h;
        } else if (certCol < 0 && /\b(?:fsc|sfi|certified)\b/i.test(h)) {
          certCol = c;
        }
      }

      if (tractCol > 0 && acresCol > 0 && valCol > 0) {
        // RT166-09: Detect tract certifiedPct column convention independently from KV section!
        let certDecVotes = 0;
        let certWholeVotes = 0;
        if (certCol > 0) {
          for (let rr = r + 1; rr <= maxR; rr++) {
            const name = parseCellRawString(sheet.cells.get(`${colToLetter(tractCol)}${rr}`));
            if (!name || /^total\b|^grand\s+total\b/i.test(name)) break;
            if (/^subtotal\b/i.test(name)) continue;
            const cCell = sheet.cells.get(`${colToLetter(certCol)}${rr}`);
            const cRaw = getNumericCellVal(cCell);
            if (cRaw === undefined || isExcelNumericPercentFormat(cCell) || isLiteralPercentString(cCell)) continue;
            if (cRaw > 0 && cRaw <= 1.0) certDecVotes++;
            else if (cRaw > 1.0 && cRaw <= 100) certWholeVotes++;
          }
        }
        const certColUsesDecimals = certDecVotes > certWholeVotes && certDecVotes > 0;
        const parsedRows: NaturalCapitalTract[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const name = parseCellRawString(sheet.cells.get(`${colToLetter(tractCol)}${rr}`));
          if (!name) break;
          if (/^total\b|^grand\s+total\b/i.test(name)) {
            if (/^subtotal\b/i.test(name)) continue;
            break;
          }
          if (/^subtotal\b/i.test(name)) continue;

          const acAddr = `${colToLetter(acresCol)}${rr}`;
          const acCell = sheet.cells.get(acAddr);
          const acRaw = getNumericCellVal(acCell);
          const valAddr = `${colToLetter(valCol)}${rr}`;
          const valCell = sheet.cells.get(valAddr);
          const valRaw = getNumericCellVal(valCell);
          if (acRaw === undefined || valRaw === undefined) continue;

          const acres = scaleQuantityValue(acRaw, acresHeader, parseCellRawString(acCell));
          const appraisedValue = scaleMoneyValue(valRaw, valHeader, parseCellRawString(valCell), sheetScale);
          const region = regionCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(regionCol)}${rr}`)) || undefined : undefined;
          const assetType = typeCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(typeCol)}${rr}`)) || undefined : undefined;

          let noi: number | undefined;
          let noiRef: NaturalCapitalTimoCellRef | undefined;
          if (noiCol > 0) {
            const nAddr = `${colToLetter(noiCol)}${rr}`;
            const nCell = sheet.cells.get(nAddr);
            const nRaw = getNumericCellVal(nCell);
            if (nRaw !== undefined) {
              noi = scaleMoneyValue(nRaw, noiHeader, parseCellRawString(nCell), sheetScale);
              noiRef = { sheet: sheet.name, address: nAddr, label: `${name} NOI`, sourceKind: "xlsx" };
            }
          }

          let certifiedPct: number | undefined;
          if (certCol > 0) {
            const cCell = sheet.cells.get(`${colToLetter(certCol)}${rr}`);
            const cMeta = getNumericCellMeta(cCell);
            if (cMeta !== undefined) {
              certifiedPct = normalizePctValue(cMeta.value, isExcelNumericPercentFormat(cCell), isLiteralPercentString(cCell), cMeta.isBps, certColUsesDecimals);
            }
          }

          parsedRows.push({
            tractName: name,
            region,
            assetType,
            acres,
            appraisedValue,
            valuePerAcre: acres > 0 ? appraisedValue / acres : undefined,
            noi,
            certifiedPct,
            tableIdx: tblIdx,
            ref: { sheet: sheet.name, address: valAddr, label: `${name} Appraised Value`, sourceKind: "xlsx" },
            acresRef: { sheet: sheet.name, address: acAddr, label: `${name} Acres`, sourceKind: "xlsx" },
            noiRef,
          });
        }
        if (parsedRows.length > 0) {
          // RT166-11: Order-insensitive canonical tract signature (including acres) catches reordered backup sheets!
          const sig = parsedRows
            .map((x) => `${x.tractName.toLowerCase()}:${Math.round(x.acres ?? 0)}:${Math.round(x.appraisedValue ?? 0)}`)
            .sort()
            .join("|");
          if (!seenTractSigs.has(sig)) {
            seenTractSigs.add(sig);
            tracts.push(...parsedRows);
            tblIdx++;
          } else {
            warnings.push(`Skipped duplicate tract schedule on sheet '${sheet.name}' (already extracted).`);
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Detected ${staleCount} stale cached formula cell(s) on Natural-Capital / TIMO sheets.`);
  }

  return { fields, tracts, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: NaturalCapitalTimoAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  tracts: NaturalCapitalTract[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: NaturalCapitalTimoCellRef[];
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const tracts: NaturalCapitalTract[] = [];
  const warnings: string[] = [];
  let allText = `${pdf.fileName} `;
  let currency = opts.currency ?? "";

  for (const t of pdf.tables) {
    allText += `${t.bannerText ?? ""} ${t.headers.join(" ")} `;
    for (const r of t.rows) allText += `${r.label} ${r.cells.map((c) => c.rawText).join(" ")} `;
  }
  const anchorHits = TIMO_ANCHOR_PATTERNS.filter((re) => re.test(allText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  const hasExclusionSignal = NON_TIMO_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 3;
  if (!currency) currency = detectCurrency(allText, "USD");

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = t.bannerScale > 1n ? Number(t.bannerScale) : 1;
    const headers = t.headers.map((h) => h.trim());
    const acresCol = headers.findIndex((h) => /\bacres?\b/i.test(h) && !/\bper\s+acre\b/i.test(h));
    const valCol = headers.findIndex((h) => /\b(?:appraised\s+value|gav|fair\s+value|value)\b/i.test(h) && !/\bper\s+acre\b/i.test(h));
    const noiCol = headers.findIndex((h) => /\b(?:noi|net\s+operating\s+income)\b/i.test(h));

    if (acresCol >= 0 && valCol >= 0) {
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || /^total\b|^grand\s+total\b|^subtotal\b/i.test(lbl)) continue;
        const byCol = new Map(row.cells.map((c) => [c.colIndex, c]));
        const acCell = byCol.get(acresCol);
        const valCell = byCol.get(valCol);
        if (!acCell || !valCell) continue;
        // RT166-03: Never multiply PDF quantity cells (Acres) by a monetary `$M` table banner!
        const acBase =
          acCell.scaleSource === "banner" || (acCell.parsed.scaleMultiplier === t.bannerScale && !hasExplicitInlineSuffix(acCell.rawText))
            ? Number(acCell.parsed.displayedValueMicro) / 1_000_000
            : Number(acCell.parsed.valueMicro) / 1_000_000;
        const acres = scaleQuantityValue(acBase, headers[acresCol] ?? "", acCell.rawText);
        const rawVal = Number(valCell.parsed.valueMicro) / 1_000_000;
        const appraisedValue = valCell.parsed.scaleMultiplier > 1n ? rawVal : scaleMoneyValue(rawVal, headers[valCol] ?? "", valCell.rawText, tblScale);
        let noi: number | undefined;
        let noiRef: NaturalCapitalTimoCellRef | undefined;
        if (noiCol >= 0 && byCol.has(noiCol)) {
          const nc = byCol.get(noiCol)!;
          const nv = Number(nc.parsed.valueMicro) / 1_000_000;
          noi = nc.parsed.scaleMultiplier > 1n ? nv : scaleMoneyValue(nv, headers[noiCol] ?? "", nc.rawText, tblScale);
          noiRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${noiCol + 1}`, label: `${lbl} NOI`, sourceKind: "pdf" };
        }
        tracts.push({
          tractName: lbl,
          acres,
          appraisedValue,
          valuePerAcre: acres > 0 ? appraisedValue / acres : undefined,
          noi,
          tableIdx: ti,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${valCol + 1}`, label: `${lbl} Appraised Value`, sourceKind: "pdf" },
          acresRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${acresCol + 1}`, label: `${lbl} Acres`, sourceKind: "pdf" },
          noiRef,
        });
      }
      continue;
    }

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const key = matchTimoField(row.label);
      if (!key || fields[key]) continue;
      const isRatio = PCT_KEYS.has(key) || key === "dscr";
      const cand = row.cells.find((c) => !(isRatio && c.parsed.currency && !c.parsed.isPercent));
      if (!cand) continue;
      let v = Number(cand.parsed.valueMicro) / 1_000_000;
      if (MONEY_KEYS.has(key)) {
        if (cand.parsed.scaleMultiplier <= 1n) v = scaleMoneyValue(v, row.label, cand.rawText, tblScale);
      } else if (QTY_KEYS.has(key)) {
        // RT166-03: Strip erroneous monetary `$M` banner scale from physical Acres / Tons / tCO2e PDF cells!
        const baseQty =
          cand.scaleSource === "banner" || (cand.parsed.scaleMultiplier === t.bannerScale && !hasExplicitInlineSuffix(cand.rawText))
            ? Number(cand.parsed.displayedValueMicro) / 1_000_000
            : v;
        v = scaleQuantityValue(baseQty, row.label, cand.rawText);
      } else if (key === "valuePerAcre" || key === "stumpagePricePerTon") {
        if (cand.scaleSource === "banner" || (cand.parsed.scaleMultiplier === t.bannerScale && !hasExplicitInlineSuffix(cand.rawText))) {
          v = Number(cand.parsed.displayedValueMicro) / 1_000_000;
        }
      } else if (PCT_KEYS.has(key)) {
        v = normalizePctValue(v, false, cand.parsed.isPercent, cand.parsed.isBps, false, key);
      }
      fields[key] = {
        value: v,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cand.colIndex + 1}`, label: row.label, sourceKind: "pdf" },
        rawText: cand.rawText,
      };
    }
  }

  return { fields, tracts, currency, periodLabel: "Current", hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

export function runNaturalCapitalTimoAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: NaturalCapitalTimoAuditOptions = {},
): NaturalCapitalTimoReport {
  const finiteOpt = (v: number | undefined, def: number): number => (v !== undefined && Number.isFinite(v) ? v : def);
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 50_000));
  const pctTol = Math.max(0.01, finiteOpt(opts.pctTolerance, 0.15));
  const maxLtvPct = Math.max(1, Math.min(95, finiteOpt(opts.maxLtvPct, 45.0)));
  const maxHarvestToGrowthPct = Math.max(50, Math.min(200, finiteOpt(opts.maxHarvestToGrowthPct, 100.0)));
  const minDscr = Math.max(1.0, finiteOpt(opts.minDscr, 1.5));
  const minCertifiedPct = Math.max(0, Math.min(100, finiteOpt(opts.minCertifiedPct, 75.0)));
  const maxRegionPct = Math.max(10, Math.min(100, finiteOpt(opts.maxRegionConcentrationPct, 60.0)));

  const extracted = isWorkbook(source) ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields, tracts, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = extracted;
  const sourceName = source.fileName;
  const checks: NaturalCapitalTimoCheck[] = [];

  if (!hasDomainAnchor || hasExclusionSignal || (Object.keys(fields).length < 3 && tracts.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { tractCount: tracts.length, timoScore: 0, timoGrade: "N/A" },
      tracts: [],
      checks: [],
      warnings: [
        ...warnings,
        "No qualifying Institutional Timberland, Farmland or Natural-Capital TIMO / REIT appraisal schedule detected.",
      ],
    };
  }

  if (formulaErrors.length > 0) {
    checks.push({
      id: "TIMO-ERR",
      kind: "TIMO_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors on TIMO / Natural-Capital Sheets",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${formulaErrors.length} formula error cell(s): ${formulaErrors.slice(0, 5).map((r) => `${r.sheet}!${r.address} (${r.label})`).join(", ")}.`,
      refs: formulaErrors.slice(0, 10),
    });
  }

  const f = fields;
  const totAcres = f.totalManagedAcres?.value;
  const prodAcres = f.productiveAcres?.value;
  const consAcres = f.conservationAcres?.value;
  const hbuAcres = f.hbuAcres?.value;
  const gav = f.totalAppraisedValue?.value;
  const timberVal = f.standingTimberValue?.value;
  const bareLandVal = f.bareLandValue?.value;
  const hbuVal = f.hbuLandValue?.value;
  const valPerAcre = f.valuePerAcre?.value;
  const cashWc = f.cashAndWorkingCapital?.value;
  const debt = f.totalFundDebt?.value;
  const nav = f.netAssetValue?.value;
  const repLtv = f.ltvPct?.value;
  const begVol = f.beginningVolumeTons?.value;
  const bioGrowth = f.biologicalGrowthTons?.value;
  const harvVol = f.harvestedVolumeTons?.value;
  const casLoss = f.casualtyLossTons?.value;
  const endVol = f.endingVolumeTons?.value;
  const repHarvRatio = f.harvestToGrowthPct?.value;
  const repBioPct = f.biologicalGrowthPct?.value;
  const stumpage = f.stumpagePricePerTon?.value;
  const harvRev = f.harvestRevenue?.value;
  const carbRev = f.carbonEasementRevenue?.value;
  const hbuRev = f.hbuSalesRevenue?.value;
  const totRev = f.totalRevenue?.value;
  const opex = f.forestryOpex?.value;
  const noi = f.noi?.value;
  const repCashYield = f.cashYieldPct?.value;
  const incRet = f.incomeReturnPct?.value;
  const appRet = f.appreciationReturnPct?.value;
  const totRet = f.totalReturnPct?.value;
  const debtSvc = f.annualDebtService?.value;
  const repDscr = f.dscr?.value;
  const certPct = f.certifiedAcreagePct?.value;
  const carbSeq = f.annualNetCarbonSequestrationTco2?.value;

  // Non-negative sanity guards (RT165-12 + RT166-09 + RT166-10: cover casualtyLossTons, valuePerAcre & tract certifiedPct bounds!)
  const negItems: Array<{ name: string; val: number; ref: NaturalCapitalTimoCellRef }> = [];
  for (const [label, fld] of [
    ["Total Managed Acres", f.totalManagedAcres],
    ["Productive Acres", f.productiveAcres],
    ["Conservation Acres", f.conservationAcres],
    ["HBU Acres", f.hbuAcres],
    ["Total Appraised Value", f.totalAppraisedValue],
    ["Standing Timber Value", f.standingTimberValue],
    ["Bare Land Value", f.bareLandValue],
    ["HBU Land Value", f.hbuLandValue],
    ["Value per Acre", f.valuePerAcre],
    ["Total Fund Debt", f.totalFundDebt],
    ["Beginning Standing Volume", f.beginningVolumeTons],
    ["Harvested Volume", f.harvestedVolumeTons],
    ["Casualty Loss Volume", f.casualtyLossTons],
    ["Ending Standing Volume", f.endingVolumeTons],
    ["Stumpage Price", f.stumpagePricePerTon],
    ["Total Revenue", f.totalRevenue],
    ["Annual Debt Service", f.annualDebtService],
    ["Certified Acreage (%)", f.certifiedAcreagePct],
  ] as Array<[string, ExtractedField | undefined]>) {
    if (fld && fld.value < 0) negItems.push({ name: label, val: fld.value, ref: fld.ref });
  }
  for (const t of tracts) {
    if (t.acres !== undefined && t.acres < 0 && (t.acresRef ?? t.ref)) {
      negItems.push({ name: `${t.tractName} Acres`, val: t.acres, ref: (t.acresRef ?? t.ref)! });
    }
    if (t.appraisedValue !== undefined && t.appraisedValue < 0 && t.ref) {
      negItems.push({ name: `${t.tractName} Appraised Value`, val: t.appraisedValue, ref: t.ref });
    }
    if (t.certifiedPct !== undefined && (t.certifiedPct < 0 || t.certifiedPct > 100) && t.ref) {
      negItems.push({ name: `${t.tractName} Certified (%)`, val: t.certifiedPct, ref: t.ref });
    }
  }
  if (negItems.length > 0) {
    checks.push({
      id: "TIMO-NEG",
      kind: "TIMO_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative Acreage, Valuation, Inventory, Debt & Tract Parameters",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Negative values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // TIMO-01: Acreage Conservation
  if (totAcres !== undefined && prodAcres !== undefined && (consAcres !== undefined || hbuAcres !== undefined)) {
    const expAcres = prodAcres + (consAcres ?? 0) + (hbuAcres ?? 0);
    const diff = Math.abs(totAcres - expAcres);
    const tolAcres = Math.max(10, totAcres * 0.001);
    checks.push({
      id: "TIMO-01",
      kind: "TIMO_LAND_VALUATION",
      category: "Land-Bank & Appraisal Valuation (IAS 41)",
      title: "Land-Bank Acreage Conservation (Total = Productive + Conservation + HBU Acres)",
      status: diff <= tolAcres ? "PASS" : "FAIL",
      expectedValue: expAcres,
      actualValue: totAcres,
      unit: "ACRES",
      detail:
        diff <= tolAcres
          ? `Total Managed Acres (${fmtQty(totAcres, "ac")}) ties to Productive (${fmtQty(prodAcres, "ac")}) + Conservation (${fmtQty(consAcres ?? 0, "ac")}) + HBU (${fmtQty(hbuAcres ?? 0, "ac")}).`
          : `Total Managed Acres (${fmtQty(totAcres, "ac")}) breaks vs sum of buckets (${fmtQty(expAcres, "ac")}, Δ ${fmtQty(diff, "ac")}).`,
      refs: [f.totalManagedAcres!.ref, f.productiveAcres!.ref, f.conservationAcres?.ref, f.hbuAcres?.ref].filter(Boolean) as NaturalCapitalTimoCellRef[],
    });
  }

  // TIMO-02: IAS 41 GAV Split (Standing Timber + Bare Land + HBU = Total Appraised Value)
  if (gav !== undefined && timberVal !== undefined && bareLandVal !== undefined) {
    const expGav = timberVal + bareLandVal + (hbuVal ?? 0);
    const diff = Math.abs(gav - expGav);
    checks.push({
      id: "TIMO-02",
      kind: "TIMO_LAND_VALUATION",
      category: "Land-Bank & Appraisal Valuation (IAS 41)",
      title: "IAS 41 Gross Asset Value = Standing Timber + Bare Land (+ HBU Land)",
      status: diff <= matDollars ? "PASS" : "FAIL",
      expectedValue: expGav,
      actualValue: gav,
      unit: "MONEY",
      detail:
        diff <= matDollars
          ? `Total Appraised Value (${fmtMoney(gav, currency)}) ties to Standing Timber (${fmtMoney(timberVal, currency)}) + Bare Land (${fmtMoney(bareLandVal, currency)})${hbuVal !== undefined ? ` + HBU (${fmtMoney(hbuVal, currency)})` : ""}.`
          : `Total Appraised Value (${fmtMoney(gav, currency)}) breaks vs IAS 41 components (${fmtMoney(expGav, currency)}, Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.totalAppraisedValue!.ref, f.standingTimberValue!.ref, f.bareLandValue!.ref, f.hbuLandValue?.ref].filter(Boolean) as NaturalCapitalTimoCellRef[],
    });
  }

  // TIMO-03: Implied Value per Acre
  const calcValPerAcre = gav !== undefined && totAcres !== undefined && totAcres > 0 ? gav / totAcres : undefined;
  if (valPerAcre !== undefined && calcValPerAcre !== undefined) {
    const diff = Math.abs(valPerAcre - calcValPerAcre);
    const tolPa = Math.max(5, calcValPerAcre * 0.005);
    checks.push({
      id: "TIMO-03",
      kind: "TIMO_LAND_VALUATION",
      category: "Land-Bank & Appraisal Valuation (IAS 41)",
      title: "Implied Appraisal Value / Acre = Total Appraised Value / Total Managed Acres",
      status: diff <= tolPa ? "PASS" : "FAIL",
      expectedValue: calcValPerAcre,
      actualValue: valPerAcre,
      unit: "PER_ACRE",
      detail:
        diff <= tolPa
          ? `Value per Acre (${fmtUnitMoney(valPerAcre, currency, 0, "/ac")}) ties to ${fmtMoney(gav, currency)} / ${fmtQty(totAcres, "ac")} = ${fmtUnitMoney(calcValPerAcre, currency, 0, "/ac")}.`
          : `Value per Acre (${fmtUnitMoney(valPerAcre, currency, 0, "/ac")}) breaks vs implied ${fmtUnitMoney(calcValPerAcre, currency, 0, "/ac")} (Δ ${fmtUnitMoney(diff, currency, 0, "/ac")}).`,
      refs: [f.valuePerAcre!.ref, f.totalAppraisedValue!.ref, f.totalManagedAcres!.ref],
    });
  }

  // TIMO-04: NAV Bridge
  if (nav !== undefined && gav !== undefined && debt !== undefined) {
    const expNav = gav + (cashWc ?? 0) - debt;
    const diff = Math.abs(nav - expNav);
    checks.push({
      id: "TIMO-04",
      kind: "TIMO_LAND_VALUATION",
      category: "Land-Bank & Appraisal Valuation (IAS 41)",
      title: "Fund / REIT NAV Bridge (NAV = Total Appraised Value + Cash/WC − Total Debt)",
      status: diff <= matDollars ? "PASS" : "FAIL",
      expectedValue: expNav,
      actualValue: nav,
      unit: "MONEY",
      detail:
        diff <= matDollars
          ? `Net Asset Value (${fmtMoney(nav, currency)}) ties to GAV (${fmtMoney(gav, currency)}) + Cash/WC (${fmtMoney(cashWc ?? 0, currency)}) − Debt (${fmtMoney(debt, currency)}).`
          : `Net Asset Value (${fmtMoney(nav, currency)}) breaks vs implied NAV (${fmtMoney(expNav, currency)}, Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.netAssetValue!.ref, f.totalAppraisedValue!.ref, f.cashAndWorkingCapital?.ref, f.totalFundDebt!.ref].filter(Boolean) as NaturalCapitalTimoCellRef[],
    });
  }

  // TIMO-05: LTV Arithmetic & Leverage Ceiling
  const calcLtv = debt !== undefined && gav !== undefined && gav > 0 ? (debt / gav) * 100 : undefined;
  if (repLtv !== undefined && calcLtv !== undefined) {
    const diff = Math.abs(repLtv - calcLtv);
    checks.push({
      id: "TIMO-05A",
      kind: "TIMO_LAND_VALUATION",
      category: "Land-Bank & Appraisal Valuation (IAS 41)",
      title: "LTV % Arithmetic Proof (LTV % = Total Fund Debt / Total Appraised Value)",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: calcLtv,
      actualValue: repLtv,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reported LTV (${fmtPct(repLtv)}) ties to ${fmtMoney(debt, currency)} / ${fmtMoney(gav, currency)} = ${fmtPct(calcLtv)}.`
          : `Reported LTV (${fmtPct(repLtv)}) breaks vs ${fmtMoney(debt, currency)} / ${fmtMoney(gav, currency)} = ${fmtPct(calcLtv)}.`,
      refs: [f.ltvPct!.ref, f.totalFundDebt!.ref, f.totalAppraisedValue!.ref],
    });
  }
  // RT166-01: Use conservative worst-of(reported, computed) LTV so hardcoded lies can NEVER bypass TIMO-05 or score <= 40!
  const effLtv = repLtv !== undefined && calcLtv !== undefined ? Math.max(repLtv, calcLtv) : (repLtv ?? calcLtv);
  if (effLtv !== undefined) {
    const ltvSt = effLtv < 0 || effLtv > 75 ? "FAIL" : effLtv > maxLtvPct ? "WARN" : "PASS";
    checks.push({
      id: "TIMO-05",
      kind: "TIMO_LAND_VALUATION",
      category: "Land-Bank & Appraisal Valuation (IAS 41)",
      title: `Institutional Real-Assets Leverage Ceiling (LTV <= ${maxLtvPct.toFixed(1)}% / Hard Breach > 75%)`,
      status: ltvSt,
      expectedValue: maxLtvPct,
      actualValue: effLtv,
      unit: "PCT",
      detail:
        ltvSt === "PASS"
          ? `Portfolio LTV (${fmtPct(effLtv)}) is within conservative TIMO/REIT ceiling (${fmtPct(maxLtvPct)}).`
          : ltvSt === "FAIL"
            ? `EXCESSIVE LEVERAGE BREACH: LTV (${fmtPct(effLtv)}) exceeds 75.00% hard distress ceiling.`
            : `Elevated leverage: LTV (${fmtPct(effLtv)}) exceeds configured ceiling (${fmtPct(maxLtvPct)}).`,
      refs: [f.ltvPct?.ref, f.totalFundDebt?.ref, f.totalAppraisedValue?.ref].filter(Boolean) as NaturalCapitalTimoCellRef[],
    });
  }

  // TIMO-06: Biological Inventory Roll-Forward
  if (begVol !== undefined && bioGrowth !== undefined && harvVol !== undefined && endVol !== undefined) {
    const expEnd = begVol + bioGrowth - harvVol - (casLoss ?? 0);
    const diff = Math.abs(endVol - expEnd);
    const volTol = Math.max(50, begVol * 0.001);
    checks.push({
      id: "TIMO-06",
      kind: "TIMO_BIOLOGICAL_GROWTH",
      category: "Biological Inventory & Harvest Sustainability",
      title: "Standing Timber Roll-Forward (Ending = Beginning + Biological Growth − Harvest − Casualty)",
      status: diff <= volTol ? "PASS" : "FAIL",
      expectedValue: expEnd,
      actualValue: endVol,
      unit: "TONS",
      detail:
        diff <= volTol
          ? `Ending Standing Volume (${fmtQty(endVol, "tons")}) ties to Beginning (${fmtQty(begVol, "tons")}) + Growth (${fmtQty(bioGrowth, "tons")}) − Harvest (${fmtQty(harvVol, "tons")})${casLoss ? ` − Casualty (${fmtQty(casLoss, "tons")})` : ""}.`
          : `Ending Standing Volume (${fmtQty(endVol, "tons")}) breaks vs roll-forward (${fmtQty(expEnd, "tons")}, Δ ${fmtQty(diff, "tons")}).`,
      refs: [f.endingVolumeTons!.ref, f.beginningVolumeTons!.ref, f.biologicalGrowthTons!.ref, f.harvestedVolumeTons!.ref, f.casualtyLossTons?.ref].filter(Boolean) as NaturalCapitalTimoCellRef[],
    });
  }

  // TIMO-07 & TIMO-07A: Sustainable Harvest-to-Growth Arithmetic Proof + Over-Liquidation Ceiling (RT166-01!)
  const calcHarvRatio =
    harvVol !== undefined && bioGrowth !== undefined
      ? bioGrowth > 0
        ? (harvVol / bioGrowth) * 100
        : harvVol > 0
          ? Number.POSITIVE_INFINITY
          : 0
      : undefined;
  if (repHarvRatio !== undefined && calcHarvRatio !== undefined) {
    const arithOk = Number.isFinite(calcHarvRatio) && Math.abs(repHarvRatio - calcHarvRatio) <= pctTol;
    checks.push({
      id: "TIMO-07A",
      kind: "TIMO_BIOLOGICAL_GROWTH",
      category: "Biological Inventory & Harvest Sustainability",
      title: "Harvest-to-Growth % Arithmetic Proof (Harvested Volume / Annual Biological Growth)",
      status: arithOk ? "PASS" : "FAIL",
      expectedValue: Number.isFinite(calcHarvRatio) ? calcHarvRatio : undefined,
      actualValue: repHarvRatio,
      unit: "PCT",
      detail: arithOk
        ? `Reported Harvest-to-Growth (${fmtPct(repHarvRatio)}) ties to ${fmtQty(harvVol, "tons")} / ${fmtQty(bioGrowth, "tons")} = ${fmtPct(calcHarvRatio)}.`
        : `FRAUD / ARITHMETIC BREAK: Reported Harvest-to-Growth (${fmtPct(repHarvRatio)}) breaks vs actual ${fmtQty(harvVol, "tons")} / ${fmtQty(bioGrowth, "tons")} (${Number.isFinite(calcHarvRatio) ? fmtPct(calcHarvRatio) : "∞% — zero/negative biological growth!"}).`,
      refs: [f.harvestToGrowthPct!.ref, f.harvestedVolumeTons!.ref, f.biologicalGrowthTons!.ref],
    });
  }
  const effHarvRatio =
    repHarvRatio !== undefined && calcHarvRatio !== undefined
      ? Math.max(repHarvRatio, calcHarvRatio)
      : (repHarvRatio ?? calcHarvRatio);
  if (effHarvRatio !== undefined) {
    const hSt = !Number.isFinite(effHarvRatio) || effHarvRatio < 0 || effHarvRatio > 135 ? "FAIL" : effHarvRatio > maxHarvestToGrowthPct ? "WARN" : "PASS";
    checks.push({
      id: "TIMO-07",
      kind: "TIMO_BIOLOGICAL_GROWTH",
      category: "Biological Inventory & Harvest Sustainability",
      title: `Sustainable Harvest Yield Ratio (Harvest / Biological Growth <= ${maxHarvestToGrowthPct.toFixed(1)}%)`,
      status: hSt,
      expectedValue: maxHarvestToGrowthPct,
      actualValue: Number.isFinite(effHarvRatio) ? effHarvRatio : undefined,
      unit: "PCT",
      detail:
        hSt === "PASS"
          ? `Harvest-to-Growth Ratio (${fmtPct(effHarvRatio)}) maintains biological capital sustainably (<= ${fmtPct(maxHarvestToGrowthPct)}).`
          : hSt === "FAIL"
            ? `OVER-LIQUIDATION BREACH: Harvest-to-Growth (${Number.isFinite(effHarvRatio) ? fmtPct(effHarvRatio) : "∞% (zero/negative growth)"}) exceeds 135.00% — rapid depletion of standing timber inventory.`
            : `Above-growth harvest: Harvest-to-Growth (${fmtPct(effHarvRatio)}) exceeds ${fmtPct(maxHarvestToGrowthPct)} sustained-yield target.`,
      refs: [f.harvestToGrowthPct?.ref, f.harvestedVolumeTons?.ref, f.biologicalGrowthTons?.ref].filter(Boolean) as NaturalCapitalTimoCellRef[],
    });
  }

  // TIMO-08: Harvest Revenue = Harvested Volume * Stumpage Price
  if (harvRev !== undefined && harvVol !== undefined && stumpage !== undefined) {
    const expRev = harvVol * stumpage;
    const diff = Math.abs(harvRev - expRev);
    checks.push({
      id: "TIMO-08",
      kind: "TIMO_BIOLOGICAL_GROWTH",
      category: "Biological Inventory & Harvest Sustainability",
      title: "Timber Harvest Revenue = Harvested Volume × Realized Stumpage Price",
      status: diff <= matDollars ? "PASS" : "FAIL",
      expectedValue: expRev,
      actualValue: harvRev,
      unit: "MONEY",
      detail:
        diff <= matDollars
          ? `Harvest Revenue (${fmtMoney(harvRev, currency)}) ties to ${fmtQty(harvVol, "tons")} × ${fmtUnitMoney(stumpage, currency, 2, "/ton")} = ${fmtMoney(expRev, currency)}.`
          : `Harvest Revenue (${fmtMoney(harvRev, currency)}) breaks vs ${fmtQty(harvVol, "tons")} × ${fmtUnitMoney(stumpage, currency, 2, "/ton")} = ${fmtMoney(expRev, currency)}.`,
      refs: [f.harvestRevenue!.ref, f.harvestedVolumeTons!.ref, f.stumpagePricePerTon!.ref],
    });
  }

  // TIMO-09: Biological Growth Rate Proof
  const calcBioPct = bioGrowth !== undefined && begVol !== undefined && begVol > 0 ? (bioGrowth / begVol) * 100 : undefined;
  const effBioPct = repBioPct ?? calcBioPct;
  if (repBioPct !== undefined && calcBioPct !== undefined) {
    const diff = Math.abs(repBioPct - calcBioPct);
    checks.push({
      id: "TIMO-09",
      kind: "TIMO_BIOLOGICAL_GROWTH",
      category: "Biological Inventory & Harvest Sustainability",
      title: "Biological Growth Rate % = Annual Biological Growth / Beginning Standing Volume",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: calcBioPct,
      actualValue: repBioPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Biological Growth Rate (${fmtPct(repBioPct)}) ties to ${fmtQty(bioGrowth, "tons")} / ${fmtQty(begVol, "tons")} = ${fmtPct(calcBioPct)}.`
          : `Biological Growth Rate (${fmtPct(repBioPct)}) breaks vs implied ${fmtPct(calcBioPct)}.`,
      refs: [f.biologicalGrowthPct!.ref, f.biologicalGrowthTons!.ref, f.beginningVolumeTons!.ref],
    });
  }

  // TIMO-10: Total Natural-Capital Revenue Bridge
  if (totRev !== undefined && harvRev !== undefined && (carbRev !== undefined || hbuRev !== undefined)) {
    const expTotRev = harvRev + (carbRev ?? 0) + (hbuRev ?? 0);
    const diff = Math.abs(totRev - expTotRev);
    checks.push({
      id: "TIMO-10",
      kind: "TIMO_NOI_RETURNS",
      category: "Cash Yield, NOI & NCREIF Return Decomposition",
      title: "Total Natural-Capital Revenue = Harvest + Carbon/Easement + HBU Land Sales",
      status: diff <= matDollars ? "PASS" : "FAIL",
      expectedValue: expTotRev,
      actualValue: totRev,
      unit: "MONEY",
      detail:
        diff <= matDollars
          ? `Total Revenue (${fmtMoney(totRev, currency)}) ties to Harvest (${fmtMoney(harvRev, currency)}) + Carbon/Easement (${fmtMoney(carbRev ?? 0, currency)}) + HBU Sales (${fmtMoney(hbuRev ?? 0, currency)}).`
          : `Total Revenue (${fmtMoney(totRev, currency)}) breaks vs revenue components (${fmtMoney(expTotRev, currency)}, Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.totalRevenue!.ref, f.harvestRevenue!.ref, f.carbonEasementRevenue?.ref, f.hbuSalesRevenue?.ref].filter(Boolean) as NaturalCapitalTimoCellRef[],
    });
  }

  // TIMO-11: NOI Proof (NOI = Total Revenue - Forestry/Property OpEx)
  if (noi !== undefined && totRev !== undefined && opex !== undefined) {
    const expNoi = totRev - Math.abs(opex);
    const diff = Math.abs(noi - expNoi);
    checks.push({
      id: "TIMO-11",
      kind: "TIMO_NOI_RETURNS",
      category: "Cash Yield, NOI & NCREIF Return Decomposition",
      title: "Net Operating Income (NOI) = Total Revenue − Silviculture / Forestry OpEx",
      status: diff <= matDollars ? "PASS" : "FAIL",
      expectedValue: expNoi,
      actualValue: noi,
      unit: "MONEY",
      detail:
        diff <= matDollars
          ? `NOI (${fmtMoney(noi, currency)}) ties to Total Revenue (${fmtMoney(totRev, currency)}) − OpEx (${fmtMoney(Math.abs(opex), currency)}).`
          : `NOI (${fmtMoney(noi, currency)}) breaks vs Revenue − OpEx (${fmtMoney(expNoi, currency)}, Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.noi!.ref, f.totalRevenue!.ref, f.forestryOpex!.ref],
    });
  }

  // TIMO-12: Cash Yield / Cap Rate Proof
  const calcCashYield = noi !== undefined && gav !== undefined && gav > 0 ? (noi / gav) * 100 : undefined;
  const effCashYield = repCashYield ?? calcCashYield;
  if (repCashYield !== undefined && calcCashYield !== undefined) {
    const diff = Math.abs(repCashYield - calcCashYield);
    checks.push({
      id: "TIMO-12",
      kind: "TIMO_NOI_RETURNS",
      category: "Cash Yield, NOI & NCREIF Return Decomposition",
      title: "Cash Yield / Implied Cap Rate % = NOI / Total Appraised Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: calcCashYield,
      actualValue: repCashYield,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Cash Yield (${fmtPct(repCashYield)}) ties to NOI (${fmtMoney(noi, currency)}) / GAV (${fmtMoney(gav, currency)}) = ${fmtPct(calcCashYield)}.`
          : `Cash Yield (${fmtPct(repCashYield)}) breaks vs NOI / GAV (${fmtPct(calcCashYield)}).`,
      refs: [f.cashYieldPct!.ref, f.noi!.ref, f.totalAppraisedValue!.ref],
    });
  }

  // TIMO-13: NCREIF Total Return = Income Return + Appreciation Return
  if (totRet !== undefined && incRet !== undefined && appRet !== undefined) {
    const expRet = incRet + appRet;
    const diff = Math.abs(totRet - expRet);
    checks.push({
      id: "TIMO-13",
      kind: "TIMO_NOI_RETURNS",
      category: "Cash Yield, NOI & NCREIF Return Decomposition",
      title: "NCREIF Total Return % = Income Return % + Appreciation Return %",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: expRet,
      actualValue: totRet,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Total Return (${fmtPct(totRet)}) ties to Income Return (${fmtPct(incRet)}) + Appreciation Return (${fmtPct(appRet)}) = ${fmtPct(expRet)}.`
          : `Total Return (${fmtPct(totRet)}) breaks vs Income + Appreciation (${fmtPct(expRet)}).`,
      refs: [f.totalReturnPct!.ref, f.incomeReturnPct!.ref, f.appreciationReturnPct!.ref],
    });
  }

  // TIMO-14: Debt Service Coverage Ratio (RT166-01: conservative min(reported, computed) so hardcoded lies never mask DSCR default!)
  const calcDscr = noi !== undefined && debtSvc !== undefined && debtSvc > 0 ? noi / debtSvc : undefined;
  const effDscr = repDscr !== undefined && calcDscr !== undefined ? Math.min(repDscr, calcDscr) : (repDscr ?? calcDscr);
  if (repDscr !== undefined && calcDscr !== undefined) {
    const diff = Math.abs(repDscr - calcDscr);
    checks.push({
      id: "TIMO-14A",
      kind: "TIMO_NOI_RETURNS",
      category: "Cash Yield, NOI & NCREIF Return Decomposition",
      title: "DSCR Arithmetic Proof (DSCR = NOI / Annual Debt Service)",
      status: diff <= 0.05 ? "PASS" : "FAIL",
      expectedValue: calcDscr,
      actualValue: repDscr,
      unit: "MULT",
      detail:
        diff <= 0.05
          ? `Reported DSCR (${fmtMult(repDscr)}) ties to NOI (${fmtMoney(noi, currency)}) / Debt Service (${fmtMoney(debtSvc, currency)}) = ${fmtMult(calcDscr)}.`
          : `Reported DSCR (${fmtMult(repDscr)}) breaks vs implied ${fmtMult(calcDscr)}.`,
      refs: [f.dscr!.ref, f.noi!.ref, f.annualDebtService!.ref],
    });
  }
  if (effDscr !== undefined) {
    const dSt = effDscr < 1.0 ? "FAIL" : effDscr < minDscr ? "WARN" : "PASS";
    checks.push({
      id: "TIMO-14",
      kind: "TIMO_NOI_RETURNS",
      category: "Cash Yield, NOI & NCREIF Return Decomposition",
      title: `Debt Service Coverage Floor (DSCR >= ${minDscr.toFixed(2)}x / Default Breach < 1.00x)`,
      status: dSt,
      expectedValue: minDscr,
      actualValue: effDscr,
      unit: "MULT",
      detail:
        dSt === "PASS"
          ? `DSCR (${fmtMult(effDscr)}) exceeds institutional real-assets coverage covenant (${fmtMult(minDscr)}).`
          : dSt === "FAIL"
            ? `COVERAGE DEFAULT: DSCR (${fmtMult(effDscr)}) is below 1.00x — NOI cannot cover debt service.`
            : `Tight coverage: DSCR (${fmtMult(effDscr)}) is below target (${fmtMult(minDscr)}).`,
      refs: [f.dscr?.ref, f.noi?.ref, f.annualDebtService?.ref].filter(Boolean) as NaturalCapitalTimoCellRef[],
    });
  }

  // TIMO-15: FSC / SFI Certified Forest Share Floor
  if (certPct !== undefined) {
    const cSt = certPct < 0 || certPct > 100 ? "FAIL" : certPct < minCertifiedPct ? "WARN" : "PASS";
    checks.push({
      id: "TIMO-15",
      kind: "TIMO_ESG_CARBON",
      category: "Natural-Capital ESG & Carbon Integrity",
      title: `FSC / SFI Sustainable Forest Certification Floor (>= ${minCertifiedPct.toFixed(1)}%)`,
      status: cSt,
      expectedValue: minCertifiedPct,
      actualValue: certPct,
      unit: "PCT",
      detail:
        cSt === "PASS"
          ? `Certified Acreage (${fmtPct(certPct)}) meets institutional FSC/SFI ESG mandate (${fmtPct(minCertifiedPct)}).`
          : cSt === "FAIL"
            ? `Invalid Certified Acreage (${fmtPct(certPct)}): must be within [0%, 100%].`
            : `Below-mandate ESG certification: ${fmtPct(certPct)} < ${fmtPct(minCertifiedPct)}.`,
      refs: [f.certifiedAcreagePct!.ref],
    });
  }

  // TIMO-16: Net Carbon Sequestration Intensity Plausibility
  const carbonIntensityPerAcre =
    carbSeq !== undefined && totAcres !== undefined && totAcres > 0 ? carbSeq / totAcres : undefined;
  if (carbonIntensityPerAcre !== undefined) {
    const ok = carbonIntensityPerAcre >= 0 && carbonIntensityPerAcre <= 25;
    checks.push({
      id: "TIMO-16",
      kind: "TIMO_ESG_CARBON",
      category: "Natural-Capital ESG & Carbon Integrity",
      title: "Annual Net Carbon Sequestration Intensity Plausibility (0–25 tCO2e / Acre)",
      status: ok ? "PASS" : "FAIL",
      expectedValue: 25,
      actualValue: carbonIntensityPerAcre,
      unit: "TCO2E_ACRE",
      detail: ok
        ? `Net Carbon Sequestration Intensity (${carbonIntensityPerAcre.toFixed(2)} tCO2e/ac) is within verified biological sequestration bounds.`
        : `IMPLAUSIBLE CARBON CLAIM: ${carbonIntensityPerAcre.toFixed(2)} tCO2e/ac violates biological forest sequestration bounds [0, 25].`,
      refs: [f.annualNetCarbonSequestrationTco2!.ref, f.totalManagedAcres!.ref],
    });
  }

  // TIMO-17..20: Multi-Region Tract Schedule
  let scheduleTotalAcres: number | undefined;
  let scheduleTotalValue: number | undefined;
  let scheduleTotalNoi: number | undefined;
  let maxRegionSharePct: number | undefined;

  if (tracts.length > 0) {
    scheduleTotalAcres = tracts.reduce((s, t) => s + (t.acres ?? 0), 0);
    scheduleTotalValue = tracts.reduce((s, t) => s + (t.appraisedValue ?? 0), 0);
    const noiTracts = tracts.filter((t) => t.noi !== undefined);
    if (noiTracts.length === tracts.length) {
      scheduleTotalNoi = noiTracts.reduce((s, t) => s + (t.noi ?? 0), 0);
    }

    if (totAcres !== undefined) {
      const diff = Math.abs(scheduleTotalAcres - totAcres);
      const tolAc = Math.max(10, totAcres * 0.001);
      checks.push({
        id: "TIMO-17",
        kind: "TIMO_TRACT_SCHEDULE",
        category: "Multi-Region Tract & Appraisal Schedule",
        title: "Tract Schedule Acreage Sum Reconciles to Total Managed Acres",
        status: diff <= tolAc ? "PASS" : "FAIL",
        expectedValue: totAcres,
        actualValue: scheduleTotalAcres,
        unit: "ACRES",
        detail:
          diff <= tolAc
            ? `Sum of ${tracts.length} tracts (${fmtQty(scheduleTotalAcres, "ac")}) ties to Total Managed Acres (${fmtQty(totAcres, "ac")}).`
            : `Sum of ${tracts.length} tracts (${fmtQty(scheduleTotalAcres, "ac")}) breaks vs Total Managed Acres (${fmtQty(totAcres, "ac")}).`,
        refs: [f.totalManagedAcres!.ref, ...tracts.map((t) => t.acresRef ?? t.ref!).filter(Boolean)],
      });
    }

    if (gav !== undefined) {
      const diff = Math.abs(scheduleTotalValue - gav);
      checks.push({
        id: "TIMO-18",
        kind: "TIMO_TRACT_SCHEDULE",
        category: "Multi-Region Tract & Appraisal Schedule",
        title: "Tract Schedule Appraisal Sum Reconciles to Total Appraised Value (GAV)",
        status: diff <= matDollars ? "PASS" : "FAIL",
        expectedValue: gav,
        actualValue: scheduleTotalValue,
        unit: "MONEY",
        detail:
          diff <= matDollars
            ? `Sum of ${tracts.length} tract appraisals (${fmtMoney(scheduleTotalValue, currency)}) ties to Total Appraised Value (${fmtMoney(gav, currency)}).`
            : `Sum of ${tracts.length} tract appraisals (${fmtMoney(scheduleTotalValue, currency)}) breaks vs Total Appraised Value (${fmtMoney(gav, currency)}).`,
        refs: [f.totalAppraisedValue!.ref, ...tracts.map((t) => t.ref!).filter(Boolean)],
      });
    }

    if (noi !== undefined && scheduleTotalNoi !== undefined) {
      const diff = Math.abs(scheduleTotalNoi - noi);
      checks.push({
        id: "TIMO-19",
        kind: "TIMO_TRACT_SCHEDULE",
        category: "Multi-Region Tract & Appraisal Schedule",
        title: "Tract Schedule NOI Sum Reconciles to Total Portfolio NOI",
        status: diff <= matDollars ? "PASS" : "FAIL",
        expectedValue: noi,
        actualValue: scheduleTotalNoi,
        unit: "MONEY",
        detail:
          diff <= matDollars
            ? `Sum of tract NOI (${fmtMoney(scheduleTotalNoi, currency)}) ties to Portfolio NOI (${fmtMoney(noi, currency)}).`
            : `Sum of tract NOI (${fmtMoney(scheduleTotalNoi, currency)}) breaks vs Portfolio NOI (${fmtMoney(noi, currency)}).`,
        refs: [f.noi!.ref, ...noiTracts.map((t) => t.noiRef ?? t.ref!).filter(Boolean)],
      });
    }

    if (scheduleTotalValue > 0 && tracts.some((t) => t.region)) {
      // RT166-11: Case-insensitive normalized region grouping (preserving first-seen display label)!
      const byRegion = new Map<string, { display: string; val: number }>();
      for (const t of tracts) {
        const disp = (t.region || "Unclassified").trim();
        const key = disp.toLowerCase();
        const cur = byRegion.get(key);
        if (cur) cur.val += Math.max(0, t.appraisedValue ?? 0);
        else byRegion.set(key, { display: disp, val: Math.max(0, t.appraisedValue ?? 0) });
      }
      let topRegion = "";
      let topVal = 0;
      for (const entry of byRegion.values()) {
        if (entry.val > topVal) {
          topVal = entry.val;
          topRegion = entry.display;
        }
      }
      maxRegionSharePct = (topVal / scheduleTotalValue) * 100;
      const rSt = maxRegionSharePct > maxRegionPct ? "WARN" : "PASS";
      checks.push({
        id: "TIMO-20",
        kind: "TIMO_TRACT_SCHEDULE",
        category: "Multi-Region Tract & Appraisal Schedule",
        title: `Geographic Concentration Ceiling (Largest Region <= ${maxRegionPct.toFixed(1)}%)`,
        status: rSt,
        expectedValue: maxRegionPct,
        actualValue: maxRegionSharePct,
        unit: "PCT",
        detail:
          rSt === "PASS"
            ? `Largest regional concentration (${topRegion}: ${fmtPct(maxRegionSharePct)}) is within diversification ceiling (${fmtPct(maxRegionPct)}).`
            : `HIGH GEOGRAPHIC CONCENTRATION: ${topRegion} represents ${fmtPct(maxRegionSharePct)} of GAV (ceiling ${fmtPct(maxRegionPct)}).`,
        refs: tracts.map((t) => t.ref!).filter(Boolean),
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
      metrics: { totalManagedAcres: totAcres, totalAppraisedValue: gav, tractCount: tracts.length, timoScore: 0, timoGrade: "N/A" },
      tracts,
      checks: [],
      warnings: [...warnings, "Insufficient paired TIMO / Natural-Capital metrics to run deterministic proofs."],
    };
  }

  let score = Math.round(((passCount + 0.5 * warningCount) / totalChecks) * 100);
  const hasCriticalBreach = checks.some(
    (c) => (c.id === "TIMO-05" || c.id === "TIMO-07" || c.id === "TIMO-14" || c.id === "TIMO-ERR") && c.status === "FAIL",
  );
  if (hasCriticalBreach) score = Math.min(score, 40);
  if (failCount > 0 && score === 100) score = 95;
  score = Math.max(0, Math.min(100, score));

  const grade: NaturalCapitalTimoMetrics["timoGrade"] =
    score >= 95 ? "A+" : score >= 90 ? "A" : score >= 80 ? "B" : score >= 70 ? "C" : score >= 60 ? "D" : "F";
  const overallStatus: NaturalCapitalTimoReport["overallStatus"] =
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
      totalManagedAcres: totAcres,
      productiveAcres: prodAcres,
      conservationAcres: consAcres,
      hbuAcres,
      totalAppraisedValue: gav,
      standingTimberValue: timberVal,
      bareLandValue: bareLandVal,
      hbuLandValue: hbuVal,
      valuePerAcre: valPerAcre ?? calcValPerAcre,
      cashAndWorkingCapital: cashWc,
      totalFundDebt: debt,
      netAssetValue: nav,
      ltvPct: effLtv,
      beginningVolumeTons: begVol,
      biologicalGrowthTons: bioGrowth,
      harvestedVolumeTons: harvVol,
      casualtyLossTons: casLoss,
      endingVolumeTons: endVol,
      harvestToGrowthPct: effHarvRatio,
      biologicalGrowthPct: effBioPct,
      stumpagePricePerTon: stumpage,
      harvestRevenue: harvRev,
      carbonEasementRevenue: carbRev,
      hbuSalesRevenue: hbuRev,
      totalRevenue: totRev,
      forestryOpex: opex,
      noi,
      cashYieldPct: effCashYield,
      incomeReturnPct: incRet,
      appreciationReturnPct: appRet,
      totalReturnPct: totRet,
      annualDebtService: debtSvc,
      dscr: effDscr,
      certifiedAcreagePct: certPct,
      annualNetCarbonSequestrationTco2: carbSeq,
      carbonIntensityPerAcre,
      tractCount: tracts.length,
      scheduleTotalAcres,
      scheduleTotalValue,
      scheduleTotalNoi,
      maxRegionSharePct,
      timoScore: score,
      timoGrade: grade,
    },
    tracts,
    checks,
    warnings,
  };
}

export function renderNaturalCapitalTimoMarkdown(
  report: NaturalCapitalTimoReport,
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
    `# Crossfoot Institutional Timberland, Farmland & Natural-Capital TIMO / REIT Audit (v${report.version})`,
    "",
    `- **Natural-Capital Fund / REIT:** ${clientLine}`,
    `- **Period:** ${periodLine} | **Currency:** ${escapeMd(ccy)}`,
    ...(prepLine ? [prepLine] : []),
    `- **Integrity Score:** **${m.timoScore}/100 (${m.timoGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive Natural-Capital & Biological Asset Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Total Managed Acres | ${fmtQty(m.totalManagedAcres, "ac")} | Total Appraised Value (GAV) | ${fmtMoney(m.totalAppraisedValue, ccy)} |`,
    `| Standing Timber / Bare Land | ${fmtMoney(m.standingTimberValue, ccy)} / ${fmtMoney(m.bareLandValue, ccy)} | Value / Acre | ${fmtUnitMoney(m.valuePerAcre, ccy, 0, "/ac")} |`,
    `| Net Asset Value (NAV) | ${fmtMoney(m.netAssetValue, ccy)} | Total Fund Debt / LTV | ${fmtMoney(m.totalFundDebt, ccy)} (${fmtPct(m.ltvPct)}) |`,
    `| Bio Growth / Harvest Volume | ${fmtQty(m.biologicalGrowthTons, "t")} / ${fmtQty(m.harvestedVolumeTons, "t")} | Harvest-to-Growth Ratio | ${fmtPct(m.harvestToGrowthPct)} |`,
    `| Total Revenue / NOI | ${fmtMoney(m.totalRevenue, ccy)} / ${fmtMoney(m.noi, ccy)} | Cash Yield / DSCR | ${fmtPct(m.cashYieldPct)} / ${fmtMult(m.dscr)} |`,
    `| NCREIF Total Return | ${fmtPct(m.totalReturnPct)} | FSC/SFI Certified / Carbon | ${fmtPct(m.certifiedAcreagePct)} / ${m.carbonIntensityPerAcre !== undefined ? `${m.carbonIntensityPerAcre.toFixed(2)} tCO2e/ac` : "—"} |`,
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

  if (report.tracts.length > 0) {
    lines.push("## Multi-Region Timberland / Farmland Tract Schedule");
    lines.push("| Tract | Region | Asset Type | Acres | Appraised Value | $/Acre | NOI |");
    lines.push("|---|---|---|---:|---:|---:|---:|");
    for (const t of report.tracts) {
      lines.push(
        `| ${escapeMd(t.tractName)} | ${escapeMd(t.region ?? "—")} | ${escapeMd(t.assetType ?? "—")} | ${fmtQty(t.acres, "ac")} | ${fmtMoney(t.appraisedValue, ccy)} | ${fmtUnitMoney(t.valuePerAcre, ccy, 0)} | ${fmtMoney(t.noi, ccy)} |`,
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

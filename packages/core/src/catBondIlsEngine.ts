import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface CatBondIlsAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Non-overridable statutory/Rule 144A SPV full collateralization floor: must be >= 100.0%. */
  minCollateralPct?: number;
  /** Minimum institutional Risk Multiple (Risk Spread / Expected Loss). Default 2.0x. */
  minRiskMultiple?: number;
  /** Maximum Expected Loss ceiling (%). Default 8.0%. */
  maxExpectedLossPct?: number;
  /** Maximum Trapped Collateral share (%). Default 15.0%. */
  maxTrappedPct?: number;
  /** Minimum Positive Net Excess Spread (Risk Spread - EL, %). Default 2.0%. */
  minNetExcessSpreadPct?: number;
  currency?: string;
}

export type CatBondIlsCheckKind =
  | "ILS_COLLATERAL_TRUST"
  | "ILS_RISK_MODEL"
  | "ILS_COUPON_SPREAD"
  | "ILS_TRAPPING_EROSION"
  | "ILS_TRANCHE_SCHEDULE"
  | "ILS_FORMULA_INTEGRITY";

export interface CatBondIlsCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface CatBondIlsCheck {
  id: string;
  kind: CatBondIlsCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULT" | "BPS" | "COUNT" | "YEAR";
  detail: string;
  refs: CatBondIlsCellRef[];
}

export interface CatBondIlsTranche {
  trancheName: string;
  trancheClass?: string;
  triggerType?: string;
  perilRegion?: string;
  principalNotional?: number;
  expectedLossPct?: number;
  riskSpreadPct?: number;
  riskMultiple?: number;
  maturityYear?: number;
  tableIdx?: number;
  ref?: CatBondIlsCellRef;
  elRef?: CatBondIlsCellRef;
  spreadRef?: CatBondIlsCellRef;
}

export interface CatBondIlsMetrics {
  principalNotional?: number;
  collateralTrustAssets?: number;
  treasuryMmfCollateral?: number;
  cashCollateral?: number;
  collateralCoveragePct?: number;
  attachmentPoint?: number;
  exhaustionPoint?: number;
  layerWidth?: number;
  attachmentProbabilityPct?: number;
  expectedLossPct?: number;
  exhaustionProbabilityPct?: number;
  pml100?: number;
  pml250?: number;
  collateralYieldPct?: number;
  riskSpreadPct?: number;
  riskSpreadBps?: number;
  totalCouponPct?: number;
  riskMultiple?: number;
  netExcessSpreadPct?: number;
  trappedCollateral?: number;
  trappedCollateralPct?: number;
  extensionSpreadBps?: number;
  aggregateErosionPct?: number;
  trancheCount: number;
  scheduleTotalNotional?: number;
  scheduleWeightedElPct?: number;
  scheduleWeightedSpreadPct?: number;
  ilsScore: number;
  ilsGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface CatBondIlsReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CatBondIlsMetrics;
  tranches: CatBondIlsTranche[];
  checks: CatBondIlsCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: CatBondIlsCellRef;
  rawText?: string;
  isPctFmt?: boolean;
  isBpsExplicit?: boolean;
}

const ILS_ANCHOR_PATTERNS: RegExp[] = [
  /\bcatastrophe\s+bond\b/i,
  /\bcat\s+bond\b/i,
  /\binsurance[\s-]+linked\s+securit/i,
  /\bils\s+(?:trust|spv|bond|note|fund|portfolio|collateral)/i,
  /\b144a\s+cat/i,
  /\battachment\s+point\b/i,
  /\bexhaustion\s+point\b/i,
  /\battachment\s+prob/i,
  /\bexhaustion\s+prob/i,
  /\bexpected\s+loss\b/i,
  /\brisk\s+multiple\b/i,
  /\btrapped\s+collateral\b/i,
  /\bcollateral\s+trust\b/i,
  /\breinsurance\s+sidecar\b/i,
  /\bper[\s-]+occurrence\b/i,
  /\bannual\s+aggregate\b/i,
  /\bpcs\s+index\b/i,
  /\bparametric\s+(?:trigger|cat|wind|quake)/i,
  /\bextension\s+spread\b/i,
  /\bprobable\s+maximum\s+loss\b/i,
  /\b1[\s-]+in[\s-]+(?:100|250)\s+pml\b/i,
  /\bspecial\s+purpose\s+insurer\b/i,
  /\bcollateralized\s+reinsurance\b/i,
];

const NON_ILS_EXCLUSION_PATTERNS: RegExp[] = [
  /\bstudent\s+loan\b|\bffelp\b|\bspecial\s+allowance\s+payment\b/i,
  /\bcredit\s+card\s+master\s+trust\b|\bmonthly\s+payment\s+rate\b|\bseller'?s?\s+interest\b/i,
  /\bwhole\s+business\s+securit|\bsystemwide\s+sales\b|\bfranchise\s+royalty\b/i,
  /\bauto\s+loan\s+abs\b|\bretail\s+installment\s+auto\b/i,
  /\brmbs\b|\bresidential\s+mortgage[\s-]+backed\b|\bloan[\s-]+to[\s-]+value\b/i,
  /\bsaas\s+arr\b|\bnet\s+dollar\s+retention\b|\bltv\s*\/\s*cac\b/i,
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

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccy === "EUR" ? "€" : ccy === "GBP" ? "£" : ccy === "JPY" ? "¥" : ccy === "CHF" ? "CHF " : "$";
  const neg = v < 0;
  const a = Math.abs(v);
  let body: string;
  if (a >= 1_000_000_000) body = `${(a / 1_000_000_000).toFixed(2)}B`;
  else if (a >= 1_000_000) body = `${(a / 1_000_000).toFixed(2)}M`;
  else if (a >= 1_000) body = `${(a / 1_000).toFixed(2)}K`;
  else body = a.toFixed(2);
  return `${neg ? "-" : ""}${sym}${body}`;
}

function fmtPct(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(2)}%`;
}

function fmtMult(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(2)}x`;
}

function fmtBps(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(0)} bps`;
}

function detectCurrency(text: string, fallback = "USD"): string {
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bUSD\b|\$/.test(text)) return "USD";
  return fallback;
}

function isWorkbook(src: XlsxWorkbookModel | PdfExtractionResult): src is XlsxWorkbookModel {
  return "sheets" in src && Array.isArray((src as XlsxWorkbookModel).sheets);
}

function getNumericCellVal(cell: XlsxCellModel | undefined): number | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  if (typeof v === "string") {
    const cleaned = v.trim();
    if (!cleaned || /^[-—–]+$|^(?:n\/a|na|tbd|none)$/i.test(cleaned)) return undefined;
    const p = parseFinancialNumber(cleaned);
    if (p) return Number(p.valueMicro) / 1_000_000;
    const mMult = cleaned.match(/^([+-]?\d+(?:\.\d+)?)\s*x$/i);
    if (mMult) {
      const num = Number(mMult[1]);
      if (Number.isFinite(num)) return num;
    }
  }
  return undefined;
}

function parseCellRawString(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  return v === null || v === undefined ? "" : String(v).trim();
}

/**
 * RT165-01: True ONLY when a numeric Excel cell carries an Excel percentage number format
 * (where 0.018 represents 1.80% and 2.60 represents 260%). NEVER true for string cells like "1.80%"
 * whose parsed value is already 1.80 percentage points!
 */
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

/** RT165-14: Scan each header cell individually so detectScaleBanner's 96-char prose guard never drops valid banners! */
function detectSheetScale(sheet: XlsxSheetModel): number {
  const maxR = Math.min(sheet.rowCount, 12);
  const maxC = Math.min(sheet.colCount, 10);
  const checkText = (txt: string): number | undefined => {
    const clean = txt.trim();
    if (!clean) return undefined;
    const detected = detectScaleBanner(clean);
    if (detected > 1n) return Number(detected);
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)?\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|\bin\s+(?:billions?|\$b|€b|£b|¥b)\b/i.test(clean)) return 1_000_000_000;
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)?\s*(?:in\s+)?(?:millions?|mm|m)\s*\)|\bin\s+(?:millions?|\$m|\$mm|€m|£m|¥m)\b/i.test(clean)) return 1_000_000;
    if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)?\s*(?:in\s+)?(?:thousands?|000s?|'000s?|k)\s*\)|\bin\s+(?:thousands?|'000s?|\$k|€k|£k|¥k)\b/i.test(clean)) return 1_000;
    return undefined;
  };
  const nameHit = checkText(sheet.name);
  if (nameHit !== undefined) return nameHit;
  for (let r = 1; r <= maxR; r++) {
    for (let c = 1; c <= maxC; c++) {
      const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (!s) continue;
      const hit = checkText(s);
      if (hit !== undefined) return hit;
    }
  }
  return 1;
}

/** RT165-09: Detect inline suffixes even inside accounting parens like `($0.5M)` or with trailing footnote superscripts `$0.5M¹`! */
function hasExplicitInlineMoneySuffix(rawVal: string): boolean {
  if (!rawVal) return false;
  const cleaned = rawVal.trim().replace(/[¹²³⁴⁵⁶⁷⁸⁹⁰*†‡]+$/g, "").trim();
  const unwrapped = cleaned.startsWith("(") && cleaned.endsWith(")") ? cleaned.slice(1, -1).trim() : cleaned;
  if (/(?:mm|[kmbt])$/i.test(unwrapped)) return true;
  const parsed = parseFinancialNumber(cleaned);
  return Boolean(parsed && parsed.scaleMultiplier > 1n);
}

function inlineMoneyScale(label: string, rawVal: string, sheetScale: number): number {
  if (hasExplicitInlineMoneySuffix(rawVal)) return 1;
  if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)?\s*(?:in\s+)?(?:billions?|bn|b)\s*\)/i.test(label)) return 1_000_000_000;
  if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)?\s*(?:in\s+)?(?:millions?|mm|m)\s*\)/i.test(label)) return 1_000_000;
  if (/\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)?\s*(?:in\s+)?(?:thousands?|000s?|'000s?|k)\s*\)/i.test(label)) return 1_000;
  if (/\(\s*(?:exact|dollars?|full\s+dollars?|actuals?)\s*\)/i.test(label)) return 1;
  return sheetScale;
}

function scaleMoneyValue(rawNum: number, label: string, rawText: string, sheetScale: number): number {
  if (hasExplicitInlineMoneySuffix(rawText)) return rawNum;
  const effScale = inlineMoneyScale(label, rawText, sheetScale);
  // Protect literal full-dollar cells (>= 1e6) from double-scaling when banner says ($ in Millions)
  if (effScale >= 1_000_000 && Math.abs(rawNum) >= 1_000_000) return rawNum;
  return rawNum * effScale;
}

type FieldKey =
  | "principalNotional"
  | "collateralTrustAssets"
  | "treasuryMmfCollateral"
  | "cashCollateral"
  | "collateralCoveragePct"
  | "attachmentPoint"
  | "exhaustionPoint"
  | "layerWidth"
  | "attachmentProbabilityPct"
  | "expectedLossPct"
  | "exhaustionProbabilityPct"
  | "pml100"
  | "pml250"
  | "collateralYieldPct"
  | "riskSpreadPct"
  | "totalCouponPct"
  | "riskMultiple"
  | "netExcessSpreadPct"
  | "trappedCollateral"
  | "trappedCollateralPct"
  | "extensionSpreadBps"
  | "aggregateErosionPct";

const PCT_KEYS = new Set<FieldKey>([
  "collateralCoveragePct",
  "attachmentProbabilityPct",
  "expectedLossPct",
  "exhaustionProbabilityPct",
  "collateralYieldPct",
  "riskSpreadPct",
  "totalCouponPct",
  "netExcessSpreadPct",
  "trappedCollateralPct",
  "aggregateErosionPct",
]);

const MONEY_KEYS = new Set<FieldKey>([
  "principalNotional",
  "collateralTrustAssets",
  "treasuryMmfCollateral",
  "cashCollateral",
  "attachmentPoint",
  "exhaustionPoint",
  "layerWidth",
  "pml100",
  "pml250",
  "trappedCollateral",
]);

function matchIlsField(label: string): { key: FieldKey; isBpsHint?: boolean } | null {
  const l = label.toLowerCase().replace(/\s+/g, " ").trim();
  if (!l || l.length > 140) return null;
  // RT165-11: Skip target/floor/covenant/trigger header rows while whitelisting Probable Maximum Loss & Reinsurance Layer Limit!
  if (
    /\b(?:minimum|min|maximum|max|target|covenant|floor|ceiling|hurdle|limit|required\s+minimum)\b/i.test(l) &&
    !/\b(?:probable\s+maximum\s+loss|reinsurance\s+layer\s+limit)\b/i.test(l)
  ) {
    return null;
  }

  const hasMoneyHint =
    /\b(?:amount|dollars?|payment|payments|expense|cost|reserve|balance|shortfall|deficit|haircut|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:(?:us|ca|au|nz|hk|s)?[$€£¥]|usd|eur|gbp|chf|cad|aud|jpy)?\s*(?:mm?|bn?|k|000s?|millions?|thousands?|billions?)\s*\)|\(\s*(?:[$€£¥]|usd|eur|gbp|chf|jpy)\s*\)/i.test(l);

  // Coverage / Collateral Trust (RT165-11: never hijack Treasury Collateral %, Collateral Haircut %, or Collateral Concentration %)
  if (
    (/\b(?:collateral\s+(?:trust\s+)?coverage|spv\s+collateralization|collateral\s+ratio)\b/i.test(l) &&
      !/\b(?:treasury|haircut|concentration|cash|allocation|trapped|yield)\b/i.test(l) &&
      !hasMoneyHint)
  ) {
    return { key: "collateralCoveragePct" };
  }
  if (/\btrapped\s+collateral\b/i.test(l)) {
    if ((/%|\b(?:pct|percent|ratio|share)\b/i.test(l)) && !hasMoneyHint) return { key: "trappedCollateralPct" };
    return { key: "trappedCollateral" };
  }
  if (/\b(?:treasury\s+mmf|u\.?s\.?\s*treasury|ibrd\s+notes?|ebrd\s+notes?|money\s+market\s+fund|permitted\s+investments?|collateral\s+securities)\b/i.test(l) && !/%|\b(?:pct|percent|ratio|share)\b/i.test(l)) {
    return { key: "treasuryMmfCollateral" };
  }
  if (/\b(?:cash\s+(?:&|and)\s+accrued\s+collateral|cash\s+collateral|accrued\s+collateral\s+cash|trust\s+cash\s+account)\b/i.test(l) && !/%|\b(?:pct|percent|ratio|share)\b/i.test(l)) {
    return { key: "cashCollateral" };
  }
  if (/\b(?:total\s+)?(?:spv\s+)?collateral\s+trust\s+(?:assets|balance|value)\b|\btotal\s+collateral\s+(?:assets|balance)\b/i.test(l)) {
    return { key: "collateralTrustAssets" };
  }
  if (/\b(?:total\s+)?(?:cat(?:astrophe)?\s+bond\s+)?(?:principal\s+notional|notional\s+principal|principal\s+amount|aggregate\s+principal|total\s+notional|spv\s+notes?\s+outstanding|total\s+ils\s+notional)\b/i.test(l)) {
    return { key: "principalNotional" };
  }

  // Layer Attachment / Exhaustion / Width
  if (/\battachment\s+prob/i.test(l) && !hasMoneyHint) return { key: "attachmentProbabilityPct" };
  if (/\bexhaustion\s+prob/i.test(l) && !hasMoneyHint) return { key: "exhaustionProbabilityPct" };
  if (/\battachment\s+point\b|\binitial\s+attachment\b/i.test(l)) return { key: "attachmentPoint" };
  if (/\bexhaustion\s+point\b|\binitial\s+exhaustion\b/i.test(l)) return { key: "exhaustionPoint" };
  if (/\b(?:layer\s+width|layer\s+size|reinsurance\s+layer\s+limit|limit\s+exhaustion\s+span)\b/i.test(l)) return { key: "layerWidth" };

  // Expected Loss & PML (RT165-11: exclude monetary lines like "Expected Loss ($M)")
  if (/\b(?:expected\s+loss|annualized\s+expected\s+loss|modeled\s+expected\s+loss|el\s*\(%\))\b/i.test(l) && !hasMoneyHint) {
    return { key: "expectedLossPct" };
  }
  if (/\b1[\s-]+in[\s-]+100\b.*\bpml\b|\bpml\b.*\b1[\s-]+in[\s-]+100\b|\b100[\s-]+year\s+(?:pml|return\s+period\s+loss)\b/i.test(l)) {
    return { key: "pml100" };
  }
  if (/\b1[\s-]+in[\s-]+250\b.*\bpml\b|\bpml\b.*\b1[\s-]+in[\s-]+250\b|\b250[\s-]+year\s+(?:pml|return\s+period\s+loss)\b/i.test(l)) {
    return { key: "pml250" };
  }

  // Yield, Spread, Coupon, Risk Multiple, Extension, Erosion (RT165-11: exclude monetary lines like "Total Coupon Payment ($M)")
  if (/\bextension\s+spread\b/i.test(l) && !hasMoneyHint) {
    return { key: "extensionSpreadBps", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\b(?:net\s+excess\s+spread|excess\s+spread\s+over\s+el|spread\s+less\s+el|expected\s+net\s+spread)\b/i.test(l) && !hasMoneyHint) {
    return { key: "netExcessSpreadPct", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\b(?:risk\s+multiple|spread[\s-]+to[\s-]+el|spread\s*\/\s*el)\b/i.test(l) && !hasMoneyHint) {
    return { key: "riskMultiple" };
  }
  if (/\b(?:collateral\s+yield|mmf\s+yield|treasury\s+yield|t[\s-]+bill\s+yield|sofr\s+collateral\s+rate)\b/i.test(l) && !hasMoneyHint) {
    return { key: "collateralYieldPct" };
  }
  if (/\b(?:risk\s+spread|cat\s+bond\s+spread|insurance\s+risk\s+spread|weighted\s+avg\s+risk\s+spread|initial\s+risk\s+interest\s+spread)\b/i.test(l) && !hasMoneyHint) {
    return { key: "riskSpreadPct", isBpsHint: /\bbps\b/i.test(l) };
  }
  if (/\b(?:total\s+coupon|all[\s-]+in\s+coupon|total\s+note\s+coupon|coupon\s+rate)\b/i.test(l) && !hasMoneyHint) {
    return { key: "totalCouponPct" };
  }
  if (/\b(?:aggregate\s+(?:retention\s+)?erosion|deductible\s+erosion|retention\s+erosion)\b/i.test(l) && !hasMoneyHint) {
    return { key: "aggregateErosionPct" };
  }

  return null;
}

/**
 * RT165-01:
 * - `isExcelNumericPctFmt === true`: raw Excel numeric cell with `%` numFmt (e.g. 0.018 -> 1.80%, 2.60 -> 260%), ALWAYS multiply by 100!
 * - `isLiteralPctStr === true`: parsed from literal `"1.80%"` string or PDF `isPercent` token -> ALREADY in percentage points!
 */
function normalizePctValue(
  rawNum: number,
  isExcelNumericPctFmt: boolean,
  isLiteralPctStr: boolean,
  isBpsExplicit: boolean,
  sheetUsesDecimalRatios: boolean,
  key: FieldKey,
): number {
  if (isBpsExplicit) return rawNum / 100; // e.g. 675 bps -> 6.75%
  if (isLiteralPctStr) return rawNum; // e.g. "1.80%" -> 1.80 (already percentage points!)
  if (isExcelNumericPctFmt) return rawNum * 100; // e.g. 0.018 -> 1.80%, 2.60 -> 260% (NO 2.5 cliff!)
  // If key is riskSpreadPct and value is clearly in bps (e.g. 450..5000 without decimal)
  if (key === "riskSpreadPct" && rawNum >= 50) return rawNum / 100;
  if (sheetUsesDecimalRatios) {
    if (key === "collateralCoveragePct") {
      if (rawNum > 0 && rawNum <= 2.5) return rawNum * 100;
      return rawNum;
    }
    if (Math.abs(rawNum) <= 1.0) return rawNum * 100;
  }
  return rawNum;
}

function normalizeExtensionBps(
  rawNum: number,
  isExcelNumericPctFmt: boolean,
  isLiteralPctStr: boolean,
  isBpsHint: boolean,
): number {
  if (isBpsHint) return rawNum;
  if (isLiteralPctStr) return rawNum * 100; // e.g. "0.50%" -> 50 bps!
  if (isExcelNumericPctFmt) return rawNum * 10_000; // e.g. Excel 0.005 (0.50%) -> 50 bps!
  // Unformatted: < 0.1 is decimal ratio (0.005 -> 50 bps); [0.1, 5) is % (0.50 -> 50 bps); >= 5 is bps (50 -> 50 bps)
  if (rawNum > 0 && rawNum < 0.1) return rawNum * 10_000;
  if (rawNum >= 0.1 && rawNum < 5) return rawNum * 100;
  return rawNum;
}

/** RT165-04: Always honor explicit trancheClass first; never match arbitrary "A" letters inside Series names like "Series Alpha-B"! */
function parseClassOrder(cls: string | undefined, name: string): number {
  const fromToken = (s: string): number => {
    const u = s.toUpperCase();
    if (/\bCLASS\s*A\b|\bSENIOR\b/.test(u)) return 1;
    if (/\bCLASS\s*B\b|\bMEZZ/.test(u)) return 2;
    if (/\bCLASS\s*C\b|\bJUNIOR\b/.test(u)) return 3;
    if (/\bCLASS\s*D\b|\bSUBORDINATE\b/.test(u)) return 4;
    return 99;
  };
  if (cls) {
    const cOrd = fromToken(cls);
    if (cOrd < 99) return cOrd;
  }
  const nOrd = fromToken(name);
  if (nOrd < 99) return nOrd;
  // Strict series suffix match: e.g. "Series 2026-A", "Series 2026-B1", "Series Alpha-B" -> last hyphenated class letter [A-D]
  const mSuf = name.toUpperCase().match(/(?:^|[\s-])([A-D])(?:\d+)?$/);
  if (mSuf) {
    const ch = mSuf[1]!;
    return ch === "A" ? 1 : ch === "B" ? 2 : ch === "C" ? 3 : 4;
  }
  return 99;
}

function extractTrancheClass(raw: string): string | undefined {
  const m = raw.match(/\b(Class\s+[A-D](?:-\d+)?|Senior|Mezzanine|Junior|Subordinate)\b/i);
  if (m) return m[1]!.replace(/\s+/g, " ");
  const mShort = raw.match(/^(A|B|C|D)(?:-\d+)?$/i);
  if (mShort) return `Class ${mShort[1]!.toUpperCase()}`;
  return undefined;
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: CatBondIlsAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  tranches: CatBondIlsTranche[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: CatBondIlsCellRef[];
  staleCount: number;
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const tranches: CatBondIlsTranche[] = [];
  const formulaErrors: CatBondIlsCellRef[] = [];
  const warnings: string[] = [];
  let staleCount = 0;
  let allText = `${wb.fileName} `;
  let periodLabel = "Current";
  let currency = opts.currency ?? "";

  // First scan text for domain anchors & exclusions
  for (const sheet of wb.sheets) {
    allText += `${sheet.name} `;
    for (const cell of sheet.cells.values()) {
      const s = parseCellRawString(cell);
      if (s && s.length < 200) allText += `${s} `;
    }
  }
  const anchorHits = ILS_ANCHOR_PATTERNS.filter((re) => re.test(allText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  const hasExclusionSignal = NON_ILS_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 3;
  if (!currency) currency = detectCurrency(allText, "USD");

  const seenTrancheSheets = new Set<string>();
  let tableIdxCounter = 0;

  for (const sheet of wb.sheets) {
    const sheetScale = detectSheetScale(sheet);
    const maxR = sheet.rowCount;
    const maxC = sheet.colCount;

    // Collect formula errors & stale warnings on relevant sheets
    for (const cell of sheet.cells.values()) {
      const errVal = cell.evaluatedValue ?? cell.cachedValue;
      const isErrStr = typeof errVal === "string" && /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA)$/.test(errVal);
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || isErrStr) {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, label: String(errVal ?? "ERROR"), sourceKind: "xlsx" });
      }
      if (cell.staleCheckStatus === "STALE_CACHE") staleCount++;
    }

    // Two-pass decimal-ratio convention detection for percentage fields on this sheet (RT164-01)
    let decimalRatioVotes = 0;
    let wholePctVotes = 0;
    for (let r = 1; r <= maxR; r++) {
      const c1 = sheet.cells.get(`A${r}`);
      const lbl = parseCellRawString(c1);
      if (!lbl) continue;
      const m = matchIlsField(lbl);
      if (!m || !PCT_KEYS.has(m.key) || m.isBpsHint) continue;
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const num = getNumericCellVal(cell);
        if (num === undefined) continue;
        if (isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        const rawStr = parseCellRawString(cell);
        if (/\bbps\b/i.test(rawStr)) break;
        if (m.key === "collateralCoveragePct") {
          if (num >= 0.8 && num <= 1.5) decimalRatioVotes += 2;
          else if (num >= 80 && num <= 150) wholePctVotes += 2;
        } else if (m.key === "totalCouponPct" || m.key === "collateralYieldPct" || m.key === "riskSpreadPct") {
          if (num > 0 && num < 0.35) decimalRatioVotes++;
          else if (num >= 1.5 && num < 50) wholePctVotes++;
        } else if (m.key === "trappedCollateralPct" || m.key === "aggregateErosionPct") {
          if (num > 0 && num <= 1.0) decimalRatioVotes++;
          else if (num > 1.0 && num <= 100) wholePctVotes++;
        }
        break;
      }
    }
    const sheetUsesDecimalRatios = decimalRatioVotes > wholePctVotes && decimalRatioVotes > 0;

    // Detect period label in row 1-2 col B..E
    for (let r = 1; r <= Math.min(3, maxR); r++) {
      for (let c = 2; c <= Math.min(6, maxC); c++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (/^(?:Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\d|Current|As\s+of\s+.+|Closing|Pricing)$/i.test(s)) {
          periodLabel = s;
          break;
        }
      }
    }

    // Pass 1: Key-Value extraction
    for (let r = 1; r <= maxR; r++) {
      const labelCell = sheet.cells.get(`A${r}`);
      const label = parseCellRawString(labelCell);
      if (!label) continue;
      const matched = matchIlsField(label);
      if (!matched) continue;
      if (fields[matched.key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const rawNum = getNumericCellVal(cell);
        if (rawNum === undefined) continue;

        const excelPctFmt = isExcelNumericPercentFormat(cell);
        const literalPctStr = isLiteralPercentString(cell);
        const isBpsExplicit = Boolean(matched.isBpsHint || /\bbps\b/i.test(rawText));
        let val = rawNum;
        if (MONEY_KEYS.has(matched.key)) {
          val = scaleMoneyValue(rawNum, label, rawText, sheetScale);
        } else if (PCT_KEYS.has(matched.key)) {
          val = normalizePctValue(rawNum, excelPctFmt, literalPctStr, isBpsExplicit, sheetUsesDecimalRatios, matched.key);
        } else if (matched.key === "extensionSpreadBps") {
          val = normalizeExtensionBps(rawNum, excelPctFmt, literalPctStr, isBpsExplicit);
        }

        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
          isPctFmt: excelPctFmt || literalPctStr,
          isBpsExplicit,
        };
        break;
      }
    }

    // Pass 2: Multi-Tranche Cat Bond Schedule detection (avoid duplicate backup sheets — RT164-05)
    for (let r = 1; r <= maxR; r++) {
      let trancheCol = -1;
      let classCol = -1;
      let triggerCol = -1;
      let perilCol = -1;
      let notionalCol = -1;
      let notionalHeader = "";
      let elCol = -1;
      let spreadCol = -1;
      let spreadHeader = "";
      let multCol = -1;
      let matCol = -1;

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (trancheCol < 0 && /^(?:tranche|series|note|bond|class\s*\/\s*tranche|layer)$/i.test(h)) trancheCol = c;
        else if (classCol < 0 && /^(?:class|seniority|tier|rating)$/i.test(h)) classCol = c;
        else if (triggerCol < 0 && /\btrigger\b/i.test(h)) triggerCol = c;
        else if (perilCol < 0 && /\b(?:peril|region|territory|covered\s+peril)\b/i.test(h)) perilCol = c;
        else if (notionalCol < 0 && /\b(?:notional|principal|size|balance|limit)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          notionalCol = c;
          notionalHeader = h;
        } else if (elCol < 0 && /\b(?:expected\s+loss|el\b)/i.test(h)) elCol = c;
        else if (spreadCol < 0 && /\b(?:risk\s+spread|spread|margin|coupon\s+spread)\b/i.test(h) && !/\bextension\b/i.test(h)) {
          spreadCol = c;
          spreadHeader = h;
        } else if (multCol < 0 && /\b(?:multiple|risk\s+mult|spread\s*\/\s*el)\b/i.test(h)) multCol = c;
        else if (matCol < 0 && /\b(?:maturity|scheduled\s+redemption|redemption|final\s+year)\b/i.test(h)) matCol = c;
      }

      if (trancheCol > 0 && notionalCol > 0 && (elCol > 0 || spreadCol > 0)) {
        const parsedRows: CatBondIlsTranche[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nameCell = sheet.cells.get(`${colToLetter(trancheCol)}${rr}`);
          const name = parseCellRawString(nameCell);
          if (!name) break;
          if (/^total\b|^grand\s+total\b|^weighted\s+avg/i.test(name)) {
            if (/^total\s+class\s+[a-d]\b|^subtotal\b/i.test(name)) continue;
            break;
          }
          if (/^subtotal\b/i.test(name)) continue;

          const balAddr = `${colToLetter(notionalCol)}${rr}`;
          const balCell = sheet.cells.get(balAddr);
          const balRaw = getNumericCellVal(balCell);
          if (balRaw === undefined) continue;
          const bal = scaleMoneyValue(balRaw, notionalHeader, parseCellRawString(balCell), sheetScale);

          const rawClass = classCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(classCol)}${rr}`)) : "";
          const cls = extractTrancheClass(rawClass) ?? extractTrancheClass(name);
          const triggerType = triggerCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(triggerCol)}${rr}`)) || undefined : undefined;
          const perilRegion = perilCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(perilCol)}${rr}`)) || undefined : undefined;

          let elPct: number | undefined;
          let elRef: CatBondIlsCellRef | undefined;
          if (elCol > 0) {
            const elAddr = `${colToLetter(elCol)}${rr}`;
            const elCell = sheet.cells.get(elAddr);
            const elRaw = getNumericCellVal(elCell);
            if (elRaw !== undefined) {
              elPct = normalizePctValue(
                elRaw,
                isExcelNumericPercentFormat(elCell),
                isLiteralPercentString(elCell),
                /\bbps\b/i.test(parseCellRawString(elCell)),
                sheetUsesDecimalRatios,
                "expectedLossPct",
              );
              elRef = { sheet: sheet.name, address: elAddr, label: `${name} Expected Loss`, sourceKind: "xlsx" };
            }
          }

          let spreadPct: number | undefined;
          let spreadRef: CatBondIlsCellRef | undefined;
          if (spreadCol > 0) {
            const spAddr = `${colToLetter(spreadCol)}${rr}`;
            const spCell = sheet.cells.get(spAddr);
            const spRaw = getNumericCellVal(spCell);
            if (spRaw !== undefined) {
              const isBps = /\bbps\b/i.test(spreadHeader) || /\bbps\b/i.test(parseCellRawString(spCell));
              spreadPct = normalizePctValue(
                spRaw,
                isExcelNumericPercentFormat(spCell),
                isLiteralPercentString(spCell),
                isBps,
                sheetUsesDecimalRatios,
                "riskSpreadPct",
              );
              spreadRef = { sheet: sheet.name, address: spAddr, label: `${name} Risk Spread`, sourceKind: "xlsx" };
            }
          }

          let mult: number | undefined;
          if (multCol > 0) {
            mult = getNumericCellVal(sheet.cells.get(`${colToLetter(multCol)}${rr}`));
          }
          if (mult === undefined && spreadPct !== undefined && elPct !== undefined && elPct > 0) {
            mult = spreadPct / elPct;
          }

          let maturityYear: number | undefined;
          if (matCol > 0) {
            const mStr = parseCellRawString(sheet.cells.get(`${colToLetter(matCol)}${rr}`));
            const ym = mStr.match(/\b(20[2-9]\d|2100)\b/);
            if (ym) maturityYear = Number(ym[1]);
          }

          parsedRows.push({
            trancheName: name,
            trancheClass: cls,
            triggerType,
            perilRegion,
            principalNotional: bal,
            expectedLossPct: elPct,
            riskSpreadPct: spreadPct,
            riskMultiple: mult,
            maturityYear,
            tableIdx: tableIdxCounter,
            ref: { sheet: sheet.name, address: balAddr, label: `${name} Principal Notional`, sourceKind: "xlsx" },
            elRef,
            spreadRef,
          });
        }

        if (parsedRows.length > 0) {
          const sig = parsedRows.map((x) => `${x.trancheName.toLowerCase()}:${Math.round(x.principalNotional ?? 0)}`).join("|");
          if (!seenTrancheSheets.has(sig)) {
            seenTrancheSheets.add(sig);
            tranches.push(...parsedRows);
            tableIdxCounter++;
          } else {
            warnings.push(`Skipped duplicate Cat Bond tranche schedule on sheet '${sheet.name}' (already extracted).`);
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Detected ${staleCount} stale cached formula cell(s) on ILS / Cat Bond sheets.`);
  }

  return { fields, tranches, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, staleCount, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: CatBondIlsAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  tranches: CatBondIlsTranche[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: CatBondIlsCellRef[];
  staleCount: number;
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const tranches: CatBondIlsTranche[] = [];
  const warnings: string[] = [];
  let allText = `${pdf.fileName} `;
  let currency = opts.currency ?? "";

  for (const t of pdf.tables) {
    allText += `${t.bannerText ?? ""} ${t.headers.join(" ")} `;
    for (const r of t.rows) allText += `${r.label} ${r.cells.map((c) => c.rawText).join(" ")} `;
  }
  const anchorHits = ILS_ANCHOR_PATTERNS.filter((re) => re.test(allText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  const hasExclusionSignal = NON_ILS_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 3;
  if (!currency) currency = detectCurrency(allText, "USD");

  const seenTrancheSigs = new Set<string>();
  let tblCounter = 0;

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = t.bannerScale > 1n ? Number(t.bannerScale) : 1;
    const headers = t.headers.map((h) => h.trim());

    // Check if tranche schedule table
    const notionalCol = headers.findIndex((h) => /\b(?:notional|principal|size|balance|limit)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const elCol = headers.findIndex((h) => /\b(?:expected\s+loss|el\b)/i.test(h));
    const spreadCol = headers.findIndex((h) => /\b(?:risk\s+spread|spread|margin)\b/i.test(h) && !/\bextension\b/i.test(h));
    const multCol = headers.findIndex((h) => /\b(?:multiple|risk\s+mult)\b/i.test(h));
    const matCol = headers.findIndex((h) => /\b(?:maturity|redemption|year)\b/i.test(h));

    if (notionalCol >= 0 && (elCol >= 0 || spreadCol >= 0)) {
      const parsed: CatBondIlsTranche[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || /^total\b|^grand\s+total\b|^subtotal\b/i.test(lbl)) continue;
        const byCol = new Map(row.cells.map((c) => [c.colIndex, c]));
        const balCell = byCol.get(notionalCol);
        if (!balCell) continue;
        const rawBal = Number(balCell.parsed.valueMicro) / 1_000_000;
        const bal = balCell.parsed.scaleMultiplier > 1n ? rawBal : rawBal * tblScale;

        let elPct: number | undefined;
        let elRef: CatBondIlsCellRef | undefined;
        if (elCol >= 0 && byCol.has(elCol)) {
          const ec = byCol.get(elCol)!;
          const v = Number(ec.parsed.valueMicro) / 1_000_000;
          elPct = ec.parsed.isBps ? v / 100 : v;
          elRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${elCol + 1}`, label: `${lbl} EL`, sourceKind: "pdf" };
        }

        let spreadPct: number | undefined;
        let spreadRef: CatBondIlsCellRef | undefined;
        if (spreadCol >= 0 && byCol.has(spreadCol)) {
          const sc = byCol.get(spreadCol)!;
          const v = Number(sc.parsed.valueMicro) / 1_000_000;
          const isBps = sc.parsed.isBps || /\bbps\b/i.test(headers[spreadCol] ?? "") || v >= 50;
          spreadPct = isBps ? v / 100 : v;
          spreadRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${spreadCol + 1}`, label: `${lbl} Spread`, sourceKind: "pdf" };
        }

        let mult: number | undefined;
        if (multCol >= 0 && byCol.has(multCol)) {
          mult = Number(byCol.get(multCol)!.parsed.valueMicro) / 1_000_000;
        } else if (spreadPct !== undefined && elPct !== undefined && elPct > 0) {
          mult = spreadPct / elPct;
        }

        let maturityYear: number | undefined;
        if (matCol >= 0 && byCol.has(matCol)) {
          const ym = byCol.get(matCol)!.rawText.match(/\b(20[2-9]\d|2100)\b/);
          if (ym) maturityYear = Number(ym[1]);
        }

        parsed.push({
          trancheName: lbl,
          trancheClass: extractTrancheClass(lbl),
          principalNotional: bal,
          expectedLossPct: elPct,
          riskSpreadPct: spreadPct,
          riskMultiple: mult,
          maturityYear,
          tableIdx: tblCounter,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${notionalCol + 1}`, label: `${lbl} Notional`, sourceKind: "pdf" },
          elRef,
          spreadRef,
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.trancheName.toLowerCase()}:${Math.round(x.principalNotional ?? 0)}`).join("|");
        if (!seenTrancheSigs.has(sig)) {
          seenTrancheSigs.add(sig);
          tranches.push(...parsed);
          tblCounter++;
        }
      }
      continue;
    }

    // KV rows (skip currency columns when expecting PCT / MULT / BPS — RT164-03!)
    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const matched = matchIlsField(row.label);
      if (!matched || fields[matched.key]) continue;

      const isPctOrMult = PCT_KEYS.has(matched.key) || matched.key === "riskMultiple" || matched.key === "extensionSpreadBps";
      const candidate = row.cells.find((c) => {
        if (isPctOrMult && c.parsed.currency && !c.parsed.isPercent && !c.parsed.isBps) return false;
        return true;
      });
      if (!candidate) continue;

      let v = Number(candidate.parsed.valueMicro) / 1_000_000;
      const isBps = Boolean(matched.isBpsHint || candidate.parsed.isBps || /\bbps\b/i.test(candidate.rawText));
      if (MONEY_KEYS.has(matched.key)) {
        if (candidate.parsed.scaleMultiplier <= 1n) {
          v = scaleMoneyValue(v, row.label, candidate.rawText, tblScale);
        }
      } else if (PCT_KEYS.has(matched.key)) {
        // RT165-01: PDF parsed tokens with isPercent=true are already percentage points (e.g. "1.80%" -> 1.80)!
        v = normalizePctValue(v, false, candidate.parsed.isPercent, isBps, false, matched.key);
      } else if (matched.key === "extensionSpreadBps") {
        v = normalizeExtensionBps(v, false, candidate.parsed.isPercent, isBps);
      }

      fields[matched.key] = {
        value: v,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${candidate.colIndex + 1}`, label: row.label, sourceKind: "pdf" },
        rawText: candidate.rawText,
        isPctFmt: candidate.parsed.isPercent,
        isBpsExplicit: isBps,
      };
    }
  }

  return { fields, tranches, currency, periodLabel: "Current", hasDomainAnchor, hasExclusionSignal, formulaErrors: [], staleCount: 0, warnings };
}

export function runCatBondIlsAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: CatBondIlsAuditOptions = {},
): CatBondIlsReport {
  // RT165-10: Guard every numeric option with Number.isFinite so NaN/Infinity NEVER flip thresholds to PASS!
  const finiteOpt = (v: number | undefined, def: number): number => (v !== undefined && Number.isFinite(v) ? v : def);
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 50_000));
  const pctTol = Math.max(0.01, finiteOpt(opts.pctTolerance, 0.15));
  const minCollateralPct = Math.max(100.0, finiteOpt(opts.minCollateralPct, 100.0));
  const minRiskMultiple = Math.max(1.0, finiteOpt(opts.minRiskMultiple, 2.0));
  const maxExpectedLossPct = Math.max(0.1, finiteOpt(opts.maxExpectedLossPct, 8.0));
  const maxTrappedPct = Math.max(0, Math.min(100, finiteOpt(opts.maxTrappedPct, 15.0)));
  const minNetExcessSpreadPct = Math.max(0, finiteOpt(opts.minNetExcessSpreadPct, 2.0));

  const extracted = isWorkbook(source) ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields, tranches, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = extracted;

  const sourceName = source.fileName;
  const checks: CatBondIlsCheck[] = [];

  const fieldCount = Object.keys(fields).length;
  if (!hasDomainAnchor || hasExclusionSignal || (fieldCount < 3 && tranches.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        trancheCount: tranches.length,
        ilsScore: 0,
        ilsGrade: "N/A",
      },
      tranches: [],
      checks: [],
      warnings: [
        ...warnings,
        "No qualifying Rule 144A Catastrophe Bond / Insurance-Linked Securities (ILS) Collateral Trust schedule detected.",
      ],
    };
  }

  // Formula error fail-closed gate
  if (formulaErrors.length > 0) {
    checks.push({
      id: "ILS-ERR",
      kind: "ILS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors on ILS / Cat Bond Sheets",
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
  const collAssets = f.collateralTrustAssets?.value;
  const mmfColl = f.treasuryMmfCollateral?.value;
  const cashColl = f.cashCollateral?.value;
  const attachPt = f.attachmentPoint?.value;
  const exhaustPt = f.exhaustionPoint?.value;
  const layerWidth = f.layerWidth?.value;
  const attachProb = f.attachmentProbabilityPct?.value;
  const elPct = f.expectedLossPct?.value;
  const exhaustProb = f.exhaustionProbabilityPct?.value;
  const pml100 = f.pml100?.value;
  const pml250 = f.pml250?.value;
  const collYield = f.collateralYieldPct?.value;
  const riskSpread = f.riskSpreadPct?.value;
  const totalCoupon = f.totalCouponPct?.value;
  const reportedMult = f.riskMultiple?.value;
  const reportedExcess = f.netExcessSpreadPct?.value;
  const trappedAmt = f.trappedCollateral?.value;
  const reportedTrappedPct = f.trappedCollateralPct?.value;
  const extBps = f.extensionSpreadBps?.value;
  const aggErosion = f.aggregateErosionPct?.value;

  const computedCoveragePct =
    notional !== undefined && notional > 0 && collAssets !== undefined ? (collAssets / notional) * 100 : undefined;
  const effCoveragePct = f.collateralCoveragePct?.value ?? computedCoveragePct;
  const effMult = reportedMult ?? (riskSpread !== undefined && elPct !== undefined && elPct > 0 ? riskSpread / elPct : undefined);
  const effExcess = reportedExcess ?? (riskSpread !== undefined && elPct !== undefined ? riskSpread - elPct : undefined);
  const effTrappedPct =
    reportedTrappedPct ??
    (trappedAmt !== undefined && notional !== undefined && notional > 0 ? (trappedAmt / notional) * 100 : undefined);

  // Non-negative sanity guards (RT164-09 + RT165-12: cover ALL collateral sub-components, actuarial params & per-tranche values!)
  const negItems: Array<{ name: string; val: number; ref: CatBondIlsCellRef }> = [];
  for (const [label, fld] of [
    ["Principal Notional", f.principalNotional],
    ["Collateral Trust Assets", f.collateralTrustAssets],
    ["Treasury MMF Collateral", f.treasuryMmfCollateral],
    ["Cash Collateral", f.cashCollateral],
    ["Collateral Coverage (%)", f.collateralCoveragePct],
    ["Attachment Point", f.attachmentPoint],
    ["Exhaustion Point", f.exhaustionPoint],
    ["Layer Width", f.layerWidth],
    ["Attachment Probability (%)", f.attachmentProbabilityPct],
    ["Expected Loss (%)", f.expectedLossPct],
    ["Exhaustion Probability (%)", f.exhaustionProbabilityPct],
    ["1-in-100 Year PML", f.pml100],
    ["1-in-250 Year PML", f.pml250],
    ["Collateral Yield (%)", f.collateralYieldPct],
    ["Risk Spread (%)", f.riskSpreadPct],
    ["Total Coupon (%)", f.totalCouponPct],
    ["Risk Multiple", f.riskMultiple],
    ["Trapped Collateral", f.trappedCollateral],
    ["Trapped Collateral (%)", f.trappedCollateralPct],
    ["Extension Spread (bps)", f.extensionSpreadBps],
    ["Aggregate Erosion (%)", f.aggregateErosionPct],
  ] as Array<[string, ExtractedField | undefined]>) {
    if (fld && fld.value < 0) negItems.push({ name: label, val: fld.value, ref: fld.ref });
  }
  for (const t of tranches) {
    if (t.principalNotional !== undefined && t.principalNotional < 0 && t.ref) {
      negItems.push({ name: `${t.trancheName} Principal Notional`, val: t.principalNotional, ref: t.ref });
    }
    if (t.expectedLossPct !== undefined && t.expectedLossPct < 0 && (t.elRef ?? t.ref)) {
      negItems.push({ name: `${t.trancheName} Expected Loss (%)`, val: t.expectedLossPct, ref: (t.elRef ?? t.ref)! });
    }
    if (t.riskSpreadPct !== undefined && t.riskSpreadPct < 0 && (t.spreadRef ?? t.ref)) {
      negItems.push({ name: `${t.trancheName} Risk Spread (%)`, val: t.riskSpreadPct, ref: (t.spreadRef ?? t.ref)! });
    }
    if (t.riskMultiple !== undefined && t.riskMultiple < 0 && t.ref) {
      negItems.push({ name: `${t.trancheName} Risk Multiple`, val: t.riskMultiple, ref: t.ref });
    }
  }
  if (negItems.length > 0) {
    checks.push({
      id: "ILS-NEG",
      kind: "ILS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative Principal, Collateral, Layer, Actuarial & Tranche Parameters",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Negative values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // ILS-01: SPV Collateral Trust Coverage Ratio Arithmetic
  if (f.collateralCoveragePct && computedCoveragePct !== undefined) {
    const diff = Math.abs(f.collateralCoveragePct.value - computedCoveragePct);
    checks.push({
      id: "ILS-01",
      kind: "ILS_COLLATERAL_TRUST",
      category: "SPV Collateral Trust & Layer Structure",
      title: "SPV Collateral Coverage % = Collateral Trust Assets / Principal Notional",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: computedCoveragePct,
      actualValue: f.collateralCoveragePct.value,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reported Collateral Coverage (${fmtPct(f.collateralCoveragePct.value)}) ties to ${fmtMoney(collAssets, currency)} / ${fmtMoney(notional, currency)} = ${fmtPct(computedCoveragePct)}.`
          : `Reported Collateral Coverage (${fmtPct(f.collateralCoveragePct.value)}) breaks vs ${fmtMoney(collAssets, currency)} / ${fmtMoney(notional, currency)} = ${fmtPct(computedCoveragePct)} (Δ ${diff.toFixed(2)}pp).`,
      refs: [f.collateralCoveragePct.ref, f.collateralTrustAssets!.ref, f.principalNotional!.ref],
    });
  }

  // ILS-02: Rule 144A 100% Full Collateralization Floor (non-overridable < 100% FAIL)
  if (effCoveragePct !== undefined) {
    const covRefs = [f.collateralCoveragePct?.ref, f.collateralTrustAssets?.ref, f.principalNotional?.ref].filter(Boolean) as CatBondIlsCellRef[];
    const status = effCoveragePct < 100.0 - 0.01 ? "FAIL" : effCoveragePct < minCollateralPct - 0.01 ? "WARN" : "PASS";
    checks.push({
      id: "ILS-02",
      kind: "ILS_COLLATERAL_TRUST",
      category: "SPV Collateral Trust & Layer Structure",
      title: `Rule 144A SPV Full Collateralization Floor (>= ${minCollateralPct.toFixed(1)}%)`,
      status,
      expectedValue: minCollateralPct,
      actualValue: effCoveragePct,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `SPV Collateral Trust Coverage (${fmtPct(effCoveragePct)}) satisfies Rule 144A 100% full collateralization floor (${fmtPct(minCollateralPct)}).`
          : status === "FAIL"
            ? `UNDER-COLLATERALIZED SPV BREACH: Collateral Coverage (${fmtPct(effCoveragePct)}) is below the mandatory 100.00% Rule 144A trust requirement.`
            : `Collateral Coverage (${fmtPct(effCoveragePct)}) is below configured target floor (${fmtPct(minCollateralPct)}).`,
      refs: covRefs,
    });
  }

  // ILS-03: SPV Collateral Trust Composition (Treasury MMF / IBRD + Cash = Total Collateral)
  if (collAssets !== undefined && mmfColl !== undefined && cashColl !== undefined) {
    const exp = mmfColl + cashColl;
    const diff = Math.abs(collAssets - exp);
    checks.push({
      id: "ILS-03",
      kind: "ILS_COLLATERAL_TRUST",
      category: "SPV Collateral Trust & Layer Structure",
      title: "Collateral Trust Assets = Treasury MMF / IBRD Notes + Cash Collateral",
      status: diff <= matDollars ? "PASS" : "FAIL",
      expectedValue: exp,
      actualValue: collAssets,
      unit: "MONEY",
      detail:
        diff <= matDollars
          ? `Collateral Trust Assets (${fmtMoney(collAssets, currency)}) ties to Treasury MMF/IBRD (${fmtMoney(mmfColl, currency)}) + Cash (${fmtMoney(cashColl, currency)}).`
          : `Collateral Trust Assets (${fmtMoney(collAssets, currency)}) breaks vs Treasury MMF/IBRD (${fmtMoney(mmfColl, currency)}) + Cash (${fmtMoney(cashColl, currency)}) = ${fmtMoney(exp, currency)} (Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.collateralTrustAssets!.ref, f.treasuryMmfCollateral!.ref, f.cashCollateral!.ref],
    });
  }

  // ILS-04 & ILS-05: Layer Monotonicity & Layer Width Proof
  if (attachPt !== undefined && exhaustPt !== undefined) {
    const monoOk = exhaustPt > attachPt && attachPt >= 0;
    checks.push({
      id: "ILS-04",
      kind: "ILS_COLLATERAL_TRUST",
      category: "SPV Collateral Trust & Layer Structure",
      title: "Reinsurance Layer Monotonicity (Exhaustion Point > Attachment Point >= 0)",
      status: monoOk ? "PASS" : "FAIL",
      expectedValue: attachPt,
      actualValue: exhaustPt,
      unit: "MONEY",
      detail: monoOk
        ? `Exhaustion Point (${fmtMoney(exhaustPt, currency)}) strictly exceeds Attachment Point (${fmtMoney(attachPt, currency)}) with implied span ${fmtMoney(exhaustPt - attachPt, currency)}.`
        : `INVERTED LAYER STRUCTURE: Exhaustion Point (${fmtMoney(exhaustPt, currency)}) must be strictly greater than Attachment Point (${fmtMoney(attachPt, currency)}).`,
      refs: [f.exhaustionPoint!.ref, f.attachmentPoint!.ref],
    });

    if (layerWidth !== undefined) {
      const expWidth = exhaustPt - attachPt;
      const diff = Math.abs(layerWidth - expWidth);
      checks.push({
        id: "ILS-05",
        kind: "ILS_COLLATERAL_TRUST",
        category: "SPV Collateral Trust & Layer Structure",
        title: "Reinsurance Layer Width = Exhaustion Point − Attachment Point",
        status: diff <= matDollars ? "PASS" : "FAIL",
        expectedValue: expWidth,
        actualValue: layerWidth,
        unit: "MONEY",
        detail:
          diff <= matDollars
            ? `Layer Width (${fmtMoney(layerWidth, currency)}) ties to Exhaustion (${fmtMoney(exhaustPt, currency)}) − Attachment (${fmtMoney(attachPt, currency)}).`
            : `Layer Width (${fmtMoney(layerWidth, currency)}) breaks vs Exhaustion − Attachment (${fmtMoney(expWidth, currency)}, Δ ${fmtMoney(diff, currency)}).`,
        refs: [f.layerWidth!.ref, f.exhaustionPoint!.ref, f.attachmentPoint!.ref],
      });
    }
  }

  // ILS-06: Actuarial Probability Monotonicity Chain (AP >= EL >= EP >= 0, and AP >= EP even when EL is omitted — RT165-13!)
  if (
    (elPct !== undefined && (attachProb !== undefined || exhaustProb !== undefined)) ||
    (attachProb !== undefined && exhaustProb !== undefined)
  ) {
    const apVsElOk = elPct === undefined || attachProb === undefined || (attachProb >= elPct - 1e-6 && attachProb <= 100);
    const elVsEpOk = elPct === undefined || exhaustProb === undefined || (elPct >= exhaustProb - 1e-6 && exhaustProb >= 0);
    const apVsEpOk = attachProb === undefined || exhaustProb === undefined || (attachProb >= exhaustProb - 1e-6 && attachProb <= 100 && exhaustProb >= 0);
    const elBoundsOk = elPct === undefined || (elPct >= 0 && elPct <= 100);
    const allOk = apVsElOk && elVsEpOk && apVsEpOk && elBoundsOk;
    const probRefs = [f.attachmentProbabilityPct?.ref, f.expectedLossPct?.ref, f.exhaustionProbabilityPct?.ref].filter(Boolean) as CatBondIlsCellRef[];
    checks.push({
      id: "ILS-06",
      kind: "ILS_RISK_MODEL",
      category: "Actuarial Risk Model (AIR / RMS)",
      title: "Actuarial Probability Monotonicity (Attachment Prob >= Expected Loss >= Exhaustion Prob)",
      status: allOk ? "PASS" : "FAIL",
      expectedValue: attachProb ?? elPct,
      actualValue: elPct ?? exhaustProb,
      unit: "PCT",
      detail: allOk
        ? `Probability chain is actuarially monotonic: Attachment ${fmtPct(attachProb)} >= Expected Loss ${fmtPct(elPct)} >= Exhaustion ${fmtPct(exhaustProb)}.`
        : `ACTUARIAL MONOTONICITY VIOLATION: Attachment Prob (${fmtPct(attachProb)}) >= Expected Loss (${fmtPct(elPct)}) >= Exhaustion Prob (${fmtPct(exhaustProb)}) is violated.`,
      refs: probRefs,
    });
  }

  // ILS-07: Expected Loss Ceiling
  if (elPct !== undefined) {
    const status = elPct < 0 || elPct > 100 ? "FAIL" : elPct > maxExpectedLossPct ? "WARN" : "PASS";
    checks.push({
      id: "ILS-07",
      kind: "ILS_RISK_MODEL",
      category: "Actuarial Risk Model (AIR / RMS)",
      title: `Expected Loss (EL %) Risk Appetite Ceiling (<= ${maxExpectedLossPct.toFixed(2)}%)`,
      status,
      expectedValue: maxExpectedLossPct,
      actualValue: elPct,
      unit: "PCT",
      detail:
        status === "PASS"
          ? `Modeled Expected Loss (${fmtPct(elPct)}) is within institutional cat-bond ceiling (${fmtPct(maxExpectedLossPct)}).`
          : status === "FAIL"
            ? `Invalid Expected Loss (${fmtPct(elPct)}): must be within [0%, 100%].`
            : `High-risk junior layer: Expected Loss (${fmtPct(elPct)}) exceeds ceiling (${fmtPct(maxExpectedLossPct)}).`,
      refs: [f.expectedLossPct!.ref],
    });
  }

  // ILS-08: Tail PML Curve Monotonicity (1-in-250 PML >= 1-in-100 PML)
  if (pml100 !== undefined && pml250 !== undefined) {
    const ok = pml250 >= pml100 && pml100 >= 0;
    checks.push({
      id: "ILS-08",
      kind: "ILS_RISK_MODEL",
      category: "Actuarial Risk Model (AIR / RMS)",
      title: "Tail Risk Curve Monotonicity (1-in-250 Year PML >= 1-in-100 Year PML)",
      status: ok ? "PASS" : "FAIL",
      expectedValue: pml100,
      actualValue: pml250,
      unit: "MONEY",
      detail: ok
        ? `1-in-250 Year PML (${fmtMoney(pml250, currency)}) >= 1-in-100 Year PML (${fmtMoney(pml100, currency)}) is tail-monotonic.`
        : `INVERTED TAIL PML CURVE: 1-in-250 Year PML (${fmtMoney(pml250, currency)}) is below 1-in-100 Year PML (${fmtMoney(pml100, currency)}).`,
      refs: [f.pml250!.ref, f.pml100!.ref],
    });
  }

  // ILS-09: Total Coupon Rate Identity (Total Coupon = Collateral Yield + Risk Spread)
  if (totalCoupon !== undefined && collYield !== undefined && riskSpread !== undefined) {
    const exp = collYield + riskSpread;
    const diff = Math.abs(totalCoupon - exp);
    checks.push({
      id: "ILS-09",
      kind: "ILS_COUPON_SPREAD",
      category: "Coupon, Risk Spread & Multiple Economics",
      title: "Total Coupon % = Collateral Yield % + Risk Spread %",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: exp,
      actualValue: totalCoupon,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Total Coupon (${fmtPct(totalCoupon)}) ties to Collateral Yield (${fmtPct(collYield)}) + Risk Spread (${fmtPct(riskSpread)}) = ${fmtPct(exp)}.`
          : `Total Coupon (${fmtPct(totalCoupon)}) breaks vs Collateral Yield (${fmtPct(collYield)}) + Risk Spread (${fmtPct(riskSpread)}) = ${fmtPct(exp)} (Δ ${diff.toFixed(2)}pp).`,
      refs: [f.totalCouponPct!.ref, f.collateralYieldPct!.ref, f.riskSpreadPct!.ref],
    });
  }

  // ILS-10: Risk Multiple Arithmetic (Risk Multiple = Risk Spread / Expected Loss)
  if (reportedMult !== undefined && riskSpread !== undefined && elPct !== undefined && elPct > 0) {
    const expMult = riskSpread / elPct;
    const diff = Math.abs(reportedMult - expMult);
    checks.push({
      id: "ILS-10",
      kind: "ILS_COUPON_SPREAD",
      category: "Coupon, Risk Spread & Multiple Economics",
      title: "Risk Multiple = Risk Spread % / Expected Loss %",
      status: diff <= 0.08 ? "PASS" : "FAIL",
      expectedValue: expMult,
      actualValue: reportedMult,
      unit: "MULT",
      detail:
        diff <= 0.08
          ? `Reported Risk Multiple (${fmtMult(reportedMult)}) ties to Risk Spread (${fmtPct(riskSpread)}) / Expected Loss (${fmtPct(elPct)}) = ${fmtMult(expMult)}.`
          : `Reported Risk Multiple (${fmtMult(reportedMult)}) breaks vs ${fmtPct(riskSpread)} / ${fmtPct(elPct)} = ${fmtMult(expMult)} (Δ ${diff.toFixed(2)}x).`,
      refs: [f.riskMultiple!.ref, f.riskSpreadPct!.ref, f.expectedLossPct!.ref],
    });
  }

  // ILS-11: Minimum Risk Multiple Hurdle (>= minRiskMultiple; < 1.0x FAIL!)
  if (effMult !== undefined) {
    const multRefs = [f.riskMultiple?.ref, f.riskSpreadPct?.ref, f.expectedLossPct?.ref].filter(Boolean) as CatBondIlsCellRef[];
    const status = effMult < 1.0 ? "FAIL" : effMult < minRiskMultiple ? "WARN" : "PASS";
    checks.push({
      id: "ILS-11",
      kind: "ILS_COUPON_SPREAD",
      category: "Coupon, Risk Spread & Multiple Economics",
      title: `Institutional Risk Multiple Hurdle (>= ${minRiskMultiple.toFixed(2)}x / Non-Negative Excess >= 1.00x)`,
      status,
      expectedValue: minRiskMultiple,
      actualValue: effMult,
      unit: "MULT",
      detail:
        status === "PASS"
          ? `Risk Multiple (${fmtMult(effMult)}) exceeds institutional pricing hurdle (${fmtMult(minRiskMultiple)}).`
          : status === "FAIL"
            ? `NEGATIVE ACTUARIAL CARRY: Risk Multiple (${fmtMult(effMult)}) is below 1.00x — Risk Spread does not even cover Expected Loss!`
            : `Tight cat-bond pricing: Risk Multiple (${fmtMult(effMult)}) is below institutional target (${fmtMult(minRiskMultiple)}).`,
      refs: multRefs,
    });
  }

  // ILS-12: Net Excess Spread Proof & Floor (Risk Spread - Expected Loss)
  if (riskSpread !== undefined && elPct !== undefined) {
    const expExcess = riskSpread - elPct;
    if (reportedExcess !== undefined) {
      const diff = Math.abs(reportedExcess - expExcess);
      checks.push({
        id: "ILS-12A",
        kind: "ILS_COUPON_SPREAD",
        category: "Coupon, Risk Spread & Multiple Economics",
        title: "Net Excess Spread % = Risk Spread % − Expected Loss %",
        status: diff <= pctTol ? "PASS" : "FAIL",
        expectedValue: expExcess,
        actualValue: reportedExcess,
        unit: "PCT",
        detail:
          diff <= pctTol
            ? `Net Excess Spread (${fmtPct(reportedExcess)}) ties to Risk Spread (${fmtPct(riskSpread)}) − Expected Loss (${fmtPct(elPct)}) = ${fmtPct(expExcess)}.`
            : `Net Excess Spread (${fmtPct(reportedExcess)}) breaks vs ${fmtPct(riskSpread)} − ${fmtPct(elPct)} = ${fmtPct(expExcess)}.`,
        refs: [f.netExcessSpreadPct!.ref, f.riskSpreadPct!.ref, f.expectedLossPct!.ref],
      });
    }
    const useExcess = reportedExcess ?? expExcess;
    const exStatus = useExcess <= 0 ? "FAIL" : useExcess < minNetExcessSpreadPct ? "WARN" : "PASS";
    checks.push({
      id: "ILS-12",
      kind: "ILS_COUPON_SPREAD",
      category: "Coupon, Risk Spread & Multiple Economics",
      title: `Net Excess Spread Floor (> 0.0% / Target >= ${minNetExcessSpreadPct.toFixed(2)}%)`,
      status: exStatus,
      expectedValue: minNetExcessSpreadPct,
      actualValue: useExcess,
      unit: "PCT",
      detail:
        exStatus === "PASS"
          ? `Net Excess Spread over Expected Loss (${fmtPct(useExcess)}) exceeds target cushion (${fmtPct(minNetExcessSpreadPct)}).`
          : exStatus === "FAIL"
            ? `NEGATIVE NET EXCESS SPREAD (${fmtPct(useExcess)}): Risk Spread fails to compensate for Expected Loss.`
            : `Compressed Net Excess Spread (${fmtPct(useExcess)}) is below target (${fmtPct(minNetExcessSpreadPct)}).`,
      refs: [f.netExcessSpreadPct?.ref, f.riskSpreadPct!.ref, f.expectedLossPct!.ref].filter(Boolean) as CatBondIlsCellRef[],
    });
  }

  // ILS-13 & ILS-14: Trapped Collateral Ratio & Ceiling
  if (trappedAmt !== undefined && notional !== undefined && notional > 0) {
    const calcTrapPct = (trappedAmt / notional) * 100;
    if (reportedTrappedPct !== undefined) {
      const diff = Math.abs(reportedTrappedPct - calcTrapPct);
      checks.push({
        id: "ILS-13",
        kind: "ILS_TRAPPING_EROSION",
        category: "Collateral Trapping & Aggregate Erosion",
        title: "Trapped Collateral % = Trapped Collateral / Principal Notional",
        status: diff <= pctTol ? "PASS" : "FAIL",
        expectedValue: calcTrapPct,
        actualValue: reportedTrappedPct,
        unit: "PCT",
        detail:
          diff <= pctTol
            ? `Trapped Collateral (${fmtPct(reportedTrappedPct)}) ties to ${fmtMoney(trappedAmt, currency)} / ${fmtMoney(notional, currency)} = ${fmtPct(calcTrapPct)}.`
            : `Trapped Collateral (${fmtPct(reportedTrappedPct)}) breaks vs ${fmtMoney(trappedAmt, currency)} / ${fmtMoney(notional, currency)} = ${fmtPct(calcTrapPct)}.`,
        refs: [f.trappedCollateralPct!.ref, f.trappedCollateral!.ref, f.principalNotional!.ref],
      });
    }
  }
  if (effTrappedPct !== undefined) {
    const tRefs = [f.trappedCollateralPct?.ref, f.trappedCollateral?.ref, f.principalNotional?.ref].filter(Boolean) as CatBondIlsCellRef[];
    const tStatus = effTrappedPct > 100 || effTrappedPct < 0 ? "FAIL" : effTrappedPct > maxTrappedPct ? "WARN" : "PASS";
    checks.push({
      id: "ILS-14",
      kind: "ILS_TRAPPING_EROSION",
      category: "Collateral Trapping & Aggregate Erosion",
      title: `Trapped Collateral Ceiling (<= ${maxTrappedPct.toFixed(1)}%)`,
      status: tStatus,
      expectedValue: maxTrappedPct,
      actualValue: effTrappedPct,
      unit: "PCT",
      detail:
        tStatus === "PASS"
          ? `Trapped Collateral (${fmtPct(effTrappedPct)}) is within liquidity ceiling (${fmtPct(maxTrappedPct)}).`
          : tStatus === "FAIL"
            ? `Invalid Trapped Collateral share (${fmtPct(effTrappedPct)}): exceeds 100% of Principal Notional.`
            : `ELEVATED COLLATERAL TRAPPING: ${fmtPct(effTrappedPct)} trapped exceeds ${fmtPct(maxTrappedPct)} watch ceiling.`,
      refs: tRefs,
    });
  }

  // ILS-15: Extension Spread & Collateral Yield Sanity
  if (extBps !== undefined) {
    const spreadBpsRef = riskSpread !== undefined ? riskSpread * 100 : undefined;
    const extOk = extBps >= 0 && (spreadBpsRef === undefined || extBps <= spreadBpsRef + 1e-6);
    checks.push({
      id: "ILS-15",
      kind: "ILS_TRAPPING_EROSION",
      category: "Collateral Trapping & Aggregate Erosion",
      title: "Extension Spread Bounds (0 bps <= Extension Spread <= Risk Spread)",
      status: extOk ? "PASS" : "FAIL",
      expectedValue: spreadBpsRef ?? 0,
      actualValue: extBps,
      unit: "BPS",
      detail: extOk
        ? `Extension Spread (${fmtBps(extBps)}) is non-negative and within Risk Spread (${fmtBps(spreadBpsRef)}).`
        : `Extension Spread (${fmtBps(extBps)}) violates [0, Risk Spread ${fmtBps(spreadBpsRef)}] bounds.`,
      refs: [f.extensionSpreadBps!.ref, f.riskSpreadPct?.ref].filter(Boolean) as CatBondIlsCellRef[],
    });
  }

  // ILS-16: Aggregate Retention Erosion Ceiling
  if (aggErosion !== undefined) {
    const erStatus = aggErosion < 0 || aggErosion > 100 ? "FAIL" : aggErosion > 50 ? "WARN" : "PASS";
    checks.push({
      id: "ILS-16",
      kind: "ILS_TRAPPING_EROSION",
      category: "Collateral Trapping & Aggregate Erosion",
      title: "Annual Aggregate Retention Erosion Monitor (<= 50% Watch / <= 100% Bound)",
      status: erStatus,
      expectedValue: 50,
      actualValue: aggErosion,
      unit: "PCT",
      detail:
        erStatus === "PASS"
          ? `Aggregate Retention Erosion (${fmtPct(aggErosion)}) remains below 50.00% early-warning threshold.`
          : erStatus === "FAIL"
            ? `Invalid Aggregate Erosion (${fmtPct(aggErosion)}): must be within [0%, 100%].`
            : `ELEVATED AGGREGATE EROSION: ${fmtPct(aggErosion)} of annual aggregate deductible eroded — elevated attachment probability.`,
      refs: [f.aggregateErosionPct!.ref],
    });
  }

  // Tranche Schedule Checks (ILS-17..ILS-20)
  let scheduleTotalNotional: number | undefined;
  let scheduleWeightedElPct: number | undefined;
  let scheduleWeightedSpreadPct: number | undefined;

  if (tranches.length > 0) {
    const balRows = tranches.filter((t) => t.principalNotional !== undefined && Number.isFinite(t.principalNotional));
    if (balRows.length > 0) {
      scheduleTotalNotional = balRows.reduce((s, t) => s + (t.principalNotional ?? 0), 0);
      const tRefs = balRows.map((t) => t.ref!).filter(Boolean);

      // ILS-17: Schedule Sum vs Principal Notional
      if (notional !== undefined) {
        const diff = Math.abs(scheduleTotalNotional - notional);
        checks.push({
          id: "ILS-17",
          kind: "ILS_TRANCHE_SCHEDULE",
          category: "Rule 144A Multi-Class Tranche Schedule",
          title: "Tranche Schedule Sum Reconciles to Total Principal Notional",
          status: diff <= matDollars ? "PASS" : "FAIL",
          expectedValue: notional,
          actualValue: scheduleTotalNotional,
          unit: "MONEY",
          detail:
            diff <= matDollars
              ? `Sum of ${balRows.length} Cat Bond tranches (${fmtMoney(scheduleTotalNotional, currency)}) ties to Principal Notional (${fmtMoney(notional, currency)}).`
              : `Sum of ${balRows.length} Cat Bond tranches (${fmtMoney(scheduleTotalNotional, currency)}) breaks vs Principal Notional (${fmtMoney(notional, currency)}, Δ ${fmtMoney(diff, currency)}).`,
          refs: [f.principalNotional!.ref, ...tRefs],
        });
      }

      // ILS-18: Balance-Weighted Expected Loss
      const elRows = balRows.filter((t) => t.expectedLossPct !== undefined);
      if (elRows.length === balRows.length && scheduleTotalNotional > 0) {
        scheduleWeightedElPct =
          elRows.reduce((s, t) => s + (t.principalNotional ?? 0) * (t.expectedLossPct ?? 0), 0) / scheduleTotalNotional;
        if (elPct !== undefined) {
          const diff = Math.abs(scheduleWeightedElPct - elPct);
          checks.push({
            id: "ILS-18",
            kind: "ILS_TRANCHE_SCHEDULE",
            category: "Rule 144A Multi-Class Tranche Schedule",
            title: "Schedule Balance-Weighted Expected Loss Reconciles to Deal Expected Loss %",
            status: diff <= pctTol ? "PASS" : "FAIL",
            expectedValue: elPct,
            actualValue: scheduleWeightedElPct,
            unit: "PCT",
            detail:
              diff <= pctTol
                ? `Tranche balance-weighted EL (${fmtPct(scheduleWeightedElPct)}) ties to Reported Expected Loss (${fmtPct(elPct)}).`
                : `Tranche balance-weighted EL (${fmtPct(scheduleWeightedElPct)}) breaks vs Reported Expected Loss (${fmtPct(elPct)}, Δ ${diff.toFixed(2)}pp).`,
            refs: [f.expectedLossPct!.ref, ...elRows.map((t) => t.elRef ?? t.ref!).filter(Boolean)],
          });
        }
      }

      // ILS-19: Balance-Weighted Risk Spread
      const spRows = balRows.filter((t) => t.riskSpreadPct !== undefined);
      if (spRows.length === balRows.length && scheduleTotalNotional > 0) {
        scheduleWeightedSpreadPct =
          spRows.reduce((s, t) => s + (t.principalNotional ?? 0) * (t.riskSpreadPct ?? 0), 0) / scheduleTotalNotional;
        if (riskSpread !== undefined) {
          const diff = Math.abs(scheduleWeightedSpreadPct - riskSpread);
          checks.push({
            id: "ILS-19",
            kind: "ILS_TRANCHE_SCHEDULE",
            category: "Rule 144A Multi-Class Tranche Schedule",
            title: "Schedule Balance-Weighted Risk Spread Reconciles to Deal Risk Spread %",
            status: diff <= pctTol ? "PASS" : "FAIL",
            expectedValue: riskSpread,
            actualValue: scheduleWeightedSpreadPct,
            unit: "PCT",
            detail:
              diff <= pctTol
                ? `Tranche balance-weighted Risk Spread (${fmtPct(scheduleWeightedSpreadPct)}) ties to Reported Risk Spread (${fmtPct(riskSpread)}).`
                : `Tranche balance-weighted Risk Spread (${fmtPct(scheduleWeightedSpreadPct)}) breaks vs Reported Risk Spread (${fmtPct(riskSpread)}, Δ ${diff.toFixed(2)}pp).`,
            refs: [f.riskSpreadPct!.ref, ...spRows.map((t) => t.spreadRef ?? t.ref!).filter(Boolean)],
          });
        }
      }

      // ILS-20: Seniority Risk-Spread & Expected-Loss Monotonicity across Classes (A <= B <= C)
      const byOrder = new Map<number, CatBondIlsTranche[]>();
      for (const t of tranches) {
        const ord = parseClassOrder(t.trancheClass, t.trancheName);
        if (ord < 99) {
          const arr = byOrder.get(ord) ?? [];
          arr.push(t);
          byOrder.set(ord, arr);
        }
      }
      const orders = [...byOrder.keys()].sort((a, b) => a - b);
      if (orders.length >= 2) {
        const inversions: string[] = [];
        const invRefs: CatBondIlsCellRef[] = [];
        for (let i = 0; i < orders.length - 1; i++) {
          const seniorList = byOrder.get(orders[i]!)!;
          const juniorList = byOrder.get(orders[i + 1]!)!;
          const maxSenSpread = Math.max(...seniorList.map((x) => x.riskSpreadPct ?? -Infinity));
          const minJunSpread = Math.min(...juniorList.map((x) => x.riskSpreadPct ?? Infinity));
          if (Number.isFinite(maxSenSpread) && Number.isFinite(minJunSpread) && minJunSpread < maxSenSpread - 1e-6) {
            inversions.push(`Senior spread ${fmtPct(maxSenSpread)} > Junior spread ${fmtPct(minJunSpread)}`);
            invRefs.push(...seniorList.map((x) => x.spreadRef ?? x.ref!).filter(Boolean), ...juniorList.map((x) => x.spreadRef ?? x.ref!).filter(Boolean));
          }
          const maxSenEl = Math.max(...seniorList.map((x) => x.expectedLossPct ?? -Infinity));
          const minJunEl = Math.min(...juniorList.map((x) => x.expectedLossPct ?? Infinity));
          if (Number.isFinite(maxSenEl) && Number.isFinite(minJunEl) && minJunEl < maxSenEl - 1e-6) {
            inversions.push(`Senior EL ${fmtPct(maxSenEl)} > Junior EL ${fmtPct(minJunEl)}`);
            invRefs.push(...seniorList.map((x) => x.elRef ?? x.ref!).filter(Boolean), ...juniorList.map((x) => x.elRef ?? x.ref!).filter(Boolean));
          }
        }
        checks.push({
          id: "ILS-20",
          kind: "ILS_TRANCHE_SCHEDULE",
          category: "Rule 144A Multi-Class Tranche Schedule",
          title: "Class Seniority Monotonicity (Junior Class Spread & EL >= Senior Class)",
          status: inversions.length === 0 ? "PASS" : "FAIL",
          expectedValue: 0,
          actualValue: inversions.length,
          unit: "COUNT",
          detail:
            inversions.length === 0
              ? `Multi-class seniority pricing & expected loss across ${orders.length} classes is strictly monotonic.`
              : `SENIORITY INVERSION DETECTED: ${inversions.join("; ")}.`,
          refs: invRefs.length > 0 ? invRefs : tranches.map((t) => t.ref!).filter(Boolean),
        });
      }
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
      metrics: {
        principalNotional: notional,
        collateralTrustAssets: collAssets,
        trancheCount: tranches.length,
        ilsScore: 0,
        ilsGrade: "N/A",
      },
      tranches,
      checks: [],
      warnings: [...warnings, "Insufficient paired ILS / Cat Bond metrics to execute deterministic proofs."],
    };
  }

  let score = Math.round(((passCount + 0.5 * warningCount) / totalChecks) * 100);
  // Critical Rule 144A under-collateralization or negative risk-multiple carry caps score <= 40
  const hasCriticalBreach = checks.some(
    (c) => (c.id === "ILS-02" || c.id === "ILS-06" || c.id === "ILS-11" || c.id === "ILS-ERR") && c.status === "FAIL",
  );
  if (hasCriticalBreach) score = Math.min(score, 40);
  if (failCount > 0 && score === 100) score = 95;
  score = Math.max(0, Math.min(100, score));

  const grade: CatBondIlsMetrics["ilsGrade"] =
    score >= 95 ? "A+" : score >= 90 ? "A" : score >= 80 ? "B" : score >= 70 ? "C" : score >= 60 ? "D" : "F";
  const overallStatus: CatBondIlsReport["overallStatus"] =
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
      collateralTrustAssets: collAssets,
      treasuryMmfCollateral: mmfColl,
      cashCollateral: cashColl,
      collateralCoveragePct: effCoveragePct,
      attachmentPoint: attachPt,
      exhaustionPoint: exhaustPt,
      layerWidth: layerWidth ?? (attachPt !== undefined && exhaustPt !== undefined ? exhaustPt - attachPt : undefined),
      attachmentProbabilityPct: attachProb,
      expectedLossPct: elPct,
      exhaustionProbabilityPct: exhaustProb,
      pml100,
      pml250,
      collateralYieldPct: collYield,
      riskSpreadPct: riskSpread,
      riskSpreadBps: riskSpread !== undefined ? riskSpread * 100 : undefined,
      totalCouponPct: totalCoupon,
      riskMultiple: effMult,
      netExcessSpreadPct: effExcess,
      trappedCollateral: trappedAmt,
      trappedCollateralPct: effTrappedPct,
      extensionSpreadBps: extBps,
      aggregateErosionPct: aggErosion,
      trancheCount: tranches.length,
      scheduleTotalNotional,
      scheduleWeightedElPct,
      scheduleWeightedSpreadPct,
      ilsScore: score,
      ilsGrade: grade,
    },
    tranches,
    checks,
    warnings,
  };
}

export function renderCatBondIlsMarkdown(report: CatBondIlsReport, engagement?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = report.currency;
  const clientLine = engagement?.clientName ? escapeMd(engagement.clientName) : escapeMd(report.sourceName);
  const periodLine = engagement?.engagementPeriod ? escapeMd(engagement.engagementPeriod) : escapeMd(report.periodLabel);
  const prepLine =
    engagement?.preparedBy || engagement?.reviewer
      ? `- **Prepared By / Reviewer:** ${escapeMd(engagement?.preparedBy || "—")} / ${escapeMd(engagement?.reviewer || "—")}`
      : null;
  const lines: string[] = [
    `# Crossfoot Institutional Insurance-Linked Securities (ILS) & Catastrophe Bond Audit (v${report.version})`,
    "",
    `- **Cat Bond / ILS SPV:** ${clientLine}`,
    `- **Period:** ${periodLine} | **Currency:** ${escapeMd(ccy)}`,
    ...(prepLine ? [prepLine] : []),
    `- **Integrity Score:** **${m.ilsScore}/100 (${m.ilsGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive ILS / Cat Bond Trust Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Principal Notional | ${fmtMoney(m.principalNotional, ccy)} | Collateral Trust Assets | ${fmtMoney(m.collateralTrustAssets, ccy)} |`,
    `| Collateral Coverage | ${fmtPct(m.collateralCoveragePct)} | Attachment / Exhaustion | ${fmtMoney(m.attachmentPoint, ccy)} / ${fmtMoney(m.exhaustionPoint, ccy)} |`,
    `| Attachment / Exhaustion Prob | ${fmtPct(m.attachmentProbabilityPct)} / ${fmtPct(m.exhaustionProbabilityPct)} | Expected Loss (EL) | ${fmtPct(m.expectedLossPct)} |`,
    `| Collateral Yield / Risk Spread | ${fmtPct(m.collateralYieldPct)} / ${fmtPct(m.riskSpreadPct)} | Total Coupon / Risk Multiple | ${fmtPct(m.totalCouponPct)} / ${fmtMult(m.riskMultiple)} |`,
    `| Net Excess Spread | ${fmtPct(m.netExcessSpreadPct)} | Trapped Collateral | ${fmtMoney(m.trappedCollateral, ccy)} (${fmtPct(m.trappedCollateralPct)}) |`,
    `| Extension Spread / Agg Erosion | ${fmtBps(m.extensionSpreadBps)} / ${fmtPct(m.aggregateErosionPct)} | 1-in-100 / 1-in-250 PML | ${fmtMoney(m.pml100, ccy)} / ${fmtMoney(m.pml250, ccy)} |`,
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

  if (report.tranches.length > 0) {
    lines.push("## Multi-Class Rule 144A Cat Bond Tranche Schedule");
    lines.push("| Tranche | Class | Trigger | Principal Notional | Expected Loss | Risk Spread | Risk Multiple | Maturity |");
    lines.push("|---|---|---|---:|---:|---:|---:|---:|");
    for (const t of report.tranches) {
      lines.push(
        `| ${escapeMd(t.trancheName)} | ${escapeMd(t.trancheClass ?? "—")} | ${escapeMd(t.triggerType ?? "—")} | ${fmtMoney(t.principalNotional, ccy)} | ${fmtPct(t.expectedLossPct)} | ${fmtPct(t.riskSpreadPct)} | ${fmtMult(t.riskMultiple)} | ${t.maturityYear ?? "—"} |`,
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

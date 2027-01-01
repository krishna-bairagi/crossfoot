import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface MusicCatalogAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum Catalog Valuation Multiple (Catalog Fair Value / NPS). Default 18.0x (Hard Bubble FAIL > 25.0x). */
  maxNpsMultipleX?: number;
  /** Minimum Weighted-Average Catalog Age (Years). Default 10.0 yrs (Hard Unseasoned Frontline Risk FAIL < 5.0 yrs). */
  minCatalogAgeYrs?: number;
  /** Maximum Catalog Securitization / Credit Facility LTV (%). Default 45.0% (Hard Covenant Breach FAIL > 65.0%). */
  maxCatalogLtvPct?: number;
  /** Maximum Single-Artist / Single-Catalog Concentration (% of Total Fair Value). Default 15.0% (Hard FAIL > 30.0%). */
  maxTopCatalogPct?: number;
  currency?: string;
}

export type MusicCatalogCheckKind =
  | "MUS_ROYALTY_NPS"
  | "MUS_VALUATION_YIELD"
  | "MUS_DECAY_LEVERAGE"
  | "MUS_CATALOG_SCHEDULE"
  | "MUS_FORMULA_INTEGRITY";

export interface MusicCatalogCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface MusicCatalogCheck {
  id: string;
  kind: MusicCatalogCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULT" | "YEARS" | "PER_SHARE" | "COUNT";
  detail: string;
  refs: MusicCatalogCellRef[];
}

export interface MusicCatalogAssetRow {
  catalogName: string;
  artist?: string;
  rightsType?: string;
  vintageYear?: number;
  annualNps?: number;
  fairValue?: number;
  multipleX?: number;
  tableIdx?: number;
  ref?: MusicCatalogCellRef;
  npsRef?: MusicCatalogCellRef;
  fvRef?: MusicCatalogCellRef;
}

export interface MusicCatalogMetrics {
  grossRoyaltyRevenue?: number;
  streamingRoyalties?: number;
  performanceRoyalties?: number;
  mechanicalRoyalties?: number;
  syncOtherRoyalties?: number;
  writerRoyaltyPayouts?: number;
  adminSubpubFees?: number;
  netPublishersShare?: number;
  streamingSharePct?: number;
  catalogFairValue?: number;
  npsMultipleX?: number;
  impliedCatalogYieldPct?: number;
  discountRatePct?: number;
  terminalGrowthPct?: number;
  weightedAvgCatalogAgeYrs?: number;
  annualDecayRatePct?: number;
  corporateOpex?: number;
  totalCatalogDebt?: number;
  annualDebtService?: number;
  catalogLtvPct?: number;
  royaltyDscrX?: number;
  cashAndReceivables?: number;
  operativeNav?: number;
  dilutedShares?: number;
  operativeNavPerShare?: number;
  catalogCount: number;
  scheduleSumNps?: number;
  scheduleSumFairValue?: number;
  maxCatalogSharePct?: number;
  maxArtistSharePct?: number;
  musScore: number;
  musGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface MusicCatalogReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: MusicCatalogMetrics;
  catalogs: MusicCatalogAssetRow[];
  checks: MusicCatalogCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: MusicCatalogCellRef;
  rawText?: string;
}

const MUS_PRIMARY_ANCHOR_RE =
  /\bmusic[\s-]+catalog\b|\bnet\s+publisher'?s?\s+share\b|\b(?:publishing|recording|master|music)\s+royalt(?:y|ies)\b|\bmechanical\s+royalt(?:y|ies)\b|\bsync(?:hronization)?\s+(?:&\s+other\s+)?royalt(?:y|ies)\b|\boperative\s+nav\b/i;

const MUS_ANCHOR_PATTERNS: RegExp[] = [
  /\bmusic[\s-]+catalog\b|\bmusic\s+royalt(?:y|ies)\b|\bmusic\s+publishing\b/i,
  /\bnet\s+publisher'?s?\s+share\b|\bnps\s+multiple\b/i,
  /\bstreaming\s+royalt(?:y|ies)\b|\bperformance\s+royalt(?:y|ies)\b/i,
  /\bmechanical\s+royalt(?:y|ies)\b|\bsync(?:hronization)?\s+(?:&\s+other\s+)?royalt(?:y|ies)\b/i,
  /\bwriter\s+(?:\/\s*artist\s+)?royalt(?:y|ies)\b|\bsub[\s-]+publishing\s+fees?\b/i,
  /\bcatalog\s+fair\s+value\b|\boperative\s+nav\b/i,
  /\bcatalog\s+age\b|\bannual\s+(?:catalog\s+)?decay\s+rate\b/i,
  /\broyalty\s+dscr\b|\bcatalog\s+ltv\b/i,
];

const NON_MUS_EXCLUSION_PATTERNS: RegExp[] = [
  /\bequipment[\s-]+lease\b|\bfleet[\s-]+finance\b|\baggregate\s+securitization\s+value\b/i,
  /\blitigation\s+(?:finance|funding|portfolio)\b|\bdamages\s+claimed\b/i,
  /\bmortgage[\s-]+servicing\s+rights?\b|\bmsr\s+valuation\b|\bfhfa\b/i,
  /\bautocall(?:able)?\b|\bequity[\s-]+linked\s+note|\bknock[\s-]+in\s+barrier\b/i,
  /\btimberland\b|\btimo\b|\bstanding\s+timber\b|\bstumpage\b/i,
  /\bcatastrophe\s+bond\b|\bcat\s+bond\b|\bstudent\s+loan\b|\bcredit\s+card\s+master\s+trust\b/i,
  /\bpharma\s+royalt|\brnpv\b|\bfda\s+approval\b|\bsaas\s+arr\b|\bproof[\s-]+of[\s-]+reserves\b/i,
  /\bnet\s+smelter\s+return\b|\bnsr\s+royalt(?:y|ies)\b|\b(?:gold|silver|copper|mining|mineral|oil\s*(?:&|and)\s*gas)\s+(?:mining\s+)?royalt(?:y|ies)\b|\bmining\s+royalty\b/i,
  /\bwhole[\s-]+business\s+securitiz|\bfranchise\s+wbs\b|\bmedia\s+ip\s+wbs\b|\bfilm\s+library\b|\bsncf\b/i,
];

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out || "A";
}

function ccySymbol(ccy: string): string {
  if (ccy === "USD") return "$";
  if (ccy === "EUR") return "€";
  if (ccy === "GBP") return "£";
  if (ccy === "JPY") return "¥";
  if (ccy === "CAD") return "C$";
  if (ccy === "AUD") return "A$";
  if (ccy === "NZD") return "NZ$";
  if (ccy === "HKD") return "HK$";
  if (ccy === "SGD") return "S$";
  return `${ccy} `;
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

function fmtPct(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(2)}%`;
}

function fmtMult(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(2)}x`;
}

function fmtYrs(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(1)} yrs`;
}

function fmtPerShare(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  return `${v < 0 ? "-" : ""}${sym}${Math.abs(v).toFixed(2)}/sh`;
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

function getNumericCellMeta(
  cell: XlsxCellModel | undefined,
  isYears = false,
): { value: number; isBps: boolean; inlineSuffixScaled: boolean } | undefined {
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
    if (isYears) {
      const mYr = cleaned.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:y|yr|yrs|years?)$/i);
      if (mYr) return { value: Number(mYr[1]), isBps: false, inlineSuffixScaled: false };
      const mMo = cleaned.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:m|mo|mos|months?)$/i);
      if (mMo) return { value: Number(mMo[1]) / 12, isBps: false, inlineSuffixScaled: false };
    }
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

const CCY_TOK = `(?:(?:us|ca|au|nz|hk|s)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|hkd|sgd|chf|jpy|inr|krw|sek|nok|dkk|cny|zar|brl|mxn|twd|pln|aed|sar)`;

function detectLabelScale(label: string): number | undefined {
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:billions?|bn|b)\\s*\\)|\\b(?:in\\s+billions?)\\b`, "i").test(label)) {
    return 1_000_000_000;
  }
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:millions?|mm|m)\\s*\\)|\\b(?:in\\s+millions?)\\b`, "i").test(label)) {
    return 1_000_000;
  }
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:thousands?|000s?|k)\\s*\\)|\\b(?:in\\s+thousands?)\\b`, "i").test(label)) {
    return 1_000;
  }
  if (new RegExp(`\\(\\s*${CCY_TOK}\\s*\\)`, "i").test(label)) {
    return 1;
  }
  return undefined;
}

function detectSheetScale(sheet: XlsxSheetModel): number {
  const maxR = Math.min(sheet.rowCount, 6);
  const maxC = Math.min(sheet.colCount, 6);
  const checkText = (txt: string): number | undefined => {
    const clean = txt.trim();
    if (!clean || clean.length > 140) return undefined;
    if (/\b(?:thousands?|millions?|billions?)\s+of\s+(?:songs?|tracks?|streams?|works?|catalogs?)\b/i.test(clean)) return undefined;
    const detected = detectScaleBanner(clean);
    if (detected && detected > 1n) return Number(detected);
    const lblSc = detectLabelScale(clean);
    return lblSc && lblSc > 1 ? lblSc : undefined;
  };
  for (let r = 1; r <= maxR; r++) {
    const colA = parseCellRawString(sheet.cells.get(`A${r}`));
    const colAIsField = Boolean(colA && matchMusField(colA) !== null);
    for (let c = 1; c <= maxC; c++) {
      if (colAIsField && (c === 1 || r > 1)) continue;
      const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      const sc = checkText(s);
      if (sc) return sc;
    }
  }
  return 1;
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

function normalizePctValue(
  rawVal: number,
  excelPctFmt: boolean,
  litPctStr: boolean,
  isBps: boolean,
  usesDecimalRatio: boolean,
): number {
  if (isBps) return rawVal / 100;
  if (excelPctFmt) return rawVal * 100;
  if (litPctStr) return rawVal;
  if (usesDecimalRatio && Math.abs(rawVal) <= 2.5) return rawVal * 100;
  return rawVal;
}

type FieldKey =
  | "grossRoyaltyRevenue"
  | "streamingRoyalties"
  | "performanceRoyalties"
  | "mechanicalRoyalties"
  | "syncOtherRoyalties"
  | "writerRoyaltyPayouts"
  | "adminSubpubFees"
  | "netPublishersShare"
  | "streamingSharePct"
  | "catalogFairValue"
  | "npsMultipleX"
  | "impliedCatalogYieldPct"
  | "discountRatePct"
  | "terminalGrowthPct"
  | "weightedAvgCatalogAgeYrs"
  | "annualDecayRatePct"
  | "corporateOpex"
  | "totalCatalogDebt"
  | "annualDebtService"
  | "catalogLtvPct"
  | "royaltyDscrX"
  | "cashAndReceivables"
  | "operativeNav"
  | "dilutedShares"
  | "operativeNavPerShare";

const MONEY_KEYS = new Set<FieldKey>([
  "grossRoyaltyRevenue",
  "streamingRoyalties",
  "performanceRoyalties",
  "mechanicalRoyalties",
  "syncOtherRoyalties",
  "writerRoyaltyPayouts",
  "adminSubpubFees",
  "netPublishersShare",
  "catalogFairValue",
  "corporateOpex",
  "totalCatalogDebt",
  "annualDebtService",
  "cashAndReceivables",
  "operativeNav",
]);

const PCT_KEYS = new Set<FieldKey>([
  "streamingSharePct",
  "impliedCatalogYieldPct",
  "discountRatePct",
  "terminalGrowthPct",
  "annualDecayRatePct",
  "catalogLtvPct",
]);

const MULT_KEYS = new Set<FieldKey>(["npsMultipleX", "royaltyDscrX"]);

function matchMusField(label: string): { key: FieldKey } | null {
  const l = label.toLowerCase().replace(/\s+/g, " ").trim();
  if (!l || l.length > 140) return null;
  if (/\b(?:minimum|min|maximum|max|target|covenant|ceiling|floor|limit|policy\s+cap|required)\b/i.test(l)) {
    return null;
  }

  const hasMoneyHint =
    new RegExp(`\\b(?:amount|dollars?|balance|in\\s+(?:millions?|thousands?|billions?))\\b|\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:mm?|bn?|k|millions?|thousands?|billions?)?\\s*\\)`, "i").test(l);
  const hasPctOrBps = /%|\b(?:pct|percent|bps|ratio|rate|share(?!\s*$))\b/i.test(l);

  // Per-share, Multiples, Percentages & Years FIRST!
  if (/\b(?:operative\s+nav\s+per\s+share|nav\s+per\s+share|nav\s*\/\s*sh(?:are)?)\b/i.test(l)) {
    return { key: "operativeNavPerShare" };
  }
  if (/\b(?:diluted\s+shares?|common\s+shares?\s+outstanding|weighted[\s-]+(?:average|avg\.?)\s+shares?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "dilutedShares" };
  }
  if (/\b(?:(?:catalog\s+|valuation\s+)?nps\s+multiple|catalog\s+valuation\s+multiple|fv\s*\/\s*nps(?:\s+multiple)?)\b/i.test(l) && !hasMoneyHint) {
    return { key: "npsMultipleX" };
  }
  if (/\b(?:royalty\s+dscr|catalog\s+dscr|debt\s+service\s+coverage(?:\s+ratio)?)\b/i.test(l) && !hasMoneyHint) {
    return { key: "royaltyDscrX" };
  }
  if (/\b(?:streaming\s+(?:mix|share)|streaming\s+%\s*of\s*royalt(?:y|ies))\b/i.test(l) && !hasMoneyHint) {
    return { key: "streamingSharePct" };
  }
  if (/\b(?:implied\s+catalog\s+yield|catalog\s+(?:cash\s+)?yield|nps\s+yield)\b/i.test(l) && !hasMoneyHint) {
    return { key: "impliedCatalogYieldPct" };
  }
  if (/\b(?:dcf\s+discount\s+rate|catalog\s+discount\s+rate|valuation\s+discount\s+rate|\bwacc\b)\b/i.test(l) && !hasMoneyHint) {
    return { key: "discountRatePct" };
  }
  if (/\b(?:terminal\s+growth\s+rate|perpetual\s+growth\s+rate)\b/i.test(l) && !hasMoneyHint) {
    return { key: "terminalGrowthPct" };
  }
  if (/\b(?:weighted[\s-]+(?:average|avg\.?)\s+catalog\s+age|average\s+catalog\s+age|catalog\s+age)\b/i.test(l) && !hasMoneyHint) {
    return { key: "weightedAvgCatalogAgeYrs" };
  }
  if (/\b(?:annual\s+(?:catalog\s+)?decay\s+rate|catalog\s+decay\s+rate|royalty\s+decay\s+rate)\b/i.test(l) && !hasMoneyHint) {
    return { key: "annualDecayRatePct" };
  }
  if (/\b(?:catalog\s+ltv|securitization\s+ltv|loan[\s-]+to[\s-]+value|debt[\s-]+to[\s-]+catalog\s+value)\b/i.test(l) && !hasMoneyHint) {
    return { key: "catalogLtvPct" };
  }

  // Monetary Royalty, NPS, Valuation, Debt & NAV lines
  if (/\b(?:gross\s+royalty\s+revenue|total\s+gross\s+royalt(?:y|ies)|gross\s+catalog\s+revenue)\b/i.test(l) && !hasPctOrBps) {
    return { key: "grossRoyaltyRevenue" };
  }
  if (/\b(?:streaming\s+royalt(?:y|ies)|digital\s+streaming\s+royalt(?:y|ies))\b/i.test(l) && !hasPctOrBps) {
    return { key: "streamingRoyalties" };
  }
  if (/\b(?:performance\s+royalt(?:y|ies)|public\s+performance\s+royalt(?:y|ies))\b/i.test(l) && !hasPctOrBps) {
    return { key: "performanceRoyalties" };
  }
  if (/\b(?:mechanical\s+royalt(?:y|ies))\b/i.test(l) && !hasPctOrBps) {
    return { key: "mechanicalRoyalties" };
  }
  if (/\b(?:sync(?:hronization)?\s*(?:&|and)?\s*other\s+royalt(?:y|ies)|sync(?:hronization)?\s+royalt(?:y|ies))\b/i.test(l) && !hasPctOrBps) {
    return { key: "syncOtherRoyalties" };
  }
  if (/\b(?:writer\s*(?:\/\s*artist\s*)?royalt(?:y|ies)(?:\s+payouts?)?|songwriter\s+royalt(?:y|ies)(?:\s+payouts?)?|artist\s+royalt(?:y|ies)(?:\s+payouts?)?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "writerRoyaltyPayouts" };
  }
  if (/\b(?:admin(?:istration)?\s*(?:&|and|\/)\s*sub[\s-]+publishing\s+fees?|sub[\s-]+publishing\s+fees?|royalty\s+admin(?:istration)?\s+fees?|admin(?:istration)?\s+fees?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "adminSubpubFees" };
  }
  if (/\b(?:net\s+publisher'?s?\s+share(?:\s*\(\s*nps\s*\))?|annual\s+nps|catalog\s+nps)\b/i.test(l) && !/%|\b(?:pct|percent|bps|multiple|yield)\b/i.test(l)) {
    return { key: "netPublishersShare" };
  }
  if (/\b(?:(?:total\s+)?catalog\s+fair\s+value|portfolio\s+catalog\s+value|independent\s+catalog\s+valuation)\b/i.test(l) && !hasPctOrBps) {
    return { key: "catalogFairValue" };
  }
  if (/\b(?:corporate\s+opex|operating\s+expenses?|g&a\s+expenses?|fund\s+management\s+fees?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "corporateOpex" };
  }
  if (/\b(?:annual\s+debt\s+service|total\s+(?:catalog\s+)?debt\s+service|cash\s+debt\s+service)\b/i.test(l) && !hasPctOrBps) {
    return { key: "annualDebtService" };
  }
  if (/\b(?:total\s+catalog\s+debt|securitized\s+royalty\s+debt|catalog\s+credit\s+facility|total\s+debt)(?!\s+service\b)\b/i.test(l) && !hasPctOrBps) {
    return { key: "totalCatalogDebt" };
  }
  if (/\b(?:cash\s*(?:&|and)\s*(?:royalty\s+)?receivables?|unrestricted\s+cash\s*(?:&|and)\s*receivables?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "cashAndReceivables" };
  }
  if (/\b(?:operative\s+nav|total\s+operative\s+nav|catalog\s+nav)\b/i.test(l) && !hasPctOrBps && !/\bper\s+share\b/i.test(l)) {
    return { key: "operativeNav" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|catalog|sub[\s-]*)?\s*total\b.*|consolidated\s+total\b.*|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  catalogs: MusicCatalogAssetRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: MusicCatalogCellRef[];
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: MusicCatalogAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const catalogs: MusicCatalogAssetRow[] = [];
  const formulaErrors: MusicCatalogCellRef[] = [];
  const warnings: string[] = [];
  let periodLabel = "Current";
  let currency = opts.currency?.toUpperCase() || "";
  let allText = `${wb.fileName} `;
  let structuralText = "";
  let hiddenSkipped = 0;
  let staleCount = 0;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) {
      hiddenSkipped++;
      continue;
    }
    allText += `${sheet.name} `;
    structuralText += `${sheet.name} `;
    for (const cell of sheet.cells.values()) {
      const s = parseCellRawString(cell);
      if (s && s.length < 200) allText += `${s} `;
      if (s && s.length <= 80 && (cell.col === 1 || cell.row <= 3)) {
        structuralText += `${s} `;
      }
    }
  }
  if (hiddenSkipped > 0) {
    warnings.push(`Skipped ${hiddenSkipped} hidden workbook sheet${hiddenSkipped === 1 ? "" : "s"} from Music-Catalog extraction.`);
  }
  const anchorHits = MUS_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = MUS_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitMusicTitle = /\bmusic[\s-]+catalog\b|\bmusic\s+(?:royalty|publishing)\s+(?:fund|trust|portfolio|valuation)\b|\bsong\s+rights?\b|\bmaster\s+recording\s+(?:catalog|fund|portfolio|valuation)\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_MUS_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitMusicTitle;
  if (!currency) currency = detectCurrency(allText, "USD");

  let primarySheetScale = 1;
  for (const s of wb.sheets) {
    if (s.hidden) continue;
    const sc = detectSheetScale(s);
    if (sc > 1) {
      primarySheetScale = sc;
      break;
    }
  }

  const seenCatSigs = new Set<string>();
  let catTblIdx = 0;
  const LOW_RATE_KEYS = new Set<FieldKey>(["terminalGrowthPct", "annualDecayRatePct"]);

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    const ownScale = detectSheetScale(sheet);
    const sheetScale = ownScale > 1 ? ownScale : primarySheetScale;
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

    let decVotes = 0;
    let wholeVotes = 0;
    for (let r = 1; r <= maxR; r++) {
      const lbl = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!lbl) continue;
      const m = matchMusField(lbl);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const explicitPct = /%|\b(?:pct|percent)\b/i.test(lbl);
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta || meta.isBps || isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        if (explicitPct) wholeVotes++;
        else if (Math.abs(meta.value) > 0 && Math.abs(meta.value) < (LOW_RATE_KEYS.has(m.key) ? 0.25 : 1.0)) decVotes++;
        else if (Math.abs(meta.value) >= 1.0 && Math.abs(meta.value) <= 500) wholeVotes++;
        break;
      }
    }
    const sheetUsesDec = decVotes > wholeVotes && decVotes > 0;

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
      const matched = matchMusField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const meta = getNumericCellMeta(cell, matched.key === "weightedAvgCatalogAgeYrs");
        if (!meta) continue;
        if (r === 1 && sheetScale === 1 && ownScale === 1 && MONEY_KEYS.has(matched.key) && Number.isInteger(meta.value) && meta.value >= 1900 && meta.value <= 2100 && !detectLabelScale(label)) {
          continue;
        }
        const excelPct = isExcelNumericPercentFormat(cell);
        const litPct = isLiteralPercentString(cell);
        let val = meta.value;
        if (MONEY_KEYS.has(matched.key)) {
          val = scaleMoneyValue(val, label, rawText, sheetScale, meta.inlineSuffixScaled);
        } else if (matched.key === "dilutedShares") {
          // Shares inherit label scale (in millions/thousands) or sheetScale if small (<10000) under $M banner!
          const lblSc = detectLabelScale(label);
          if (!meta.inlineSuffixScaled) {
            if (lblSc !== undefined) val = val * lblSc;
            else if (sheetScale > 1 && Math.abs(val) < 10_000) val = val * sheetScale;
          }
        } else if (PCT_KEYS.has(matched.key)) {
          const explicitPct = /%|\b(?:pct|percent)\b/i.test(label);
          val = normalizePctValue(val, excelPct, litPct, meta.isBps, explicitPct ? false : sheetUsesDec);
        } else if (MULT_KEYS.has(matched.key) && excelPct) {
          val = meta.value;
        }
        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
        };
        break;
      }
    }

    // Pass 2: Multi-Catalog / Artist Valuation Schedule
    for (let r = 1; r <= maxR; r++) {
      let catCol = -1;
      let artCol = -1;
      let rightsCol = -1;
      let vintCol = -1;
      let npsCol = -1;
      let fvCol = -1;
      let multCol = -1;
      let npsHdr = "";
      let fvHdr = "";

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (catCol < 0 && /^(?:catalog|catalog\s+name|song\s+catalog|asset|title|portfolio\s+catalog)$/i.test(h)) catCol = c;
        else if (artCol < 0 && /^(?:artist|songwriter|writer|creator|composer|band)$/i.test(h)) artCol = c;
        else if (rightsCol < 0 && /^(?:rights|rights\s+type|copyright\s+type|type)$/i.test(h)) rightsCol = c;
        else if (vintCol < 0 && /^(?:vintage|vintage\s+year|release\s+year|year)$/i.test(h)) vintCol = c;
        else if (multCol < 0 && /\b(?:multiple|nps\s+multiple|fv\s*\/\s*nps)\b/i.test(h)) {
          multCol = c;
        } else if (npsCol < 0 && /\b(?:nps|net\s+publisher'?s?\s+share|annual\s+royalt(?:y|ies))\b/i.test(h) && !/%|\bpct|multiple|fv\s*\/\s*nps\b/i.test(h)) {
          npsCol = c;
          npsHdr = h;
        } else if (fvCol < 0 && /\b(?:fair\s+value|valuation|catalog\s+value|fv)\b/i.test(h) && !/%|\bpct|multiple|fv\s*\/\s*nps\b/i.test(h)) {
          fvCol = c;
          fvHdr = h;
        }
      }

      if (catCol > 0 && fvCol > 0 && npsCol > 0) {
        const parsed: MusicCatalogAssetRow[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nm = parseCellRawString(sheet.cells.get(`${colToLetter(catCol)}${rr}`));
          if (!nm || isSummaryRowLabel(nm)) break;
          const npsAddr = `${colToLetter(npsCol)}${rr}`;
          const fvAddr = `${colToLetter(fvCol)}${rr}`;
          const npsCell = sheet.cells.get(npsAddr);
          const fvCell = sheet.cells.get(fvAddr);
          const npsMeta = getNumericCellMeta(npsCell);
          const fvMeta = getNumericCellMeta(fvCell);
          if (!npsMeta || !fvMeta) continue;
          const annualNps = scaleMoneyValue(npsMeta.value, npsHdr, parseCellRawString(npsCell), sheetScale, npsMeta.inlineSuffixScaled);
          const fairValue = scaleMoneyValue(fvMeta.value, fvHdr, parseCellRawString(fvCell), sheetScale, fvMeta.inlineSuffixScaled);
          let vintageYear: number | undefined;
          if (vintCol > 0) {
            const vm = getNumericCellMeta(sheet.cells.get(`${colToLetter(vintCol)}${rr}`));
            if (vm && Number.isInteger(vm.value) && vm.value >= 1900 && vm.value <= 2100) vintageYear = vm.value;
          }
          let multipleX: number | undefined;
          if (multCol > 0) {
            const mm = getNumericCellMeta(sheet.cells.get(`${colToLetter(multCol)}${rr}`));
            if (mm) multipleX = mm.value;
          }
          parsed.push({
            catalogName: nm,
            artist: artCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(artCol)}${rr}`)) || undefined : undefined,
            rightsType: rightsCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(rightsCol)}${rr}`)) || undefined : undefined,
            vintageYear,
            annualNps,
            fairValue,
            multipleX,
            tableIdx: catTblIdx,
            ref: { sheet: sheet.name, address: fvAddr, label: `${nm} Fair Value`, sourceKind: "xlsx" },
            npsRef: { sheet: sheet.name, address: npsAddr, label: `${nm} NPS`, sourceKind: "xlsx" },
            fvRef: { sheet: sheet.name, address: fvAddr, label: `${nm} Fair Value`, sourceKind: "xlsx" },
          });
        }
        if (parsed.length > 0) {
          const sig = parsed
            .map((x) => `${x.catalogName.toLowerCase()}:${(x.artist ?? "").toLowerCase()}:${(x.rightsType ?? "").toLowerCase()}:${x.vintageYear ?? ""}:${Math.round(x.annualNps ?? 0)}:${Math.round(x.fairValue ?? 0)}`)
            .sort()
            .join("|");
          if (!seenCatSigs.has(sig)) {
            seenCatSigs.add(sig);
            catalogs.push(...parsed);
            catTblIdx++;
          } else {
            warnings.push(`Skipped duplicate music catalog schedule on sheet '${sheet.name}' (already extracted).`);
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }

  return { fields, catalogs, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: MusicCatalogAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const catalogs: MusicCatalogAssetRow[] = [];
  const warnings: string[] = [];
  let allText = `${pdf.fileName} `;
  let structuralText = "";
  for (const t of pdf.tables) {
    allText += `${t.title ?? ""} ${t.bannerText ?? ""} ${t.headers.join(" ")} `;
    structuralText += `${t.title ?? ""} ${t.headers.join(" ")} `;
    for (const r of t.rows) {
      allText += `${r.label} `;
      if (r.label.length <= 80) structuralText += `${r.label} `;
    }
  }
  for (const nc of pdf.narrativeClaims) {
    allText += `${nc.label} ${nc.contextSnippet} `;
    if (nc.label.length <= 80) structuralText += `${nc.label} `;
  }
  const anchorHits = MUS_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = MUS_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitMusicTitle = /\bmusic[\s-]+catalog\b|\bmusic\s+(?:royalty|publishing)\s+(?:fund|trust|portfolio|valuation)\b|\bsong\s+rights?\b|\bmaster\s+recording\s+(?:catalog|fund|portfolio|valuation)\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_MUS_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitMusicTitle;
  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d)\b/i);
  if (pm) periodLabel = pm[1]!;

  const LOW_RATE_KEYS = new Set<FieldKey>(["terminalGrowthPct", "annualDecayRatePct"]);
  const seenPdfSigs = new Set<string>();
  let pdfTblIdx = 0;

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = Number(t.bannerScale || 1n);
    const headers = t.headers.map((h) => h.trim());
    const npsCol = headers.findIndex((h) => /\b(?:nps|net\s+publisher'?s?\s+share)\b/i.test(h) && !/%|\bpct|multiple|fv\s*\/\s*nps\b/i.test(h));
    const fvCol = headers.findIndex((h) => /\b(?:fair\s+value|valuation|catalog\s+value|fv)\b/i.test(h) && !/%|\bpct|multiple|fv\s*\/\s*nps\b/i.test(h));
    if (npsCol >= 0 && fvCol >= 0) {
      const explicitNpsSc = detectLabelScale(headers[npsCol]!);
      const explicitFvSc = detectLabelScale(headers[fvCol]!);
      const parsed: MusicCatalogAssetRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;
        const nc = row.cells.find((c) => c.colIndex === npsCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        const fc = row.cells.find((c) => c.colIndex === fvCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        if (!nc || !fc) continue;
        let annualNps: number;
        if (nc.scaleSource === "banner" && explicitNpsSc !== undefined && explicitNpsSc !== tblScale) {
          annualNps = (Number(nc.parsed.displayedValueMicro) / 1_000_000) * explicitNpsSc;
        } else {
          annualNps = Number(nc.parsed.valueMicro) / 1_000_000;
          if (nc.parsed.scaleMultiplier <= 1n) annualNps = scaleMoneyValue(annualNps, headers[npsCol]!, nc.rawText, tblScale, false);
        }
        let fairValue: number;
        if (fc.scaleSource === "banner" && explicitFvSc !== undefined && explicitFvSc !== tblScale) {
          fairValue = (Number(fc.parsed.displayedValueMicro) / 1_000_000) * explicitFvSc;
        } else {
          fairValue = Number(fc.parsed.valueMicro) / 1_000_000;
          if (fc.parsed.scaleMultiplier <= 1n) fairValue = scaleMoneyValue(fairValue, headers[fvCol]!, fc.rawText, tblScale, false);
        }
        parsed.push({
          catalogName: lbl,
          annualNps,
          fairValue,
          tableIdx: pdfTblIdx,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${fvCol + 1}`, label: `${lbl} Fair Value`, sourceKind: "pdf" },
          npsRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${npsCol + 1}`, label: `${lbl} NPS`, sourceKind: "pdf" },
          fvRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${fvCol + 1}`, label: `${lbl} Fair Value`, sourceKind: "pdf" },
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.catalogName.toLowerCase()}:${Math.round(x.annualNps ?? 0)}:${Math.round(x.fairValue ?? 0)}`).sort().join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          catalogs.push(...parsed);
          pdfTblIdx++;
        }
      }
      continue;
    }

    let pdfDec = 0;
    let pdfWhole = 0;
    for (const row of t.rows) {
      const m = matchMusField(row.label);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const c0 = row.cells[0];
      if (!c0 || c0.parsed.isPercent || c0.parsed.isBps) continue;
      if (/%|\b(?:pct|percent)\b/i.test(row.label)) {
        pdfWhole++;
        continue;
      }
      const rawV = Number((c0.scaleSource === "banner" ? c0.parsed.displayedValueMicro : c0.parsed.valueMicro)) / 1_000_000;
      if (Math.abs(rawV) > 0 && Math.abs(rawV) < (LOW_RATE_KEYS.has(m.key) ? 0.25 : 1.0)) pdfDec++;
      else if (Math.abs(rawV) >= 1.0 && Math.abs(rawV) <= 500) pdfWhole++;
    }
    const pdfUsesDec = pdfDec > 0 && pdfDec > pdfWhole;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const matched = matchMusField(row.label);
      if (!matched || fields[matched.key]) continue;
      const isMoney = MONEY_KEYS.has(matched.key);
      const isPerShare = matched.key === "operativeNavPerShare";
      const cand = row.cells.find((c) => {
        if (!c.parsed) return false;
        return isMoney || isPerShare
          ? !c.parsed.isPercent && !c.parsed.isBps
          : !(c.parsed.currency && !c.parsed.isPercent && !c.parsed.isBps);
      });
      if (!cand) continue;
      const explicitSc = isMoney ? detectLabelScale(row.label) : undefined;
      let v: number;
      if (isMoney && cand.scaleSource === "banner" && explicitSc !== undefined && explicitSc !== tblScale) {
        v = (Number(cand.parsed.displayedValueMicro) / 1_000_000) * explicitSc;
      } else {
        v = Number((!isMoney && cand.scaleSource === "banner" ? cand.parsed.displayedValueMicro : cand.parsed.valueMicro)) / 1_000_000;
      }
      if (isMoney) {
        if (cand.parsed.scaleMultiplier <= 1n) v = scaleMoneyValue(v, row.label, cand.rawText, tblScale, false);
      } else if (matched.key === "dilutedShares") {
        const lblSc = detectLabelScale(row.label);
        if (cand.scaleSource === "banner") {
          if (lblSc !== undefined) v = v * lblSc;
          else if (tblScale > 1 && Math.abs(v) < 10_000) v = v * tblScale;
        } else if (cand.parsed.scaleMultiplier <= 1n) {
          if (lblSc !== undefined) v = v * lblSc;
          else if (tblScale > 1 && Math.abs(v) < 10_000) v = v * tblScale;
        }
      } else if (PCT_KEYS.has(matched.key)) {
        const explicitPct = /%|\b(?:pct|percent)\b/i.test(row.label);
        v = normalizePctValue(v, false, cand.parsed.isPercent, cand.parsed.isBps, explicitPct ? false : pdfUsesDec);
      }
      fields[matched.key] = {
        value: v,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cand.colIndex + 1}`, label: row.label, sourceKind: "pdf" },
        rawText: cand.rawText,
      };
    }
  }

  for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
    const nc = pdf.narrativeClaims[ni]!;
    const matched = matchMusField(nc.label);
    if (!matched || fields[matched.key]) continue;
    let v = Number(nc.parsed.valueMicro) / 1_000_000;
    if (PCT_KEYS.has(matched.key)) {
      v = normalizePctValue(v, false, nc.parsed.isPercent, nc.parsed.isBps, false);
    }
    fields[matched.key] = {
      value: v,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim-${ni + 1}`, label: nc.label, sourceKind: "pdf" },
      rawText: nc.rawText,
    };
  }

  return { fields, catalogs, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

export function runMusicCatalogAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: MusicCatalogAuditOptions = {},
): MusicCatalogReport {
  const finiteOpt = (v: number | undefined, def: number): number => (v !== undefined && Number.isFinite(v) ? v : def);
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 50_000));
  const pctTol = Math.max(0.01, finiteOpt(opts.pctTolerance, 0.25));
  const maxNpsMultipleX = Math.max(5, Math.min(25, finiteOpt(opts.maxNpsMultipleX, 18.0)));
  const minCatalogAgeYrs = Math.max(5, Math.min(25, finiteOpt(opts.minCatalogAgeYrs, 10.0)));
  const maxCatalogLtvPct = Math.max(10, Math.min(65, finiteOpt(opts.maxCatalogLtvPct, 45.0)));
  const maxTopCatalogPct = Math.max(5, Math.min(30, finiteOpt(opts.maxTopCatalogPct, 15.0)));

  const extracted = isWorkbook(source) ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, catalogs, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = extracted;
  const sourceName = source.fileName;
  const checks: MusicCatalogCheck[] = [];

  if (!hasDomainAnchor || hasExclusionSignal || (Object.keys(f).length < 3 && catalogs.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { catalogCount: catalogs.length, musScore: 0, musGrade: "N/A" },
      catalogs,
      checks: [],
      warnings: [
        ...warnings,
        hasExclusionSignal
          ? "Workbook belongs to a non-Music-Catalog domain (strict exclusion active)."
          : "No Institutional Music-Catalog / Publishing & Streaming Royalty valuation schedule detected.",
      ],
    };
  }

  // MUS-ERR: Formula Error Integrity Gate
  if (formulaErrors.length > 0) {
    checks.push({
      id: "MUS-ERR",
      kind: "MUS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors on Music-Catalog Valuation Sheets",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `${formulaErrors.length} formula error cell${formulaErrors.length === 1 ? "" : "s"} detected (${formulaErrors.slice(0, 5).map((r) => `${r.sheet}!${r.address}:${r.label}`).join(", ")}).`,
      refs: formulaErrors.slice(0, 10),
    });
  }

  const grossRev = f.grossRoyaltyRevenue?.value;
  const streaming = f.streamingRoyalties?.value;
  const perf = f.performanceRoyalties?.value;
  const mech = f.mechanicalRoyalties?.value;
  const sync = f.syncOtherRoyalties?.value;
  const writerPay = f.writerRoyaltyPayouts !== undefined ? Math.abs(f.writerRoyaltyPayouts.value) : undefined;
  const adminFee = f.adminSubpubFees !== undefined ? Math.abs(f.adminSubpubFees.value) : undefined;
  const nps = f.netPublishersShare?.value;
  const repStreamSh = f.streamingSharePct?.value;
  const catFv = f.catalogFairValue?.value;
  const repMult = f.npsMultipleX?.value;
  const repYield = f.impliedCatalogYieldPct?.value;
  const discRate = f.discountRatePct?.value;
  const termG = f.terminalGrowthPct?.value;
  const catAge = f.weightedAvgCatalogAgeYrs?.value;
  const decay = f.annualDecayRatePct?.value;
  const corpOpex = f.corporateOpex !== undefined ? Math.abs(f.corporateOpex.value) : undefined;
  const debt = f.totalCatalogDebt !== undefined ? Math.abs(f.totalCatalogDebt.value) : undefined;
  const debtSvc = f.annualDebtService !== undefined ? Math.abs(f.annualDebtService.value) : undefined;
  const repLtv = f.catalogLtvPct?.value;
  const repDscr = f.royaltyDscrX?.value;
  const cashRec = f.cashAndReceivables?.value;
  const opNav = f.operativeNav?.value;
  const shares = f.dilutedShares?.value;
  const repNavPs = f.operativeNavPerShare?.value;

  // MUS-NEG: Non-negative & bounded sanity guards (deduction/outflow items allow negative sign convention)
  const negItems: Array<{ name: string; val: number; ref: MusicCatalogCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Gross Royalty Revenue", f.grossRoyaltyRevenue, false],
    ["Streaming Royalties", f.streamingRoyalties, false],
    ["Performance Royalties", f.performanceRoyalties, false],
    ["Mechanical Royalties", f.mechanicalRoyalties, false],
    ["Sync & Other Royalties", f.syncOtherRoyalties, false],
    ["Net Publisher's Share (NPS)", f.netPublishersShare, false],
    ["Catalog Fair Value", f.catalogFairValue, true],
    ["NPS Multiple (x)", f.npsMultipleX, false],
    ["Implied Catalog Yield (%)", f.impliedCatalogYieldPct, false],
    ["Discount Rate (%)", f.discountRatePct, true],
    ["Weighted-Avg Catalog Age (Yrs)", f.weightedAvgCatalogAgeYrs, true],
    ["Catalog LTV (%)", f.catalogLtvPct, false],
    ["Royalty DSCR (x)", f.royaltyDscrX, false],
    ["Cash & Receivables", f.cashAndReceivables, false],
    ["Diluted Shares", f.dilutedShares, true],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (!Number.isFinite(fld.value) || (strictPos ? fld.value <= 0 : fld.value < 0))) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  if (f.terminalGrowthPct && (!Number.isFinite(f.terminalGrowthPct.value) || f.terminalGrowthPct.value < -20 || f.terminalGrowthPct.value > 25)) {
    negItems.push({ name: "Terminal Growth Rate (%)", val: f.terminalGrowthPct.value, ref: f.terminalGrowthPct.ref });
  }
  for (const [label, fld] of [
    ["Streaming Share (%)", f.streamingSharePct],
    ["Annual Decay Rate (%)", f.annualDecayRatePct],
  ] as Array<[string, ExtractedField | undefined]>) {
    if (fld && (!Number.isFinite(fld.value) || fld.value < 0 || fld.value > 100) && !negItems.some((x) => x.ref === fld.ref)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const c of catalogs) {
    if (c.annualNps !== undefined && c.annualNps < 0 && c.npsRef) negItems.push({ name: `${c.catalogName} NPS`, val: c.annualNps, ref: c.npsRef });
    if (c.fairValue !== undefined && c.fairValue < 0 && c.fvRef) negItems.push({ name: `${c.catalogName} Fair Value`, val: c.fairValue, ref: c.fvRef });
    if (c.multipleX !== undefined && c.multipleX < 0 && c.ref) negItems.push({ name: `${c.catalogName} Multiple`, val: c.multipleX, ref: c.ref });
  }
  if (negItems.length > 0) {
    checks.push({
      id: "MUS-NEG",
      kind: "MUS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative Royalties, NPS, Catalog Fair Value, Age, Debt & Share Bounds",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // MUS-01: Gross Royalty Revenue = Streaming + Performance + Mechanical + Sync & Other
  const revParts = [streaming, perf, mech, sync].filter((x) => x !== undefined);
  if (grossRev !== undefined && revParts.length >= 2) {
    const expGross = (streaming ?? 0) + (perf ?? 0) + (mech ?? 0) + (sync ?? 0);
    const diff = Math.abs(grossRev - expGross);
    const tol = Math.max(matDollars, grossRev * 0.002);
    checks.push({
      id: "MUS-01",
      kind: "MUS_ROYALTY_NPS",
      category: "Gross Royalties & Net Publisher's Share (NPS)",
      title: "Gross Royalty Revenue = Streaming + Performance + Mechanical + Sync & Other",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expGross,
      actualValue: grossRev,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Gross Royalty Revenue (${fmtMoney(grossRev, currency)}) ties to component royalty streams (${fmtMoney(expGross, currency)}).`
          : `GROSS ROYALTY BRIDGE BREAK: Reported (${fmtMoney(grossRev, currency)}) vs sum of streams (${fmtMoney(expGross, currency)}).`,
      refs: [f.grossRoyaltyRevenue!.ref, f.streamingRoyalties?.ref, f.performanceRoyalties?.ref, f.mechanicalRoyalties?.ref, f.syncOtherRoyalties?.ref].filter(Boolean) as MusicCatalogCellRef[],
    });
  }

  // MUS-02: Net Publisher's Share (NPS) = Gross Royalty Revenue − Writer Payouts − Admin/Sub-Publishing Fees
  if (nps !== undefined && grossRev !== undefined && (writerPay !== undefined || adminFee !== undefined)) {
    const expNps = grossRev - (writerPay ?? 0) - (adminFee ?? 0);
    const diff = Math.abs(nps - expNps);
    const tol = Math.max(matDollars, Math.abs(grossRev) * 0.002);
    checks.push({
      id: "MUS-02",
      kind: "MUS_ROYALTY_NPS",
      category: "Gross Royalties & Net Publisher's Share (NPS)",
      title: "Net Publisher's Share (NPS) = Gross Royalties − Writer Payouts − Admin / Sub-Pub Fees",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expNps,
      actualValue: nps,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `NPS (${fmtMoney(nps, currency)}) ties to Gross (${fmtMoney(grossRev, currency)}) − Writer/Admin deductions (${fmtMoney(expNps, currency)}).`
          : `NPS WATERFALL BREAK: Reported NPS (${fmtMoney(nps, currency)}) vs Gross − Payouts/Admin (${fmtMoney(expNps, currency)}).`,
      refs: [f.netPublishersShare!.ref, f.grossRoyaltyRevenue!.ref, f.writerRoyaltyPayouts?.ref, f.adminSubpubFees?.ref].filter(Boolean) as MusicCatalogCellRef[],
    });
  }

  // MUS-03A / MUS-03: Catalog Valuation Multiple (FV / NPS) & Valuation Discipline Cap
  const rawMult = catFv !== undefined && nps !== undefined && nps > 0 ? catFv / nps : undefined;
  const compMult = rawMult !== undefined && Number.isFinite(rawMult) ? rawMult : undefined;
  if (repMult !== undefined && compMult !== undefined) {
    const diff = Math.abs(repMult - compMult);
    checks.push({
      id: "MUS-03A",
      kind: "MUS_VALUATION_YIELD",
      category: "Catalog Valuation, Multiple & DCF Discipline",
      title: "Catalog NPS Valuation Multiple (x) = Catalog Fair Value / Net Publisher's Share",
      status: diff <= 0.15 ? "PASS" : "FAIL",
      expectedValue: compMult,
      actualValue: repMult,
      unit: "MULT",
      detail:
        diff <= 0.15
          ? `Reported NPS Multiple (${fmtMult(repMult)}) ties to ${fmtMoney(catFv, currency)} / ${fmtMoney(nps, currency)} = ${fmtMult(compMult)}.`
          : `NPS MULTIPLE BREAK: Reported (${fmtMult(repMult)}) vs computed ${fmtMult(compMult)}.`,
      refs: [f.npsMultipleX!.ref, f.catalogFairValue!.ref, f.netPublishersShare!.ref],
    });
  }
  const worstMult = repMult !== undefined && compMult !== undefined ? Math.max(repMult, compMult) : (compMult ?? repMult);
  if (worstMult !== undefined) {
    const mSt = worstMult > 25.0 ? "FAIL" : worstMult > maxNpsMultipleX ? "WARN" : "PASS";
    checks.push({
      id: "MUS-03",
      kind: "MUS_VALUATION_YIELD",
      category: "Catalog Valuation, Multiple & DCF Discipline",
      title: `Catalog NPS Multiple Discipline (<= ${maxNpsMultipleX.toFixed(1)}x / Hard Bubble > 25.0x)`,
      status: mSt,
      expectedValue: maxNpsMultipleX,
      actualValue: worstMult,
      unit: "MULT",
      detail:
        mSt === "PASS"
          ? `Catalog valuation multiple (${fmtMult(worstMult)} NPS) is within institutional underwriting discipline (${fmtMult(maxNpsMultipleX)}).`
          : mSt === "FAIL"
            ? `AGGRESSIVE CATALOG MARKUP: ${fmtMult(worstMult)} NPS exceeds 25.0x hard valuation ceiling.`
            : `Elevated NPS Multiple: ${fmtMult(worstMult)} exceeds target underwriting ceiling (${fmtMult(maxNpsMultipleX)}).`,
      refs: [f.npsMultipleX?.ref, f.catalogFairValue?.ref, f.netPublishersShare?.ref].filter(Boolean) as MusicCatalogCellRef[],
    });
  }

  // MUS-04A / MUS-04: Implied Catalog Cash Yield (%) & DCF Discount Rate / Terminal Growth Guard
  const rawYield = nps !== undefined && catFv !== undefined && catFv > 0 ? (nps / catFv) * 100 : undefined;
  const compYield = rawYield !== undefined && Number.isFinite(rawYield) ? rawYield : undefined;
  if (repYield !== undefined && compYield !== undefined) {
    const diff = Math.abs(repYield - compYield);
    checks.push({
      id: "MUS-04A",
      kind: "MUS_VALUATION_YIELD",
      category: "Catalog Valuation, Multiple & DCF Discipline",
      title: "Implied Catalog Cash Yield (%) = Net Publisher's Share / Catalog Fair Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compYield,
      actualValue: repYield,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Implied Catalog Yield (${fmtPct(repYield)}) ties to ${fmtMoney(nps, currency)} / ${fmtMoney(catFv, currency)} = ${fmtPct(compYield)}.`
          : `CATALOG YIELD BREAK: Reported (${fmtPct(repYield)}) vs computed ${fmtPct(compYield)}.`,
      refs: [f.impliedCatalogYieldPct!.ref, f.netPublishersShare!.ref, f.catalogFairValue!.ref],
    });
  }
  if (discRate !== undefined) {
    const termExceedsWacc = termG !== undefined && termG >= discRate;
    const drSt = termExceedsWacc || discRate < 5.5 ? "FAIL" : discRate < 7.5 ? "WARN" : "PASS";
    checks.push({
      id: "MUS-04",
      kind: "MUS_VALUATION_YIELD",
      category: "Catalog Valuation, Multiple & DCF Discipline",
      title: "DCF Discount Rate Floor (>= 7.50% / Aggressive < 5.50%) & Terminal Growth < WACC",
      status: drSt,
      expectedValue: 7.5,
      actualValue: discRate,
      unit: "PCT",
      detail:
        termExceedsWacc
          ? `INVALID DCF TERMINAL GROWTH: Terminal Growth (${fmtPct(termG)}) >= Discount Rate (${fmtPct(discRate)}).`
          : drSt === "PASS"
            ? `DCF Discount Rate (${fmtPct(discRate)}) satisfies institutional royalty underwriting floor (>= 7.50%).`
            : drSt === "FAIL"
              ? `AGGRESSIVE DISCOUNT RATE: ${fmtPct(discRate)} is below 5.50% hard valuation floor.`
              : `Tight Discount Rate: ${fmtPct(discRate)} is below 7.50% institutional benchmark.`,
      refs: [f.discountRatePct!.ref, f.terminalGrowthPct?.ref].filter(Boolean) as MusicCatalogCellRef[],
    });
  }

  // MUS-05A / MUS-05: Streaming Mix Reconciliation & Catalog Vintage Seasoning
  const rawStreamSh = streaming !== undefined && grossRev !== undefined && grossRev > 0 ? (streaming / grossRev) * 100 : undefined;
  const compStreamSh = rawStreamSh !== undefined && Number.isFinite(rawStreamSh) ? rawStreamSh : undefined;
  if (repStreamSh !== undefined && compStreamSh !== undefined) {
    const diff = Math.abs(repStreamSh - compStreamSh);
    checks.push({
      id: "MUS-05A",
      kind: "MUS_DECAY_LEVERAGE",
      category: "Vintage Seasoning, Decay & Securitization Covenants",
      title: "Streaming Revenue Share (%) = Streaming Royalties / Gross Royalty Revenue",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compStreamSh,
      actualValue: repStreamSh,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Streaming Mix (${fmtPct(repStreamSh)}) ties to ${fmtMoney(streaming, currency)} / ${fmtMoney(grossRev, currency)} = ${fmtPct(compStreamSh)}.`
          : `STREAMING MIX BREAK: Reported (${fmtPct(repStreamSh)}) vs computed ${fmtPct(compStreamSh)}.`,
      refs: [f.streamingSharePct!.ref, f.streamingRoyalties!.ref, f.grossRoyaltyRevenue!.ref],
    });
  }
  if (catAge !== undefined) {
    const ageSt = catAge < 5.0 ? "FAIL" : catAge < minCatalogAgeYrs ? "WARN" : "PASS";
    checks.push({
      id: "MUS-05",
      kind: "MUS_DECAY_LEVERAGE",
      category: "Vintage Seasoning, Decay & Securitization Covenants",
      title: `Weighted-Average Catalog Age Seasoning (>= ${minCatalogAgeYrs.toFixed(1)} yrs / Frontline Risk < 5.0 yrs)`,
      status: ageSt,
      expectedValue: minCatalogAgeYrs,
      actualValue: catAge,
      unit: "YEARS",
      detail:
        ageSt === "PASS"
          ? `Catalog Age (${fmtYrs(catAge)}) reflects seasoned evergreen repertoire (>= ${fmtYrs(minCatalogAgeYrs)}).`
          : ageSt === "FAIL"
            ? `UNSEASONED FRONTLINE DECAY RISK: Catalog Age (${fmtYrs(catAge)}) is below 5.0-year seasoning floor.`
            : `Moderate Seasoning: Catalog Age (${fmtYrs(catAge)}) is below ${fmtYrs(minCatalogAgeYrs)} evergreen benchmark.`,
      refs: [f.weightedAvgCatalogAgeYrs!.ref],
    });
  }

  // MUS-06: Annual Catalog Decay Rate
  if (decay !== undefined) {
    const decSt = decay > 15.0 || decay < 0 ? "FAIL" : decay > 8.0 ? "WARN" : "PASS";
    checks.push({
      id: "MUS-06",
      kind: "MUS_DECAY_LEVERAGE",
      category: "Vintage Seasoning, Decay & Securitization Covenants",
      title: "Annual Catalog Royalty Decay Rate Ceiling (<= 8.0% / Steep Erosion > 15.0%)",
      status: decSt,
      expectedValue: 8.0,
      actualValue: decay,
      unit: "PCT",
      detail:
        decSt === "PASS"
          ? `Annual Decay Rate (${fmtPct(decay)}) is stable and within evergreen catalog expectations (<= 8.0%).`
          : decay < 0
            ? `INVALID NEGATIVE DECAY RATE: Annual Decay (${fmtPct(decay)}) cannot be negative (use positive erosion rate).`
            : decSt === "FAIL"
              ? `STEEP ROYALTY DECAY BREACH: Annual Decay (${fmtPct(decay)}) exceeds 15.0% structural erosion threshold.`
              : `Elevated Royalty Decay: ${fmtPct(decay)} exceeds 8.0% watch ceiling.`,
      refs: [f.annualDecayRatePct!.ref],
    });
  }

  // MUS-07A / MUS-07: Catalog Securitization LTV (%)
  const rawLtv = debt !== undefined && catFv !== undefined && catFv > 0 ? (debt / catFv) * 100 : undefined;
  const compLtv = rawLtv !== undefined && Number.isFinite(rawLtv) ? rawLtv : undefined;
  if (repLtv !== undefined && compLtv !== undefined) {
    const diff = Math.abs(repLtv - compLtv);
    checks.push({
      id: "MUS-07A",
      kind: "MUS_DECAY_LEVERAGE",
      category: "Vintage Seasoning, Decay & Securitization Covenants",
      title: "Catalog LTV (%) = Total Catalog Debt / Catalog Fair Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compLtv,
      actualValue: repLtv,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Catalog LTV (${fmtPct(repLtv)}) ties to ${fmtMoney(debt, currency)} / ${fmtMoney(catFv, currency)} = ${fmtPct(compLtv)}.`
          : `CATALOG LTV BREAK: Reported (${fmtPct(repLtv)}) vs computed ${fmtPct(compLtv)}.`,
      refs: [f.catalogLtvPct!.ref, f.totalCatalogDebt!.ref, f.catalogFairValue!.ref],
    });
  }
  const worstLtv = repLtv !== undefined && compLtv !== undefined ? Math.max(repLtv, compLtv) : (compLtv ?? repLtv);
  if (worstLtv !== undefined) {
    const ltvSt = worstLtv > 65.0 ? "FAIL" : worstLtv > maxCatalogLtvPct ? "WARN" : "PASS";
    checks.push({
      id: "MUS-07",
      kind: "MUS_DECAY_LEVERAGE",
      category: "Vintage Seasoning, Decay & Securitization Covenants",
      title: `Catalog Securitization LTV Ceiling (<= ${maxCatalogLtvPct.toFixed(1)}% / Hard Breach > 65.0%)`,
      status: ltvSt,
      expectedValue: maxCatalogLtvPct,
      actualValue: worstLtv,
      unit: "PCT",
      detail:
        ltvSt === "PASS"
          ? `Catalog LTV (${fmtPct(worstLtv)}) is comfortably within facility advance cap (${fmtPct(maxCatalogLtvPct)}).`
          : ltvSt === "FAIL"
            ? `CATALOG LTV COVENANT BREACH: LTV (${fmtPct(worstLtv)}) exceeded 65.0% cash-trap / margin-call ceiling.`
            : `Elevated Catalog Leverage: LTV (${fmtPct(worstLtv)}) exceeds target ceiling (${fmtPct(maxCatalogLtvPct)}).`,
      refs: [f.catalogLtvPct?.ref, f.totalCatalogDebt?.ref, f.catalogFairValue?.ref].filter(Boolean) as MusicCatalogCellRef[],
    });
  }

  // MUS-08A / MUS-08: Royalty DSCR = (NPS − Corporate OpEx) / Annual Debt Service
  const rawDscr =
    nps !== undefined && debtSvc !== undefined && debtSvc > 0
      ? (nps - (corpOpex ?? 0)) / debtSvc
      : undefined;
  const compDscr = rawDscr !== undefined && Number.isFinite(rawDscr) ? rawDscr : undefined;
  if (repDscr !== undefined && compDscr !== undefined) {
    const diff = Math.abs(repDscr - compDscr);
    checks.push({
      id: "MUS-08A",
      kind: "MUS_DECAY_LEVERAGE",
      category: "Vintage Seasoning, Decay & Securitization Covenants",
      title: "Royalty DSCR (x) = (Net Publisher's Share − Corporate OpEx) / Annual Debt Service",
      status: diff <= 0.08 ? "PASS" : "FAIL",
      expectedValue: compDscr,
      actualValue: repDscr,
      unit: "MULT",
      detail:
        diff <= 0.08
          ? `Royalty DSCR (${fmtMult(repDscr)}) ties to (${fmtMoney(nps, currency)} − ${fmtMoney(corpOpex ?? 0, currency)}) / ${fmtMoney(debtSvc, currency)} = ${fmtMult(compDscr)}.`
          : `ROYALTY DSCR BREAK: Reported (${fmtMult(repDscr)}) vs computed ${fmtMult(compDscr)}.`,
      refs: [f.royaltyDscrX!.ref, f.netPublishersShare!.ref, f.corporateOpex?.ref, f.annualDebtService!.ref].filter(Boolean) as MusicCatalogCellRef[],
    });
  }
  const worstDscr = repDscr !== undefined && compDscr !== undefined ? Math.min(repDscr, compDscr) : (compDscr ?? repDscr);
  if (worstDscr !== undefined) {
    const dscrSt = worstDscr < 1.2 ? "FAIL" : worstDscr < 1.75 ? "WARN" : "PASS";
    checks.push({
      id: "MUS-08",
      kind: "MUS_DECAY_LEVERAGE",
      category: "Vintage Seasoning, Decay & Securitization Covenants",
      title: "Royalty Debt Service Coverage Floor (>= 1.75x / Hard Cash-Sweep < 1.20x)",
      status: dscrSt,
      expectedValue: 1.75,
      actualValue: worstDscr,
      unit: "MULT",
      detail:
        dscrSt === "PASS"
          ? `Royalty DSCR (${fmtMult(worstDscr)}) provides strong debt service protection (>= 1.75x).`
          : dscrSt === "FAIL"
            ? `ROYALTY DSCR BREACH: Coverage (${fmtMult(worstDscr)}) fell below 1.20x hard rapid-amortization trigger.`
            : `Tight Royalty Coverage: DSCR (${fmtMult(worstDscr)}) is below 1.75x target floor.`,
      refs: [f.royaltyDscrX?.ref, f.netPublishersShare?.ref, f.annualDebtService?.ref].filter(Boolean) as MusicCatalogCellRef[],
    });
  }

  // MUS-09A / MUS-09B: Operative NAV Bridge & NAV per Share
  if (opNav !== undefined && catFv !== undefined && debt !== undefined) {
    const expNav = catFv + (cashRec ?? 0) - debt;
    const diff = Math.abs(opNav - expNav);
    const tol = Math.max(matDollars, Math.abs(catFv) * 0.002);
    checks.push({
      id: "MUS-09A",
      kind: "MUS_VALUATION_YIELD",
      category: "Catalog Valuation, Multiple & DCF Discipline",
      title: "Operative NAV = Catalog Fair Value + Cash & Receivables − Total Catalog Debt",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expNav,
      actualValue: opNav,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Operative NAV (${fmtMoney(opNav, currency)}) ties to FV (${fmtMoney(catFv, currency)}) + Cash/Rec (${fmtMoney(cashRec ?? 0, currency)}) − Debt (${fmtMoney(debt, currency)}).`
          : `OPERATIVE NAV BREAK: Reported NAV (${fmtMoney(opNav, currency)}) vs implied ${fmtMoney(expNav, currency)}.`,
      refs: [f.operativeNav!.ref, f.catalogFairValue!.ref, f.cashAndReceivables?.ref, f.totalCatalogDebt!.ref].filter(Boolean) as MusicCatalogCellRef[],
    });
  }
  const effNav = opNav ?? (catFv !== undefined && debt !== undefined ? catFv + (cashRec ?? 0) - debt : undefined);
  const rawExpPs = effNav !== undefined && shares !== undefined && shares > 0 ? effNav / shares : undefined;
  if (repNavPs !== undefined && rawExpPs !== undefined && Number.isFinite(rawExpPs) && shares !== undefined) {
    const expPs = rawExpPs;
    const diff = Math.abs(repNavPs - expPs);
    checks.push({
      id: "MUS-09B",
      kind: "MUS_VALUATION_YIELD",
      category: "Catalog Valuation, Multiple & DCF Discipline",
      title: "Operative NAV per Share = Operative NAV / Diluted Shares",
      status: diff <= Math.max(0.02, Math.abs(expPs) * 0.005) ? "PASS" : "FAIL",
      expectedValue: expPs,
      actualValue: repNavPs,
      unit: "PER_SHARE",
      detail:
        diff <= Math.max(0.02, Math.abs(expPs) * 0.005)
          ? `Operative NAV/Share (${fmtPerShare(repNavPs, currency)}) ties to ${fmtMoney(effNav, currency)} / ${shares.toLocaleString("en-US")} shares.`
          : `NAV PER SHARE BREAK: Reported (${fmtPerShare(repNavPs, currency)}) vs computed ${fmtPerShare(expPs, currency)}.`,
      refs: [f.operativeNavPerShare!.ref, f.operativeNav?.ref, f.dilutedShares!.ref].filter(Boolean) as MusicCatalogCellRef[],
    });
  }

  // MUS-10A..C: Multi-Catalog Schedule Tie-Out & Top-Catalog / Top-Artist Concentration
  let scheduleSumNps: number | undefined;
  let scheduleSumFairValue: number | undefined;
  let maxCatalogSharePct: number | undefined;
  let maxArtistSharePct: number | undefined;

  if (catalogs.length > 0) {
    const groups = new Map<number, MusicCatalogAssetRow[]>();
    for (const c of catalogs) {
      const k = c.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(c);
      groups.set(k, arr);
    }
    const gList = [...groups.values()];
    scheduleSumNps = gList[0]!.reduce((a, x) => a + (x.annualNps ?? 0), 0);
    scheduleSumFairValue = gList[0]!.reduce((a, x) => a + (x.fairValue ?? 0), 0);

    if (catFv !== undefined) {
      const broken: string[] = [];
      const brokenRefs: MusicCatalogCellRef[] = [];
      let worstFv = scheduleSumFairValue;
      for (let gi = 0; gi < gList.length; gi++) {
        const grp = gList[gi]!;
        const s = grp.reduce((a, x) => a + (x.fairValue ?? 0), 0);
        if (Math.abs(s - catFv) > Math.max(matDollars, catFv * 0.005)) {
          broken.push(`Schedule ${gi + 1}: ${fmtMoney(s, currency)}`);
          worstFv = s;
          for (const x of grp.slice(0, 6)) if (x.fvRef) brokenRefs.push(x.fvRef);
        }
      }
      if (broken.length > 0) scheduleSumFairValue = worstFv;
      checks.push({
        id: "MUS-10A",
        kind: "MUS_CATALOG_SCHEDULE",
        category: "Catalog Schedule & Artist Concentration",
        title: "Sum of Individual Catalog Fair Values Ties to Total Catalog Fair Value",
        status: broken.length === 0 ? "PASS" : "FAIL",
        expectedValue: catFv,
        actualValue: worstFv,
        unit: "MONEY",
        detail:
          broken.length === 0
            ? `All ${gList.length} catalog valuation schedule${gList.length === 1 ? "" : "s"} (${catalogs.length} catalogs) tie to Total FV (${fmtMoney(catFv, currency)}).`
            : `CATALOG SCHEDULE FV MISMATCH: ${broken.join("; ")} vs Total FV (${fmtMoney(catFv, currency)}).`,
        refs: [
          f.catalogFairValue!.ref,
          ...(brokenRefs.length > 0 ? brokenRefs.slice(0, 6) : catalogs.slice(0, 6).map((x) => x.fvRef!).filter(Boolean)),
        ],
      });
    }

    if (nps !== undefined) {
      const broken: string[] = [];
      const brokenRefs: MusicCatalogCellRef[] = [];
      let worstNps = scheduleSumNps;
      for (let gi = 0; gi < gList.length; gi++) {
        const grp = gList[gi]!;
        const s = grp.reduce((a, x) => a + (x.annualNps ?? 0), 0);
        if (Math.abs(s - nps) > Math.max(matDollars, nps * 0.005)) {
          broken.push(`Schedule ${gi + 1}: ${fmtMoney(s, currency)}`);
          worstNps = s;
          for (const x of grp.slice(0, 6)) if (x.npsRef) brokenRefs.push(x.npsRef);
        }
      }
      if (broken.length > 0) scheduleSumNps = worstNps;
      checks.push({
        id: "MUS-10B",
        kind: "MUS_CATALOG_SCHEDULE",
        category: "Catalog Schedule & Artist Concentration",
        title: "Sum of Individual Catalog NPS Ties to Portfolio Net Publisher's Share",
        status: broken.length === 0 ? "PASS" : "FAIL",
        expectedValue: nps,
        actualValue: worstNps,
        unit: "MONEY",
        detail:
          broken.length === 0
            ? `All ${gList.length} catalog schedule${gList.length === 1 ? "" : "s"} tie to Total NPS (${fmtMoney(nps, currency)}).`
            : `CATALOG SCHEDULE NPS MISMATCH: ${broken.join("; ")} vs Portfolio NPS (${fmtMoney(nps, currency)}).`,
        refs: [
          f.netPublishersShare!.ref,
          ...(brokenRefs.length > 0 ? brokenRefs.slice(0, 6) : catalogs.slice(0, 6).map((x) => x.npsRef!).filter(Boolean)),
        ],
      });
    }

    // Concentration across EVERY catalog schedule group (case-insensitive artist merge!)
    let worstCatShare = -1;
    let worstCatName = "";
    let worstCatRef: MusicCatalogCellRef | undefined;
    let worstArtShare = -1;
    let worstArtName = "";
    let worstArtRefs: MusicCatalogCellRef[] = [];

    for (const grp of gList) {
      if (grp.length < 1) continue;
      const gFv = grp.reduce((a, x) => a + (x.fairValue ?? 0), 0);
      const denom = catFv && catFv > 0 ? catFv : gFv;
      if (denom <= 0) continue;

      const byArt = new Map<string, { display: string; amt: number; refs: MusicCatalogCellRef[] }>();
      for (const c of grp) {
        const sh = ((c.fairValue ?? 0) / denom) * 100;
        if (sh > worstCatShare) {
          worstCatShare = sh;
          worstCatName = c.catalogName;
          worstCatRef = c.fvRef ?? c.ref;
        }
        if (c.artist && c.fairValue !== undefined) {
          const disp = c.artist.trim();
          if (!disp || /^(?:[-—–]+|n\/a|na|tbd|none|various(?:\s+artists?)?|multiple)$/i.test(disp)) continue;
          const ak = disp.toLowerCase();
          const cur = byArt.get(ak) ?? { display: disp, amt: 0, refs: [] };
          cur.amt += c.fairValue;
          if (c.fvRef && cur.refs.length < 4) cur.refs.push(c.fvRef);
          byArt.set(ak, cur);
        }
      }
      for (const e of byArt.values()) {
        const sh = (e.amt / denom) * 100;
        if (sh > worstArtShare) {
          worstArtShare = sh;
          worstArtName = e.display;
          worstArtRefs = e.refs;
        }
      }
    }

    if (worstCatName && worstCatShare >= 0) {
      maxCatalogSharePct = worstCatShare;
      const cSt = maxCatalogSharePct > 30.0 ? "FAIL" : maxCatalogSharePct > maxTopCatalogPct ? "WARN" : "PASS";
      checks.push({
        id: "MUS-10C",
        kind: "MUS_CATALOG_SCHEDULE",
        category: "Catalog Schedule & Artist Concentration",
        title: `Top-Catalog Concentration Cap (<= ${maxTopCatalogPct.toFixed(1)}% / Hard Cap 30.0%)`,
        status: cSt,
        expectedValue: maxTopCatalogPct,
        actualValue: maxCatalogSharePct,
        unit: "PCT",
        detail:
          cSt === "PASS"
            ? `Largest single catalog (${worstCatName}: ${fmtPct(maxCatalogSharePct)}) is within diversification ceiling (${fmtPct(maxTopCatalogPct)}).`
            : cSt === "FAIL"
              ? `SINGLE-CATALOG CONCENTRATION BREACH: ${worstCatName} represents ${fmtPct(maxCatalogSharePct)} (> 30.0%) of Portfolio FV.`
              : `Elevated Single-Catalog Concentration: ${worstCatName} is ${fmtPct(maxCatalogSharePct)} of Portfolio FV.`,
        refs: worstCatRef ? [worstCatRef] : [],
      });
    }

    if (worstArtName && worstArtShare >= 0) {
      maxArtistSharePct = worstArtShare;
      const aSt = maxArtistSharePct > 35.0 ? "FAIL" : maxArtistSharePct > 20.0 ? "WARN" : "PASS";
      checks.push({
        id: "MUS-10D",
        kind: "MUS_CATALOG_SCHEDULE",
        category: "Catalog Schedule & Artist Concentration",
        title: "Single-Artist / Songwriter Concentration Cap (<= 20.0% / Hard Cap 35.0%)",
        status: aSt,
        expectedValue: 20.0,
        actualValue: maxArtistSharePct,
        unit: "PCT",
        detail:
          aSt === "PASS"
            ? `Largest artist exposure (${worstArtName}: ${fmtPct(maxArtistSharePct)}) is within 20.0% diversification cap.`
            : `Artist concentration: ${worstArtName} represents ${fmtPct(maxArtistSharePct)} of Portfolio Fair Value.`,
        refs: worstArtRefs,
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
      metrics: { catalogFairValue: catFv, netPublishersShare: nps, catalogCount: catalogs.length, musScore: 0, musGrade: "N/A" },
      catalogs,
      checks: [],
      warnings: [...warnings, "Insufficient paired Music-Catalog valuation metrics to execute deterministic proofs."],
    };
  }

  let score = Math.round(((passCount + 0.5 * warningCount) / totalChecks) * 100);
  if (failCount > 0) score = Math.min(score, 40);
  score = Math.max(0, Math.min(100, score));

  const grade: MusicCatalogMetrics["musGrade"] =
    score >= 95 ? "A+" : score >= 90 ? "A" : score >= 80 ? "B" : score >= 70 ? "C" : score >= 60 ? "D" : "F";
  const overallStatus: MusicCatalogReport["overallStatus"] =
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
      grossRoyaltyRevenue: grossRev,
      streamingRoyalties: streaming,
      performanceRoyalties: perf,
      mechanicalRoyalties: mech,
      syncOtherRoyalties: sync,
      writerRoyaltyPayouts: writerPay,
      adminSubpubFees: adminFee,
      netPublishersShare: nps,
      streamingSharePct: compStreamSh ?? repStreamSh,
      catalogFairValue: catFv,
      npsMultipleX: compMult ?? repMult,
      impliedCatalogYieldPct: compYield ?? repYield,
      discountRatePct: discRate,
      terminalGrowthPct: termG,
      weightedAvgCatalogAgeYrs: catAge,
      annualDecayRatePct: decay,
      corporateOpex: corpOpex,
      totalCatalogDebt: debt,
      annualDebtService: debtSvc,
      catalogLtvPct: compLtv ?? repLtv,
      royaltyDscrX: compDscr ?? repDscr,
      cashAndReceivables: cashRec,
      operativeNav: effNav,
      dilutedShares: shares,
      operativeNavPerShare: repNavPs,
      catalogCount: catalogs.length,
      scheduleSumNps,
      scheduleSumFairValue,
      maxCatalogSharePct,
      maxArtistSharePct,
      musScore: score,
      musGrade: grade,
    },
    catalogs,
    checks,
    warnings,
  };
}

export function renderMusicCatalogMarkdown(
  report: MusicCatalogReport,
  engagement?: EngagementMetadata,
): string {
  const esc = (s: string) =>
    String(s ?? "")
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/\r?\n/g, " ")
      .trim();
  const ccy = report.currency || "USD";
  const m = report.metrics;
  const lines: string[] = [
    `# Crossfoot Institutional Music-Catalog, Publishing & Streaming Royalty Audit (v${report.version})`,
    "",
    `- **Music Rights Fund / Issuer:** ${esc(engagement?.clientName || report.sourceName)}`,
    `- **Period:** ${esc(engagement?.engagementPeriod || report.periodLabel)} | **Currency:** ${esc(ccy)}`,
    `- **Integrity Score:** **${m.musScore}/100 (${m.musGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive Royalty, NPS Valuation & Securitization Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Gross Royalty Revenue | ${fmtMoney(m.grossRoyaltyRevenue, ccy)} | Net Publisher's Share (NPS) | ${fmtMoney(m.netPublishersShare, ccy)} |`,
    `| Catalog Fair Value | ${fmtMoney(m.catalogFairValue, ccy)} | NPS Valuation Multiple | ${fmtMult(m.npsMultipleX)} |`,
    `| Implied Catalog Yield / WACC | ${fmtPct(m.impliedCatalogYieldPct)} / ${fmtPct(m.discountRatePct)} | Streaming Mix / Catalog Age | ${fmtPct(m.streamingSharePct)} / ${fmtYrs(m.weightedAvgCatalogAgeYrs)} |`,
    `| Annual Decay Rate | ${fmtPct(m.annualDecayRatePct)} | Catalog Debt / LTV | ${fmtMoney(m.totalCatalogDebt, ccy)} (${fmtPct(m.catalogLtvPct)}) |`,
    `| Royalty DSCR | ${fmtMult(m.royaltyDscrX)} | Operative NAV / Per Share | ${fmtMoney(m.operativeNav, ccy)} (${fmtPerShare(m.operativeNavPerShare, ccy)}) |`,
    "",
    "## Deterministic Proof Ledger",
    "| ID | Category | Proof | Status | Detail |",
    "|---|---|---|---|---|",
  ];
  for (const c of report.checks) {
    lines.push(`| ${esc(c.id)} | ${esc(c.category)} | ${esc(c.title)} | **${c.status}** | ${esc(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Audit Scope Notes");
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }
  return lines.join("\n");
}

import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface LitigationFinanceAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum Realized Loss Rate (% of Realized Deployed Cost). Default 25.0% (Hard FAIL > 45.0%). */
  maxLossRatePct?: number;
  /** Maximum Unrealized Fair-Value Markup Multiple (Unrealized FV / Active Cost Basis). Default 2.50x (Hard Over-Marking FAIL > 4.00x). */
  maxMarkupMultipleX?: number;
  /** Maximum Single-Case Concentration (% of Total Portfolio Fair Value). Default 15.0% (Hard FAIL > 30.0%). */
  maxSingleCasePct?: number;
  /** Minimum Unfunded Case Commitment Liquidity Coverage (%). Default 125.0% (Hard Liquidity Deficit FAIL < 100.0%). */
  minUnfundedCoveragePct?: number;
  currency?: string;
}

export type LitigationFinanceCheckKind =
  | "LF_COMMITMENTS_FV"
  | "LF_RETURNS_MOIC"
  | "LF_WATERFALL_LIQUIDITY"
  | "LF_DOCKET_SCHEDULE"
  | "LF_FORMULA_INTEGRITY";

export interface LitigationFinanceCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface LitigationFinanceCheck {
  id: string;
  kind: LitigationFinanceCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULT" | "YEARS" | "COUNT";
  detail: string;
  refs: LitigationFinanceCellRef[];
}

export interface LitigationMatterRow {
  matterName: string;
  jurisdiction?: string;
  lawFirm?: string;
  stage?: string;
  deployedCost?: number;
  damagesClaimed?: number;
  winProbPct?: number;
  fairValue?: number;
  tableIdx?: number;
  ref?: LitigationFinanceCellRef;
  costRef?: LitigationFinanceCellRef;
  fvRef?: LitigationFinanceCellRef;
  damagesRef?: LitigationFinanceCellRef;
}

export interface LitigationFinanceMetrics {
  totalCommitments?: number;
  deployedCapital?: number;
  undrawnCommitments?: number;
  activeCostBasis?: number;
  realizedCostBasis?: number;
  realizedLosses?: number;
  realizedProceeds?: number;
  netUnrealizedGain?: number;
  portfolioFairValue?: number;
  realizedRoicPct?: number;
  realizedIrrPct?: number;
  weightedAvgDurationYrs?: number;
  lossRatePct?: number;
  dpiX?: number;
  rvpiX?: number;
  tvpiX?: number;
  markupMultipleX?: number;
  grossAwardOrSettlement?: number;
  counselContingencyFee?: number;
  ateInsurancePremium?: number;
  funderPriorityReturn?: number;
  claimantNetRecovery?: number;
  unrestrictedCash?: number;
  undrawnCreditFacility?: number;
  unfundedCoveragePct?: number;
  maxSingleCaseSharePct?: number;
  maxLawFirmSharePct?: number;
  matterCount: number;
  docketSumCost?: number;
  docketSumFairValue?: number;
  lfScore: number;
  lfGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface LitigationFinanceReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LitigationFinanceMetrics;
  matters: LitigationMatterRow[];
  checks: LitigationFinanceCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: LitigationFinanceCellRef;
  rawText?: string;
}

const LF_ANCHOR_PATTERNS: RegExp[] = [
  /\blitigation\s+(?:finance|funding|fund|portfolio|assets?|claims?)\b/i,
  /\blegal[\s-]+claim\s+portfolio\b|\bcommercial\s+litigation\b|\bpatent\s+litigation\b|\barbitration\s+(?:award|funding|claim)\b/i,
  /\b(?:active\s+case|litigation)\s+cost\s+basis\b/i,
  /\bate\s+insurance\b|\bafter[\s-]+the[\s-]+event\s+insurance\b/i,
  /\bcounsel\s+contingency\s+fee\b|\bfunder\s+priority\s+return\b|\bclaimant\s+net\s+recovery\b/i,
  /\bdamages\s+claimed\b|\bgross\s+(?:award|settlement)\b/i,
  /\bfair[\s-]+value\s+markup\b|\bunrealized\s+markup\b/i,
  /\bcase\s+docket\b|\bmatter\s+schedule\b|\blaw\s+firm\b/i,
];

const NON_LF_EXCLUSION_PATTERNS: RegExp[] = [
  /\bmortgage[\s-]+servicing\s+rights?\b|\bmsr\s+valuation\b|\bfhfa\b/i,
  /\bautocall(?:able)?\b|\bequity[\s-]+linked\s+note|\bknock[\s-]+in\s+barrier\b/i,
  /\btimberland\b|\btimo\b|\bstanding\s+timber\b|\bstumpage\b/i,
  /\bcatastrophe\s+bond\b|\bcat\s+bond\b|\battachment\s+point\b/i,
  /\bstudent\s+loan\b|\bffelp\b|\bcredit\s+card\s+master\s+trust\b/i,
  /\bsaas\s+arr\b|\bnet\s+dollar\s+retention\b|\bproof[\s-]+of[\s-]+reserves\b/i,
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
  return `${v.toFixed(2)} yrs`;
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
  isDurationYrs = false,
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
    if (isDurationYrs) {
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
    if (/\b(?:thousands?|millions?|billions?)\s+of\s+(?:cases?|matters?|claims?)\b/i.test(clean)) return undefined;
    const detected = detectScaleBanner(clean);
    if (detected && detected > 1n) return Number(detected);
    const lblSc = detectLabelScale(clean);
    return lblSc && lblSc > 1 ? lblSc : undefined;
  };
  for (let r = 1; r <= maxR; r++) {
    const colA = parseCellRawString(sheet.cells.get(`A${r}`));
    if (colA && matchLfField(colA) !== null) continue;
    for (let c = 1; c <= maxC; c++) {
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

type FieldKey =
  | "totalCommitments"
  | "deployedCapital"
  | "undrawnCommitments"
  | "activeCostBasis"
  | "realizedCostBasis"
  | "realizedLosses"
  | "realizedProceeds"
  | "netUnrealizedGain"
  | "portfolioFairValue"
  | "realizedRoicPct"
  | "realizedIrrPct"
  | "weightedAvgDurationYrs"
  | "lossRatePct"
  | "dpiX"
  | "rvpiX"
  | "tvpiX"
  | "markupMultipleX"
  | "grossAwardOrSettlement"
  | "counselContingencyFee"
  | "ateInsurancePremium"
  | "funderPriorityReturn"
  | "claimantNetRecovery"
  | "unrestrictedCash"
  | "undrawnCreditFacility"
  | "unfundedCoveragePct";

const MONEY_KEYS = new Set<FieldKey>([
  "totalCommitments",
  "deployedCapital",
  "undrawnCommitments",
  "activeCostBasis",
  "realizedCostBasis",
  "realizedLosses",
  "realizedProceeds",
  "netUnrealizedGain",
  "portfolioFairValue",
  "grossAwardOrSettlement",
  "counselContingencyFee",
  "ateInsurancePremium",
  "funderPriorityReturn",
  "claimantNetRecovery",
  "unrestrictedCash",
  "undrawnCreditFacility",
]);

const PCT_KEYS = new Set<FieldKey>(["realizedRoicPct", "realizedIrrPct", "lossRatePct", "unfundedCoveragePct"]);
const MULT_KEYS = new Set<FieldKey>(["dpiX", "rvpiX", "tvpiX", "markupMultipleX"]);

function matchLfField(label: string): { key: FieldKey } | null {
  const l = label.toLowerCase().replace(/\s+/g, " ").trim();
  if (!l || l.length > 140) return null;
  if (/\b(?:minimum|min|maximum|max|target|covenant|ceiling|hurdle|limit|policy\s+cap|required)\b/i.test(l)) {
    return null;
  }

  const hasMoneyHint =
    new RegExp(`\\b(?:amount|dollars?|in\\s+(?:millions?|thousands?|billions?))\\b|\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:mm?|bn?|k|millions?|thousands?|billions?)?\\s*\\)`, "i").test(l);
  const hasPctOrBps = /%|\b(?:pct|percent|bps|ratio|rate)\b/i.test(l);

  // Commitments & Capital Deployment
  if (/\b(?:total\s+(?:portfolio\s+|litigation\s+|case\s+)?commitments?)\b/i.test(l) && !hasPctOrBps) return { key: "totalCommitments" };
  if (/\b(?:undrawn|unfunded)\s+(?:case\s+|litigation\s+|portfolio\s+)?commitments?\b/i.test(l) && !hasPctOrBps) return { key: "undrawnCommitments" };
  if (/\b(?:total\s+)?(?:deployed|funded)\s+capital\b|\bcumulative\s+deployed\b/i.test(l) && !hasPctOrBps) return { key: "deployedCapital" };
  if (/\b(?:active\s+(?:case\s+|portfolio\s+)?cost\s+basis|remaining\s+cost\s+basis|active\s+deployed\s+cost)\b/i.test(l) && !hasPctOrBps) {
    return { key: "activeCostBasis" };
  }
  if (/\b(?:realized\s+(?:case\s+)?cost\s+basis|concluded\s+case\s+cost)\b/i.test(l) && !hasPctOrBps) return { key: "realizedCostBasis" };
  if (/\b(?:realized\s+(?:case\s+)?losses?|write[\s-]+offs?|lost\s+case\s+cost)\b/i.test(l) && !hasPctOrBps) return { key: "realizedLosses" };
  if (/\b(?:realized\s+(?:case\s+)?(?:proceeds|recoveries|cash\s+recoveries))\b/i.test(l) && !hasPctOrBps) return { key: "realizedProceeds" };
  // RT169-02: Match markup multiple BEFORE netUnrealizedGain and exclude `multiple|ratio` from `markup`!
  if (/\b(?:fair[\s-]+value\s+markup\s+multiple|unrealized\s+markup\s+(?:multiple|ratio)|fv\s*\/\s*cost\s+multiple)\b/i.test(l) && !hasMoneyHint) {
    return { key: "markupMultipleX" };
  }
  if (/\b(?:net\s+)?unrealized\s+(?:fair\s+value\s+)?(?:gain|gains|appreciation|markup(?!\s*(?:multiple|ratio)))\b/i.test(l) && !hasPctOrBps) {
    return { key: "netUnrealizedGain" };
  }
  if (/\b(?:total\s+|active\s+)?(?:portfolio|litigation)\s+fair\s+value\b|\bcarrying\s+fair\s+value\b/i.test(l) && !hasPctOrBps) {
    return { key: "portfolioFairValue" };
  }

  // Returns, MOIC, Duration & Loss Rate
  if (/\b(?:realized\s+roic|return\s+on\s+invested\s+capital)\b/i.test(l) && !hasMoneyHint) return { key: "realizedRoicPct" };
  if (/\b(?:realized\s+irr|net\s+realized\s+irr|portfolio\s+irr)\b/i.test(l) && !hasMoneyHint) return { key: "realizedIrrPct" };
  if (/\b(?:weighted[\s-]+(?:average|avg\.?)\s+(?:case\s+|matter\s+)?duration|average\s+case\s+duration|case\s+duration)\b/i.test(l) && !hasMoneyHint) {
    return { key: "weightedAvgDurationYrs" };
  }
  if (/\b(?:realized\s+)?loss\s+rate\b/i.test(l) && !hasMoneyHint) return { key: "lossRatePct" };
  if (/\b(?:unfunded\s+(?:commitment\s+)?coverage|commitment\s+liquidity\s+coverage)\b/i.test(l) && !hasMoneyHint) {
    return { key: "unfundedCoveragePct" };
  }
  if (/\b(?:portfolio\s+|fund\s+)?tvpi\b|\btotal\s+value\s+to\s+paid[\s-]+in\b/i.test(l) && !hasMoneyHint) return { key: "tvpiX" };
  if (/\b(?:portfolio\s+|fund\s+)?dpi\b|\bdistributions?\s+to\s+paid[\s-]+in\b/i.test(l) && !hasMoneyHint) return { key: "dpiX" };
  if (/\b(?:portfolio\s+|fund\s+)?rvpi\b|\bresidual\s+value\s+to\s+paid[\s-]+in\b/i.test(l) && !hasMoneyHint) return { key: "rvpiX" };

  // Litigation Waterfall & Fund Liquidity
  if (/\b(?:gross\s+(?:award|settlement|judgment|recovery))\b/i.test(l) && !hasPctOrBps) return { key: "grossAwardOrSettlement" };
  if (/\b(?:counsel\s+contingency\s+fee|legal\s+counsel\s+fee)\b/i.test(l) && !hasPctOrBps) return { key: "counselContingencyFee" };
  if (/\b(?:ate\s+insurance\s+premium|after[\s-]+the[\s-]+event\s+(?:insurance\s+)?premium)\b/i.test(l) && !hasPctOrBps) {
    return { key: "ateInsurancePremium" };
  }
  if (/\b(?:funder\s+priority\s+return|funder\s+entitlement|litigation\s+funder\s+share)\b/i.test(l) && !hasPctOrBps) {
    return { key: "funderPriorityReturn" };
  }
  if (/\b(?:claimant\s+net\s+recovery|plaintiff\s+net\s+proceeds|net\s+claimant\s+recovery)\b/i.test(l) && !hasPctOrBps) {
    return { key: "claimantNetRecovery" };
  }
  if (/\b(?:unrestricted\s+cash|cash\s+and\s+cash\s+equivalents|available\s+cash)\b/i.test(l) && !hasPctOrBps) return { key: "unrestrictedCash" };
  if (/\b(?:undrawn\s+(?:revolver|credit\s+facility|credit\s+line))\b/i.test(l) && !hasPctOrBps) return { key: "undrawnCreditFacility" };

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

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: LitigationFinanceAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  matters: LitigationMatterRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: LitigationFinanceCellRef[];
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const matters: LitigationMatterRow[] = [];
  const formulaErrors: LitigationFinanceCellRef[] = [];
  const warnings: string[] = [];
  let staleCount = 0;
  let allText = `${wb.fileName} `;
  let periodLabel = "Current";
  let currency = opts.currency ?? "";

  let hiddenSkipped = 0;
  let structuralText = "";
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
      // RT169-09: Only sheet names, row labels (col A), and short header cells (row <= 3, <= 80 chars) count as structural anchors!
      if (s && s.length <= 80 && (cell.col === 1 || cell.row <= 3)) {
        structuralText += `${s} `;
      }
    }
  }
  if (hiddenSkipped > 0) {
    warnings.push(`Skipped ${hiddenSkipped} hidden workbook sheet${hiddenSkipped === 1 ? "" : "s"} from Litigation Finance extraction.`);
  }
  const anchorHits = LF_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  // RT169-09: Require >= 4 structural LF anchors (excluding footnote prose) to override a hard non-LF exclusion signal!
  const hasExclusionSignal = NON_LF_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 4;
  if (!currency) currency = detectCurrency(allText, "USD");

  const seenDocketSigs = new Set<string>();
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

    // Two-pass decimal-ratio convention vote (RT169-08: explicit `%`/`pct`/`percent` labels vote whole, never decimal!)
    let decVotes = 0;
    let wholeVotes = 0;
    for (let r = 1; r <= maxR; r++) {
      const lbl = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!lbl) continue;
      const m = matchLfField(lbl);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const lblExplicitPct = /%|\b(?:pct|percent)\b/i.test(lbl);
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta || meta.isBps || isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        if (lblExplicitPct) wholeVotes++;
        else if (meta.value > 0 && meta.value <= 2.5) decVotes++;
        else if (meta.value >= 5 && meta.value <= 500) wholeVotes++;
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
      const matched = matchLfField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const meta = getNumericCellMeta(cell, matched.key === "weightedAvgDurationYrs");
        if (!meta) continue;
        // RT169-15: Skip calendar year integers (1900..2100) on header row 1 for ALL MONEY_KEYS when label carries no explicit scale!
        if (r === 1 && MONEY_KEYS.has(matched.key) && Number.isInteger(meta.value) && meta.value >= 1900 && meta.value <= 2100 && !detectLabelScale(label)) {
          continue;
        }

        const excelPct = isExcelNumericPercentFormat(cell);
        const litPct = isLiteralPercentString(cell);
        let val = meta.value;
        if (MONEY_KEYS.has(matched.key)) {
          val = scaleMoneyValue(val, label, rawText, sheetScale, meta.inlineSuffixScaled);
        } else if (PCT_KEYS.has(matched.key)) {
          const explicitPctLabel = /%|\b(?:pct|percent)\b/i.test(label);
          val = normalizePctValue(val, excelPct, litPct, meta.isBps, explicitPctLabel ? false : sheetUsesDecimalRatios);
        } else if (MULT_KEYS.has(matched.key) && excelPct) {
          // Multiples are never scaled by 100x; keep raw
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

    // Pass 2: Multi-Matter / Case Docket Schedule
    for (let r = 1; r <= maxR; r++) {
      let matterCol = -1;
      let jurisCol = -1;
      let firmCol = -1;
      let stageCol = -1;
      let costCol = -1;
      let damagesCol = -1;
      let probCol = -1;
      let fvCol = -1;
      let costHdr = "";
      let dmgHdr = "";
      let fvHdr = "";

      for (let c = 1; c <= Math.min(maxC, 14); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (matterCol < 0 && /^(?:case|matter|case\s*\/\s*matter|claim|docket|litigation\s+matter|matter\s+name)$/i.test(h)) matterCol = c;
        else if (jurisCol < 0 && /^(?:jurisdiction|venue|court|forum)$/i.test(h)) jurisCol = c;
        else if (firmCol < 0 && /^(?:law\s+firm|counsel|firm|lead\s+counsel)$/i.test(h)) firmCol = c;
        else if (stageCol < 0 && /^(?:stage|status|phase)$/i.test(h)) stageCol = c;
        else if (costCol < 0 && /\b(?:deployed|cost\s+basis|invested|funded\s+cost)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          costCol = c;
          costHdr = h;
        } else if (damagesCol < 0 && /\b(?:damages|claim\s+size|claim\s+amount|max\s+award)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          damagesCol = c;
          dmgHdr = h;
        } else if (probCol < 0 && /\b(?:prob|probability|win\s+prob|pos)\b/i.test(h)) probCol = c;
        else if (fvCol < 0 && /\b(?:fair\s+value|carrying\s+value|fv)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          fvCol = c;
          fvHdr = h;
        }
      }

      if (matterCol > 0 && costCol > 0 && fvCol > 0) {
        const isSummaryRowLabel = (nm: string): boolean =>
          /^(?:(?:grand|portfolio|docket|active|sub[\s-]*)?\s*total(?:\s+(?:cases?|matters?|docket|portfolio|active|all|litigation))?|consolidated\s+total|sum(?:\s+of\b.*)?)$/i.test(
            nm.trim(),
          );
        const probHdr = probCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(probCol)}${r}`)) : "";
        const probHdrExplicitPct = /%|\b(?:pct|percent)\b/i.test(probHdr);
        let pDec = 0;
        let pWhole = 0;
        if (probCol > 0 && !probHdrExplicitPct) {
          for (let rr = r + 1; rr <= maxR; rr++) {
            const nm = parseCellRawString(sheet.cells.get(`${colToLetter(matterCol)}${rr}`));
            if (!nm || isSummaryRowLabel(nm)) break;
            const pc = sheet.cells.get(`${colToLetter(probCol)}${rr}`);
            const pm = getNumericCellMeta(pc);
            if (!pm || isExcelNumericPercentFormat(pc) || isLiteralPercentString(pc)) continue;
            if (pm.value > 0 && pm.value <= 1.0) pDec++;
            else if (pm.value > 1 && pm.value <= 100) pWhole++;
          }
        }
        const probUsesDec = !probHdrExplicitPct && pDec > 0 && pDec >= pWhole;

        const parsed: LitigationMatterRow[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nm = parseCellRawString(sheet.cells.get(`${colToLetter(matterCol)}${rr}`));
          if (!nm || isSummaryRowLabel(nm)) break;
          const costAddr = `${colToLetter(costCol)}${rr}`;
          const fvAddr = `${colToLetter(fvCol)}${rr}`;
          const costCell = sheet.cells.get(costAddr);
          const fvCell = sheet.cells.get(fvAddr);
          const costMeta = getNumericCellMeta(costCell);
          const fvMeta = getNumericCellMeta(fvCell);
          if (!costMeta || !fvMeta) continue;

          const deployedCost = scaleMoneyValue(costMeta.value, costHdr, parseCellRawString(costCell), sheetScale, costMeta.inlineSuffixScaled);
          const fairValue = scaleMoneyValue(fvMeta.value, fvHdr, parseCellRawString(fvCell), sheetScale, fvMeta.inlineSuffixScaled);
          let damagesClaimed: number | undefined;
          let damagesRef: LitigationFinanceCellRef | undefined;
          if (damagesCol > 0) {
            const dAddr = `${colToLetter(damagesCol)}${rr}`;
            const dCell = sheet.cells.get(dAddr);
            const dm = getNumericCellMeta(dCell);
            if (dm) {
              damagesClaimed = scaleMoneyValue(dm.value, dmgHdr, parseCellRawString(dCell), sheetScale, dm.inlineSuffixScaled);
              damagesRef = { sheet: sheet.name, address: dAddr, label: `${nm} Damages`, sourceKind: "xlsx" };
            }
          }
          let winProbPct: number | undefined;
          if (probCol > 0) {
            const pc = sheet.cells.get(`${colToLetter(probCol)}${rr}`);
            const pm = getNumericCellMeta(pc);
            if (pm) winProbPct = normalizePctValue(pm.value, isExcelNumericPercentFormat(pc), isLiteralPercentString(pc), pm.isBps, probUsesDec);
          }

          parsed.push({
            matterName: nm,
            jurisdiction: jurisCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(jurisCol)}${rr}`)) || undefined : undefined,
            lawFirm: firmCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(firmCol)}${rr}`)) || undefined : undefined,
            stage: stageCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(stageCol)}${rr}`)) || undefined : undefined,
            deployedCost,
            damagesClaimed,
            winProbPct,
            fairValue,
            tableIdx: tblIdx,
            ref: { sheet: sheet.name, address: fvAddr, label: `${nm} Fair Value`, sourceKind: "xlsx" },
            costRef: { sheet: sheet.name, address: costAddr, label: `${nm} Deployed Cost`, sourceKind: "xlsx" },
            fvRef: { sheet: sheet.name, address: fvAddr, label: `${nm} Fair Value`, sourceKind: "xlsx" },
            damagesRef,
          });
        }
        if (parsed.length > 0) {
          // RT169-07: Include jurisdiction, lawFirm, stage, damagesClaimed & winProbPct in docket dedup signature!
          const sig = parsed
            .map(
              (x) =>
                `${x.matterName.toLowerCase()}:${(x.jurisdiction ?? "").toLowerCase()}:${(x.lawFirm ?? "").toLowerCase()}:${(x.stage ?? "").toLowerCase()}:${Math.round(x.deployedCost ?? 0)}:${Math.round(x.damagesClaimed ?? -1)}:${x.winProbPct !== undefined ? x.winProbPct.toFixed(2) : ""}:${Math.round(x.fairValue ?? 0)}`,
            )
            .sort()
            .join("|");
          if (!seenDocketSigs.has(sig)) {
            seenDocketSigs.add(sig);
            matters.push(...parsed);
            tblIdx++;
          } else {
            warnings.push(`Skipped duplicate litigation matter schedule on sheet '${sheet.name}' (already extracted).`);
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }
  return { fields, matters, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: LitigationFinanceAuditOptions): {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  matters: LitigationMatterRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: LitigationFinanceCellRef[];
  warnings: string[];
} {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const matters: LitigationMatterRow[] = [];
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
  const anchorHits = LF_ANCHOR_PATTERNS.filter((re) => re.test(allText)).length;
  const hasDomainAnchor = anchorHits >= 2;
  const hasExclusionSignal = NON_LF_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && anchorHits < 3;
  if (!currency) currency = detectCurrency(allText, "USD");

  const seenPdfSigs = new Set<string>();
  let pdfTblIdx = 0;

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = t.bannerScale > 1n ? Number(t.bannerScale) : 1;
    const headers = t.headers.map((h) => h.trim());
    const costCol = headers.findIndex((h) => /\b(?:deployed|cost\s+basis|invested|funded\s+cost)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const fvCol = headers.findIndex((h) => /\b(?:fair\s+value|carrying\s+value|fv)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const dmgCol = headers.findIndex((h) => /\b(?:damages|claim\s+size|claim\s+amount)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const probCol = headers.findIndex((h) => /\b(?:prob|probability|win\s+prob)\b/i.test(h));

    if (costCol >= 0 && fvCol >= 0) {
      const isPdfSummaryRow = (nm: string): boolean =>
        /^(?:(?:grand|portfolio|docket|active|sub[\s-]*)?\s*total(?:\s+(?:cases?|matters?|docket|portfolio|active|all|litigation))?|consolidated\s+total|sum(?:\s+of\b.*)?)$/i.test(
          nm.trim(),
        );
      const probHdrExplicitPct = probCol >= 0 && /%|\b(?:pct|percent)\b/i.test(headers[probCol]!);
      let pDec = 0;
      let pWhole = 0;
      if (probCol >= 0 && !probHdrExplicitPct) {
        for (const r of t.rows) {
          const pc = r.cells.find((x) => x.colIndex === probCol);
          if (!pc || pc.parsed.isPercent || pc.parsed.isBps) continue;
          const v = Number((pc.scaleSource === "banner" ? pc.parsed.displayedValueMicro : pc.parsed.valueMicro)) / 1_000_000;
          if (v > 0 && v <= 1.0) pDec++;
          else if (v > 1 && v <= 100) pWhole++;
        }
      }
      const probDec = !probHdrExplicitPct && pDec > 0 && pDec >= pWhole;
      const parsed: LitigationMatterRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isPdfSummaryRow(lbl)) continue;
        const byCol = new Map(row.cells.map((c) => [c.colIndex, c]));
        const cc = byCol.get(costCol);
        const fc = byCol.get(fvCol);
        if (!cc || !fc) continue;
        const cHdrSc = detectLabelScale(headers[costCol]!);
        const fHdrSc = detectLabelScale(headers[fvCol]!);
        let deployedCost =
          cc.scaleSource === "banner" && cHdrSc !== undefined && cHdrSc !== tblScale
            ? (Number(cc.parsed.displayedValueMicro) / 1_000_000) * cHdrSc
            : Number(cc.parsed.valueMicro) / 1_000_000;
        let fairValue =
          fc.scaleSource === "banner" && fHdrSc !== undefined && fHdrSc !== tblScale
            ? (Number(fc.parsed.displayedValueMicro) / 1_000_000) * fHdrSc
            : Number(fc.parsed.valueMicro) / 1_000_000;
        if (cc.parsed.scaleMultiplier <= 1n) deployedCost = scaleMoneyValue(deployedCost, headers[costCol]!, cc.rawText, tblScale, false);
        if (fc.parsed.scaleMultiplier <= 1n) fairValue = scaleMoneyValue(fairValue, headers[fvCol]!, fc.rawText, tblScale, false);
        let damagesClaimed: number | undefined;
        let damagesRef: LitigationFinanceCellRef | undefined;
        if (dmgCol >= 0 && byCol.has(dmgCol)) {
          const dc = byCol.get(dmgCol)!;
          const dHdrSc = detectLabelScale(headers[dmgCol]!);
          damagesClaimed =
            dc.scaleSource === "banner" && dHdrSc !== undefined && dHdrSc !== tblScale
              ? (Number(dc.parsed.displayedValueMicro) / 1_000_000) * dHdrSc
              : Number(dc.parsed.valueMicro) / 1_000_000;
          if (dc.parsed.scaleMultiplier <= 1n) damagesClaimed = scaleMoneyValue(damagesClaimed, headers[dmgCol]!, dc.rawText, tblScale, false);
          damagesRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${dmgCol + 1}`, label: `${lbl} Damages`, sourceKind: "pdf" };
        }
        let winProbPct: number | undefined;
        if (probCol >= 0 && byCol.has(probCol)) {
          const pc = byCol.get(probCol)!;
          const rawP = Number((pc.scaleSource === "banner" ? pc.parsed.displayedValueMicro : pc.parsed.valueMicro)) / 1_000_000;
          winProbPct = normalizePctValue(rawP, false, pc.parsed.isPercent, pc.parsed.isBps, probDec);
        }
        parsed.push({
          matterName: lbl,
          deployedCost,
          damagesClaimed,
          winProbPct,
          fairValue,
          tableIdx: pdfTblIdx,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${fvCol + 1}`, label: `${lbl} Fair Value`, sourceKind: "pdf" },
          costRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${costCol + 1}`, label: `${lbl} Cost`, sourceKind: "pdf" },
          fvRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${fvCol + 1}`, label: `${lbl} Fair Value`, sourceKind: "pdf" },
          damagesRef,
        });
      }
      if (parsed.length > 0) {
        const sig = parsed
          .map(
            (x) =>
              `${x.matterName.toLowerCase()}:${(x.jurisdiction ?? "").toLowerCase()}:${(x.lawFirm ?? "").toLowerCase()}:${(x.stage ?? "").toLowerCase()}:${Math.round(x.deployedCost ?? 0)}:${Math.round(x.damagesClaimed ?? -1)}:${x.winProbPct !== undefined ? x.winProbPct.toFixed(2) : ""}:${Math.round(x.fairValue ?? 0)}`,
          )
          .sort()
          .join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          matters.push(...parsed);
          pdfTblIdx++;
        } else {
          warnings.push(`Skipped duplicate litigation matter schedule on PDF p.${t.page} (already extracted).`);
        }
      }
      continue;
    }

    let pdfDec = 0;
    let pdfWhole = 0;
    for (const row of t.rows) {
      const m = matchLfField(row.label);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const c0 = row.cells[0];
      if (!c0 || c0.parsed.isPercent || c0.parsed.isBps) continue;
      if (/%|\b(?:pct|percent)\b/i.test(row.label)) {
        pdfWhole++;
        continue;
      }
      const rawV = Number((c0.scaleSource === "banner" ? c0.parsed.displayedValueMicro : c0.parsed.valueMicro)) / 1_000_000;
      if (rawV > 0 && rawV <= 2.5) pdfDec++;
      else if (rawV >= 5 && rawV <= 500) pdfWhole++;
    }
    const pdfUsesDec = pdfDec > 0 && pdfDec >= pdfWhole;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const matched = matchLfField(row.label);
      if (!matched || fields[matched.key]) continue;
      const isNonMoney = !MONEY_KEYS.has(matched.key);
      const cand = row.cells.find((c) => !(isNonMoney && c.parsed.currency && !c.parsed.isPercent && !c.parsed.isBps));
      if (!cand) continue;
      const explicitSc = MONEY_KEYS.has(matched.key) ? detectLabelScale(row.label) : undefined;
      let v: number;
      if (MONEY_KEYS.has(matched.key) && cand.scaleSource === "banner" && explicitSc !== undefined && explicitSc !== tblScale) {
        v = (Number(cand.parsed.displayedValueMicro) / 1_000_000) * explicitSc;
      } else {
        v = Number((isNonMoney && cand.scaleSource === "banner" ? cand.parsed.displayedValueMicro : cand.parsed.valueMicro)) / 1_000_000;
      }
      if (MONEY_KEYS.has(matched.key)) {
        if (cand.parsed.scaleMultiplier <= 1n) v = scaleMoneyValue(v, row.label, cand.rawText, tblScale, false);
      } else if (PCT_KEYS.has(matched.key)) {
        const explicitPctLabel = /%|\b(?:pct|percent)\b/i.test(row.label);
        v = normalizePctValue(v, false, cand.parsed.isPercent, cand.parsed.isBps, explicitPctLabel ? false : pdfUsesDec);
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
    const matched = matchLfField(nc.label);
    if (!matched || fields[matched.key]) continue;
    const isNonMoney = !MONEY_KEYS.has(matched.key);
    if (isNonMoney && nc.parsed.currency && !nc.parsed.isPercent && !nc.parsed.isBps) continue;
    let v = Number(nc.parsed.valueMicro) / 1_000_000;
    if (PCT_KEYS.has(matched.key)) v = normalizePctValue(v, false, nc.parsed.isPercent, nc.parsed.isBps, false);
    fields[matched.key] = {
      value: v,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim-${ni + 1}`, label: nc.label, sourceKind: "pdf" },
      rawText: nc.rawText,
    };
  }

  return { fields, matters, currency, periodLabel: "Current", hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

export function runLitigationFinanceAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: LitigationFinanceAuditOptions = {},
): LitigationFinanceReport {
  const finiteOpt = (v: number | undefined, def: number): number => (v !== undefined && Number.isFinite(v) ? v : def);
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 50_000));
  const pctTol = Math.max(0.01, finiteOpt(opts.pctTolerance, 0.25));
  const maxLossRatePct = Math.max(1, Math.min(45, finiteOpt(opts.maxLossRatePct, 25.0)));
  const maxMarkupMultipleX = Math.max(1.0, Math.min(4.0, finiteOpt(opts.maxMarkupMultipleX, 2.5)));
  const maxSingleCasePct = Math.max(5, Math.min(30, finiteOpt(opts.maxSingleCasePct, 15.0)));
  const minUnfundedCoveragePct = Math.max(100, Math.min(300, finiteOpt(opts.minUnfundedCoveragePct, 125.0)));

  const extracted = isWorkbook(source) ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, matters, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = extracted;
  const sourceName = source.fileName;
  const checks: LitigationFinanceCheck[] = [];

  if (!hasDomainAnchor || hasExclusionSignal || (Object.keys(f).length < 3 && matters.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { matterCount: matters.length, lfScore: 0, lfGrade: "N/A" },
      matters,
      checks: [],
      warnings: [
        ...warnings,
        hasExclusionSignal
          ? "Workbook belongs to a non-Litigation-Finance domain (strict exclusion active)."
          : "No Institutional Litigation Finance / Legal-Claim Portfolio schedule detected.",
      ],
    };
  }

  // LF-ERR: Formula Error Integrity Gate
  if (formulaErrors.length > 0) {
    checks.push({
      id: "LF-ERR",
      kind: "LF_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors on Litigation Finance Portfolio Sheets",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `${formulaErrors.length} formula error cell${formulaErrors.length === 1 ? "" : "s"} detected (${formulaErrors.slice(0, 5).map((r) => `${r.sheet}!${r.address}:${r.label}`).join(", ")}).`,
      refs: formulaErrors.slice(0, 10),
    });
  }

  const totComm = f.totalCommitments?.value;
  const deployed = f.deployedCapital?.value;
  const undrawn = f.undrawnCommitments?.value;
  const activeCost = f.activeCostBasis?.value;
  const realCost = f.realizedCostBasis?.value;
  const realLoss = f.realizedLosses?.value;
  const realProc = f.realizedProceeds?.value;
  const unrGain = f.netUnrealizedGain?.value;
  const portFv = f.portfolioFairValue?.value;
  const repRoic = f.realizedRoicPct?.value;
  const repIrr = f.realizedIrrPct?.value;
  const avgDur = f.weightedAvgDurationYrs?.value;
  const repLossRate = f.lossRatePct?.value;
  const repDpi = f.dpiX?.value;
  const repRvpi = f.rvpiX?.value;
  const repTvpi = f.tvpiX?.value;
  const repMarkup = f.markupMultipleX?.value;
  const grossAward = f.grossAwardOrSettlement?.value;
  const counselFee = f.counselContingencyFee?.value;
  const atePrem = f.ateInsurancePremium?.value;
  const funderRet = f.funderPriorityReturn?.value;
  const claimantNet = f.claimantNetRecovery?.value;
  const cash = f.unrestrictedCash?.value;
  const revolver = f.undrawnCreditFacility?.value;
  const repUnfCov = f.unfundedCoveragePct?.value;

  // LF-NEG: Non-negative sanity guards (netUnrealizedGain, realizedRoicPct, realizedIrrPct can legitimately be negative!)
  const negItems: Array<{ name: string; val: number; ref: LitigationFinanceCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Total Commitments", f.totalCommitments, true],
    ["Deployed Capital", f.deployedCapital, false],
    ["Undrawn Commitments", f.undrawnCommitments, false],
    ["Active Case Cost Basis", f.activeCostBasis, false],
    ["Realized Case Cost Basis", f.realizedCostBasis, false],
    ["Realized Losses", f.realizedLosses, false],
    ["Realized Proceeds", f.realizedProceeds, false],
    ["Portfolio Fair Value", f.portfolioFairValue, false],
    ["Weighted-Avg Duration (Yrs)", f.weightedAvgDurationYrs, true],
    ["Loss Rate (%)", f.lossRatePct, false],
    ["DPI (x)", f.dpiX, false],
    ["RVPI (x)", f.rvpiX, false],
    ["TVPI (x)", f.tvpiX, false],
    ["Markup Multiple (x)", f.markupMultipleX, false],
    ["Gross Award / Settlement", f.grossAwardOrSettlement, false],
    ["Counsel Contingency Fee", f.counselContingencyFee, false],
    ["ATE Insurance Premium", f.ateInsurancePremium, false],
    ["Funder Priority Return", f.funderPriorityReturn, false],
    ["Claimant Net Recovery", f.claimantNetRecovery, false],
    ["Unrestricted Cash", f.unrestrictedCash, false],
    ["Undrawn Credit Facility", f.undrawnCreditFacility, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (strictPos ? fld.value <= 0 : fld.value < 0)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const mt of matters) {
    const mRef = mt.ref ?? mt.fvRef ?? mt.costRef;
    if (mt.deployedCost !== undefined && mt.deployedCost < 0 && mt.costRef) negItems.push({ name: `${mt.matterName} Deployed Cost`, val: mt.deployedCost, ref: mt.costRef });
    if (mt.fairValue !== undefined && mt.fairValue < 0 && mt.fvRef) negItems.push({ name: `${mt.matterName} Fair Value`, val: mt.fairValue, ref: mt.fvRef });
    if (mt.damagesClaimed !== undefined && mt.damagesClaimed <= 0 && mt.damagesRef) negItems.push({ name: `${mt.matterName} Damages`, val: mt.damagesClaimed, ref: mt.damagesRef });
    if (mt.winProbPct !== undefined && (mt.winProbPct < 0 || mt.winProbPct > 100) && mRef) negItems.push({ name: `${mt.matterName} Win Prob %`, val: mt.winProbPct, ref: mRef });
  }
  if (negItems.length > 0) {
    checks.push({
      id: "LF-NEG",
      kind: "LF_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative Commitments, Cost Basis, Fair Value, Waterfall & Win Probability Bounds",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // LF-01: Total Commitments = Deployed Capital + Undrawn Commitments
  if (totComm !== undefined && deployed !== undefined && undrawn !== undefined) {
    const exp = deployed + undrawn;
    const diff = Math.abs(totComm - exp);
    const tol = Math.max(matDollars, totComm * 0.002);
    checks.push({
      id: "LF-01",
      kind: "LF_COMMITMENTS_FV",
      category: "Commitments & ASC 820 / IFRS 13 Fair Value",
      title: "Total Portfolio Commitments = Deployed Capital + Undrawn Commitments",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: exp,
      actualValue: totComm,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total Commitments (${fmtMoney(totComm, currency)}) ties to Deployed (${fmtMoney(deployed, currency)}) + Undrawn (${fmtMoney(undrawn, currency)}).`
          : `COMMITMENT BRIDGE BREAK: Total Commitments (${fmtMoney(totComm, currency)}) vs Deployed + Undrawn (${fmtMoney(exp, currency)}).`,
      refs: [f.totalCommitments!.ref, f.deployedCapital!.ref, f.undrawnCommitments!.ref],
    });
  }

  // LF-02: Deployed Capital = Active Case Cost Basis + Realized Case Cost Basis
  if (deployed !== undefined && activeCost !== undefined && realCost !== undefined) {
    const exp = activeCost + realCost;
    const diff = Math.abs(deployed - exp);
    const tol = Math.max(matDollars, deployed * 0.002);
    checks.push({
      id: "LF-02",
      kind: "LF_COMMITMENTS_FV",
      category: "Commitments & ASC 820 / IFRS 13 Fair Value",
      title: "Total Deployed Capital = Active Case Cost Basis + Realized Case Cost Basis",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: exp,
      actualValue: deployed,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Deployed Capital (${fmtMoney(deployed, currency)}) ties to Active Cost (${fmtMoney(activeCost, currency)}) + Realized Cost (${fmtMoney(realCost, currency)}).`
          : `DEPLOYED COST BASIS BREAK: Deployed Capital (${fmtMoney(deployed, currency)}) vs Active + Realized (${fmtMoney(exp, currency)}).`,
      refs: [f.deployedCapital!.ref, f.activeCostBasis!.ref, f.realizedCostBasis!.ref],
    });
  }

  // LF-03: Portfolio Fair Value = Active Case Cost Basis + Net Unrealized Fair Value Gains
  if (portFv !== undefined && activeCost !== undefined && unrGain !== undefined) {
    const expFv = activeCost + unrGain;
    const diff = Math.abs(portFv - expFv);
    const tol = Math.max(matDollars, Math.abs(portFv) * 0.002);
    checks.push({
      id: "LF-03",
      kind: "LF_COMMITMENTS_FV",
      category: "Commitments & ASC 820 / IFRS 13 Fair Value",
      title: "Portfolio Fair Value (ASC 820 / IFRS 13 Level 3) = Active Cost Basis + Net Unrealized Gain",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expFv,
      actualValue: portFv,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Portfolio Fair Value (${fmtMoney(portFv, currency)}) ties to Active Cost (${fmtMoney(activeCost, currency)}) + Unrealized Gain (${fmtMoney(unrGain, currency)}).`
          : `ASC 820 FAIR VALUE BREAK: Portfolio FV (${fmtMoney(portFv, currency)}) vs Active Cost + Gain (${fmtMoney(expFv, currency)}).`,
      refs: [f.portfolioFairValue!.ref, f.activeCostBasis!.ref, f.netUnrealizedGain!.ref],
    });
  }

  // LF-04: Fair-Value Markup Discipline (Unrealized FV / Active Cost Basis <= 2.50x Watch / > 4.00x Hard FAIL)
  const compMarkup = portFv !== undefined && activeCost !== undefined && activeCost > 0 ? portFv / activeCost : undefined;
  if (repMarkup !== undefined && compMarkup !== undefined) {
    const diff = Math.abs(repMarkup - compMarkup);
    checks.push({
      id: "LF-04A",
      kind: "LF_COMMITMENTS_FV",
      category: "Commitments & ASC 820 / IFRS 13 Fair Value",
      title: "Reported Fair-Value Markup Multiple Ties to Portfolio Fair Value / Active Cost Basis",
      status: diff <= 0.05 ? "PASS" : "FAIL",
      expectedValue: compMarkup,
      actualValue: repMarkup,
      unit: "MULT",
      detail:
        diff <= 0.05
          ? `Reported Markup Multiple (${fmtMult(repMarkup)}) ties to ${fmtMoney(portFv, currency)} / ${fmtMoney(activeCost, currency)} = ${fmtMult(compMarkup)}.`
          : `MARKUP MULTIPLE BREAK: Reported (${fmtMult(repMarkup)}) vs computed ${fmtMult(compMarkup)}.`,
      refs: [f.markupMultipleX!.ref, f.portfolioFairValue!.ref, f.activeCostBasis!.ref],
    });
  }
  const worstMarkup =
    repMarkup !== undefined && compMarkup !== undefined ? Math.max(repMarkup, compMarkup) : (compMarkup ?? repMarkup);
  if (worstMarkup !== undefined) {
    const mkSt = worstMarkup > 4.0 ? "FAIL" : worstMarkup > maxMarkupMultipleX ? "WARN" : "PASS";
    checks.push({
      id: "LF-04",
      kind: "LF_COMMITMENTS_FV",
      category: "Commitments & ASC 820 / IFRS 13 Fair Value",
      title: `Level 3 Unrealized Fair-Value Markup Discipline (<= ${maxMarkupMultipleX.toFixed(2)}x / Over-Marking FAIL > 4.00x)`,
      status: mkSt,
      expectedValue: maxMarkupMultipleX,
      actualValue: worstMarkup,
      unit: "MULT",
      detail:
        mkSt === "PASS"
          ? `Unrealized Markup Multiple (${fmtMult(worstMarkup)}) is disciplined within institutional ceiling (${fmtMult(maxMarkupMultipleX)}).`
          : mkSt === "FAIL"
            ? `AGGRESSIVE LEVEL 3 OVER-MARKING: Unrealized Markup (${fmtMult(worstMarkup)}) exceeds 4.00x active cost basis.`
            : `Elevated Unrealized Markup: ${fmtMult(worstMarkup)} exceeds target conservatism ceiling (${fmtMult(maxMarkupMultipleX)}).`,
      refs: [f.markupMultipleX?.ref, f.portfolioFairValue?.ref, f.activeCostBasis?.ref].filter(Boolean) as LitigationFinanceCellRef[],
    });
  }

  // LF-05: DPI / RVPI / TVPI Reconciliation (DPI = Proceeds/Deployed, RVPI = FV/Deployed, TVPI = DPI + RVPI)
  const compDpi = realProc !== undefined && deployed !== undefined && deployed > 0 ? realProc / deployed : undefined;
  const compRvpi = portFv !== undefined && deployed !== undefined && deployed > 0 ? portFv / deployed : undefined;
  const compTvpi = compDpi !== undefined && compRvpi !== undefined ? compDpi + compRvpi : undefined;
  if (repDpi !== undefined && compDpi !== undefined) {
    const diff = Math.abs(repDpi - compDpi);
    checks.push({
      id: "LF-05A",
      kind: "LF_RETURNS_MOIC",
      category: "Realized Returns, MOIC & Loss Rate",
      title: "DPI (x) = Realized Cash Proceeds / Total Deployed Capital",
      status: diff <= 0.03 ? "PASS" : "FAIL",
      expectedValue: compDpi,
      actualValue: repDpi,
      unit: "MULT",
      detail:
        diff <= 0.03
          ? `DPI (${fmtMult(repDpi)}) ties to ${fmtMoney(realProc, currency)} / ${fmtMoney(deployed, currency)} = ${fmtMult(compDpi)}.`
          : `DPI BREAK: Reported (${fmtMult(repDpi)}) vs computed ${fmtMult(compDpi)}.`,
      refs: [f.dpiX!.ref, f.realizedProceeds!.ref, f.deployedCapital!.ref],
    });
  }
  if (repRvpi !== undefined && compRvpi !== undefined) {
    const diff = Math.abs(repRvpi - compRvpi);
    checks.push({
      id: "LF-05B",
      kind: "LF_RETURNS_MOIC",
      category: "Realized Returns, MOIC & Loss Rate",
      title: "RVPI (x) = Portfolio Fair Value / Total Deployed Capital",
      status: diff <= 0.03 ? "PASS" : "FAIL",
      expectedValue: compRvpi,
      actualValue: repRvpi,
      unit: "MULT",
      detail:
        diff <= 0.03
          ? `RVPI (${fmtMult(repRvpi)}) ties to ${fmtMoney(portFv, currency)} / ${fmtMoney(deployed, currency)} = ${fmtMult(compRvpi)}.`
          : `RVPI BREAK: Reported (${fmtMult(repRvpi)}) vs computed ${fmtMult(compRvpi)}.`,
      refs: [f.rvpiX!.ref, f.portfolioFairValue!.ref, f.deployedCapital!.ref],
    });
  }
  if (repTvpi !== undefined && (compTvpi !== undefined || (repDpi !== undefined && repRvpi !== undefined))) {
    const expTvpi = compTvpi ?? (repDpi! + repRvpi!);
    const diff = Math.abs(repTvpi - expTvpi);
    checks.push({
      id: "LF-05C",
      kind: "LF_RETURNS_MOIC",
      category: "Realized Returns, MOIC & Loss Rate",
      title: "TVPI (x) = DPI (x) + RVPI (x)",
      status: diff <= 0.03 ? "PASS" : "FAIL",
      expectedValue: expTvpi,
      actualValue: repTvpi,
      unit: "MULT",
      detail:
        diff <= 0.03
          ? `TVPI (${fmtMult(repTvpi)}) ties to DPI + RVPI (${fmtMult(expTvpi)}).`
          : `TVPI IDENTITY BREAK: Reported TVPI (${fmtMult(repTvpi)}) vs DPI + RVPI (${fmtMult(expTvpi)}).`,
      refs: [f.tvpiX!.ref, f.dpiX?.ref, f.rvpiX?.ref].filter(Boolean) as LitigationFinanceCellRef[],
    });
  }

  // LF-06: Realized ROIC & Implied IRR vs Weighted-Average Duration
  const compRoic = realProc !== undefined && realCost !== undefined && realCost > 0 ? ((realProc - realCost) / realCost) * 100 : undefined;
  if (repRoic !== undefined && compRoic !== undefined) {
    const diff = Math.abs(repRoic - compRoic);
    checks.push({
      id: "LF-06A",
      kind: "LF_RETURNS_MOIC",
      category: "Realized Returns, MOIC & Loss Rate",
      title: "Realized ROIC (%) = (Realized Proceeds − Realized Cost) / Realized Cost",
      status: diff <= pctTol * 2 ? "PASS" : "FAIL",
      expectedValue: compRoic,
      actualValue: repRoic,
      unit: "PCT",
      detail:
        diff <= pctTol * 2
          ? `Realized ROIC (${fmtPct(repRoic)}) reconciles to (${fmtMoney(realProc, currency)} − ${fmtMoney(realCost, currency)}) / ${fmtMoney(realCost, currency)} = ${fmtPct(compRoic)}.`
          : `REALIZED ROIC BREAK: Reported (${fmtPct(repRoic)}) vs computed ${fmtPct(compRoic)}.`,
      refs: [f.realizedRoicPct!.ref, f.realizedProceeds!.ref, f.realizedCostBasis!.ref],
    });
  }
  const effRoic = compRoic ?? repRoic;
  if (repIrr !== undefined && effRoic !== undefined && avgDur !== undefined && avgDur > 0 && effRoic > -100) {
    const implIrr = (Math.pow(1 + effRoic / 100, 1 / avgDur) - 1) * 100;
    // RT169-14: Guard against overflow (`Infinity`) on tiny weighted-average case duration!
    if (Number.isFinite(implIrr)) {
      const diff = Math.abs(repIrr - implIrr);
      const irrSt = diff <= 4.0 ? "PASS" : diff <= 10.0 ? "WARN" : "FAIL";
      checks.push({
        id: "LF-06B",
        kind: "LF_RETURNS_MOIC",
        category: "Realized Returns, MOIC & Loss Rate",
        title: "Realized IRR (%) Consistency with ROIC & Weighted-Average Case Duration",
        status: irrSt,
        expectedValue: implIrr,
        actualValue: repIrr,
        unit: "PCT",
        detail:
          irrSt === "PASS"
            ? `Reported IRR (${fmtPct(repIrr)}) aligns with (1 + ${fmtPct(effRoic)})^(1/${avgDur.toFixed(2)}) − 1 = ${fmtPct(implIrr)}.`
            : `IRR / DURATION DISCREPANCY: Reported IRR (${fmtPct(repIrr)}) deviates from ROIC-implied ${fmtPct(implIrr)} at ${fmtYrs(avgDur)} duration (Δ ${diff.toFixed(2)}pp).`,
        refs: [f.realizedIrrPct!.ref, f.weightedAvgDurationYrs!.ref, f.realizedRoicPct?.ref].filter(Boolean) as LitigationFinanceCellRef[],
      });
    } else {
      warnings.push(`Skipped LF-06B duration-implied IRR check because duration (${avgDur}) overflows annualized IRR.`);
    }
  }

  // LF-07: Realized Case Loss Rate Reconciliation & Ceiling
  const compLossRate = realLoss !== undefined && realCost !== undefined && realCost > 0 ? (realLoss / realCost) * 100 : undefined;
  if (repLossRate !== undefined && compLossRate !== undefined) {
    const diff = Math.abs(repLossRate - compLossRate);
    checks.push({
      id: "LF-07A",
      kind: "LF_RETURNS_MOIC",
      category: "Realized Returns, MOIC & Loss Rate",
      title: "Realized Loss Rate (%) = Realized Case Losses / Realized Cost Basis",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compLossRate,
      actualValue: repLossRate,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reported Loss Rate (${fmtPct(repLossRate)}) ties to ${fmtMoney(realLoss, currency)} / ${fmtMoney(realCost, currency)} = ${fmtPct(compLossRate)}.`
          : `LOSS RATE BREAK: Reported (${fmtPct(repLossRate)}) vs computed ${fmtPct(compLossRate)}.`,
      refs: [f.lossRatePct!.ref, f.realizedLosses!.ref, f.realizedCostBasis!.ref],
    });
  }
  const worstLossRate =
    repLossRate !== undefined && compLossRate !== undefined ? Math.max(repLossRate, compLossRate) : (compLossRate ?? repLossRate);
  if (worstLossRate !== undefined) {
    const lrSt = worstLossRate > 45.0 ? "FAIL" : worstLossRate > maxLossRatePct ? "WARN" : "PASS";
    checks.push({
      id: "LF-07",
      kind: "LF_RETURNS_MOIC",
      category: "Realized Returns, MOIC & Loss Rate",
      title: `Realized Litigation Loss Rate Ceiling (<= ${maxLossRatePct.toFixed(1)}% / Distress > 45.0%)`,
      status: lrSt,
      expectedValue: maxLossRatePct,
      actualValue: worstLossRate,
      unit: "PCT",
      detail:
        lrSt === "PASS"
          ? `Realized Loss Rate (${fmtPct(worstLossRate)}) is within institutional underwriting ceiling (${fmtPct(maxLossRatePct)}).`
          : lrSt === "FAIL"
            ? `UNDERWRITING LOSS BREACH: Realized Loss Rate (${fmtPct(worstLossRate)}) exceeds 45.0% distress threshold.`
            : `Elevated Loss Rate: ${fmtPct(worstLossRate)} exceeds target underwriting ceiling (${fmtPct(maxLossRatePct)}).`,
      refs: [f.lossRatePct?.ref, f.realizedLosses?.ref, f.realizedCostBasis?.ref].filter(Boolean) as LitigationFinanceCellRef[],
    });
  }

  // LF-08: Settlement / Award Distribution Waterfall (Gross − Counsel Fee − ATE Premium − Funder Priority = Claimant Net)
  if (grossAward !== undefined && claimantNet !== undefined && (counselFee !== undefined || atePrem !== undefined || funderRet !== undefined)) {
    const expNet = grossAward - (counselFee ?? 0) - (atePrem ?? 0) - (funderRet ?? 0);
    const diff = Math.abs(claimantNet - expNet);
    const tol = Math.max(matDollars, grossAward * 0.002);
    checks.push({
      id: "LF-08",
      kind: "LF_WATERFALL_LIQUIDITY",
      category: "Settlement Waterfall & Unfunded Liquidity",
      title: "Litigation Settlement Waterfall (Gross Award − Counsel Fee − ATE Premium − Funder Return = Claimant Net)",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expNet,
      actualValue: claimantNet,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Claimant Net Recovery (${fmtMoney(claimantNet, currency)}) reconciles to Gross Award (${fmtMoney(grossAward, currency)}) net of Counsel/ATE/Funder waterfall (${fmtMoney(expNet, currency)}).`
          : `SETTLEMENT WATERFALL BREAK: Claimant Net (${fmtMoney(claimantNet, currency)}) vs implied ${fmtMoney(expNet, currency)} (Δ ${fmtMoney(diff, currency)}).`,
      refs: [f.grossAwardOrSettlement!.ref, f.counselContingencyFee?.ref, f.ateInsurancePremium?.ref, f.funderPriorityReturn?.ref, f.claimantNetRecovery!.ref].filter(Boolean) as LitigationFinanceCellRef[],
    });
  }

  // LF-09: Fund Liquidity & Unfunded Commitment Coverage ((Cash + Revolver) / Undrawn Commitments >= 125% / Hard FAIL < 100%)
  const availLiq = cash !== undefined || revolver !== undefined ? (cash ?? 0) + (revolver ?? 0) : undefined;
  const compUnfCov = availLiq !== undefined && undrawn !== undefined && undrawn > 0 ? (availLiq / undrawn) * 100 : undefined;
  if (repUnfCov !== undefined && compUnfCov !== undefined) {
    const diff = Math.abs(repUnfCov - compUnfCov);
    checks.push({
      id: "LF-09A",
      kind: "LF_WATERFALL_LIQUIDITY",
      category: "Settlement Waterfall & Unfunded Liquidity",
      title: "Unfunded Commitment Coverage (%) = (Cash + Undrawn Revolver) / Undrawn Commitments",
      status: diff <= pctTol * 2 ? "PASS" : "FAIL",
      expectedValue: compUnfCov,
      actualValue: repUnfCov,
      unit: "PCT",
      detail:
        diff <= pctTol * 2
          ? `Reported Unfunded Coverage (${fmtPct(repUnfCov)}) ties to ${fmtMoney(availLiq, currency)} / ${fmtMoney(undrawn, currency)} = ${fmtPct(compUnfCov)}.`
          : `UNFUNDED COVERAGE BREAK: Reported (${fmtPct(repUnfCov)}) vs computed ${fmtPct(compUnfCov)}.`,
      refs: [f.unfundedCoveragePct!.ref, f.unrestrictedCash?.ref, f.undrawnCreditFacility?.ref, f.undrawnCommitments!.ref].filter(Boolean) as LitigationFinanceCellRef[],
    });
  }
  const worstUnfCov =
    repUnfCov !== undefined && compUnfCov !== undefined ? Math.min(repUnfCov, compUnfCov) : (compUnfCov ?? repUnfCov);
  if (worstUnfCov !== undefined) {
    const covSt = worstUnfCov < 100.0 ? "FAIL" : worstUnfCov < minUnfundedCoveragePct ? "WARN" : "PASS";
    checks.push({
      id: "LF-09",
      kind: "LF_WATERFALL_LIQUIDITY",
      category: "Settlement Waterfall & Unfunded Liquidity",
      title: `Unfunded Case Commitment Liquidity Coverage (>= ${minUnfundedCoveragePct.toFixed(1)}% / Hard Deficit < 100.0%)`,
      status: covSt,
      expectedValue: minUnfundedCoveragePct,
      actualValue: worstUnfCov,
      unit: "PCT",
      detail:
        covSt === "PASS"
          ? `Available Liquidity covers ${fmtPct(worstUnfCov)} of Undrawn Case Commitments (floor ${fmtPct(minUnfundedCoveragePct)}).`
          : covSt === "FAIL"
            ? `COMMITMENT LIQUIDITY DEFICIT: Available Liquidity covers only ${fmtPct(worstUnfCov)} (< 100.0%) of binding Undrawn Case Commitments.`
            : `Tight Unfunded Liquidity Cushion: ${fmtPct(worstUnfCov)} is below target ${fmtPct(minUnfundedCoveragePct)}.`,
      refs: [f.unfundedCoveragePct?.ref, f.unrestrictedCash?.ref, f.undrawnCreditFacility?.ref, f.undrawnCommitments?.ref].filter(Boolean) as LitigationFinanceCellRef[],
    });
  }

  // LF-10: Multi-Matter Case Docket Schedule (Group per tableIdx, Sum FV = Portfolio FV, Per-Case FV <= Damages Claimed, Concentration)
  let docketSumCost: number | undefined;
  let docketSumFairValue: number | undefined;
  let maxSingleCaseSharePct: number | undefined;
  let maxLawFirmSharePct: number | undefined;

  if (matters.length > 0) {
    const groups = new Map<number, LitigationMatterRow[]>();
    for (const mt of matters) {
      const k = mt.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(mt);
      groups.set(k, arr);
    }
    const groupList = [...groups.values()];
    const primary = groupList[0]!;
    docketSumCost = primary.reduce((a, m) => a + (m.deployedCost ?? 0), 0);
    docketSumFairValue = primary.reduce((a, m) => a + (m.fairValue ?? 0), 0);

    if (portFv !== undefined) {
      const brokenFv: string[] = [];
      const brokenRefs: LitigationFinanceCellRef[] = [];
      let worstFv = docketSumFairValue;
      for (let gi = 0; gi < groupList.length; gi++) {
        const grp = groupList[gi]!;
        const gSum = grp.reduce((a, m) => a + (m.fairValue ?? 0), 0);
        const diff = Math.abs(gSum - portFv);
        const tol = Math.max(matDollars, Math.abs(portFv) * 0.005);
        if (diff > tol) {
          brokenFv.push(`Docket ${gi + 1}: ${fmtMoney(gSum, currency)}`);
          worstFv = gSum;
          for (const m of grp.slice(0, 6)) {
            if (m.fvRef) brokenRefs.push(m.fvRef);
          }
        }
      }
      checks.push({
        id: "LF-10A",
        kind: "LF_DOCKET_SCHEDULE",
        category: "Case Docket & Concentration",
        title: "Sum of Case Docket Fair Values Ties to Total Portfolio Fair Value",
        status: brokenFv.length === 0 ? "PASS" : "FAIL",
        expectedValue: portFv,
        actualValue: worstFv,
        unit: "MONEY",
        detail:
          brokenFv.length === 0
            ? `All ${groupList.length} case docket schedule${groupList.length === 1 ? "" : "s"} (${matters.length} matters) tie to Portfolio Fair Value (${fmtMoney(portFv, currency)}).`
            : `DOCKET FAIR VALUE MISMATCH: ${brokenFv.join("; ")} vs Portfolio FV (${fmtMoney(portFv, currency)}).`,
        // RT169-12: Cite broken docket group(s) refs when a secondary schedule fails!
        refs: [
          f.portfolioFairValue!.ref,
          ...(brokenRefs.length > 0 ? brokenRefs.slice(0, 6) : matters.slice(0, 6).map((m) => m.fvRef!).filter(Boolean)),
        ],
      });
    }

    // Per-matter cap: Fair Value cannot exceed Damages Claimed!
    const withDamages = matters.filter((m) => m.fairValue !== undefined && m.damagesClaimed !== undefined);
    if (withDamages.length > 0) {
      const cappedBreaches = withDamages.filter((m) => m.fairValue! > m.damagesClaimed! + matDollars);
      checks.push({
        id: "LF-10B",
        kind: "LF_DOCKET_SCHEDULE",
        category: "Case Docket & Concentration",
        title: "Per-Matter Fair Value <= Maximum Legal Damages Claimed",
        status: cappedBreaches.length === 0 ? "PASS" : "FAIL",
        expectedValue: 0,
        actualValue: cappedBreaches.length,
        unit: "COUNT",
        detail:
          cappedBreaches.length === 0
            ? `All ${withDamages.length} matters carry Fair Value strictly within legal Damages Claimed.`
            : `IMPOSSIBLE MARKUP: ${cappedBreaches.map((b) => `${b.matterName} (FV ${fmtMoney(b.fairValue, currency)} > Damages ${fmtMoney(b.damagesClaimed, currency)})`).join("; ")}.`,
        refs: cappedBreaches.length > 0
          ? (cappedBreaches.slice(0, 6).map((b) => b.fvRef ?? b.ref).filter(Boolean) as LitigationFinanceCellRef[])
          : (withDamages.slice(0, 4).map((m) => m.fvRef ?? m.ref).filter(Boolean) as LitigationFinanceCellRef[]),
      });
    }

    // RT169-03 + RT169-10 + RT169-12: Evaluate Single-Case & Law-Firm Concentration across EVERY docket group (case-insensitive firm keys, incl. 100% single-firm concentration)!
    let worstCaseShare = -1;
    let worstCaseMatter: LitigationMatterRow | undefined;
    let worstFirmShare = -1;
    let worstFirmName = "";
    let worstFirmRefs: LitigationFinanceCellRef[] = [];

    for (const grp of groupList) {
      if (grp.length < 2) continue;
      const gFvSum = grp.reduce((a, m) => a + (m.fairValue ?? 0), 0);
      const gDenom = portFv && portFv > 0 ? portFv : gFvSum;
      if (gDenom <= 0) continue;

      for (const m of grp) {
        const share = ((m.fairValue ?? 0) / gDenom) * 100;
        if (share > worstCaseShare) {
          worstCaseShare = share;
          worstCaseMatter = m;
        }
      }

      const byFirm = new Map<string, { display: string; amt: number; refs: LitigationFinanceCellRef[] }>();
      for (const m of grp) {
        if (m.lawFirm && m.fairValue !== undefined) {
          const disp = m.lawFirm.trim();
          if (!disp) continue;
          const fk = disp.toLowerCase();
          const cur = byFirm.get(fk) ?? { display: disp, amt: 0, refs: [] };
          cur.amt += m.fairValue;
          if (m.fvRef && cur.refs.length < 4) cur.refs.push(m.fvRef);
          byFirm.set(fk, cur);
        }
      }
      if (byFirm.size >= 1) {
        for (const entry of byFirm.values()) {
          const share = (entry.amt / gDenom) * 100;
          if (share > worstFirmShare) {
            worstFirmShare = share;
            worstFirmName = entry.display;
            worstFirmRefs = entry.refs;
          }
        }
      }
    }

    if (worstCaseMatter && worstCaseShare >= 0) {
      maxSingleCaseSharePct = worstCaseShare;
      const scSt = maxSingleCaseSharePct > 30.0 ? "FAIL" : maxSingleCaseSharePct > maxSingleCasePct ? "WARN" : "PASS";
      checks.push({
        id: "LF-10C",
        kind: "LF_DOCKET_SCHEDULE",
        category: "Case Docket & Concentration",
        title: `Single-Case Exposure Concentration Cap (<= ${maxSingleCasePct.toFixed(1)}% / Hard Cap 30.0%)`,
        status: scSt,
        expectedValue: maxSingleCasePct,
        actualValue: maxSingleCaseSharePct,
        unit: "PCT",
        detail:
          scSt === "PASS"
            ? `Largest single matter (${worstCaseMatter.matterName}: ${fmtPct(maxSingleCaseSharePct)}) is within concentration ceiling (${fmtPct(maxSingleCasePct)}).`
            : scSt === "FAIL"
              ? `BINARY CASE CONCENTRATION BREACH: ${worstCaseMatter.matterName} represents ${fmtPct(maxSingleCaseSharePct)} (> 30.0%) of Portfolio Fair Value.`
              : `Elevated Single-Case Concentration: ${worstCaseMatter.matterName} is ${fmtPct(maxSingleCaseSharePct)} of Portfolio Fair Value (cap ${fmtPct(maxSingleCasePct)}).`,
        refs: [worstCaseMatter.fvRef ?? worstCaseMatter.ref].filter(Boolean) as LitigationFinanceCellRef[],
      });
    }

    if (worstFirmName && worstFirmShare >= 0) {
      maxLawFirmSharePct = worstFirmShare;
      const lfSt = maxLawFirmSharePct > 50.0 ? "FAIL" : maxLawFirmSharePct > 35.0 ? "WARN" : "PASS";
      checks.push({
        id: "LF-10D",
        kind: "LF_DOCKET_SCHEDULE",
        category: "Case Docket & Concentration",
        title: "Single Law-Firm Counterparty Concentration Cap (<= 35.0% / Hard Cap 50.0%)",
        status: lfSt,
        expectedValue: 35.0,
        actualValue: maxLawFirmSharePct,
        unit: "PCT",
        detail:
          lfSt === "PASS"
            ? `Largest lead counsel (${worstFirmName}: ${fmtPct(maxLawFirmSharePct)}) is within 35.0% diversification cap.`
            : `Law-firm concentration: ${worstFirmName} manages ${fmtPct(maxLawFirmSharePct)} of Portfolio Fair Value.`,
        refs: worstFirmRefs,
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
      metrics: { totalCommitments: totComm, portfolioFairValue: portFv, matterCount: matters.length, lfScore: 0, lfGrade: "N/A" },
      matters,
      checks: [],
      warnings: [...warnings, "Insufficient paired Litigation Finance metrics to execute deterministic proofs."],
    };
  }

  let score = Math.round(((passCount + 0.5 * warningCount) / totalChecks) * 100);
  // RT169-13: Include ALL reconciliation breaks & hard concentration breaches in hasCriticalBreach (no FAIL report gets grade A!)
  const hasCriticalBreach = checks.some(
    (c) =>
      (c.id === "LF-01" ||
        c.id === "LF-02" ||
        c.id === "LF-03" ||
        c.id === "LF-04A" ||
        c.id === "LF-04" ||
        c.id === "LF-05A" ||
        c.id === "LF-05B" ||
        c.id === "LF-05C" ||
        c.id === "LF-06A" ||
        c.id === "LF-06B" ||
        c.id === "LF-07A" ||
        c.id === "LF-07" ||
        c.id === "LF-08" ||
        c.id === "LF-09A" ||
        c.id === "LF-09" ||
        c.id === "LF-10A" ||
        c.id === "LF-10B" ||
        c.id === "LF-10C" ||
        c.id === "LF-10D" ||
        c.id === "LF-NEG" ||
        c.id === "LF-ERR") &&
      c.status === "FAIL",
  );
  if (hasCriticalBreach) score = Math.min(score, 40);
  if (failCount > 0 && score >= 85) score = 84;
  score = Math.max(0, Math.min(100, score));

  const grade: LitigationFinanceMetrics["lfGrade"] =
    score >= 95 ? "A+" : score >= 90 ? "A" : score >= 80 ? "B" : score >= 70 ? "C" : score >= 60 ? "D" : "F";
  const overallStatus: LitigationFinanceReport["overallStatus"] =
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
      totalCommitments: totComm,
      deployedCapital: deployed,
      undrawnCommitments: undrawn,
      activeCostBasis: activeCost,
      realizedCostBasis: realCost,
      realizedLosses: realLoss,
      realizedProceeds: realProc,
      netUnrealizedGain: unrGain,
      portfolioFairValue: portFv,
      realizedRoicPct: effRoic,
      realizedIrrPct: repIrr,
      weightedAvgDurationYrs: avgDur,
      lossRatePct: worstLossRate,
      dpiX: repDpi ?? compDpi,
      rvpiX: repRvpi ?? compRvpi,
      tvpiX: repTvpi ?? compTvpi,
      markupMultipleX: worstMarkup,
      grossAwardOrSettlement: grossAward,
      counselContingencyFee: counselFee,
      ateInsurancePremium: atePrem,
      funderPriorityReturn: funderRet,
      claimantNetRecovery: claimantNet,
      unrestrictedCash: cash,
      undrawnCreditFacility: revolver,
      unfundedCoveragePct: worstUnfCov,
      maxSingleCaseSharePct,
      maxLawFirmSharePct,
      matterCount: matters.length,
      docketSumCost,
      docketSumFairValue,
      lfScore: score,
      lfGrade: grade,
    },
    matters,
    checks,
    warnings,
  };
}

export function renderLitigationFinanceMarkdown(
  report: LitigationFinanceReport,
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
    `# Crossfoot Institutional Litigation Finance & Legal-Claim Portfolio Audit (v${report.version})`,
    "",
    `- **Litigation Fund / Portfolio:** ${clientLine}`,
    `- **Period:** ${periodLine} | **Currency:** ${escapeMd(ccy)}`,
    ...(prepLine ? [prepLine] : []),
    `- **Integrity Score:** **${m.lfScore}/100 (${m.lfGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive Litigation Portfolio, Fair Value & MOIC Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Total Commitments / Deployed | ${fmtMoney(m.totalCommitments, ccy)} / ${fmtMoney(m.deployedCapital, ccy)} | Undrawn Commitments | ${fmtMoney(m.undrawnCommitments, ccy)} |`,
    `| Active Cost / Portfolio Fair Value | ${fmtMoney(m.activeCostBasis, ccy)} / ${fmtMoney(m.portfolioFairValue, ccy)} | Level 3 Markup Multiple | ${fmtMult(m.markupMultipleX)} |`,
    `| DPI / RVPI / TVPI | ${fmtMult(m.dpiX)} / ${fmtMult(m.rvpiX)} / ${fmtMult(m.tvpiX)} | Realized ROIC / IRR | ${fmtPct(m.realizedRoicPct)} / ${fmtPct(m.realizedIrrPct)} |`,
    `| Loss Rate / Duration | ${fmtPct(m.lossRatePct)} / ${fmtYrs(m.weightedAvgDurationYrs)} | Unfunded Coverage | ${fmtPct(m.unfundedCoveragePct)} |`,
    `| Max Single Case / Law Firm | ${fmtPct(m.maxSingleCaseSharePct)} / ${fmtPct(m.maxLawFirmSharePct)} | Active Matters | ${m.matterCount} |`,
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

  if (report.matters.length > 0) {
    lines.push("## Case / Matter Docket Schedule");
    lines.push("| Case / Matter | Jurisdiction | Law Firm | Deployed Cost | Damages Claimed | Win Prob | Fair Value |");
    lines.push("|---|---|---|---:|---:|---:|---:|");
    for (const mt of report.matters) {
      lines.push(
        `| ${escapeMd(mt.matterName)} | ${escapeMd(mt.jurisdiction ?? "—")} | ${escapeMd(mt.lawFirm ?? "—")} | ${fmtMoney(mt.deployedCost, ccy)} | ${fmtMoney(mt.damagesClaimed, ccy)} | ${fmtPct(mt.winProbPct)} | ${fmtMoney(mt.fairValue, ccy)} |`,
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

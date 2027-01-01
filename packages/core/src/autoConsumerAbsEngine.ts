// Crossfoot v16.9.0 — Enterprise Platform Super-Engine #47:
// Institutional Auto Loan, Equipment & Consumer Credit ABS Securitization Engine
// (Pool Balance, WAC/WAM, Excess Spread, Cumulative Net Loss [CNL], Overcollateralization [OC],
// Reserve Account, Senior Hard Credit Enhancement [CE], Loss Coverage Multiple & Tranche Schedule)

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";
import { detectScaleBanner } from "./decimal.ts";

export type AutoAbsCheckStatus = "PASS" | "WARN" | "FAIL";

export type AutoAbsCheckKind =
  | "ABS_CAPITAL_STRUCTURE"
  | "ABS_EXCESS_SPREAD"
  | "ABS_COLLATERAL_LOSS"
  | "ABS_TRANCHE_SCHEDULE"
  | "ABS_FORMULA_INTEGRITY";

export interface AutoAbsCellRef {
  sheet: string;
  address: string;
  label: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface AutoAbsCheck {
  id: string;
  kind: AutoAbsCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "MONTHS" | "SCORE" | "COUNT";
  currency?: string;
  status: AutoAbsCheckStatus;
  detail: string;
  refs: AutoAbsCellRef[];
  severity: "GREEN" | "AMBER" | "RED";
}

export interface AutoAbsTrancheRow {
  trancheName: string;
  row: number;
  tableIdx: number;
  rating?: string;
  principalBalance?: number;
  couponPct?: number;
  walYears?: number;
  subordinationPct?: number;
  totalCePct?: number;
  refs: {
    principalBalance?: AutoAbsCellRef;
    couponPct?: AutoAbsCellRef;
    walYears?: AutoAbsCellRef;
    subordinationPct?: AutoAbsCellRef;
    totalCePct?: AutoAbsCellRef;
  };
}

export interface AutoConsumerAbsMetrics {
  currency: string;
  poolBalance?: number;
  totalNotesBalance?: number;
  seniorClassABalance?: number;
  subordinateNotesBalance?: number;
  overcollateralizationAmount?: number;
  overcollateralizationPct?: number;
  reserveAccountAmount?: number;
  reserveAccountPct?: number;
  subordinationPct?: number;
  totalCreditEnhancementPct?: number;
  wacPct?: number;
  weightedAvgNoteCouponPct?: number;
  servicingFeePct?: number;
  excessSpreadPct?: number;
  wamMonths?: number;
  weightedAvgFico?: number;
  delinquency60PlusPct?: number;
  cumulativeNetLossPct?: number;
  cnlTriggerPct?: number;
  lossCoverageMultipleX?: number;
  trancheCount: number;
  scheduleTotalNotes?: number;
  absScore: number;
  absGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface AutoConsumerAbsReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: AutoConsumerAbsMetrics;
  checks: AutoAbsCheck[];
  tranches: AutoAbsTrancheRow[];
  warnings: string[];
}

export interface AutoConsumerAbsOptions {
  materiality?: number;
  currency?: string;
  minHardCePct?: number;
  minExcessSpreadPct?: number;
  minFico?: number;
  maxDq60Pct?: number;
  maxCnlPct?: number;
  minLossCoverageX?: number;
}

export interface AutoConsumerAbsAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  options?: AutoConsumerAbsOptions;
}

interface ExtractedAbsMetric {
  value: number;
  ref: AutoAbsCellRef;
  sheet: string;
}

interface ParsedAbsNum {
  value: number;
  inlineScaled: boolean;
  isBps: boolean;
}

function getCellColumn(address: string): number {
  const m = /^([A-Za-z]+)/.exec(address);
  if (!m) return 1;
  let n = 0;
  for (const ch of m[1]!.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function getCellRow(address: string): number {
  const m = /(\d+)$/.exec(address);
  return m ? Number(m[1]) : 1;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bCAD\b|C\$/.test(text)) return "CAD";
  if (/\bAUD\b|A\$/.test(text)) return "AUD";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bUSD\b|\$/.test(text)) return "USD";
  return undefined;
}

function detectSheetScaleFactor(sheet: XlsxSheetModel): number {
  const rowsByNum = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    if (c.row > 12) continue;
    const list = rowsByNum.get(c.row) ?? [];
    list.push(c);
    rowsByNum.set(c.row, list);
  }
  const sortedRows = [...rowsByNum.keys()].sort((a, b) => a - b);
  for (const r of sortedRows) {
    const rowCells = rowsByNum.get(r) ?? [];
    // RT159-09: Only inspect banner/title/header rows without numeric data values (prevent row-level ($M) from bleeding into raw ($) rows!)
    const hasNumericData = rowCells.some((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "number");
    if (hasNumericData) continue;
    for (const c of rowCells) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v !== "string") continue;
      const b = detectScaleBanner(v);
      if (b && b > 1n) return Number(b);
    }
  }
  return 1;
}

function parseCellNumeric(cell: XlsxCellModel | undefined): ParsedAbsNum | undefined {
  if (!cell) return undefined;
  const raw = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof raw === "number" && Number.isFinite(raw)) {
    return { value: raw, inlineScaled: Boolean(cell.inlineSuffixScaled), isBps: Boolean(cell.isBpsFmt) };
  }
  if (typeof raw === "string") {
    const t = raw.trim();
    if (!t || /^#(REF|DIV\/0|VALUE|NAME\?|N\/A|NUM|NULL)!?/i.test(t)) return undefined;
    if (cell.isZeroDash || /^[-\u2013\u2014]$/.test(t)) return { value: 0, inlineScaled: false, isBps: false };
    const neg = /^\(.*\)$/.test(t);
    let inner = t.replace(/^\((.*)\)$/, "$1").trim();
    const isBps = Boolean(cell.isBpsFmt) || /\bbps\b$/i.test(inner);
    inner = inner.replace(/^(?:USD|EUR|GBP|CAD|AUD|NZD|CHF|JPY|INR|SGD|HKD|SEK|NOK|DKK|CNY|BRL|MXN|ZAR)\s*/i, "");
    inner = inner.replace(/^(?:C\$|A\$|US\$|S\$|HK\$|[$€£¥₹])\s*/i, "");
    let mult = 1;
    let inlineScaled = Boolean(cell.inlineSuffixScaled);
    const magM = /^([+-]?[\d,]+(?:\.\d+)?)\s*(T|BN|B|MM|MN|M|K)\b$/i.exec(inner);
    if (magM) {
      const suf = magM[2]!.toUpperCase();
      mult = suf === "T" ? 1e12 : suf === "B" || suf === "BN" ? 1e9 : suf === "M" || suf === "MM" || suf === "MN" ? 1e6 : 1e3;
      inner = magM[1]!;
      inlineScaled = true;
    } else {
      inner = inner.replace(/(?:x|yrs?|years?|mos?|months?|%|bps)$/i, "").trim();
    }
    const cleaned = inner.replace(/[,\s]/g, "");
    if (!/^[+-]?\d+(?:\.\d+)?$/.test(cleaned)) return undefined;
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return undefined;
    let out = (neg ? -n : n) * mult;
    if (cell.isPercentFmt && !t.includes("%") && !isBps && !inlineScaled) out *= 100;
    return { value: out, inlineScaled, isBps };
  }
  return undefined;
}

function isPctFmt(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  // RT159-07: Trust cell.isPercentFmt (reader.ts strips quoted "%" literals) and literal "%" suffix; never raw numFmt.includes("%")!
  if (cell.isPercentFmt) return true;
  const raw = cell.evaluatedValue ?? cell.cachedValue;
  return typeof raw === "string" && raw.trim().endsWith("%");
}

function cellHasError(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string" && /^#(REF|DIV\/0|VALUE|NAME\?|N\/A|NUM|NULL)!?/i.test(v.trim())) return true;
  if (cell.staleCheckStatus === "EVAL_ERROR") return true;
  return false;
}

const DECIMAL_FRACTION_PCT_KEYS = new Set<string>([
  "totalCreditEnhancementPct",
  "wacPct",
  "weightedAvgNoteCouponPct",
  "subordinationPct",
  "cnlTriggerPct",
]);

function normalizePct(val: number, cell: XlsxCellModel | undefined, _label: string, parsed?: ParsedAbsNum, key?: string): number {
  if (parsed?.isBps || cell?.isBpsFmt) return val / 100;
  if (isPctFmt(cell)) {
    const raw = cell?.evaluatedValue ?? cell?.cachedValue;
    if (typeof raw === "number") return raw * 100;
    return val;
  }
  // RT159-08: Unformatted General-format decimal fractions (0.13 -> 13%, 0.04 -> 4%, 0.034 -> 3.4%, 0.018 -> 1.8%),
  // while preserving unformatted percentage-point figures like 0.85 (0.85% DQ), 0.50 (0.50% reserve), and 1.0 (1.0% servicing)!
  if (val > 0 && val < 1 && key && DECIMAL_FRACTION_PCT_KEYS.has(key)) {
    return val * 100;
  }
  if (val > 0 && val < 0.2) {
    return val * 100;
  }
  return val;
}

function detectLabelUnitScale(label: string, sheetScale: number, cell?: XlsxCellModel, inlineScaled?: boolean): number {
  if (inlineScaled || cell?.inlineSuffixScaled || (cell?.numFmtScale && cell.numFmtScale > 1n)) return 1;
  // RT159-09: Explicit raw currency tag like "($)" or "(USD)" overrides any sheet-level scale banner
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)\s*\)/i.test(label)) return 1;
  const bannerScale = detectScaleBanner(label);
  if (bannerScale && bannerScale > 1n) return Number(bannerScale);
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)?\s*(?:b|bn|billions?)\s*\)/i.test(label)) return 1_000_000_000;
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)?\s*(?:m|mm|mn|millions?)\s*\)/i.test(label)) return 1_000_000;
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)?\s*(?:k|'000|000s?|thousands?)\s*\)/i.test(label)) return 1_000;
  return sheetScale;
}

export function formatAutoAbsMoney(val: number | undefined, currency = "USD"): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const sym = currency === "EUR" ? "€" : currency === "GBP" ? "£" : currency === "JPY" ? "¥" : "$";
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function escapeMd(s: string): string {
  return s
    .replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, "")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/([_*`[\]<>])/g, "\\$1");
}

function computeAbsGrade(score: number): "A+" | "A" | "B" | "C" | "D" | "F" {
  if (score >= 95) return "A+";
  if (score >= 85) return "A";
  if (score >= 75) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

function isAutoAbsRelevantSheet(sheet: XlsxSheetModel): boolean {
  const nameMatch =
    /(?:^|[\s_-])(?:auto[\s_-]*abs|consumer[\s_-]*abs|equipment[\s_-]*abs|retail[\s_-]*abs|loan[\s_-]*abs|auto[\s_-]*loan|auto[\s_-]*trust|receivables[\s_-]*trust|abs[\s_-]*pool|abs[\s_-]*tranche|abs[\s_-]*waterfall|abs[\s_-]*summary)(?=$|[\s_-])/i.test(
      sheet.name,
    );
  const excludedName = /(?:^|[\s_-])(?:cmbs|rmbs|clo|credit[\s_-]*card|student[\s_-]*loan|mortgage|heloc|basel|treasury|music|pharma|gpu)(?=$|[\s_-])/i.test(
    sheet.name,
  );
  let explicitAutoAbsHits = 0;
  let genericAbsHits = 0;
  let otherStructHits = excludedName ? 1 : 0;
  for (const c of sheet.cells.values()) {
    const v = c.evaluatedValue ?? c.cachedValue;
    if (typeof v !== "string") continue;
    if (
      /auto\s+loan\s+abs|auto\s+owner\s+trust|auto\s+receivables|equipment\s+abs|equipment\s+receivables|consumer\s+(?:loan|installment|credit)\s+abs|retail\s+installment\s+sale\s+contracts|securitized\s+receivables\s+pool/i.test(
        v,
      )
    ) {
      explicitAutoAbsHits++;
    } else if (
      /receivables\s+pool\s+balance|cumulative\s+net\s+loss|\bcnl\s+trigger\b|60\+?\s*day\s+delinquen|weighted\s+avg\.?\s+fico|weighted\s+average\s+fico|overcollateralization\s+(?:amount|%|target)|hard\s+credit\s+enhancement|annual\s+excess\s+spread|pool\s+wac|pool\s+wam/i.test(
        v,
      )
    ) {
      genericAbsHits++;
    }
    if (
      /\b(?:cmbs|rmbs|clo\s+trustee|acpa|warf|credit\s+card|student\s+loan|mortgage|heloc|basel\s+iii|basel\s+iv|cet1|rwa\s+floor|treasury\s+cash\s+pool|music\s+catalog|net\s+publisher\s+share|gpu\s+spv|tax[\s-]*equity|pharma|drug\s+pipeline)\b/i.test(
        v,
      )
    ) {
      otherStructHits++;
    }
  }
  // RT159-06: Non-Auto-ABS domain markers (CMBS/RMBS/CLO/Credit Card/Mortgage/Basel) override generic FICO/DQ/CNL hits!
  if (otherStructHits > 0 && explicitAutoAbsHits === 0) return false;
  return nameMatch || explicitAutoAbsHits >= 1 || genericAbsHits >= 2;
}

interface AbsLabelRule {
  key: keyof Omit<AutoConsumerAbsMetrics, "currency" | "trancheCount" | "scheduleTotalNotes" | "absScore" | "absGrade">;
  kind: "MONEY" | "PCT" | "MULTIPLE" | "MONTHS" | "SCORE";
  pattern: RegExp;
  exclude?: RegExp;
}

const AUTO_ABS_LABEL_RULES: AbsLabelRule[] = [
  {
    key: "poolBalance",
    kind: "MONEY",
    pattern: /(?:securitized\s+)?(?:receivables\s+|collateral\s+|auto\s+loan\s+|equipment\s+loan\s+|consumer\s+loan\s+)?pool\s+(?:principal\s+)?balance|initial\s+pool\s+balance/i,
    exclude: /%|pct|wac|wam|fico|loss|delinq/i,
  },
  {
    key: "seniorClassABalance",
    kind: "MONEY",
    pattern: /(?:senior\s+)?class\s+a(?:\s*\/\s*aaa)?\s+(?:notes?|tranche|principal)?\s*(?:balance|size|amount)?|total\s+senior\s+abs\s+notes/i,
    exclude: /%|pct|coupon|rate|subord|enhancement/i,
  },
  {
    key: "subordinateNotesBalance",
    kind: "MONEY",
    pattern: /(?:subordinate|mezzanine|junior)(?:\s+class\s+[b-z](?:\s*[-\u2013/]\s*[b-z])?)?\s+(?:notes?|tranches?)\s*(?:balance|size|amount)?/i,
    exclude: /%|pct|coupon|rate/i,
  },
  {
    key: "totalNotesBalance",
    kind: "MONEY",
    pattern: /(?:total\s+)?(?:offered\s+|securitized\s+)?(?:abs\s+)?notes?\s+(?:principal\s+)?balance|\btotal\s+abs\s+notes\b/i,
    exclude: /%|pct|coupon|rate|senior|subord|mezz|class\s+a/i,
  },
  {
    key: "overcollateralizationPct",
    kind: "PCT",
    pattern: /(?:initial\s+|target\s+|current\s+)?(?:overcollateralization|\boc\b)\s*(?:\(%|%|pct|ratio|rate)/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥|\b(?:usd|eur|gbp|cad|aud|chf|jpy)\b/i,
  },
  {
    key: "overcollateralizationAmount",
    kind: "MONEY",
    pattern: /(?:initial\s+|target\s+|current\s+)?(?:overcollateralization|\boc\b)\s*(?:amount|balance|dollars?|\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy))/i,
    exclude: /%|pct|ratio|rate/i,
  },
  {
    key: "reserveAccountPct",
    kind: "PCT",
    pattern: /(?:cash\s+|target\s+)?reserve\s+account\s*(?:\(%|%|pct|ratio|rate)/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥|\b(?:usd|eur|gbp|cad|aud|chf|jpy)\b|months?/i,
  },
  {
    key: "reserveAccountAmount",
    kind: "MONEY",
    pattern: /(?:cash\s+|target\s+)?reserve\s+account\s*(?:amount|balance|dollars?|\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy))/i,
    exclude: /%|pct|ratio|rate|months?/i,
  },
  {
    key: "subordinationPct",
    kind: "PCT",
    pattern: /(?:senior\s+|class\s+a\s+)?subordination\s*(?:\(%|%|pct|level|support)?/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥|\b(?:usd|eur|gbp|cad|aud|chf|jpy)\b|notes?\s+balance/i,
  },
  {
    key: "totalCreditEnhancementPct",
    kind: "PCT",
    pattern: /(?:total\s+)?(?:senior\s+|class\s+a\s+)?(?:hard\s+)?credit\s+enhancement/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥|\b(?:usd|eur|gbp|cad|aud|chf|jpy)\b|multiple|coverage/i,
  },
  {
    key: "wacPct",
    kind: "PCT",
    pattern: /(?:pool\s+)?(?:weighted\s+avg\.?\s+coupon|weighted\s+average\s+coupon|weighted\s+avg\.?\s+apr|\bwac\b)/i,
    exclude: /note|bond|tranche|amount|balance|dollars?|\$|€|£|¥/i,
  },
  {
    key: "weightedAvgNoteCouponPct",
    kind: "PCT",
    pattern: /(?:weighted\s+avg\.?\s+|weighted\s+average\s+)?(?:abs\s+)?(?:note|bond|liability)\s+(?:coupon|rate|cost)/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥/i,
  },
  {
    key: "servicingFeePct",
    kind: "PCT",
    pattern: /(?:annual\s+)?servicing\s+fee\s*(?:rate|\(%|%|pct)?/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥|\b(?:usd|eur|gbp|cad|aud|chf|jpy)\b/i,
  },
  {
    key: "excessSpreadPct",
    kind: "PCT",
    pattern: /(?:annual\s+|net\s+)?excess\s+spread/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥|\b(?:usd|eur|gbp|cad|aud|chf|jpy)\b/i,
  },
  {
    key: "wamMonths",
    kind: "MONTHS",
    pattern: /(?:pool\s+)?(?:weighted\s+avg\.?\s+|weighted\s+average\s+)?(?:remaining\s+)?(?:maturity|term)|\b(?:pool\s+)?wam\b/i,
    exclude: /%|pct/i,
  },
  {
    key: "weightedAvgFico",
    kind: "SCORE",
    pattern: /(?:weighted\s+avg\.?\s+|weighted\s+average\s+|wtd\.?\s+avg\.?\s+)?(?:borrower\s+|obligor\s+)?fico(?:\s+score)?/i,
  },
  {
    key: "delinquency60PlusPct",
    kind: "PCT",
    pattern: /60\+?\s*(?:day|d)\s+delinquen(?:cy|cies|t)|delinquen(?:cy|cies)\s*60\+/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥|\b(?:usd|eur|gbp|cad|aud|chf|jpy)\b/i,
  },
  {
    key: "cumulativeNetLossPct",
    kind: "PCT",
    pattern: /(?:expected\s+|base[\s-]*case\s+|current\s+)?(?:cumulative\s+net\s+loss|\bcnl\b)(?:\s+rate|\s*\(%|\s*%)?/i,
    exclude: /trigger|cap|limit|threshold|multiple|coverage|amount|balance|dollars?|\$|€|£|¥|\b(?:usd|eur|gbp|cad|aud|chf|jpy)\b/i,
  },
  {
    key: "cnlTriggerPct",
    kind: "PCT",
    pattern: /(?:indenture\s+|sequential\s+)?(?:cumulative\s+net\s+loss|cnl)\s+(?:trigger|step[\s-]*up|cap|threshold)/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥|\b(?:usd|eur|gbp|cad|aud|chf|jpy)\b/i,
  },
  {
    key: "lossCoverageMultipleX",
    kind: "MULTIPLE",
    pattern: /(?:credit\s+enhancement\s+|ce\s+)?loss\s+coverage\s+multiple|hard\s+ce\s*\/\s*cnl/i,
  },
];

function parseTrancheSchedule(
  sheet: XlsxSheetModel,
  sourceKind: "xlsx" | "pdf",
  tableCounter: { next: number },
  sheetHasAbsContext: boolean,
): AutoAbsTrancheRow[] {
  const rowsByNum = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    const r = getCellRow(c.address);
    const list = rowsByNum.get(r) ?? [];
    list.push(c);
    rowsByNum.set(r, list);
  }
  const sortedRows = [...rowsByNum.keys()].sort((a, b) => a - b);
  const sheetScale = detectSheetScaleFactor(sheet);
  const results: AutoAbsTrancheRow[] = [];

  for (let i = 0; i < sortedRows.length; i++) {
    const rNum = sortedRows[i]!;
    const cells = rowsByNum.get(rNum) ?? [];
    const cols: {
      name?: number;
      rating?: number;
      principal?: number;
      principalScale?: number;
      coupon?: number;
      wal?: number;
      subord?: number;
      totalCe?: number;
    } = {};

    for (const c of cells) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v !== "string") continue;
      const h = v.trim();
      const col = getCellColumn(c.address);
      if (/(?:tranche|class|note\s+class|bond\s+class)\s*(?:name|id)?$/i.test(h)) {
        if (cols.name === undefined) cols.name = col;
      } else if (/^(?:rating|s&p|moody|fitch|kbra|expected\s+rating)$/i.test(h)) {
        if (cols.rating === undefined) cols.rating = col;
      } else if (/(?:principal|note|tranche|initial)\s*(?:balance|size|amount)/i.test(h) && !/%|pct/i.test(h)) {
        if (cols.principal === undefined) {
          cols.principal = col;
          cols.principalScale = detectLabelUnitScale(h, sheetScale);
        }
      } else if (
        /(?:coupon|interest\s+rate|\brate\b)/i.test(h) &&
        !/advance|loss|delinq|spread|default|prepay|step[\s-]*up|fee|discount|recovery|oc|reserve/i.test(h)
      ) {
        // RT159-10: Keep first coupon column; never overwrite with later "Advance Rate (%)" etc.
        if (cols.coupon === undefined) cols.coupon = col;
      } else if (/\bwal\b|weighted\s+avg\.?\s+life/i.test(h)) {
        if (cols.wal === undefined) cols.wal = col;
      } else if (/subord/i.test(h)) {
        if (cols.subord === undefined) cols.subord = col;
      } else if (/(?:total\s+|hard\s+)?(?:credit\s+enhancement|\bce\b)/i.test(h)) {
        if (cols.totalCe === undefined) cols.totalCe = col;
      }
    }

    const hasAbsDistinctive =
      cols.name !== undefined &&
      cols.principal !== undefined &&
      (sheetHasAbsContext || cols.subord !== undefined || cols.totalCe !== undefined) &&
      (cols.coupon !== undefined || cols.subord !== undefined || cols.totalCe !== undefined || cols.wal !== undefined);

    if (!hasAbsDistinctive) continue;
    const tableIdx = tableCounter.next++;

    let consecutiveBlanks = 0;
    for (let j = i + 1; j < sortedRows.length; j++) {
      const dr = sortedRows[j]!;
      const dCells = rowsByNum.get(dr) ?? [];
      const byCol = new Map<number, XlsxCellModel>();
      for (const dc of dCells) byCol.set(getCellColumn(dc.address), dc);

      // RT159-10: Only treat as repeated table header if >= 2 column headers match (so a tranche literally named "Senior Class" is NOT misclassified!)
      let headerMatchCount = 0;
      for (const dc of dCells) {
        const dv = dc.evaluatedValue ?? dc.cachedValue;
        if (
          typeof dv === "string" &&
          /(?:tranche\s*class|principal\s+balance|coupon|subord|credit\s+enhancement|\bwal\b|rating)/i.test(dv.trim())
        ) {
          headerMatchCount++;
        }
      }
      if (headerMatchCount >= 2) {
        i = j - 1;
        break;
      }

      const nameCell = byCol.get(cols.name!);
      const nameRaw = nameCell ? (nameCell.evaluatedValue ?? nameCell.cachedValue) : undefined;
      if (typeof nameRaw !== "string" || !nameRaw.trim()) {
        consecutiveBlanks++;
        if (consecutiveBlanks > 2) break;
        continue;
      }
      consecutiveBlanks = 0;
      const name = nameRaw.trim();
      if (/^(?:subtotal|sub-total)/i.test(name)) continue;
      if (/^(?:total|blended|weighted|summary|all\s+notes|all\s+tranches)/i.test(name)) break;

      const prCell = cols.principal !== undefined ? byCol.get(cols.principal) : undefined;
      const cpCell = cols.coupon !== undefined ? byCol.get(cols.coupon) : undefined;
      const walCell = cols.wal !== undefined ? byCol.get(cols.wal) : undefined;
      const subCell = cols.subord !== undefined ? byCol.get(cols.subord) : undefined;
      const ceCell = cols.totalCe !== undefined ? byCol.get(cols.totalCe) : undefined;
      const ratCell = cols.rating !== undefined ? byCol.get(cols.rating) : undefined;

      const prParsed = parseCellNumeric(prCell);
      const cpParsed = parseCellNumeric(cpCell);
      const walParsed = parseCellNumeric(walCell);
      const subParsed = parseCellNumeric(subCell);
      const ceParsed = parseCellNumeric(ceCell);

      if (prParsed === undefined && cpParsed === undefined && ceParsed === undefined) break;

      const prScaled =
        prParsed !== undefined
          ? prParsed.value * (prParsed.inlineScaled || (prCell?.numFmtScale && prCell.numFmtScale > 1n) ? 1 : (cols.principalScale ?? sheetScale))
          : undefined;

      results.push({
        trancheName: name,
        row: dr,
        tableIdx,
        rating: ratCell && typeof (ratCell.evaluatedValue ?? ratCell.cachedValue) === "string" ? String(ratCell.evaluatedValue ?? ratCell.cachedValue).trim() : undefined,
        principalBalance: prScaled,
        couponPct: cpParsed !== undefined ? normalizePct(cpParsed.value, cpCell, "coupon (%)", cpParsed, "weightedAvgNoteCouponPct") : undefined,
        walYears: walParsed?.value,
        subordinationPct: subParsed !== undefined ? normalizePct(subParsed.value, subCell, "subordination (%)", subParsed, "subordinationPct") : undefined,
        totalCePct: ceParsed !== undefined ? normalizePct(ceParsed.value, ceCell, "credit enhancement (%)", ceParsed, "totalCreditEnhancementPct") : undefined,
        refs: {
          principalBalance: prCell ? { sheet: sheet.name, address: prCell.address, label: name, sourceKind } : undefined,
          couponPct: cpCell ? { sheet: sheet.name, address: cpCell.address, label: name, sourceKind } : undefined,
          walYears: walCell ? { sheet: sheet.name, address: walCell.address, label: name, sourceKind } : undefined,
          subordinationPct: subCell ? { sheet: sheet.name, address: subCell.address, label: name, sourceKind } : undefined,
          totalCePct: ceCell ? { sheet: sheet.name, address: ceCell.address, label: name, sourceKind } : undefined,
        },
      });
    }
  }
  return results;
}

function pdfToSyntheticWorkbook(pdf: PdfExtractionResult): XlsxWorkbookModel {
  const sheets: XlsxSheetModel[] = [];
  const colLetter = (c: number): string => {
    let s = "";
    let n = c;
    while (n > 0) {
      const r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  };
  for (let tIdx = 0; tIdx < pdf.tables.length; tIdx++) {
    const tbl = pdf.tables[tIdx]!;
    const cells = new Map<string, XlsxCellModel>();
    const sheetName = `Page ${tbl.page} Table ${tIdx + 1}`;
    let maxCol = 1;
    let rNum = 1;
    if (tbl.title) {
      cells.set("A1", {
        sheet: sheetName,
        address: "A1",
        row: 1,
        col: 1,
        rawType: "string",
        cachedValue: tbl.title,
        numFmtScale: 1n,
        isPercentFmt: false,
        staleCheckStatus: "N/A",
      });
      rNum++;
    }
    const effBannerText =
      tbl.bannerText ||
      (tbl.bannerScale === 1_000_000_000n
        ? "($ in billions)"
        : tbl.bannerScale === 1_000_000n
          ? "($ in millions)"
          : tbl.bannerScale === 1_000n
            ? "($ in thousands)"
            : "");
    if (effBannerText) {
      const bAddr = `A${rNum}`;
      cells.set(bAddr, {
        sheet: sheetName,
        address: bAddr,
        row: rNum,
        col: 1,
        rawType: "string",
        cachedValue: effBannerText,
        numFmtScale: 1n,
        isPercentFmt: false,
        staleCheckStatus: "N/A",
      });
      rNum++;
    }
    if (tbl.headers.length > 0) {
      const firstIsLabelHeader = /^(?:tranche|class|note|bond|metric|item|description)/i.test(tbl.headers[0] ?? "");
      const headerStartCol = firstIsLabelHeader ? 1 : 2;
      if (!firstIsLabelHeader && tbl.headers.length >= 2) {
        const lhAddr = `A${rNum}`;
        cells.set(lhAddr, {
          sheet: sheetName,
          address: lhAddr,
          row: rNum,
          col: 1,
          rawType: "string",
          cachedValue: "Tranche",
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      if (tbl.headers.length + headerStartCol - 1 > maxCol) maxCol = tbl.headers.length + headerStartCol - 1;
      for (let hIdx = 0; hIdx < tbl.headers.length; hIdx++) {
        const cPos = hIdx + headerStartCol;
        const addr = `${colLetter(cPos)}${rNum}`;
        cells.set(addr, {
          sheet: sheetName,
          address: addr,
          row: rNum,
          col: cPos,
          rawType: "string",
          cachedValue: tbl.headers[hIdx]!,
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      rNum++;
    }
    for (const row of tbl.rows) {
      if (row.label) {
        const lAddr = `A${rNum}`;
        cells.set(lAddr, {
          sheet: sheetName,
          address: lAddr,
          row: rNum,
          col: 1,
          rawType: "string",
          cachedValue: row.label,
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      for (let cIdx = 0; cIdx < row.cells.length; cIdx++) {
        const cell = row.cells[cIdx]!;
        const cPos = (typeof cell.colIndex === "number" && cell.colIndex >= 0 ? cell.colIndex : cIdx) + 2;
        if (cPos > maxCol) maxCol = cPos;
        const addr = `${colLetter(cPos)}${rNum}`;
        const rawText = cell.rawText ?? "";
        const isPct = Boolean(cell.parsed?.isPercent) || /%/.test(rawText);
        const isBps = Boolean(cell.parsed?.isBps) || /\bbps\b/i.test(rawText);
        let val: string | number = rawText;
        let inlineScaled = false;
        if (cell.parsed && cell.parsed.valueMicro !== undefined) {
          const baseNum = Number(cell.parsed.valueMicro) / 1_000_000;
          if (isPct) {
            val = baseNum / 100;
          } else if (isBps) {
            val = baseNum;
          } else {
            val = baseNum;
            inlineScaled = cell.scaleSource !== "none" || cell.parsed.scaleMultiplier > 1n;
          }
        }
        cells.set(addr, {
          sheet: sheetName,
          address: addr,
          row: rNum,
          col: cPos,
          rawType: typeof val === "number" ? "number" : "string",
          cachedValue: val,
          numFmtScale: 1n,
          isPercentFmt: isPct,
          isBpsFmt: isBps,
          inlineSuffixScaled: inlineScaled,
          staleCheckStatus: "N/A",
        });
      }
      rNum++;
    }
    sheets.push({
      name: sheetName,
      hidden: false,
      rowCount: rNum - 1,
      colCount: maxCol,
      cells,
      headersByCol: new Map(),
      labelsByRow: new Map(),
    });
  }
  return {
    fileName: pdf.fileName,
    sha256Hex: pdf.sha256Hex ?? "",
    sheets,
    definedNames: new Map(),
    structuralFindings: [],
    unsupportedFormulaCount: 0,
    warnings: [],
  };
}

export function runAutoConsumerAbsAudit(
  workbookOrInput: XlsxWorkbookModel | AutoConsumerAbsAuditInput,
  optionsArg: AutoConsumerAbsOptions = {},
): AutoConsumerAbsReport {
  let workbook: XlsxWorkbookModel;
  let options: AutoConsumerAbsOptions;
  let sourceKind: "xlsx" | "pdf" = "xlsx";
  if ("sheets" in workbookOrInput) {
    workbook = workbookOrInput;
    options = optionsArg;
  } else {
    options = workbookOrInput.options ?? optionsArg;
    if (workbookOrInput.xlsxModel) {
      workbook = workbookOrInput.xlsxModel;
      sourceKind = "xlsx";
    } else if (workbookOrInput.pdfModel) {
      workbook = pdfToSyntheticWorkbook(workbookOrInput.pdfModel);
      sourceKind = "pdf";
    } else {
      return {
        version: CROSSFOOT_VERSION,
        sourceName: "unknown",
        sourceKind: "xlsx",
        evaluatedAtIso: new Date().toISOString(),
        overallStatus: "INCOMPLETE",
        passCount: 0,
        warningCount: 0,
        failCount: 0,
        metrics: { currency: options.currency ?? "USD", trancheCount: 0, absScore: 0, absGrade: "N/A" },
        checks: [],
        tranches: [],
        warnings: ["No workbook or PDF provided for Auto / Equipment / Consumer ABS audit."],
      };
    }
  }

  const materiality = Math.max(0, options.materiality ?? 1_000);
  const minHardCePct = options.minHardCePct ?? 10;
  const minExcessSpreadPct = options.minExcessSpreadPct ?? 2;
  const minFico = options.minFico ?? 660;
  const maxDq60Pct = options.maxDq60Pct ?? 4;
  const maxCnlPct = options.maxCnlPct ?? 6;
  const minLossCoverageX = options.minLossCoverageX ?? 2.5;

  const warnings: string[] = [];
  const checks: AutoAbsCheck[] = [];
  const extracted = new Map<AbsLabelRule["key"], ExtractedAbsMetric>();
  const tranches: AutoAbsTrancheRow[] = [];
  const errorRefs: AutoAbsCellRef[] = [];

  let detectedCurrency: string | undefined = options.currency;
  const primaryRelevant = workbook.sheets.filter(isAutoAbsRelevantSheet);
  const relevantSet = new Set(primaryRelevant);
  // RT159-03: Once the workbook has at least one Auto/Consumer ABS sheet, also include sibling tranche/offered-notes sheets/tables!
  const relevantSheets = [...primaryRelevant];
  if (primaryRelevant.length > 0) {
    for (const sh of workbook.sheets) {
      if (relevantSet.has(sh)) continue;
      const siblingTrancheName =
        /(?:^|[\s_-])(?:tranche|tranches|tranche[\s_-]*schedule|offered[\s_-]*notes|capital[\s_-]*stack|note[\s_-]*schedule|waterfall)(?=$|[\s_-])/i.test(
          sh.name,
        );
      let hasTrancheHeader = false;
      for (const c of sh.cells.values()) {
        const v = c.evaluatedValue ?? c.cachedValue;
        if (typeof v === "string" && /tranche\s*class|offered\s+notes|total\s+hard\s+ce|subordination\s*\(%|class\s+a-?1/i.test(v)) {
          hasTrancheHeader = true;
          break;
        }
      }
      if (siblingTrancheName || hasTrancheHeader) {
        relevantSheets.push(sh);
        relevantSet.add(sh);
      }
    }
  }
  const tableCounter = { next: 0 };

  for (const sheet of relevantSheets) {
    const sheetScale = detectSheetScaleFactor(sheet);
    const rowsByNum = new Map<number, XlsxCellModel[]>();
    let sheetHasAbsContext =
      primaryRelevant.length > 0 ||
      /(?:^|[\s_-])(?:auto[\s_-]*abs|consumer[\s_-]*abs|equipment[\s_-]*abs|retail[\s_-]*abs|loan[\s_-]*abs|auto[\s_-]*loan|auto[\s_-]*trust|receivables[\s_-]*trust|abs[\s_-]*pool|abs[\s_-]*tranche|abs[\s_-]*waterfall)(?=$|[\s_-])/i.test(
        sheet.name,
      );

    for (const c of sheet.cells.values()) {
      if (cellHasError(c)) {
        errorRefs.push({ sheet: sheet.name, address: c.address, label: String(c.evaluatedValue ?? c.cachedValue ?? "#ERR"), sourceKind });
      }
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string") {
        if (!detectedCurrency) {
          const d = detectCurrencyFromText(v);
          if (d) detectedCurrency = d;
        }
        if (
          !sheetHasAbsContext &&
          /auto\s+loan\s+abs|equipment\s+abs|consumer\s+(?:loan|credit)\s+abs|receivables\s+pool|cumulative\s+net\s+loss|weighted\s+avg\.?\s+fico|hard\s+credit\s+enhancement|overcollateralization/i.test(
            v,
          )
        ) {
          sheetHasAbsContext = true;
        }
      }
      const r = getCellRow(c.address);
      const list = rowsByNum.get(r) ?? [];
      list.push(c);
      rowsByNum.set(r, list);
    }

    const parsedSchedule = parseTrancheSchedule(sheet, sourceKind, tableCounter, sheetHasAbsContext);
    tranches.push(...parsedSchedule);

    for (const [, rowCells] of rowsByNum) {
      rowCells.sort((a, b) => getCellColumn(a.address) - getCellColumn(b.address));
      let labelCell: XlsxCellModel | undefined;
      let labelText = "";
      for (const c of rowCells) {
        const v = c.evaluatedValue ?? c.cachedValue;
        if (typeof v === "string" && v.trim().length > 1 && /[A-Za-z]/.test(v) && !/^[-+]?[\d,.\s$€£¥₹%]+$/.test(v.trim())) {
          labelCell = c;
          labelText = v.trim();
          break;
        }
      }
      if (!labelCell || !labelText) continue;
      const labelCol = getCellColumn(labelCell.address);

      let valCell: XlsxCellModel | undefined;
      let parsedNum: ParsedAbsNum | undefined;
      for (const c of rowCells) {
        if (getCellColumn(c.address) <= labelCol) continue;
        const p = parseCellNumeric(c);
        if (p !== undefined) {
          valCell = c;
          parsedNum = p;
          break;
        }
      }
      if (!valCell || !parsedNum) continue;

      for (const rule of AUTO_ABS_LABEL_RULES) {
        if (extracted.has(rule.key)) continue;
        if (!rule.pattern.test(labelText)) continue;
        if (rule.exclude && rule.exclude.test(labelText)) continue;

        let val = parsedNum.value;
        if (rule.kind === "MONEY") {
          val = parsedNum.value * detectLabelUnitScale(labelText, sheetScale, valCell, parsedNum.inlineScaled);
        } else if (rule.kind === "PCT") {
          val = normalizePct(parsedNum.value, valCell, labelText, parsedNum, rule.key);
        }
        extracted.set(rule.key, {
          value: val,
          ref: { sheet: sheet.name, address: valCell.address, label: labelText, sourceKind },
          sheet: sheet.name,
        });
        break;
      }
    }
  }

  const currency = detectedCurrency ?? "USD";
  const getM = (k: AbsLabelRule["key"]) => extracted.get(k);

  const hasAutoAbsSpecific =
    extracted.has("poolBalance") ||
    extracted.has("overcollateralizationAmount") ||
    extracted.has("overcollateralizationPct") ||
    extracted.has("totalCreditEnhancementPct") ||
    extracted.has("excessSpreadPct") ||
    extracted.has("weightedAvgFico") ||
    extracted.has("delinquency60PlusPct") ||
    extracted.has("cumulativeNetLossPct") ||
    extracted.has("cnlTriggerPct") ||
    tranches.length > 0;

  const hasEnoughSignals = extracted.size >= 3 || tranches.length > 0;

  if (!hasAutoAbsSpecific || !hasEnoughSignals) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: workbook.fileName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, trancheCount: 0, absScore: 0, absGrade: "N/A" },
      checks: [],
      tranches: [],
      warnings: [
        "No Auto Loan, Equipment, or Consumer Credit ABS Securitization (Pool / OC / Excess Spread / CNL / Credit Enhancement) structure detected.",
      ],
    };
  }

  const pushCheck = (c: Omit<AutoAbsCheck, "severity">) => {
    const severity: "GREEN" | "AMBER" | "RED" = c.status === "PASS" ? "GREEN" : c.status === "WARN" ? "AMBER" : "RED";
    checks.push({ ...c, severity });
  };

  const primarySheet = extracted.values().next().value?.sheet ?? relevantSheets[0]?.name ?? workbook.sheets[0]?.name ?? "Auto_ABS";
  const moneyTol = (refAmt: number) => Math.max(materiality, Math.abs(refAmt) * 0.002);

  // 0. Fail-closed formula integrity gate
  if (errorRefs.length > 0) {
    pushCheck({
      id: "ABS-FORMULA-ERRORS",
      kind: "ABS_FORMULA_INTEGRITY",
      sheetName: errorRefs[0]!.sheet,
      category: "Formula Integrity",
      title: "Zero Formula Error Cells on Auto/Consumer ABS Sheets",
      expectedValue: 0,
      actualValue: errorRefs.length,
      variance: errorRefs.length,
      unit: "COUNT",
      currency,
      status: "FAIL",
      detail: `Detected ${errorRefs.length} formula error cell(s): ${errorRefs.slice(0, 5).map((r) => `${r.sheet}!${r.address} (${r.label})`).join(", ")}.`,
      refs: errorRefs.slice(0, 8),
    });
  }

  const pool = getM("poolBalance");
  const totNotes = getM("totalNotesBalance");
  const senA = getM("seniorClassABalance");
  const subNotes = getM("subordinateNotesBalance");
  const ocAmt = getM("overcollateralizationAmount");
  const ocPct = getM("overcollateralizationPct");
  const resAmt = getM("reserveAccountAmount");
  const resPct = getM("reserveAccountPct");
  const subPct = getM("subordinationPct");
  const totCePct = getM("totalCreditEnhancementPct");
  const wac = getM("wacPct");
  const noteCpn = getM("weightedAvgNoteCouponPct");
  const svcFee = getM("servicingFeePct");
  const exSpread = getM("excessSpreadPct");
  const wam = getM("wamMonths");
  const fico = getM("weightedAvgFico");
  const dq60 = getM("delinquency60PlusPct");
  const cnl = getM("cumulativeNetLossPct");
  const cnlTrig = getM("cnlTriggerPct");
  const lossCovX = getM("lossCoverageMultipleX");

  // RT159-01: Unconditional pool positivity, notes positivity, and solvency (Total Notes <= Pool Balance) gates!
  if (pool && pool.value <= 0) {
    pushCheck({
      id: "ABS-POOL-BALANCE-POS",
      kind: "ABS_CAPITAL_STRUCTURE",
      sheetName: pool.sheet,
      category: "Pool & Capital Structure",
      title: "Securitized Pool Balance Positivity Gate",
      expectedValue: 1,
      actualValue: pool.value,
      variance: pool.value,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Reported Pool Balance (${formatAutoAbsMoney(pool.value, currency)}) must be strictly positive.`,
      refs: [pool.ref],
    });
  }
  if (totNotes && totNotes.value <= 0) {
    pushCheck({
      id: "ABS-NOTES-BALANCE-POS",
      kind: "ABS_CAPITAL_STRUCTURE",
      sheetName: totNotes.sheet,
      category: "Pool & Capital Structure",
      title: "Total ABS Notes Balance Positivity Gate",
      expectedValue: 1,
      actualValue: totNotes.value,
      variance: totNotes.value,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Reported Total ABS Notes (${formatAutoAbsMoney(totNotes.value, currency)}) must be strictly positive.`,
      refs: [totNotes.ref],
    });
  }
  if (pool && pool.value > 0 && totNotes && totNotes.value > pool.value + moneyTol(pool.value)) {
    pushCheck({
      id: "ABS-SOLVENCY-POOL-COVERAGE",
      kind: "ABS_CAPITAL_STRUCTURE",
      sheetName: totNotes.sheet,
      category: "Pool & Capital Structure",
      title: "Pool Solvency / Non-Negative Overcollateralization (Total Notes <= Pool Balance)",
      expectedValue: pool.value,
      actualValue: totNotes.value,
      variance: totNotes.value - pool.value,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Undercollateralized trust: Total Notes (${formatAutoAbsMoney(totNotes.value, currency)}) exceed Pool Balance (${formatAutoAbsMoney(pool.value, currency)}).`,
      refs: [pool.ref, totNotes.ref],
    });
  }

  // 1. Senior Class A + Subordinate Notes = Total ABS Notes
  if (senA && subNotes && totNotes) {
    const exp = senA.value + subNotes.value;
    const diff = totNotes.value - exp;
    const ok = Math.abs(diff) <= moneyTol(exp) && senA.value >= 0 && subNotes.value >= 0 && totNotes.value > 0;
    pushCheck({
      id: "ABS-NOTES-SUM-PROOF",
      kind: "ABS_CAPITAL_STRUCTURE",
      sheetName: totNotes.sheet,
      category: "Pool & Capital Structure",
      title: "Total ABS Notes Proof (Class A + Subordinate Notes)",
      expectedValue: exp,
      actualValue: totNotes.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `Class A (${formatAutoAbsMoney(senA.value, currency)}) + Sub (${formatAutoAbsMoney(subNotes.value, currency)}) = ${formatAutoAbsMoney(exp, currency)} vs Reported ${formatAutoAbsMoney(totNotes.value, currency)}.`,
      refs: [senA.ref, subNotes.ref, totNotes.ref],
    });
  }

  // 2. Overcollateralization Amount Proof (Pool - Total Notes = OC $)
  const impliedOcAmt = pool && totNotes ? pool.value - totNotes.value : undefined;
  if (pool && totNotes && ocAmt) {
    const expOc = pool.value - totNotes.value;
    const diff = ocAmt.value - expOc;
    const ok = Math.abs(diff) <= moneyTol(pool.value) && ocAmt.value >= 0 && pool.value > 0;
    pushCheck({
      id: "ABS-OC-AMOUNT-PROOF",
      kind: "ABS_CAPITAL_STRUCTURE",
      sheetName: ocAmt.sheet,
      category: "Pool & Capital Structure",
      title: "Overcollateralization ($) Proof (Pool Balance − Total Notes)",
      expectedValue: expOc,
      actualValue: ocAmt.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `Pool (${formatAutoAbsMoney(pool.value, currency)}) − Notes (${formatAutoAbsMoney(totNotes.value, currency)}) = ${formatAutoAbsMoney(expOc, currency)} vs Reported ${formatAutoAbsMoney(ocAmt.value, currency)}.`,
      refs: [pool.ref, totNotes.ref, ocAmt.ref],
    });
  }

  // 3. OC %, Reserve %, Subordination % Proofs (RT159-01: fallback to impliedOcAmt when ocAmt omitted; FAIL when pool <= 0!)
  let impliedOcPct: number | undefined;
  const ocBasis = ocAmt?.value ?? impliedOcAmt;
  if (pool && ocBasis !== undefined) {
    if (pool.value > 0) {
      impliedOcPct = (ocBasis / pool.value) * 100;
      if (ocPct) {
        const diff = ocPct.value - impliedOcPct;
        pushCheck({
          id: "ABS-OC-PCT-PROOF",
          kind: "ABS_CAPITAL_STRUCTURE",
          sheetName: ocPct.sheet,
          category: "Pool & Capital Structure",
          title: "Overcollateralization (%) Proof (OC $ / Pool Balance)",
          expectedValue: impliedOcPct,
          actualValue: ocPct.value,
          variance: diff,
          unit: "PCT",
          currency,
          status: Math.abs(diff) <= 0.15 && ocPct.value >= 0 && impliedOcPct >= 0 ? "PASS" : "FAIL",
          detail: `${formatAutoAbsMoney(ocBasis, currency)} / ${formatAutoAbsMoney(pool.value, currency)} = ${impliedOcPct.toFixed(2)}% vs Reported ${ocPct.value.toFixed(2)}%.`,
          refs: [...(ocAmt ? [ocAmt.ref] : totNotes ? [totNotes.ref] : []), pool.ref, ocPct.ref],
        });
      }
    } else if (ocPct) {
      pushCheck({
        id: "ABS-OC-PCT-PROOF",
        kind: "ABS_CAPITAL_STRUCTURE",
        sheetName: ocPct.sheet,
        category: "Pool & Capital Structure",
        title: "Overcollateralization (%) Proof (OC $ / Pool Balance)",
        expectedValue: undefined,
        actualValue: ocPct.value,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `Cannot validate Overcollateralization (${ocPct.value.toFixed(2)}%) against non-positive Pool Balance (${formatAutoAbsMoney(pool.value, currency)}).`,
        refs: [pool.ref, ocPct.ref],
      });
    }
  }

  let impliedResPct: number | undefined;
  if (pool && resAmt) {
    if (pool.value > 0) {
      impliedResPct = (resAmt.value / pool.value) * 100;
      if (resPct) {
        const diff = resPct.value - impliedResPct;
        pushCheck({
          id: "ABS-RESERVE-PCT-PROOF",
          kind: "ABS_CAPITAL_STRUCTURE",
          sheetName: resPct.sheet,
          category: "Pool & Capital Structure",
          title: "Cash Reserve Account (%) Proof (Reserve $ / Pool Balance)",
          expectedValue: impliedResPct,
          actualValue: resPct.value,
          variance: diff,
          unit: "PCT",
          currency,
          status: Math.abs(diff) <= 0.15 && resPct.value >= 0 && resAmt.value >= 0 ? "PASS" : "FAIL",
          detail: `${formatAutoAbsMoney(resAmt.value, currency)} / ${formatAutoAbsMoney(pool.value, currency)} = ${impliedResPct.toFixed(2)}% vs Reported ${resPct.value.toFixed(2)}%.`,
          refs: [resAmt.ref, pool.ref, resPct.ref],
        });
      }
    } else if (resPct) {
      pushCheck({
        id: "ABS-RESERVE-PCT-PROOF",
        kind: "ABS_CAPITAL_STRUCTURE",
        sheetName: resPct.sheet,
        category: "Pool & Capital Structure",
        title: "Cash Reserve Account (%) Proof (Reserve $ / Pool Balance)",
        expectedValue: undefined,
        actualValue: resPct.value,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `Cannot validate Reserve Account (${resPct.value.toFixed(2)}%) against non-positive Pool Balance (${formatAutoAbsMoney(pool.value, currency)}).`,
        refs: [pool.ref, resPct.ref],
      });
    }
  }

  let impliedSubPct: number | undefined;
  if (pool && subNotes) {
    if (pool.value > 0) {
      impliedSubPct = (subNotes.value / pool.value) * 100;
      if (subPct) {
        const diff = subPct.value - impliedSubPct;
        pushCheck({
          id: "ABS-SUBORDINATION-PROOF",
          kind: "ABS_CAPITAL_STRUCTURE",
          sheetName: subPct.sheet,
          category: "Pool & Capital Structure",
          title: "Senior Subordination (%) Proof (Subordinate Notes / Pool Balance)",
          expectedValue: impliedSubPct,
          actualValue: subPct.value,
          variance: diff,
          unit: "PCT",
          currency,
          status: Math.abs(diff) <= 0.15 && subPct.value >= 0 && subNotes.value >= 0 ? "PASS" : "FAIL",
          detail: `${formatAutoAbsMoney(subNotes.value, currency)} / ${formatAutoAbsMoney(pool.value, currency)} = ${impliedSubPct.toFixed(2)}% vs Reported ${subPct.value.toFixed(2)}%.`,
          refs: [subNotes.ref, pool.ref, subPct.ref],
        });
      }
    } else if (subPct) {
      pushCheck({
        id: "ABS-SUBORDINATION-PROOF",
        kind: "ABS_CAPITAL_STRUCTURE",
        sheetName: subPct.sheet,
        category: "Pool & Capital Structure",
        title: "Senior Subordination (%) Proof (Subordinate Notes / Pool Balance)",
        expectedValue: undefined,
        actualValue: subPct.value,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `Cannot validate Subordination (${subPct.value.toFixed(2)}%) against non-positive Pool Balance (${formatAutoAbsMoney(pool.value, currency)}).`,
        refs: [pool.ref, subPct.ref],
      });
    }
  }

  // 4. Total Hard Credit Enhancement Bridge & Floor (RT159-05: reject negative components & flag unexplained CE gap when reserve omitted!)
  const effSubPct = subPct?.value !== undefined && impliedSubPct !== undefined ? Math.min(subPct.value, impliedSubPct) : (subPct?.value ?? impliedSubPct);
  const effOcPct = ocPct?.value !== undefined && impliedOcPct !== undefined ? Math.min(ocPct.value, impliedOcPct) : (ocPct?.value ?? impliedOcPct);
  const effResPct = resPct?.value !== undefined && impliedResPct !== undefined ? Math.min(resPct.value, impliedResPct) : (resPct?.value ?? impliedResPct);
  let impliedHardCe: number | undefined;
  if (effSubPct !== undefined && effOcPct !== undefined && effResPct !== undefined) {
    impliedHardCe = effSubPct + effOcPct + effResPct;
    if (totCePct) {
      const diff = totCePct.value - impliedHardCe;
      const nonNeg = effSubPct >= 0 && effOcPct >= 0 && effResPct >= 0 && totCePct.value >= 0;
      pushCheck({
        id: "ABS-HARD-CE-BRIDGE",
        kind: "ABS_CAPITAL_STRUCTURE",
        sheetName: totCePct.sheet,
        category: "Pool & Capital Structure",
        title: "Total Senior Hard Credit Enhancement Proof (Subordination + OC + Reserve)",
        expectedValue: impliedHardCe,
        actualValue: totCePct.value,
        variance: diff,
        unit: "PCT",
        currency,
        status: nonNeg && Math.abs(diff) <= 0.2 ? "PASS" : "FAIL",
        detail: `Sub (${effSubPct.toFixed(2)}%) + OC (${effOcPct.toFixed(2)}%) + Reserve (${effResPct.toFixed(2)}%) = ${impliedHardCe.toFixed(2)}% vs Reported ${totCePct.value.toFixed(2)}%.`,
        refs: [...(subPct ? [subPct.ref] : []), ...(ocPct ? [ocPct.ref] : []), ...(resPct ? [resPct.ref] : []), totCePct.ref],
      });
    }
  } else if (totCePct && (effSubPct !== undefined || effOcPct !== undefined || effResPct !== undefined)) {
    const knownSum = (effSubPct ?? 0) + (effOcPct ?? 0) + (effResPct ?? 0);
    const hasNegComp = (effSubPct !== undefined && effSubPct < 0) || (effOcPct !== undefined && effOcPct < 0) || (effResPct !== undefined && effResPct < 0);
    if (hasNegComp || totCePct.value - knownSum > 0.25) {
      pushCheck({
        id: "ABS-HARD-CE-BRIDGE",
        kind: "ABS_CAPITAL_STRUCTURE",
        sheetName: totCePct.sheet,
        category: "Pool & Capital Structure",
        title: "Total Senior Hard Credit Enhancement Completeness (Unexplained CE Gap)",
        expectedValue: knownSum,
        actualValue: totCePct.value,
        variance: totCePct.value - knownSum,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `Reported Hard CE (${totCePct.value.toFixed(2)}%) exceeds disclosed components sum (${knownSum.toFixed(2)}%) with missing or negative CE pillar.`,
        refs: [...(subPct ? [subPct.ref] : []), ...(ocPct ? [ocPct.ref] : []), ...(resPct ? [resPct.ref] : []), totCePct.ref],
      });
    }
  }

  const worstCaseHardCe =
    totCePct !== undefined && impliedHardCe !== undefined
      ? Math.min(totCePct.value, impliedHardCe)
      : (totCePct?.value ?? impliedHardCe);

  if (worstCaseHardCe !== undefined) {
    const status: AutoAbsCheckStatus =
      worstCaseHardCe < minHardCePct ? "FAIL" : worstCaseHardCe < minHardCePct + 2 ? "WARN" : "PASS";
    pushCheck({
      id: "ABS-HARD-CE-FLOOR",
      kind: "ABS_CAPITAL_STRUCTURE",
      sheetName: (totCePct ?? subPct ?? ocPct)?.sheet ?? primarySheet,
      category: "Pool & Capital Structure",
      title: `Senior Hard Credit Enhancement Floor (>= ${minHardCePct.toFixed(1)}%)`,
      expectedValue: minHardCePct,
      actualValue: worstCaseHardCe,
      variance: worstCaseHardCe - minHardCePct,
      unit: "PCT",
      currency,
      status,
      detail: `Hard Credit Enhancement ${worstCaseHardCe.toFixed(2)}% (conservative) vs institutional floor ${minHardCePct.toFixed(1)}%.`,
      refs: totCePct ? [totCePct.ref] : [],
    });
  }

  // 5. Annual Excess Spread Proof & Floor (RT159-05: reject negative WAC, Note Coupon, or Servicing Fee!)
  let impliedExcessSpread: number | undefined;
  if (wac && noteCpn && svcFee) {
    impliedExcessSpread = wac.value - noteCpn.value - svcFee.value;
    const validRates = wac.value >= 0 && noteCpn.value >= 0 && svcFee.value >= 0;
    if (exSpread) {
      const diff = exSpread.value - impliedExcessSpread;
      pushCheck({
        id: "ABS-EXCESS-SPREAD-PROOF",
        kind: "ABS_EXCESS_SPREAD",
        sheetName: exSpread.sheet,
        category: "Yield & Excess Spread",
        title: "Annual Excess Spread Proof (Pool WAC − Note Coupon − Servicing Fee)",
        expectedValue: impliedExcessSpread,
        actualValue: exSpread.value,
        variance: diff,
        unit: "PCT",
        currency,
        status: validRates && Math.abs(diff) <= 0.15 ? "PASS" : "FAIL",
        detail: `WAC (${wac.value.toFixed(2)}%) − Note Coupon (${noteCpn.value.toFixed(2)}%) − Servicing (${svcFee.value.toFixed(2)}%) = ${impliedExcessSpread.toFixed(2)}% vs Reported ${exSpread.value.toFixed(2)}%.`,
        refs: [wac.ref, noteCpn.ref, svcFee.ref, exSpread.ref],
      });
    }
  }
  const worstCaseExSpread =
    exSpread !== undefined && impliedExcessSpread !== undefined
      ? Math.min(exSpread.value, impliedExcessSpread)
      : (exSpread?.value ?? impliedExcessSpread);
  if (worstCaseExSpread !== undefined) {
    const status: AutoAbsCheckStatus =
      worstCaseExSpread < minExcessSpreadPct ? "FAIL" : worstCaseExSpread < minExcessSpreadPct + 1 ? "WARN" : "PASS";
    pushCheck({
      id: "ABS-EXCESS-SPREAD-FLOOR",
      kind: "ABS_EXCESS_SPREAD",
      sheetName: (exSpread ?? wac)?.sheet ?? primarySheet,
      category: "Yield & Excess Spread",
      title: `Annual Excess Spread Floor (>= ${minExcessSpreadPct.toFixed(2)}%)`,
      expectedValue: minExcessSpreadPct,
      actualValue: worstCaseExSpread,
      variance: worstCaseExSpread - minExcessSpreadPct,
      unit: "PCT",
      currency,
      status,
      detail: `Excess Spread ${worstCaseExSpread.toFixed(2)}% vs floor ${minExcessSpreadPct.toFixed(2)}%.`,
      refs: exSpread ? [exSpread.ref] : [],
    });
  }

  // 6. Collateral Quality: FICO, WAM, 60+ Delinquency, CNL & Loss Coverage Multiple
  if (fico) {
    const invalidFico = fico.value < 300 || fico.value > 850;
    const status: AutoAbsCheckStatus =
      invalidFico || fico.value < minFico ? "FAIL" : fico.value < minFico + 40 ? "WARN" : "PASS";
    pushCheck({
      id: "ABS-FICO-FLOOR",
      kind: "ABS_COLLATERAL_LOSS",
      sheetName: fico.sheet,
      category: "Collateral Credit Quality & Loss Triggers",
      title: `Weighted Average Borrower FICO Floor (>= ${minFico})`,
      expectedValue: minFico,
      actualValue: fico.value,
      variance: fico.value - minFico,
      unit: "SCORE",
      currency,
      status,
      detail: invalidFico
        ? `Reported FICO (${fico.value.toFixed(0)}) outside valid [300, 850] score domain.`
        : `Weighted Avg FICO ${fico.value.toFixed(0)} vs underwriting floor ${minFico}.`,
      refs: [fico.ref],
    });
  }

  if (wam) {
    const status: AutoAbsCheckStatus = wam.value <= 0 || wam.value > 84 ? "FAIL" : wam.value > 66 ? "WARN" : "PASS";
    pushCheck({
      id: "ABS-WAM-SANITY",
      kind: "ABS_COLLATERAL_LOSS",
      sheetName: wam.sheet,
      category: "Collateral Credit Quality & Loss Triggers",
      title: "Weighted Average Remaining Maturity (WAM <= 84 mos)",
      expectedValue: 66,
      actualValue: wam.value,
      variance: wam.value - 66,
      unit: "MONTHS",
      currency,
      status,
      detail: `Pool WAM ${wam.value.toFixed(1)} months (watch > 66 mos, fail > 84 mos or <= 0).`,
      refs: [wam.ref],
    });
  }

  if (dq60) {
    const status: AutoAbsCheckStatus =
      dq60.value < 0 || dq60.value > 100 || dq60.value > maxDq60Pct
        ? "FAIL"
        : dq60.value > maxDq60Pct * 0.65
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "ABS-DQ60-CAP",
      kind: "ABS_COLLATERAL_LOSS",
      sheetName: dq60.sheet,
      category: "Collateral Credit Quality & Loss Triggers",
      title: `60+ Day Delinquency Ceiling (<= ${maxDq60Pct.toFixed(2)}%)`,
      expectedValue: maxDq60Pct,
      actualValue: dq60.value,
      variance: dq60.value - maxDq60Pct,
      unit: "PCT",
      currency,
      status,
      detail: `60+ Day Delinquency ${dq60.value.toFixed(2)}% vs cap ${maxDq60Pct.toFixed(2)}%.`,
      refs: [dq60.ref],
    });
  }

  if (cnl) {
    const effLimit = cnlTrig ? Math.min(cnlTrig.value, maxCnlPct) : maxCnlPct;
    const status: AutoAbsCheckStatus =
      cnl.value < 0 || cnl.value > 100 || cnl.value > effLimit || (cnlTrig !== undefined && cnl.value >= cnlTrig.value)
        ? "FAIL"
        : cnl.value === 0 || cnl.value >= effLimit * 0.8
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "ABS-CNL-TRIGGER-GATE",
      kind: "ABS_COLLATERAL_LOSS",
      sheetName: cnl.sheet,
      category: "Collateral Credit Quality & Loss Triggers",
      title: `Cumulative Net Loss (CNL) vs Trigger (${effLimit.toFixed(2)}%)`,
      expectedValue: effLimit,
      actualValue: cnl.value,
      variance: cnl.value - effLimit,
      unit: "PCT",
      currency,
      status,
      detail:
        cnl.value === 0
          ? `Reported CNL is 0.00% — verify base-case expected loss vs unseasoned pool assumption.`
          : `Cumulative Net Loss ${cnl.value.toFixed(2)}% vs ceiling/trigger ${effLimit.toFixed(2)}%.`,
      refs: cnlTrig ? [cnl.ref, cnlTrig.ref] : [cnl.ref],
    });
  }

  // Loss Coverage Multiple Proof & Floor (RT159-02: never skip & trust fabricated 99x when CNL <= 0!)
  let impliedLossCov: number | undefined;
  if (worstCaseHardCe !== undefined && cnl) {
    if (cnl.value > 0) {
      impliedLossCov = worstCaseHardCe / cnl.value;
      if (lossCovX) {
        const diff = lossCovX.value - impliedLossCov;
        pushCheck({
          id: "ABS-LOSS-COVERAGE-PROOF",
          kind: "ABS_COLLATERAL_LOSS",
          sheetName: lossCovX.sheet,
          category: "Collateral Credit Quality & Loss Triggers",
          title: "Credit Enhancement Loss Coverage Proof (Hard CE / CNL)",
          expectedValue: impliedLossCov,
          actualValue: lossCovX.value,
          variance: diff,
          unit: "MULTIPLE",
          currency,
          status: Math.abs(diff) <= 0.15 ? "PASS" : "FAIL",
          detail: `${worstCaseHardCe.toFixed(2)}% / ${cnl.value.toFixed(2)}% = ${impliedLossCov.toFixed(2)}x vs Reported ${lossCovX.value.toFixed(2)}x.`,
          refs: [...(totCePct ? [totCePct.ref] : []), cnl.ref, lossCovX.ref],
        });
      }
    } else if (lossCovX) {
      pushCheck({
        id: "ABS-LOSS-COVERAGE-PROOF",
        kind: "ABS_COLLATERAL_LOSS",
        sheetName: lossCovX.sheet,
        category: "Collateral Credit Quality & Loss Triggers",
        title: "Credit Enhancement Loss Coverage Proof (Hard CE / CNL)",
        expectedValue: undefined,
        actualValue: lossCovX.value,
        unit: "MULTIPLE",
        currency,
        status: "FAIL",
        detail: `Cannot verify reported Loss Coverage (${lossCovX.value.toFixed(2)}x) when Cumulative Net Loss is zero or negative (${cnl.value.toFixed(2)}%).`,
        refs: [cnl.ref, lossCovX.ref],
      });
    }
  }
  const worstCaseLossCov =
    lossCovX !== undefined && impliedLossCov !== undefined
      ? Math.min(lossCovX.value, impliedLossCov)
      : (lossCovX?.value ?? impliedLossCov);
  if (worstCaseLossCov !== undefined) {
    const status: AutoAbsCheckStatus =
      worstCaseLossCov < minLossCoverageX ? "FAIL" : worstCaseLossCov < minLossCoverageX + 1.0 ? "WARN" : "PASS";
    pushCheck({
      id: "ABS-CE-LOSS-COVERAGE",
      kind: "ABS_COLLATERAL_LOSS",
      sheetName: (lossCovX ?? cnl)?.sheet ?? primarySheet,
      category: "Collateral Credit Quality & Loss Triggers",
      title: `Hard CE Loss Coverage Multiple Floor (>= ${minLossCoverageX.toFixed(2)}x)`,
      expectedValue: minLossCoverageX,
      actualValue: worstCaseLossCov,
      variance: worstCaseLossCov - minLossCoverageX,
      unit: "MULTIPLE",
      currency,
      status,
      detail: `Hard CE covers CNL by ${worstCaseLossCov.toFixed(2)}x vs floor ${minLossCoverageX.toFixed(2)}x.`,
      refs: lossCovX ? [lossCovX.ref] : cnl ? [cnl.ref] : [],
    });
  }

  // 7. Tranche Schedule Proofs + Duplicate Tranche Detection + Primary Schedule Reconciliation
  let schedNotes = 0;
  let hasSchedNotes = false;
  const primaryTranches = tranches.filter((t) => t.tableIdx === 0);
  const seenTranchesByTable = new Map<number, Map<string, AutoAbsTrancheRow>>();

  for (let idx = 0; idx < tranches.length; idx++) {
    const row = tranches[idx]!;
    const rowSheet = row.refs.principalBalance?.sheet ?? primarySheet;

    const normName = row.trancheName.trim().toLowerCase().replace(/\s+/g, " ");
    const seenMap = seenTranchesByTable.get(row.tableIdx) ?? new Map<string, AutoAbsTrancheRow>();
    const prev = seenMap.get(normName);
    if (prev) {
      pushCheck({
        id: `ABS-SCHED-DUP-TRANCHE-${idx + 1}`,
        kind: "ABS_TRANCHE_SCHEDULE",
        sheetName: rowSheet,
        category: "ABS Tranche Schedule",
        title: `${row.trancheName}: Duplicate ABS Tranche Row`,
        expectedValue: 1,
        actualValue: 2,
        variance: 1,
        unit: "COUNT",
        currency,
        status: "FAIL",
        detail: `Duplicate tranche "${row.trancheName}" on row ${row.row} (already listed on row ${prev.row}).`,
        refs: [prev.refs.principalBalance, row.refs.principalBalance].filter((x): x is AutoAbsCellRef => Boolean(x)),
      });
    } else {
      seenMap.set(normName, row);
      seenTranchesByTable.set(row.tableIdx, seenMap);
    }

    if (row.tableIdx === 0 && row.principalBalance !== undefined) {
      schedNotes += row.principalBalance;
      hasSchedNotes = true;
    }

    if (row.principalBalance !== undefined && row.principalBalance <= 0) {
      pushCheck({
        id: `ABS-TR-${idx + 1}-PRIN`,
        kind: "ABS_TRANCHE_SCHEDULE",
        sheetName: rowSheet,
        category: "ABS Tranche Schedule",
        title: `${row.trancheName}: Positive Tranche Principal Balance`,
        expectedValue: 1,
        actualValue: row.principalBalance,
        variance: row.principalBalance,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `${row.trancheName} reports non-positive principal balance (${formatAutoAbsMoney(row.principalBalance, currency)}).`,
        refs: row.refs.principalBalance ? [row.refs.principalBalance] : [],
      });
    }

    if (row.couponPct !== undefined && (row.couponPct < 0 || row.couponPct > 25)) {
      pushCheck({
        id: `ABS-TR-${idx + 1}-CPN`,
        kind: "ABS_TRANCHE_SCHEDULE",
        sheetName: rowSheet,
        category: "ABS Tranche Schedule",
        title: `${row.trancheName}: Tranche Coupon Bounds [0%, 25%]`,
        expectedValue: 25,
        actualValue: row.couponPct,
        variance: row.couponPct,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${row.trancheName} coupon (${row.couponPct.toFixed(2)}%) outside [0%, 25%] bounds.`,
        refs: row.refs.couponPct ? [row.refs.couponPct] : [],
      });
    }

    if (row.subordinationPct !== undefined && (row.subordinationPct < 0 || row.subordinationPct > 100)) {
      pushCheck({
        id: `ABS-TR-${idx + 1}-SUB`,
        kind: "ABS_TRANCHE_SCHEDULE",
        sheetName: rowSheet,
        category: "ABS Tranche Schedule",
        title: `${row.trancheName}: Subordination Bounds [0%, 100%]`,
        expectedValue: 100,
        actualValue: row.subordinationPct,
        variance: row.subordinationPct,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${row.trancheName} subordination (${row.subordinationPct.toFixed(2)}%) outside [0%, 100%] bounds.`,
        refs: row.refs.subordinationPct ? [row.refs.subordinationPct] : [],
      });
    }

    // RT159-04: Validate tranche WAL (0..15 yrs), Total Hard CE [0%, 100%], and Total CE >= Subordination!
    if (row.walYears !== undefined && (row.walYears <= 0 || row.walYears > 15)) {
      pushCheck({
        id: `ABS-TR-${idx + 1}-WAL`,
        kind: "ABS_TRANCHE_SCHEDULE",
        sheetName: rowSheet,
        category: "ABS Tranche Schedule",
        title: `${row.trancheName}: Tranche WAL Bounds (0..15 yrs)`,
        expectedValue: 5,
        actualValue: row.walYears,
        variance: row.walYears,
        unit: "MULTIPLE",
        currency,
        status: "FAIL",
        detail: `${row.trancheName} WAL (${row.walYears.toFixed(2)} yrs) outside (0, 15] year ABS bounds.`,
        refs: row.refs.walYears ? [row.refs.walYears] : [],
      });
    }
    if (row.totalCePct !== undefined && (row.totalCePct < 0 || row.totalCePct > 100)) {
      pushCheck({
        id: `ABS-TR-${idx + 1}-CE`,
        kind: "ABS_TRANCHE_SCHEDULE",
        sheetName: rowSheet,
        category: "ABS Tranche Schedule",
        title: `${row.trancheName}: Total Hard CE Bounds [0%, 100%]`,
        expectedValue: 100,
        actualValue: row.totalCePct,
        variance: row.totalCePct,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${row.trancheName} Total Hard CE (${row.totalCePct.toFixed(2)}%) outside [0%, 100%] bounds.`,
        refs: row.refs.totalCePct ? [row.refs.totalCePct] : [],
      });
    }
    if (
      row.totalCePct !== undefined &&
      row.subordinationPct !== undefined &&
      row.totalCePct + 0.05 < row.subordinationPct
    ) {
      pushCheck({
        id: `ABS-TR-${idx + 1}-CE-SUB`,
        kind: "ABS_TRANCHE_SCHEDULE",
        sheetName: rowSheet,
        category: "ABS Tranche Schedule",
        title: `${row.trancheName}: Total Hard CE >= Subordination`,
        expectedValue: row.subordinationPct,
        actualValue: row.totalCePct,
        variance: row.totalCePct - row.subordinationPct,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${row.trancheName} Total Hard CE (${row.totalCePct.toFixed(2)}%) cannot be lower than Subordination (${row.subordinationPct.toFixed(2)}%).`,
        refs: [row.refs.totalCePct, row.refs.subordinationPct].filter((x): x is AutoAbsCellRef => Boolean(x)),
      });
    }
  }

  // RT159-04: Reconcile primary schedule against totNotes OR (senA + subNotes), plus Senior Class A vs Sub splits & multi-table disagreements!
  const headlineNotesTarget = totNotes?.value ?? (senA && subNotes ? senA.value + subNotes.value : undefined);
  if (primaryTranches.length > 0 && hasSchedNotes && headlineNotesTarget !== undefined) {
    const diff = schedNotes - headlineNotesTarget;
    pushCheck({
      id: "ABS-SCHED-HEADLINE-NOTES",
      kind: "ABS_TRANCHE_SCHEDULE",
      sheetName: (totNotes ?? senA)?.sheet ?? primarySheet,
      category: "ABS Tranche Schedule",
      title: "Schedule Total Tranches vs Headline Total ABS Notes",
      expectedValue: headlineNotesTarget,
      actualValue: schedNotes,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol(headlineNotesTarget) ? "PASS" : "FAIL",
      detail: `Primary Tranche Schedule Total (${formatAutoAbsMoney(schedNotes, currency)}) vs Headline (${formatAutoAbsMoney(headlineNotesTarget, currency)}).`,
      refs: totNotes ? [totNotes.ref] : [senA!.ref, subNotes!.ref],
    });
  }
  if (primaryTranches.length > 0 && (senA || subNotes)) {
    let schedSenior = 0;
    let schedSub = 0;
    let hasClassLabel = false;
    for (const tr of primaryTranches) {
      if (tr.principalBalance === undefined) continue;
      if (/\bclass\s+a\b|\bclass\s+a[-\s]?\d|\bsenior\b/i.test(tr.trancheName)) {
        schedSenior += tr.principalBalance;
        hasClassLabel = true;
      } else if (/\bclass\s+[b-z]\b|\bsub(?:ord)?\b|\bmezz/i.test(tr.trancheName)) {
        schedSub += tr.principalBalance;
        hasClassLabel = true;
      }
    }
    if (hasClassLabel && senA && schedSenior > 0) {
      const diffA = schedSenior - senA.value;
      if (Math.abs(diffA) > moneyTol(senA.value)) {
        pushCheck({
          id: "ABS-SCHED-HEADLINE-CLASS-A",
          kind: "ABS_TRANCHE_SCHEDULE",
          sheetName: senA.sheet,
          category: "ABS Tranche Schedule",
          title: "Schedule Senior Class A Notes vs Headline Class A Balance",
          expectedValue: senA.value,
          actualValue: schedSenior,
          variance: diffA,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Schedule Class A Sum (${formatAutoAbsMoney(schedSenior, currency)}) disagrees with Headline Class A (${formatAutoAbsMoney(senA.value, currency)}).`,
          refs: [senA.ref],
        });
      }
    }
    if (hasClassLabel && subNotes && schedSub > 0) {
      const diffS = schedSub - subNotes.value;
      if (Math.abs(diffS) > moneyTol(subNotes.value)) {
        pushCheck({
          id: "ABS-SCHED-HEADLINE-SUB",
          kind: "ABS_TRANCHE_SCHEDULE",
          sheetName: subNotes.sheet,
          category: "ABS Tranche Schedule",
          title: "Schedule Subordinate Notes vs Headline Subordinate Balance",
          expectedValue: subNotes.value,
          actualValue: schedSub,
          variance: diffS,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Schedule Subordinate Sum (${formatAutoAbsMoney(schedSub, currency)}) disagrees with Headline Subordinate (${formatAutoAbsMoney(subNotes.value, currency)}).`,
          refs: [subNotes.ref],
        });
      }
    }
  }
  if (hasSchedNotes) {
    const totalsByTbl = new Map<number, number>();
    for (const tr of tranches) {
      if (tr.principalBalance !== undefined) {
        totalsByTbl.set(tr.tableIdx, (totalsByTbl.get(tr.tableIdx) ?? 0) + tr.principalBalance);
      }
    }
    for (const [tblIdx, tblSum] of totalsByTbl.entries()) {
      if (tblIdx === 0) continue;
      if (Math.abs(tblSum - schedNotes) > moneyTol(schedNotes)) {
        pushCheck({
          id: `ABS-SCHED-MULTI-TABLE-DIFF-${tblIdx + 1}`,
          kind: "ABS_TRANCHE_SCHEDULE",
          sheetName: primarySheet,
          category: "ABS Tranche Schedule",
          title: `Secondary Tranche Schedule #${tblIdx + 1} Disagrees with Primary Schedule`,
          expectedValue: schedNotes,
          actualValue: tblSum,
          variance: tblSum - schedNotes,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Schedule #${tblIdx + 1} Total (${formatAutoAbsMoney(tblSum, currency)}) disagrees with Primary Schedule #1 Total (${formatAutoAbsMoney(schedNotes, currency)}).`,
          refs: [],
        });
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let score = 100 - failCount * 16 - warningCount * 6;
  if (errorRefs.length > 0) score = Math.min(score, 40);
  if (failCount >= 3) score = Math.min(score, 45);
  score = Math.max(0, Math.min(100, Math.round(score)));

  const overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE" =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  return {
    version: CROSSFOOT_VERSION,
    sourceName: workbook.fileName,
    sourceKind,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      poolBalance: pool?.value,
      totalNotesBalance: totNotes?.value,
      seniorClassABalance: senA?.value,
      subordinateNotesBalance: subNotes?.value,
      overcollateralizationAmount: ocAmt?.value,
      overcollateralizationPct: ocPct?.value ?? impliedOcPct,
      reserveAccountAmount: resAmt?.value,
      reserveAccountPct: resPct?.value ?? impliedResPct,
      subordinationPct: subPct?.value ?? impliedSubPct,
      totalCreditEnhancementPct: totCePct?.value ?? impliedHardCe,
      wacPct: wac?.value,
      weightedAvgNoteCouponPct: noteCpn?.value,
      servicingFeePct: svcFee?.value,
      excessSpreadPct: exSpread?.value ?? impliedExcessSpread,
      wamMonths: wam?.value,
      weightedAvgFico: fico?.value,
      delinquency60PlusPct: dq60?.value,
      cumulativeNetLossPct: cnl?.value,
      cnlTriggerPct: cnlTrig?.value,
      lossCoverageMultipleX: worstCaseLossCov,
      trancheCount: tranches.length,
      scheduleTotalNotes: hasSchedNotes ? schedNotes : undefined,
      absScore: checks.length > 0 ? score : 0,
      absGrade: checks.length > 0 ? computeAbsGrade(score) : "N/A",
    },
    checks,
    tranches,
    warnings,
  };
}

export function renderAutoConsumerAbsMarkdown(
  report: AutoConsumerAbsReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const lines: string[] = [
    "# Crossfoot Institutional Auto Loan, Equipment & Consumer Credit ABS Audit Memo",
    "",
    `- **Engine Version:** v${escapeMd(report.version)}`,
    ...(engagement?.clientName ? [`- **Trust / Issuer:** ${escapeMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Period:** ${escapeMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy || engagement?.reviewer
      ? [`- **Sign-Off:** Prepared By ${escapeMd(engagement.preparedBy || "—")} · Reviewer ${escapeMd(engagement.reviewer || "—")}`]
      : []),
    `- **Source:** ${escapeMd(report.sourceName)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Auto/Consumer ABS Integrity Score **${m.absScore}/100 (${m.absGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Pool, Credit Enhancement & Loss Coverage Metrics (${m.currency})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Pool Balance / Total ABS Notes | ${formatAutoAbsMoney(m.poolBalance, m.currency)} / ${formatAutoAbsMoney(m.totalNotesBalance, m.currency)} |`,
    `| Senior Class A / Subordinate Notes | ${formatAutoAbsMoney(m.seniorClassABalance, m.currency)} / ${formatAutoAbsMoney(m.subordinateNotesBalance, m.currency)} |`,
    `| OC (%) / Reserve (%) / Subordination (%) | ${m.overcollateralizationPct !== undefined ? `${m.overcollateralizationPct.toFixed(2)}%` : "—"} / ${m.reserveAccountPct !== undefined ? `${m.reserveAccountPct.toFixed(2)}%` : "—"} / ${m.subordinationPct !== undefined ? `${m.subordinationPct.toFixed(2)}%` : "—"} |`,
    `| Total Senior Hard Credit Enhancement (%) | ${m.totalCreditEnhancementPct !== undefined ? `${m.totalCreditEnhancementPct.toFixed(2)}%` : "—"} |`,
    `| Pool WAC / Note Coupon / Servicing / Excess Spread | ${m.wacPct !== undefined ? `${m.wacPct.toFixed(2)}%` : "—"} / ${m.weightedAvgNoteCouponPct !== undefined ? `${m.weightedAvgNoteCouponPct.toFixed(2)}%` : "—"} / ${m.servicingFeePct !== undefined ? `${m.servicingFeePct.toFixed(2)}%` : "—"} / ${m.excessSpreadPct !== undefined ? `${m.excessSpreadPct.toFixed(2)}%` : "—"} |`,
    `| Weighted Avg FICO / WAM (mos) | ${m.weightedAvgFico !== undefined ? m.weightedAvgFico.toFixed(0) : "—"} / ${m.wamMonths !== undefined ? `${m.wamMonths.toFixed(1)} mos` : "—"} |`,
    `| 60+ Day DQ (%) / Cumulative Net Loss (%) / Trigger | ${m.delinquency60PlusPct !== undefined ? `${m.delinquency60PlusPct.toFixed(2)}%` : "—"} / ${m.cumulativeNetLossPct !== undefined ? `${m.cumulativeNetLossPct.toFixed(2)}%` : "—"} / ${m.cnlTriggerPct !== undefined ? `${m.cnlTriggerPct.toFixed(2)}%` : "—"} |`,
    `| Hard CE Loss Coverage Multiple (x) | ${m.lossCoverageMultipleX !== undefined ? `${m.lossCoverageMultipleX.toFixed(2)}x` : "—"} |`,
    "",
    `## Deterministic Audit Proofs (${report.checks.length} Checks)`,
    "",
    "| ID | Category | Proof | Status | Detail |",
    "| --- | --- | --- | --- | --- |",
  ];
  for (const c of report.checks) {
    lines.push(`| ${escapeMd(c.id)} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | **${c.status}** | ${escapeMd(c.detail)} |`);
  }
  return lines.join("\n") + "\n";
}

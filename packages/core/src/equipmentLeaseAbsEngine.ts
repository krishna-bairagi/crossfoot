import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface EquipmentLeaseAbsAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum Discounted Residual Value Share of ASV (%). Default 35.0% (Hard FAIL > 55.0%). */
  maxResidualSharePct?: number;
  /** Minimum Overcollateralization Ratio (% of ASV). Default 8.0% (Hard Deficit FAIL < 4.0%). */
  minEquipOcPct?: number;
  /** Maximum Single-Obligor Concentration (% of ASV). Default 3.0% (Hard FAIL > 8.0%). */
  maxObligorPct?: number;
  /** Minimum Fleet / Equipment Utilization (%). Default 85.0% (Hard Distress FAIL < 70.0%). */
  minFleetUtilPct?: number;
  currency?: string;
}

export type EquipmentLeaseAbsCheckKind =
  | "ELABS_POOL_RESIDUAL"
  | "ELABS_CREDIT_ENHANCEMENT"
  | "ELABS_SPREAD_PERFORMANCE"
  | "ELABS_SCHEDULE_CONCENTRATION"
  | "ELABS_FORMULA_INTEGRITY";

export interface EquipmentLeaseAbsCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface EquipmentLeaseAbsCheck {
  id: string;
  kind: EquipmentLeaseAbsCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "COUNT";
  detail: string;
  refs: EquipmentLeaseAbsCellRef[];
}

export interface EquipmentLeaseTrancheRow {
  trancheName: string;
  rating?: string;
  balance?: number;
  couponPct?: number;
  subordinationPct?: number;
  tableIdx?: number;
  ref?: EquipmentLeaseAbsCellRef;
  balRef?: EquipmentLeaseAbsCellRef;
}

export interface EquipmentLeaseObligorRow {
  obligorName: string;
  equipmentType?: string;
  balance?: number;
  residualValue?: number;
  sharePct?: number;
  tableIdx?: number;
  ref?: EquipmentLeaseAbsCellRef;
  balRef?: EquipmentLeaseAbsCellRef;
}

export interface EquipmentLeaseAbsMetrics {
  aggregateSecuritizationValue?: number;
  discountedLeaseReceivables?: number;
  discountedResidualValue?: number;
  residualSharePct?: number;
  totalNotesBalance?: number;
  overcollateralizationAmt?: number;
  ocRatioPct?: number;
  subordinationPct?: number;
  reserveAccountBalance?: number;
  reserveAccountPct?: number;
  totalCreditEnhancementPct?: number;
  waLeaseYieldPct?: number;
  waNoteCouponPct?: number;
  servicingFeePct?: number;
  netExcessSpreadPct?: number;
  bookedResidualValue?: number;
  actualResidualProceeds?: number;
  residualRealizationPct?: number;
  cumulativeNetLossPct?: number;
  delinquency60Pct?: number;
  fleetUtilizationPct?: number;
  trancheCount: number;
  obligorCount: number;
  trancheSumBalance?: number;
  obligorSumBalance?: number;
  maxObligorSharePct?: number;
  maxEquipmentTypeSharePct?: number;
  elabsScore: number;
  elabsGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface EquipmentLeaseAbsReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: EquipmentLeaseAbsMetrics;
  tranches: EquipmentLeaseTrancheRow[];
  obligors: EquipmentLeaseObligorRow[];
  checks: EquipmentLeaseAbsCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: EquipmentLeaseAbsCellRef;
  rawText?: string;
}

const ELABS_PRIMARY_ANCHOR_RE =
  /\bequipment[\s-]+(?:lease|finance|contract|receivables?)\s+(?:abs|securitization|trust|pool)\b|\bfleet[\s-]+(?:lease|finance)\s+(?:abs|securitization|trust|pool)\b|\bdiscounted\s+(?:lease\s+receivables?|residual\s+value)\b|\bresidual\s+realization\b/i;

const ELABS_ANCHOR_PATTERNS: RegExp[] = [
  /\bequipment[\s-]+(?:lease|finance|contract|receivables?)\s+(?:abs|securitization|trust|pool)\b/i,
  /\bfleet[\s-]+(?:lease|finance)\s+(?:abs|securitization|trust|pool)\b/i,
  /\baggregate\s+securitization\s+value\b|\bdiscounted\s+lease\s+receivables?\b/i,
  /\bdiscounted\s+residual\s+value\b|\bresidual\s+realization\b/i,
  /\bovercollateralization\b|\breserve\s+account\b/i,
  /\bequipment\s+(?:type|category|segment)\b|\bfleet\s+utilization\b/i,
  /\bweighted[\s-]+average\s+lease\s+(?:yield|discount\s+rate)\b|\bnet\s+excess\s+spread\b/i,
  /\bobligor\s+(?:concentration|schedule|exposure)\b/i,
];

const NON_ELABS_EXCLUSION_PATTERNS: RegExp[] = [
  /\blitigation\s+(?:finance|funding|portfolio)\b|\bdamages\s+claimed\b|\bfunder\s+priority\s+return\b/i,
  /\bmortgage[\s-]+servicing\s+rights?\b|\bmsr\s+valuation\b|\bfhfa\b/i,
  /\bautocall(?:able)?\b|\bequity[\s-]+linked\s+note|\bknock[\s-]+in\s+barrier\b/i,
  /\btimberland\b|\btimo\b|\bstanding\s+timber\b|\bstumpage\b/i,
  /\bcatastrophe\s+bond\b|\bcat\s+bond\b|\battachment\s+point\b/i,
  /\bstudent\s+loan\b|\bffelp\b|\bcredit\s+card\s+master\s+trust\b/i,
  /\bauto\s+(?:loan|lease|receivables?)\s+(?:abs|trust|securitization)\b|\bprime\s+auto\b|\bsubprime\s+auto\b/i,
  /\baircraft\s+eetc\b|\bhalf[\s-]+life\s+base\s+value\b|\brailcar\s+lessor\b|\bequipment\s+lessor\b/i,
  /\bsaas\s+arr\b|\bnet\s+dollar\s+retention\b|\bproof[\s-]+of[\s-]+reserves\b/i,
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
): { value: number; isBps: boolean; inlineSuffixScaled: boolean } | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, isBps: Boolean(cell.isBpsFmt), inlineSuffixScaled: Boolean(cell.inlineSuffixScaled) };
  }
  if (typeof v === "string") {
    const cleaned = v.trim();
    if (!cleaned || /^[-—–]+$|^(?:n\/a|na|tbd|none)$/i.test(cleaned)) return undefined;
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
    if (/\b(?:thousands?|millions?|billions?)\s+of\s+(?:contracts?|units?|leases?|vehicles?|assets?)\b/i.test(clean)) return undefined;
    const detected = detectScaleBanner(clean);
    if (detected && detected > 1n) return Number(detected);
    const lblSc = detectLabelScale(clean);
    return lblSc && lblSc > 1 ? lblSc : undefined;
  };
  for (let r = 1; r <= maxR; r++) {
    const colA = parseCellRawString(sheet.cells.get(`A${r}`));
    const colAIsField = Boolean(colA && matchElabsField(colA) !== null);
    for (let c = 1; c <= maxC; c++) {
      // RT170-03: Still scan non-colA cells on row 1 even if col A matches a field (e.g. headerless sheet with banner in C1)!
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
  | "aggregateSecuritizationValue"
  | "discountedLeaseReceivables"
  | "discountedResidualValue"
  | "residualSharePct"
  | "totalNotesBalance"
  | "overcollateralizationAmt"
  | "ocRatioPct"
  | "subordinationPct"
  | "reserveAccountBalance"
  | "reserveAccountPct"
  | "totalCreditEnhancementPct"
  | "waLeaseYieldPct"
  | "waNoteCouponPct"
  | "servicingFeePct"
  | "netExcessSpreadPct"
  | "bookedResidualValue"
  | "actualResidualProceeds"
  | "residualRealizationPct"
  | "cumulativeNetLossPct"
  | "delinquency60Pct"
  | "fleetUtilizationPct";

const MONEY_KEYS = new Set<FieldKey>([
  "aggregateSecuritizationValue",
  "discountedLeaseReceivables",
  "discountedResidualValue",
  "totalNotesBalance",
  "overcollateralizationAmt",
  "reserveAccountBalance",
  "bookedResidualValue",
  "actualResidualProceeds",
]);

const PCT_KEYS = new Set<FieldKey>([
  "residualSharePct",
  "ocRatioPct",
  "subordinationPct",
  "reserveAccountPct",
  "totalCreditEnhancementPct",
  "waLeaseYieldPct",
  "waNoteCouponPct",
  "servicingFeePct",
  "netExcessSpreadPct",
  "residualRealizationPct",
  "cumulativeNetLossPct",
  "delinquency60Pct",
  "fleetUtilizationPct",
]);

function matchElabsField(label: string): { key: FieldKey } | null {
  const l = label.toLowerCase().replace(/\s+/g, " ").trim();
  if (!l || l.length > 140) return null;
  if (/\b(?:minimum|min|maximum|max|target|trigger|covenant|ceiling|floor|limit|policy\s+cap|required)\b/i.test(l)) {
    return null;
  }

  const hasMoneyHint =
    new RegExp(`\\b(?:amount|dollars?|balance|in\\s+(?:millions?|thousands?|billions?))\\b|\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:mm?|bn?|k|millions?|thousands?|billions?)?\\s*\\)`, "i").test(l);
  const hasPctOrBps = /%|\b(?:pct|percent|bps|ratio|rate|share)\b/i.test(l);

  // Percentage / Ratio metrics FIRST (so "Residual Value Share (%)" never hijacks discountedResidualValue!)
  if (/\b(?:residual\s+(?:value\s+)?share|residual\s+concentration|residual\s+%\s*of\s*asv)\b/i.test(l) && !hasMoneyHint) {
    return { key: "residualSharePct" };
  }
  if (/\b(?:overcollateralization|oc)\s*(?:ratio|%|pct|percent|\(\s*%\s*\))|\binitial\s+oc\s*(?:%|pct|ratio)\b/i.test(l) && !hasMoneyHint) {
    return { key: "ocRatioPct" };
  }
  if (/\b(?:class\s*a\s+|senior\s+|note\s+)?subordination\b/i.test(l) && !hasMoneyHint) {
    return { key: "subordinationPct" };
  }
  if (/\b(?:reserve\s+account|cash\s+reserve)\s*(?:\(\s*%\s*\)|%|(?:\b(?:pct|percent|ratio|coverage)\b))/i.test(l) && !hasMoneyHint) {
    return { key: "reserveAccountPct" };
  }
  if (/\b(?:total\s+(?:hard\s+)?credit\s+enhancement|total\s+enhancement)\b/i.test(l) && !hasMoneyHint) {
    return { key: "totalCreditEnhancementPct" };
  }
  if (/\b(?:weighted[\s-]+(?:average|avg\.?)\s+lease\s+(?:yield|rate|discount\s+rate)|wa\s+lease\s+(?:yield|rate|discount\s+rate)|securitization\s+discount\s+rate|pool\s+discount\s+rate)\b/i.test(l) && !hasMoneyHint) {
    return { key: "waLeaseYieldPct" };
  }
  if (/\b(?:weighted[\s-]+(?:average|avg\.?)\s+(?:abs\s+)?note\s+(?:coupon|rate)|wa\s+note\s+coupon)\b/i.test(l) && !hasMoneyHint) {
    return { key: "waNoteCouponPct" };
  }
  if (/\bservicing\s+fee\s*(?:rate\b|\(\s*%\s*\)|%|\bpct\b|\bpercent\b|\bbps\b)/i.test(l) && !hasMoneyHint) {
    return { key: "servicingFeePct" };
  }
  if (/\b(?:net\s+excess\s+spread|annualized\s+excess\s+spread|excess\s+spread)\b/i.test(l) && !hasMoneyHint) {
    return { key: "netExcessSpreadPct" };
  }
  if (/\b(?:residual\s+realization(?:\s+ratio|\s+rate)?|residual\s+recovery\s+rate)\b/i.test(l) && !hasMoneyHint) {
    return { key: "residualRealizationPct" };
  }
  if (/\b(?:cumulative\s+net\s+loss(?:es)?|cnl)\b/i.test(l) && !hasMoneyHint) {
    return { key: "cumulativeNetLossPct" };
  }
  if (/\b(?:60\+\s*(?:day(?:s)?\s+)?delinquenc(?:y|ies)|delinquenc(?:y|ies)\s*60\+)\b/i.test(l) && !hasMoneyHint) {
    return { key: "delinquency60Pct" };
  }
  if (/\b(?:fleet\s+utilization|equipment\s+utilization|physical\s+utilization)\b/i.test(l) && !hasMoneyHint) {
    return { key: "fleetUtilizationPct" };
  }

  // Monetary Pool, Notes, Credit Enhancement & Residual Values
  if (/\b(?:aggregate\s+securitization\s+value|\basv\b|total\s+securitization\s+value|initial\s+pool\s+asv)\b/i.test(l) && !hasPctOrBps) {
    return { key: "aggregateSecuritizationValue" };
  }
  if (/\b(?:discounted\s+lease\s+receivables?|pv\s+of\s+lease\s+payments?|scheduled\s+lease\s+receivables?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "discountedLeaseReceivables" };
  }
  if (/\b(?:discounted\s+residual\s+value|pv\s+of\s+residuals?|securitized\s+residual\s+value)\b/i.test(l) && !hasPctOrBps) {
    return { key: "discountedResidualValue" };
  }
  if (/\b(?:total\s+(?:abs\s+|securitized\s+)?notes?\s+(?:balance|principal|issued)|total\s+offered\s+notes?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "totalNotesBalance" };
  }
  if (/\b(?:overcollateralization(?:\s+amount|\s+balance)?|\boc\s+amount|\boc\s+balance)\b/i.test(l) && !hasPctOrBps) {
    return { key: "overcollateralizationAmt" };
  }
  if (/\b(?:reserve\s+account(?:\s+balance|\s+amount)?|cash\s+reserve\s+balance)\b/i.test(l) && !hasPctOrBps) {
    return { key: "reserveAccountBalance" };
  }
  if (/\b(?:booked\s+residual\s+value|contractual\s+booked\s+residual|maturing\s+booked\s+residuals?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "bookedResidualValue" };
  }
  if (/\b(?:actual\s+residual\s+proceeds|realized\s+residual\s+proceeds|net\s+disposition\s+proceeds)\b/i.test(l) && !hasPctOrBps) {
    return { key: "actualResidualProceeds" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|pool|total\s+pool|sub[\s-]*)?\s*total(?:\s+(?:notes?|tranches?|obligors?|pool|asv|balance|all|collateral|equipment|fleet))?|consolidated\s+total|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  tranches: EquipmentLeaseTrancheRow[];
  obligors: EquipmentLeaseObligorRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: EquipmentLeaseAbsCellRef[];
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: EquipmentLeaseAbsAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const tranches: EquipmentLeaseTrancheRow[] = [];
  const obligors: EquipmentLeaseObligorRow[] = [];
  const formulaErrors: EquipmentLeaseAbsCellRef[] = [];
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
    warnings.push(`Skipped ${hiddenSkipped} hidden workbook sheet${hiddenSkipped === 1 ? "" : "s"} from Equipment-Lease ABS extraction.`);
  }
  const anchorHits = ELABS_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  // RT170-04: Require at least one equipment-lease/fleet-finance ABS specific anchor AND never let generic ABS lines override explicit peer exclusions!
  const hasPrimaryElabsAnchor = ELABS_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitEquipAbsTitle = /\b(?:equipment[\s-]+(?:lease|finance|contract|receivables?)|fleet[\s-]+(?:lease|finance))\s+(?:abs|securitization|trust)\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryElabsAnchor;
  const hasExclusionSignal = NON_ELABS_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && !hasExplicitEquipAbsTitle;
  if (!currency) currency = detectCurrency(allText, "USD");

  // RT170-03: Compute workbook-wide primarySheetScale fallback so Tranche / Obligor schedules omitting a repeated ($M) banner inherit summary scale cleanly!
  let primarySheetScale = 1;
  for (const s of wb.sheets) {
    if (s.hidden) continue;
    const sc = detectSheetScale(s);
    if (sc > 1) {
      primarySheetScale = sc;
      break;
    }
  }

  const seenTrancheSigs = new Set<string>();
  const seenObligorSigs = new Set<string>();
  let trancheTblIdx = 0;
  let obligorTblIdx = 0;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    const ownSheetScale = detectSheetScale(sheet);
    const sheetScale = ownSheetScale > 1 ? ownSheetScale : primarySheetScale;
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

    // RT170-05: Two-pass decimal-ratio vote with realistic cutoff (<= 0.35; low-rate fields reserve/servicing/CNL/DQ only vote dec <= 0.20, explicit % labels vote whole!)
    const LOW_RATE_PCT_KEYS = new Set<FieldKey>(["reserveAccountPct", "servicingFeePct", "cumulativeNetLossPct", "delinquency60Pct"]);
    let decVotes = 0;
    let wholeVotes = 0;
    for (let r = 1; r <= maxR; r++) {
      const lbl = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!lbl) continue;
      const m = matchElabsField(lbl);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const explicitPct = /%|\b(?:pct|percent)\b/i.test(lbl);
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta || meta.isBps || isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        if (explicitPct) wholeVotes++;
        else if (meta.value > 0 && meta.value <= (LOW_RATE_PCT_KEYS.has(m.key) ? 0.20 : 0.35)) decVotes++;
        else if (meta.value > 0.35 && meta.value <= 500) wholeVotes++;
        break;
      }
    }
    const sheetUsesDec = decVotes > wholeVotes && decVotes > 0;

    for (let r = 1; r <= Math.min(3, maxR); r++) {
      for (let c = 2; c <= Math.min(6, maxC); c++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (/^(?:Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\d[\-\s]?[A-Z0-9]+|20\d\d|Current|Closing)$/i.test(s)) {
          periodLabel = s;
          break;
        }
      }
    }

    // Pass 1: Key-Value extraction
    for (let r = 1; r <= maxR; r++) {
      const label = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!label) continue;
      const matched = matchElabsField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const meta = getNumericCellMeta(cell);
        if (!meta) continue;
        if (r === 1 && MONEY_KEYS.has(matched.key) && Number.isInteger(meta.value) && meta.value >= 1900 && meta.value <= 2100 && !detectLabelScale(label)) {
          continue;
        }
        const excelPct = isExcelNumericPercentFormat(cell);
        const litPct = isLiteralPercentString(cell);
        let val = meta.value;
        if (MONEY_KEYS.has(matched.key)) {
          val = scaleMoneyValue(val, label, rawText, sheetScale, meta.inlineSuffixScaled);
        } else if (PCT_KEYS.has(matched.key)) {
          const explicitPct = /%|\b(?:pct|percent)\b/i.test(label);
          val = normalizePctValue(val, excelPct, litPct, meta.isBps, explicitPct ? false : sheetUsesDec);
        }
        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
        };
        break;
      }
    }

    // Pass 2: Tranche Capital Structure Schedule & Obligor/Equipment Collateral Schedule
    for (let r = 1; r <= maxR; r++) {
      let trCol = -1;
      let ratCol = -1;
      let trBalCol = -1;
      let trCpnCol = -1;
      let trSubCol = -1;
      let trBalHdr = "";
      let trCpnHdr = "";
      let trSubHdr = "";

      let obCol = -1;
      let eqTypeCol = -1;
      let obBalCol = -1;
      let obResCol = -1;
      let obShareCol = -1;
      let obBalHdr = "";
      let obResHdr = "";
      let obShareHdr = "";

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (trCol < 0 && /^(?:tranche|class|note\s+class|abs\s+tranche|bond\s+class)$/i.test(h)) trCol = c;
        else if (ratCol < 0 && /^(?:rating|sp\/moody|fitch|credit\s+rating)$/i.test(h)) ratCol = c;
        else if (trBalCol < 0 && /\b(?:note\s+balance|principal|tranche\s+balance|initial\s+balance|offered\s+amount)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          trBalCol = c;
          trBalHdr = h;
        } else if (trCpnCol < 0 && /\b(?:coupon|note\s+rate|interest\s+rate)\b/i.test(h)) {
          trCpnCol = c;
          trCpnHdr = h;
        } else if (trSubCol < 0 && /\b(?:subordination|credit\s+enhancement|hard\s+ce)\b/i.test(h)) {
          trSubCol = c;
          trSubHdr = h;
        }

        if (obCol < 0 && /^(?:obligor|lessee|customer|account|borrower|obligor\s+name|lessee\s+name)$/i.test(h)) obCol = c;
        else if (eqTypeCol < 0 && /^(?:equipment\s+type|asset\s+type|asset\s+class|equipment\s+category|segment|collateral\s+type)$/i.test(h)) eqTypeCol = c;
        else if (obBalCol < 0 && /\b(?:asv|securitization\s+value|pool\s+balance|lease\s+balance|exposure|collateral\s+balance)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          obBalCol = c;
          obBalHdr = h;
        } else if (obResCol < 0 && /\b(?:residual|residual\s+value|discounted\s+residual)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          obResCol = c;
          obResHdr = h;
        } else if (obShareCol < 0 && /(?:(?<!\w)%\s*of\s*(?:asv|pool)\b|\b(?:pool\s+share|concentration)\b)/i.test(h)) {
          obShareCol = c;
          obShareHdr = h;
        }
      }

      if (trCol > 0 && trBalCol > 0) {
        // RT170-05: Two-pass column-level decimal voting for Tranche coupon & subordination (no per-cell <= 0.5/1.0 corruption!)
        const voteColDec = (col: number, decMax: number): boolean => {
          if (col <= 0) return false;
          let d = 0;
          let w = 0;
          for (let rr = r + 1; rr <= maxR; rr++) {
            const nm = parseCellRawString(sheet.cells.get(`${colToLetter(trCol)}${rr}`));
            if (!nm || isSummaryRowLabel(nm)) break;
            const c = sheet.cells.get(`${colToLetter(col)}${rr}`);
            const m = getNumericCellMeta(c);
            if (!m || m.isBps || isExcelNumericPercentFormat(c) || isLiteralPercentString(c)) continue;
            if (m.value > 0 && m.value <= decMax) d++;
            else if (m.value > decMax && m.value <= 100) w++;
          }
          return d > 0 && w === 0;
        };
        const cpnUsesDec = voteColDec(trCpnCol, 0.25);
        const subUsesDec = voteColDec(trSubCol, 0.50);
        const parsed: EquipmentLeaseTrancheRow[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nm = parseCellRawString(sheet.cells.get(`${colToLetter(trCol)}${rr}`));
          if (!nm || isSummaryRowLabel(nm)) break;
          const bAddr = `${colToLetter(trBalCol)}${rr}`;
          const bCell = sheet.cells.get(bAddr);
          const bMeta = getNumericCellMeta(bCell);
          if (!bMeta) continue;
          const balance = scaleMoneyValue(bMeta.value, trBalHdr, parseCellRawString(bCell), sheetScale, bMeta.inlineSuffixScaled);
          let couponPct: number | undefined;
          if (trCpnCol > 0) {
            const cCell = sheet.cells.get(`${colToLetter(trCpnCol)}${rr}`);
            const cMeta = getNumericCellMeta(cCell);
            if (cMeta) {
              couponPct = normalizePctValue(cMeta.value, isExcelNumericPercentFormat(cCell), isLiteralPercentString(cCell), cMeta.isBps, cpnUsesDec);
            }
          }
          let subordinationPct: number | undefined;
          if (trSubCol > 0) {
            const sCell = sheet.cells.get(`${colToLetter(trSubCol)}${rr}`);
            const sMeta = getNumericCellMeta(sCell);
            if (sMeta) {
              subordinationPct = normalizePctValue(sMeta.value, isExcelNumericPercentFormat(sCell), isLiteralPercentString(sCell), sMeta.isBps, subUsesDec);
            }
          }
          parsed.push({
            trancheName: nm,
            rating: ratCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(ratCol)}${rr}`)) || undefined : undefined,
            balance,
            couponPct,
            subordinationPct,
            tableIdx: trancheTblIdx,
            ref: { sheet: sheet.name, address: bAddr, label: `${nm} Balance`, sourceKind: "xlsx" },
            balRef: { sheet: sheet.name, address: bAddr, label: `${nm} Balance`, sourceKind: "xlsx" },
          });
        }
        if (parsed.length > 0) {
          const sig = parsed
            .map((x) => `${x.trancheName.toLowerCase()}:${(x.rating ?? "").toLowerCase()}:${Math.round(x.balance ?? 0)}:${x.couponPct !== undefined ? x.couponPct.toFixed(3) : ""}:${x.subordinationPct !== undefined ? x.subordinationPct.toFixed(2) : ""}`)
            .sort()
            .join("|");
          if (!seenTrancheSigs.has(sig)) {
            seenTrancheSigs.add(sig);
            tranches.push(...parsed);
            trancheTblIdx++;
          } else {
            warnings.push(`Skipped duplicate ABS tranche schedule on sheet '${sheet.name}' (already extracted).`);
          }
        }
      }

      if (obCol > 0 && obBalCol > 0) {
        const shareExplicit = /%|\b(?:pct|percent)\b/i.test(obShareHdr);
        let shDec = 0;
        let shWhole = 0;
        if (obShareCol > 0) {
          for (let rr = r + 1; rr <= maxR; rr++) {
            const nm = parseCellRawString(sheet.cells.get(`${colToLetter(obCol)}${rr}`));
            if (!nm || isSummaryRowLabel(nm)) break;
            const sCell = sheet.cells.get(`${colToLetter(obShareCol)}${rr}`);
            const sMeta = getNumericCellMeta(sCell);
            if (!sMeta || sMeta.isBps || isExcelNumericPercentFormat(sCell) || isLiteralPercentString(sCell)) continue;
            if (!shareExplicit && sMeta.value > 0 && sMeta.value <= 0.20) shDec++;
            else if (sMeta.value > 0.20 && sMeta.value <= 100) shWhole++;
          }
        }
        const shareUsesDec = !shareExplicit && shDec > 0 && shWhole === 0;
        const parsed: EquipmentLeaseObligorRow[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nm = parseCellRawString(sheet.cells.get(`${colToLetter(obCol)}${rr}`));
          if (!nm || isSummaryRowLabel(nm)) break;
          const bAddr = `${colToLetter(obBalCol)}${rr}`;
          const bCell = sheet.cells.get(bAddr);
          const bMeta = getNumericCellMeta(bCell);
          if (!bMeta) continue;
          const balance = scaleMoneyValue(bMeta.value, obBalHdr, parseCellRawString(bCell), sheetScale, bMeta.inlineSuffixScaled);
          let residualValue: number | undefined;
          if (obResCol > 0) {
            const rCell = sheet.cells.get(`${colToLetter(obResCol)}${rr}`);
            const rMeta = getNumericCellMeta(rCell);
            if (rMeta) residualValue = scaleMoneyValue(rMeta.value, obResHdr, parseCellRawString(rCell), sheetScale, rMeta.inlineSuffixScaled);
          }
          let sharePct: number | undefined;
          if (obShareCol > 0) {
            const sCell = sheet.cells.get(`${colToLetter(obShareCol)}${rr}`);
            const sMeta = getNumericCellMeta(sCell);
            if (sMeta) {
              sharePct = normalizePctValue(sMeta.value, isExcelNumericPercentFormat(sCell), isLiteralPercentString(sCell), sMeta.isBps, shareUsesDec);
            }
          }
          parsed.push({
            obligorName: nm,
            equipmentType: eqTypeCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(eqTypeCol)}${rr}`)) || undefined : undefined,
            balance,
            residualValue,
            sharePct,
            tableIdx: obligorTblIdx,
            ref: { sheet: sheet.name, address: bAddr, label: `${nm} ASV`, sourceKind: "xlsx" },
            balRef: { sheet: sheet.name, address: bAddr, label: `${nm} ASV`, sourceKind: "xlsx" },
          });
        }
        if (parsed.length > 0) {
          const sig = parsed
            .map((x) => `${x.obligorName.toLowerCase()}:${(x.equipmentType ?? "").toLowerCase()}:${Math.round(x.balance ?? 0)}:${Math.round(x.residualValue ?? -1)}:${x.sharePct !== undefined ? x.sharePct.toFixed(2) : ""}`)
            .sort()
            .join("|");
          if (!seenObligorSigs.has(sig)) {
            seenObligorSigs.add(sig);
            obligors.push(...parsed);
            obligorTblIdx++;
          } else {
            warnings.push(`Skipped duplicate obligor/collateral schedule on sheet '${sheet.name}' (already extracted).`);
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }

  return { fields, tranches, obligors, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: EquipmentLeaseAbsAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const tranches: EquipmentLeaseTrancheRow[] = [];
  const obligors: EquipmentLeaseObligorRow[] = [];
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
  const anchorHits = ELABS_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryElabsAnchor = ELABS_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitEquipAbsTitle = /\b(?:equipment[\s-]+(?:lease|finance|contract|receivables?)|fleet[\s-]+(?:lease|finance))\s+(?:abs|securitization|trust)\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryElabsAnchor;
  const hasExclusionSignal = NON_ELABS_EXCLUSION_PATTERNS.some((re) => re.test(allText)) && !hasExplicitEquipAbsTitle;
  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const periodMatch = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\d-[A-Z0-9]+)\b/i);
  if (periodMatch) periodLabel = periodMatch[1]!;

  const LOW_RATE_PCT_KEYS = new Set<FieldKey>(["reserveAccountPct", "servicingFeePct", "cumulativeNetLossPct", "delinquency60Pct"]);
  const seenPdfTrancheSigs = new Set<string>();
  const seenPdfObligorSigs = new Set<string>();
  let pdfTrTblIdx = 0;
  let pdfObTblIdx = 0;

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = Number(t.bannerScale || 1n);
    const headers = t.headers.map((h) => h.trim());

    // RT170-08: Extract PDF Tranche & Obligor schedules when table headers match!
    const trBalCol = headers.findIndex((h) => /\b(?:note\s+balance|principal|tranche\s+balance|initial\s+balance|offered\s+amount)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const trCpnCol = headers.findIndex((h) => /\b(?:coupon|note\s+rate|interest\s+rate)\b/i.test(h));
    const trSubCol = headers.findIndex((h) => /\b(?:subordination|credit\s+enhancement|hard\s+ce)\b/i.test(h));
    const isTrancheTbl = trBalCol >= 0 && (headers.some((h) => /^(?:tranche|class|note\s+class|abs\s+tranche|bond\s+class)$/i.test(h)) || /tranche|capital\s+structure|offered\s+notes/i.test(t.title ?? ""));
    if (isTrancheTbl) {
      const parsed: EquipmentLeaseTrancheRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;
        const bc = row.cells.find((c) => c.colIndex === trBalCol);
        if (!bc || bc.parsed.isPercent || bc.parsed.isBps) continue;
        let balance = Number(bc.parsed.valueMicro) / 1_000_000;
        if (bc.parsed.scaleMultiplier <= 1n) balance = scaleMoneyValue(balance, headers[trBalCol]!, bc.rawText, tblScale, false);
        const cc = trCpnCol >= 0 ? row.cells.find((c) => c.colIndex === trCpnCol) : undefined;
        const sc = trSubCol >= 0 ? row.cells.find((c) => c.colIndex === trSubCol) : undefined;
        parsed.push({
          trancheName: lbl,
          balance,
          couponPct: cc ? Number((cc.scaleSource === "banner" ? cc.parsed.displayedValueMicro : cc.parsed.valueMicro)) / 1_000_000 : undefined,
          subordinationPct: sc ? Number((sc.scaleSource === "banner" ? sc.parsed.displayedValueMicro : sc.parsed.valueMicro)) / 1_000_000 : undefined,
          tableIdx: pdfTrTblIdx,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${trBalCol + 1}`, label: `${lbl} Balance`, sourceKind: "pdf" },
          balRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${trBalCol + 1}`, label: `${lbl} Balance`, sourceKind: "pdf" },
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.trancheName.toLowerCase()}:${Math.round(x.balance ?? 0)}`).sort().join("|");
        if (!seenPdfTrancheSigs.has(sig)) {
          seenPdfTrancheSigs.add(sig);
          tranches.push(...parsed);
          pdfTrTblIdx++;
        }
      }
      continue;
    }

    const obBalCol = headers.findIndex((h) => /\b(?:asv|securitization\s+value|pool\s+balance|lease\s+balance|exposure|collateral\s+balance)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    const obShareCol = headers.findIndex((h) => /(?:(?<!\w)%\s*of\s*(?:asv|pool)\b|\b(?:pool\s+share|concentration)\b)/i.test(h));
    const isObligorTbl = obBalCol >= 0 && (headers.some((h) => /^(?:obligor|lessee|customer|account|borrower|obligor\s+name|lessee\s+name)$/i.test(h)) || /obligor|lessee/i.test(t.title ?? ""));
    if (isObligorTbl) {
      const parsed: EquipmentLeaseObligorRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;
        const bc = row.cells.find((c) => c.colIndex === obBalCol);
        if (!bc || bc.parsed.isPercent || bc.parsed.isBps) continue;
        let balance = Number(bc.parsed.valueMicro) / 1_000_000;
        if (bc.parsed.scaleMultiplier <= 1n) balance = scaleMoneyValue(balance, headers[obBalCol]!, bc.rawText, tblScale, false);
        const sc = obShareCol >= 0 ? row.cells.find((c) => c.colIndex === obShareCol) : undefined;
        parsed.push({
          obligorName: lbl,
          balance,
          sharePct: sc ? Number((sc.scaleSource === "banner" ? sc.parsed.displayedValueMicro : sc.parsed.valueMicro)) / 1_000_000 : undefined,
          tableIdx: pdfObTblIdx,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${obBalCol + 1}`, label: `${lbl} ASV`, sourceKind: "pdf" },
          balRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${obBalCol + 1}`, label: `${lbl} ASV`, sourceKind: "pdf" },
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.obligorName.toLowerCase()}:${Math.round(x.balance ?? 0)}`).sort().join("|");
        if (!seenPdfObligorSigs.has(sig)) {
          seenPdfObligorSigs.add(sig);
          obligors.push(...parsed);
          pdfObTblIdx++;
        }
      }
      continue;
    }

    let pdfDec = 0;
    let pdfWhole = 0;
    for (const row of t.rows) {
      const m = matchElabsField(row.label);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const c0 = row.cells[0];
      if (!c0 || c0.parsed.isPercent || c0.parsed.isBps) continue;
      if (/%|\b(?:pct|percent)\b/i.test(row.label)) {
        pdfWhole++;
        continue;
      }
      const rawV = Number((c0.scaleSource === "banner" ? c0.parsed.displayedValueMicro : c0.parsed.valueMicro)) / 1_000_000;
      if (rawV > 0 && rawV <= (LOW_RATE_PCT_KEYS.has(m.key) ? 0.20 : 0.35)) pdfDec++;
      else if (rawV > 0.35 && rawV <= 500) pdfWhole++;
    }
    const pdfUsesDec = pdfDec > 0 && pdfDec > pdfWhole;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const matched = matchElabsField(row.label);
      if (!matched || fields[matched.key]) continue;
      const isMoney = MONEY_KEYS.has(matched.key);
      // RT170-08: Skip `%`/`bps` cells for MONEY_KEYS and currency cells for PCT_KEYS!
      const cand = row.cells.find((c) =>
        isMoney
          ? !c.parsed.isPercent && !c.parsed.isBps
          : !(c.parsed.currency && !c.parsed.isPercent && !c.parsed.isBps),
      );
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
    const matched = matchElabsField(nc.label);
    if (!matched || fields[matched.key]) continue;
    let v = Number(nc.parsed.valueMicro) / 1_000_000;
    if (PCT_KEYS.has(matched.key)) {
      // RT170-05: Never blindly multiply bare narrative claims <= 2.5 by 100x; only scale genuine bps!
      v = normalizePctValue(v, false, nc.parsed.isPercent, nc.parsed.isBps, false);
    }
    fields[matched.key] = {
      value: v,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim-${ni + 1}`, label: nc.label, sourceKind: "pdf" },
      rawText: nc.rawText,
    };
  }

  return { fields, tranches, obligors, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

export function runEquipmentLeaseAbsAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: EquipmentLeaseAbsAuditOptions = {},
): EquipmentLeaseAbsReport {
  const finiteOpt = (v: number | undefined, def: number): number => (v !== undefined && Number.isFinite(v) ? v : def);
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 50_000));
  const pctTol = Math.max(0.01, finiteOpt(opts.pctTolerance, 0.25));
  const maxResidualSharePct = Math.max(5, Math.min(55, finiteOpt(opts.maxResidualSharePct, 35.0)));
  const minEquipOcPct = Math.max(4, Math.min(35, finiteOpt(opts.minEquipOcPct, 8.0)));
  const maxObligorPct = Math.max(1, Math.min(8, finiteOpt(opts.maxObligorPct, 3.0)));
  const minFleetUtilPct = Math.max(70, Math.min(98, finiteOpt(opts.minFleetUtilPct, 85.0)));

  const extracted = isWorkbook(source) ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, tranches, obligors, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = extracted;
  const sourceName = source.fileName;
  const checks: EquipmentLeaseAbsCheck[] = [];

  if (!hasDomainAnchor || hasExclusionSignal || (Object.keys(f).length < 3 && tranches.length === 0 && obligors.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { trancheCount: tranches.length, obligorCount: obligors.length, elabsScore: 0, elabsGrade: "N/A" },
      tranches,
      obligors,
      checks: [],
      warnings: [
        ...warnings,
        hasExclusionSignal
          ? "Workbook belongs to a non-Equipment-Lease-ABS domain (strict exclusion active)."
          : "No Institutional Equipment-Lease / Fleet-Finance ABS Securitization schedule detected.",
      ],
    };
  }

  // ELABS-ERR: Formula Error Integrity Gate
  if (formulaErrors.length > 0) {
    checks.push({
      id: "ELABS-ERR",
      kind: "ELABS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors on Equipment-Lease ABS Sheets",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `${formulaErrors.length} formula error cell${formulaErrors.length === 1 ? "" : "s"} detected (${formulaErrors.slice(0, 5).map((r) => `${r.sheet}!${r.address}:${r.label}`).join(", ")}).`,
      refs: formulaErrors.slice(0, 10),
    });
  }

  const asv = f.aggregateSecuritizationValue?.value;
  const leaseRec = f.discountedLeaseReceivables?.value;
  const discRes = f.discountedResidualValue?.value;
  const repResShare = f.residualSharePct?.value;
  const notesBal = f.totalNotesBalance?.value;
  const repOcAmt = f.overcollateralizationAmt?.value;
  const repOcPct = f.ocRatioPct?.value;
  const subPct = f.subordinationPct?.value;
  const resBal = f.reserveAccountBalance?.value;
  const repResPct = f.reserveAccountPct?.value;
  const repTotalCe = f.totalCreditEnhancementPct?.value;
  const leaseYield = f.waLeaseYieldPct?.value;
  const noteCoupon = f.waNoteCouponPct?.value;
  const svcFee = f.servicingFeePct?.value;
  const repExcess = f.netExcessSpreadPct?.value;
  const bookedRes = f.bookedResidualValue?.value;
  const actualRes = f.actualResidualProceeds?.value;
  const repResReal = f.residualRealizationPct?.value;
  const cnlPct = f.cumulativeNetLossPct?.value;
  const dq60Pct = f.delinquency60Pct?.value;
  const utilPct = f.fleetUtilizationPct?.value;

  // ELABS-NEG: Non-negative sanity guards (overcollateralizationAmt & netExcessSpreadPct can legitimately be negative in distress!)
  const negItems: Array<{ name: string; val: number; ref: EquipmentLeaseAbsCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Aggregate Securitization Value", f.aggregateSecuritizationValue, true],
    ["Discounted Lease Receivables", f.discountedLeaseReceivables, false],
    ["Discounted Residual Value", f.discountedResidualValue, false],
    ["Residual Share (%)", f.residualSharePct, false],
    ["Total ABS Notes Balance", f.totalNotesBalance, false],
    ["Subordination (%)", f.subordinationPct, false],
    ["Reserve Account Balance", f.reserveAccountBalance, false],
    ["Reserve Account (%)", f.reserveAccountPct, false],
    ["WA Lease Yield (%)", f.waLeaseYieldPct, false],
    ["WA Note Coupon (%)", f.waNoteCouponPct, false],
    ["Servicing Fee (%)", f.servicingFeePct, false],
    ["Booked Residual Value", f.bookedResidualValue, false],
    ["Actual Residual Proceeds", f.actualResidualProceeds, false],
    ["Residual Realization (%)", f.residualRealizationPct, false],
    ["Cumulative Net Loss (%)", f.cumulativeNetLossPct, false],
    ["60+ Day Delinquency (%)", f.delinquency60Pct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (strictPos ? fld.value <= 0 : fld.value < 0)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  // RT170-09: Upper-bound [0, 100]% guards on bounded percentages + tranche/obligor negative checks!
  for (const [label, fld] of [
    ["Residual Share (%)", f.residualSharePct],
    ["Subordination (%)", f.subordinationPct],
    ["Reserve Account (%)", f.reserveAccountPct],
    ["Cumulative Net Loss (%)", f.cumulativeNetLossPct],
    ["60+ Day Delinquency (%)", f.delinquency60Pct],
    ["Fleet Utilization (%)", f.fleetUtilizationPct],
  ] as Array<[string, ExtractedField | undefined]>) {
    if (fld && (fld.value < 0 || fld.value > 100)) {
      if (!negItems.some((x) => x.ref === fld.ref && x.name === label)) {
        negItems.push({ name: label, val: fld.value, ref: fld.ref });
      }
    }
  }
  for (const tr of tranches) {
    if (tr.balance !== undefined && tr.balance < 0 && tr.balRef) negItems.push({ name: `${tr.trancheName} Balance`, val: tr.balance, ref: tr.balRef });
    if (tr.couponPct !== undefined && tr.couponPct < 0 && tr.ref) negItems.push({ name: `${tr.trancheName} Coupon %`, val: tr.couponPct, ref: tr.ref });
    if (tr.subordinationPct !== undefined && (tr.subordinationPct < 0 || tr.subordinationPct > 100) && tr.ref) {
      negItems.push({ name: `${tr.trancheName} Subordination %`, val: tr.subordinationPct, ref: tr.ref });
    }
  }
  for (const ob of obligors) {
    if (ob.balance !== undefined && ob.balance < 0 && ob.balRef) negItems.push({ name: `${ob.obligorName} ASV`, val: ob.balance, ref: ob.balRef });
    if (ob.residualValue !== undefined && ob.residualValue < 0 && ob.ref) negItems.push({ name: `${ob.obligorName} Residual`, val: ob.residualValue, ref: ob.ref });
    if (ob.sharePct !== undefined && (ob.sharePct < 0 || ob.sharePct > 100) && ob.ref) {
      negItems.push({ name: `${ob.obligorName} Share %`, val: ob.sharePct, ref: ob.ref });
    }
  }
  if (negItems.length > 0) {
    checks.push({
      id: "ELABS-NEG",
      kind: "ELABS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative Securitization Value, Residuals, Notes, Reserves & Utilization Bounds",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // ELABS-01: Aggregate Securitization Value (ASV) = Discounted Lease Receivables + Discounted Residual Value
  if (asv !== undefined && leaseRec !== undefined && discRes !== undefined) {
    const expAsv = leaseRec + discRes;
    const diff = Math.abs(asv - expAsv);
    const tol = Math.max(matDollars, asv * 0.002);
    checks.push({
      id: "ELABS-01",
      kind: "ELABS_POOL_RESIDUAL",
      category: "Pool Securitization Value & Residual Risk",
      title: "Aggregate Securitization Value (ASV) = Discounted Lease Receivables + Discounted Residual Value",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expAsv,
      actualValue: asv,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `ASV (${fmtMoney(asv, currency)}) ties to Discounted Lease Receivables (${fmtMoney(leaseRec, currency)}) + Discounted Residuals (${fmtMoney(discRes, currency)}).`
          : `ASV BRIDGE BREAK: Reported ASV (${fmtMoney(asv, currency)}) vs Lease Receivables + Residuals (${fmtMoney(expAsv, currency)}).`,
      refs: [f.aggregateSecuritizationValue!.ref, f.discountedLeaseReceivables!.ref, f.discountedResidualValue!.ref],
    });
  }

  // ELABS-02A / ELABS-02: Residual Value Share of ASV (%) & Rating-Agency Ceiling
  const compResShare = discRes !== undefined && asv !== undefined && asv > 0 ? (discRes / asv) * 100 : undefined;
  if (repResShare !== undefined && compResShare !== undefined) {
    const diff = Math.abs(repResShare - compResShare);
    checks.push({
      id: "ELABS-02A",
      kind: "ELABS_POOL_RESIDUAL",
      category: "Pool Securitization Value & Residual Risk",
      title: "Residual Value Share (%) = Discounted Residual Value / Aggregate Securitization Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compResShare,
      actualValue: repResShare,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reported Residual Share (${fmtPct(repResShare)}) ties to ${fmtMoney(discRes, currency)} / ${fmtMoney(asv, currency)} = ${fmtPct(compResShare)}.`
          : `RESIDUAL SHARE BREAK: Reported (${fmtPct(repResShare)}) vs computed ${fmtPct(compResShare)}.`,
      refs: [f.residualSharePct!.ref, f.discountedResidualValue!.ref, f.aggregateSecuritizationValue!.ref],
    });
  }
  const worstResShare =
    repResShare !== undefined && compResShare !== undefined ? Math.max(repResShare, compResShare) : (compResShare ?? repResShare);
  if (worstResShare !== undefined) {
    const resSt = worstResShare > 55.0 ? "FAIL" : worstResShare > maxResidualSharePct ? "WARN" : "PASS";
    checks.push({
      id: "ELABS-02",
      kind: "ELABS_POOL_RESIDUAL",
      category: "Pool Securitization Value & Residual Risk",
      title: `Discounted Residual Value Concentration Cap (<= ${maxResidualSharePct.toFixed(1)}% / Hard Cap 55.0%)`,
      status: resSt,
      expectedValue: maxResidualSharePct,
      actualValue: worstResShare,
      unit: "PCT",
      detail:
        resSt === "PASS"
          ? `Residual Share (${fmtPct(worstResShare)}) is within rating-agency concentration ceiling (${fmtPct(maxResidualSharePct)}).`
          : resSt === "FAIL"
            ? `EXCESSIVE RESIDUAL VALUE EXPOSURE: ${fmtPct(worstResShare)} exceeds 55.0% hard market-value risk cap.`
            : `Elevated Residual Share: ${fmtPct(worstResShare)} exceeds target ceiling (${fmtPct(maxResidualSharePct)}).`,
      refs: [f.residualSharePct?.ref, f.discountedResidualValue?.ref, f.aggregateSecuritizationValue?.ref].filter(Boolean) as EquipmentLeaseAbsCellRef[],
    });
  }

  // ELABS-03A / ELABS-03B / ELABS-03: Overcollateralization (OC) Bridge, Ratio & Floor
  const compOcAmt = asv !== undefined && notesBal !== undefined ? asv - notesBal : undefined;
  if (repOcAmt !== undefined && compOcAmt !== undefined) {
    const diff = Math.abs(repOcAmt - compOcAmt);
    const tol = Math.max(matDollars, (asv ?? 0) * 0.002);
    checks.push({
      id: "ELABS-03A",
      kind: "ELABS_CREDIT_ENHANCEMENT",
      category: "Overcollateralization & Credit Enhancement",
      title: "Overcollateralization ($) = Aggregate Securitization Value − Total ABS Notes Balance",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: compOcAmt,
      actualValue: repOcAmt,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `OC Amount (${fmtMoney(repOcAmt, currency)}) ties to ASV (${fmtMoney(asv, currency)}) − Notes (${fmtMoney(notesBal, currency)}).`
          : `OC AMOUNT BREAK: Reported OC (${fmtMoney(repOcAmt, currency)}) vs ASV − Notes (${fmtMoney(compOcAmt, currency)}).`,
      refs: [f.overcollateralizationAmt!.ref, f.aggregateSecuritizationValue!.ref, f.totalNotesBalance!.ref],
    });
  }
  const effOcAmt = compOcAmt ?? repOcAmt;
  const compOcPct = effOcAmt !== undefined && asv !== undefined && asv > 0 ? (effOcAmt / asv) * 100 : undefined;
  if (repOcPct !== undefined && compOcPct !== undefined) {
    const diff = Math.abs(repOcPct - compOcPct);
    checks.push({
      id: "ELABS-03B",
      kind: "ELABS_CREDIT_ENHANCEMENT",
      category: "Overcollateralization & Credit Enhancement",
      title: "Overcollateralization Ratio (%) = OC Amount / Aggregate Securitization Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compOcPct,
      actualValue: repOcPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `OC Ratio (${fmtPct(repOcPct)}) ties to ${fmtMoney(effOcAmt, currency)} / ${fmtMoney(asv, currency)} = ${fmtPct(compOcPct)}.`
          : `OC RATIO BREAK: Reported (${fmtPct(repOcPct)}) vs computed ${fmtPct(compOcPct)}.`,
      refs: [f.ocRatioPct!.ref, f.overcollateralizationAmt?.ref, f.aggregateSecuritizationValue!.ref].filter(Boolean) as EquipmentLeaseAbsCellRef[],
    });
  }
  const worstOcPct = repOcPct !== undefined && compOcPct !== undefined ? Math.min(repOcPct, compOcPct) : (compOcPct ?? repOcPct);
  if (worstOcPct !== undefined) {
    const ocSt = worstOcPct < 4.0 ? "FAIL" : worstOcPct < minEquipOcPct ? "WARN" : "PASS";
    checks.push({
      id: "ELABS-03",
      kind: "ELABS_CREDIT_ENHANCEMENT",
      category: "Overcollateralization & Credit Enhancement",
      title: `Overcollateralization Floor (>= ${minEquipOcPct.toFixed(1)}% / Hard Deficit < 4.0%)`,
      status: ocSt,
      expectedValue: minEquipOcPct,
      actualValue: worstOcPct,
      unit: "PCT",
      detail:
        ocSt === "PASS"
          ? `OC Ratio (${fmtPct(worstOcPct)}) meets institutional equipment ABS floor (${fmtPct(minEquipOcPct)}).`
          : ocSt === "FAIL"
            ? `UNDERCOLLATERALIZATION BREACH: OC Ratio (${fmtPct(worstOcPct)}) falls below 4.0% hard indenture minimum.`
            : `Thin OC Cushion: ${fmtPct(worstOcPct)} is below target floor (${fmtPct(minEquipOcPct)}).`,
      refs: [f.ocRatioPct?.ref, f.overcollateralizationAmt?.ref, f.aggregateSecuritizationValue?.ref, f.totalNotesBalance?.ref].filter(Boolean) as EquipmentLeaseAbsCellRef[],
    });
  }

  // ELABS-04: Reserve Account Coverage (%) & Floor
  const compResPct = resBal !== undefined && asv !== undefined && asv > 0 ? (resBal / asv) * 100 : undefined;
  if (repResPct !== undefined && compResPct !== undefined) {
    const diff = Math.abs(repResPct - compResPct);
    checks.push({
      id: "ELABS-04A",
      kind: "ELABS_CREDIT_ENHANCEMENT",
      category: "Overcollateralization & Credit Enhancement",
      title: "Cash Reserve Account (%) = Reserve Balance / Aggregate Securitization Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compResPct,
      actualValue: repResPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reserve Account (${fmtPct(repResPct)}) ties to ${fmtMoney(resBal, currency)} / ${fmtMoney(asv, currency)} = ${fmtPct(compResPct)}.`
          : `RESERVE ACCOUNT % BREAK: Reported (${fmtPct(repResPct)}) vs computed ${fmtPct(compResPct)}.`,
      refs: [f.reserveAccountPct!.ref, f.reserveAccountBalance!.ref, f.aggregateSecuritizationValue!.ref],
    });
  }
  const worstResPct = repResPct !== undefined && compResPct !== undefined ? Math.min(repResPct, compResPct) : (compResPct ?? repResPct);
  if (worstResPct !== undefined) {
    const rvSt = worstResPct < 0.5 ? "FAIL" : worstResPct < 1.0 ? "WARN" : "PASS";
    checks.push({
      id: "ELABS-04",
      kind: "ELABS_CREDIT_ENHANCEMENT",
      category: "Overcollateralization & Credit Enhancement",
      title: "Non-Declining Cash Reserve Account Floor (>= 1.00% / Hard Floor < 0.50%)",
      status: rvSt,
      expectedValue: 1.0,
      actualValue: worstResPct,
      unit: "PCT",
      detail:
        rvSt === "PASS"
          ? `Cash Reserve (${fmtPct(worstResPct)} of ASV) satisfies 1.00% institutional liquidity reserve floor.`
          : rvSt === "FAIL"
            ? `RESERVE ACCOUNT DEFICIT: Cash Reserve (${fmtPct(worstResPct)}) breached 0.50% hard minimum.`
            : `Low Cash Reserve: ${fmtPct(worstResPct)} is below standard 1.00% target.`,
      refs: [f.reserveAccountPct?.ref, f.reserveAccountBalance?.ref].filter(Boolean) as EquipmentLeaseAbsCellRef[],
    });
  }

  // ELABS-05: Total Credit Enhancement Bridge = Subordination % + OC Ratio % + Reserve %
  const effOcForCe = compOcPct ?? repOcPct;
  const effResForCe = compResPct ?? repResPct;
  if (repTotalCe !== undefined && subPct !== undefined && effOcForCe !== undefined && effResForCe !== undefined) {
    const expCe = subPct + effOcForCe + effResForCe;
    const diff = Math.abs(repTotalCe - expCe);
    checks.push({
      id: "ELABS-05",
      kind: "ELABS_CREDIT_ENHANCEMENT",
      category: "Overcollateralization & Credit Enhancement",
      title: "Total Hard Credit Enhancement (%) = Subordination % + OC Ratio % + Cash Reserve %",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: expCe,
      actualValue: repTotalCe,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Total Credit Enhancement (${fmtPct(repTotalCe)}) ties to Subordination (${fmtPct(subPct)}) + OC (${fmtPct(effOcForCe)}) + Reserve (${fmtPct(effResForCe)}).`
          : `CREDIT ENHANCEMENT BRIDGE BREAK: Reported (${fmtPct(repTotalCe)}) vs sum ${fmtPct(expCe)}.`,
      refs: [f.totalCreditEnhancementPct!.ref, f.subordinationPct!.ref, f.ocRatioPct?.ref, f.reserveAccountPct?.ref].filter(Boolean) as EquipmentLeaseAbsCellRef[],
    });
  }

  // ELABS-06A / ELABS-06: Net Excess Spread = WA Lease Yield − WA Note Coupon − Servicing Fee
  const compExcess =
    leaseYield !== undefined && noteCoupon !== undefined
      ? leaseYield - noteCoupon - (svcFee ?? 0)
      : undefined;
  if (repExcess !== undefined && compExcess !== undefined) {
    const diff = Math.abs(repExcess - compExcess);
    checks.push({
      id: "ELABS-06A",
      kind: "ELABS_SPREAD_PERFORMANCE",
      category: "Excess Spread, Residual Realization & Credit Triggers",
      title: "Net Excess Spread (%) = WA Lease Yield − WA Note Coupon − Servicing Fee",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compExcess,
      actualValue: repExcess,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Net Excess Spread (${fmtPct(repExcess)}) ties to Yield (${fmtPct(leaseYield)}) − Coupon (${fmtPct(noteCoupon)}) − Servicing (${fmtPct(svcFee ?? 0)}).`
          : `EXCESS SPREAD BREAK: Reported (${fmtPct(repExcess)}) vs computed ${fmtPct(compExcess)}.`,
      refs: [f.netExcessSpreadPct!.ref, f.waLeaseYieldPct!.ref, f.waNoteCouponPct!.ref, f.servicingFeePct?.ref].filter(Boolean) as EquipmentLeaseAbsCellRef[],
    });
  }
  const worstExcess = repExcess !== undefined && compExcess !== undefined ? Math.min(repExcess, compExcess) : (compExcess ?? repExcess);
  if (worstExcess !== undefined) {
    const exSt = worstExcess < 0 ? "FAIL" : worstExcess < 1.5 ? "WARN" : "PASS";
    checks.push({
      id: "ELABS-06",
      kind: "ELABS_SPREAD_PERFORMANCE",
      category: "Excess Spread, Residual Realization & Credit Triggers",
      title: "Positive Net Excess Spread Cushion (>= 1.50% / Negative Spread < 0.00%)",
      status: exSt,
      expectedValue: 1.5,
      actualValue: worstExcess,
      unit: "PCT",
      detail:
        exSt === "PASS"
          ? `Net Excess Spread (${fmtPct(worstExcess)}) provides healthy first-loss absorption above 1.50%.`
          : exSt === "FAIL"
            ? `NEGATIVE EXCESS SPREAD BREACH: ${fmtPct(worstExcess)} indicates structural cash-flow carry deficit.`
            : `Compressed Excess Spread: ${fmtPct(worstExcess)} is below 1.50% target cushion.`,
      refs: [f.netExcessSpreadPct?.ref, f.waLeaseYieldPct?.ref, f.waNoteCouponPct?.ref].filter(Boolean) as EquipmentLeaseAbsCellRef[],
    });
  }

  // ELABS-07A / ELABS-07: Residual Realization Ratio (Actual Proceeds / Booked Residual Value)
  const compResReal = actualRes !== undefined && bookedRes !== undefined && bookedRes > 0 ? (actualRes / bookedRes) * 100 : undefined;
  if (repResReal !== undefined && compResReal !== undefined) {
    const diff = Math.abs(repResReal - compResReal);
    checks.push({
      id: "ELABS-07A",
      kind: "ELABS_SPREAD_PERFORMANCE",
      category: "Excess Spread, Residual Realization & Credit Triggers",
      title: "Residual Realization (%) = Actual Residual Proceeds / Booked Residual Value",
      status: diff <= pctTol * 2 ? "PASS" : "FAIL",
      expectedValue: compResReal,
      actualValue: repResReal,
      unit: "PCT",
      detail:
        diff <= pctTol * 2
          ? `Residual Realization (${fmtPct(repResReal)}) ties to ${fmtMoney(actualRes, currency)} / ${fmtMoney(bookedRes, currency)} = ${fmtPct(compResReal)}.`
          : `RESIDUAL REALIZATION BREAK: Reported (${fmtPct(repResReal)}) vs computed ${fmtPct(compResReal)}.`,
      refs: [f.residualRealizationPct!.ref, f.actualResidualProceeds!.ref, f.bookedResidualValue!.ref],
    });
  }
  const worstResReal =
    repResReal !== undefined && compResReal !== undefined ? Math.min(repResReal, compResReal) : (compResReal ?? repResReal);
  if (worstResReal !== undefined) {
    const rrSt = worstResReal < 80.0 ? "FAIL" : worstResReal < 95.0 ? "WARN" : "PASS";
    checks.push({
      id: "ELABS-07",
      kind: "ELABS_SPREAD_PERFORMANCE",
      category: "Excess Spread, Residual Realization & Credit Triggers",
      title: "Secondary-Market Residual Realization Floor (>= 95.0% / Impairment < 80.0%)",
      status: rrSt,
      expectedValue: 95.0,
      actualValue: worstResReal,
      unit: "PCT",
      detail:
        rrSt === "PASS"
          ? `Residual Realization (${fmtPct(worstResReal)}) confirms conservative booked residual assumptions (>= 95.0%).`
          : rrSt === "FAIL"
            ? `SEVERE RESIDUAL IMPAIRMENT: Realization (${fmtPct(worstResReal)}) fell below 80.0% recovery threshold.`
            : `Residual Realization Softness: ${fmtPct(worstResReal)} is below 95.0% par benchmark.`,
      refs: [f.residualRealizationPct?.ref, f.actualResidualProceeds?.ref, f.bookedResidualValue?.ref].filter(Boolean) as EquipmentLeaseAbsCellRef[],
    });
  }

  // ELABS-08A / ELABS-08B / ELABS-08C: CNL Trigger, 60+ Day DQ Trigger & Fleet Utilization
  if (cnlPct !== undefined) {
    const cnlSt = cnlPct > 6.0 ? "FAIL" : cnlPct > 3.5 ? "WARN" : "PASS";
    checks.push({
      id: "ELABS-08A",
      kind: "ELABS_SPREAD_PERFORMANCE",
      category: "Excess Spread, Residual Realization & Credit Triggers",
      title: "Cumulative Net Loss (CNL) Indenture Trigger (<= 3.50% / Rapid Amort > 6.00%)",
      status: cnlSt,
      expectedValue: 3.5,
      actualValue: cnlPct,
      unit: "PCT",
      detail:
        cnlSt === "PASS"
          ? `Cumulative Net Loss (${fmtPct(cnlPct)}) is comfortably below 3.50% watch / 6.00% rapid amortization trigger.`
          : cnlSt === "FAIL"
            ? `CNL TRIGGER BREACH: Cumulative Net Loss (${fmtPct(cnlPct)}) breached 6.00% rapid amortization trigger.`
            : `Elevated CNL: ${fmtPct(cnlPct)} exceeds 3.50% early-warning threshold.`,
      refs: [f.cumulativeNetLossPct!.ref],
    });
  }
  if (dq60Pct !== undefined) {
    const dqSt = dq60Pct > 5.0 ? "FAIL" : dq60Pct > 2.5 ? "WARN" : "PASS";
    checks.push({
      id: "ELABS-08B",
      kind: "ELABS_SPREAD_PERFORMANCE",
      category: "Excess Spread, Residual Realization & Credit Triggers",
      title: "60+ Day Delinquency Trigger (<= 2.50% / Trigger Breach > 5.00%)",
      status: dqSt,
      expectedValue: 2.5,
      actualValue: dq60Pct,
      unit: "PCT",
      detail:
        dqSt === "PASS"
          ? `60+ Day Delinquency (${fmtPct(dq60Pct)}) is within 2.50% performance covenant.`
          : dqSt === "FAIL"
            ? `DELINQUENCY TRIGGER BREACH: 60+ Day Delinquency (${fmtPct(dq60Pct)}) exceeded 5.00% indenture trigger.`
            : `Elevated Delinquency: 60+ Day DQ (${fmtPct(dq60Pct)}) exceeds 2.50% watch ceiling.`,
      refs: [f.delinquency60Pct!.ref],
    });
  }
  if (utilPct !== undefined) {
    // RT170-09: Out-of-bounds utilization (>100% or <0%) MUST FAIL, never PASS!
    const utSt = utilPct < 70.0 || utilPct > 100.0 ? "FAIL" : utilPct < minFleetUtilPct ? "WARN" : "PASS";
    checks.push({
      id: "ELABS-08C",
      kind: "ELABS_SPREAD_PERFORMANCE",
      category: "Excess Spread, Residual Realization & Credit Triggers",
      title: `Fleet / Equipment Physical Utilization Floor (>= ${minFleetUtilPct.toFixed(1)}% / Distress < 70.0%)`,
      status: utSt,
      expectedValue: minFleetUtilPct,
      actualValue: utilPct,
      unit: "PCT",
      detail:
        utSt === "PASS"
          ? `Fleet Utilization (${fmtPct(utilPct)}) meets institutional operating floor (${fmtPct(minFleetUtilPct)}).`
          : utilPct > 100.0
            ? `INVALID FLEET UTILIZATION: Reported utilization (${fmtPct(utilPct)}) exceeds 100.0% physical maximum.`
            : utSt === "FAIL"
              ? `FLEET UTILIZATION DISTRESS: Utilization (${fmtPct(utilPct)}) fell below 70.0% idle-fleet threshold.`
              : `Soft Fleet Utilization: ${fmtPct(utilPct)} is below target floor (${fmtPct(minFleetUtilPct)}).`,
      refs: [f.fleetUtilizationPct!.ref],
    });
  }

  // ELABS-09: Multi-Tranche Note Balance Tie-Out
  let trancheSumBalance: number | undefined;
  if (tranches.length > 0) {
    const tGroups = new Map<number, EquipmentLeaseTrancheRow[]>();
    for (const tr of tranches) {
      const k = tr.tableIdx ?? 0;
      const arr = tGroups.get(k) ?? [];
      arr.push(tr);
      tGroups.set(k, arr);
    }
    const tList = [...tGroups.values()];
    trancheSumBalance = tList[0]!.reduce((a, x) => a + (x.balance ?? 0), 0);
    if (notesBal !== undefined) {
      const broken: string[] = [];
      const brokenRefs: EquipmentLeaseAbsCellRef[] = [];
      let worstSum = trancheSumBalance;
      for (let gi = 0; gi < tList.length; gi++) {
        const grp = tList[gi]!;
        const s = grp.reduce((a, x) => a + (x.balance ?? 0), 0);
        const diff = Math.abs(s - notesBal);
        const tol = Math.max(matDollars, notesBal * 0.002);
        if (diff > tol) {
          broken.push(`Schedule ${gi + 1}: ${fmtMoney(s, currency)}`);
          worstSum = s;
          for (const x of grp.slice(0, 6)) if (x.balRef) brokenRefs.push(x.balRef);
        }
      }
      if (broken.length > 0) trancheSumBalance = worstSum;
      checks.push({
        id: "ELABS-09",
        kind: "ELABS_SCHEDULE_CONCENTRATION",
        category: "Capital Structure & Obligor Concentration",
        title: "Sum of Offered ABS Note Tranches Ties to Total Notes Balance",
        status: broken.length === 0 ? "PASS" : "FAIL",
        expectedValue: notesBal,
        actualValue: worstSum,
        unit: "MONEY",
        detail:
          broken.length === 0
            ? `All ${tList.length} note tranche schedule${tList.length === 1 ? "" : "s"} (${tranches.length} tranches) tie to Total Notes (${fmtMoney(notesBal, currency)}).`
            : `TRANCHE BALANCE MISMATCH: ${broken.join("; ")} vs Total Notes (${fmtMoney(notesBal, currency)}).`,
        refs: [
          f.totalNotesBalance!.ref,
          ...(brokenRefs.length > 0 ? brokenRefs.slice(0, 6) : tranches.slice(0, 6).map((x) => x.balRef!).filter(Boolean)),
        ],
      });
    }
  }

  // ELABS-10A / ELABS-10B / ELABS-10C: Obligor & Equipment-Category Concentration (across EVERY obligor group!)
  let obligorSumBalance: number | undefined;
  let maxObligorSharePct: number | undefined;
  let maxEquipmentTypeSharePct: number | undefined;
  if (obligors.length > 0) {
    const oGroups = new Map<number, EquipmentLeaseObligorRow[]>();
    for (const ob of obligors) {
      const k = ob.tableIdx ?? 0;
      const arr = oGroups.get(k) ?? [];
      arr.push(ob);
      oGroups.set(k, arr);
    }
    const oList = [...oGroups.values()];
    obligorSumBalance = oList[0]!.reduce((a, x) => a + (x.balance ?? 0), 0);

    // ELABS-10A: Obligor sum must not exceed Total Pool ASV!
    if (asv !== undefined) {
      const overPool: string[] = [];
      const overRefs: EquipmentLeaseAbsCellRef[] = [];
      let worstObSum = obligorSumBalance;
      for (let gi = 0; gi < oList.length; gi++) {
        const grp = oList[gi]!;
        const s = grp.reduce((a, x) => a + (x.balance ?? 0), 0);
        if (s > asv + Math.max(matDollars, asv * 0.005)) {
          overPool.push(`Schedule ${gi + 1}: ${fmtMoney(s, currency)}`);
          worstObSum = s;
          for (const x of grp.slice(0, 6)) if (x.balRef) overRefs.push(x.balRef);
        }
      }
      if (overPool.length > 0) obligorSumBalance = worstObSum;
      checks.push({
        id: "ELABS-10A",
        kind: "ELABS_SCHEDULE_CONCENTRATION",
        category: "Capital Structure & Obligor Concentration",
        title: "Top-Obligor Schedule Exposure <= Total Aggregate Securitization Value",
        status: overPool.length === 0 ? "PASS" : "FAIL",
        expectedValue: asv,
        actualValue: worstObSum,
        unit: "MONEY",
        detail:
          overPool.length === 0
            ? `Obligor schedule balance (${fmtMoney(obligorSumBalance, currency)}) is consistent with Pool ASV (${fmtMoney(asv, currency)}).`
            : `IMPOSSIBLE OBLIGOR OVERCOUNT: ${overPool.join("; ")} exceeds total Pool ASV (${fmtMoney(asv, currency)}).`,
        refs: [
          f.aggregateSecuritizationValue!.ref,
          ...(overRefs.length > 0 ? overRefs.slice(0, 6) : obligors.slice(0, 6).map((x) => x.balRef!).filter(Boolean)),
        ],
      });
    }

    // ELABS-10B & ELABS-10C: Worst single-obligor & equipment-type concentration across ALL groups (case-insensitive merge!)
    let worstObShare = -1;
    let worstObName = "";
    let worstObRefs: EquipmentLeaseAbsCellRef[] = [];
    let worstEqShare = -1;
    let worstEqName = "";
    let worstEqRefs: EquipmentLeaseAbsCellRef[] = [];

    for (const grp of oList) {
      const gSum = grp.reduce((a, x) => a + (x.balance ?? 0), 0);
      const denom = asv && asv > 0 ? asv : gSum;
      if (denom <= 0) continue;

      const byObligor = new Map<string, { display: string; amt: number; refs: EquipmentLeaseAbsCellRef[] }>();
      const byEq = new Map<string, { display: string; amt: number; refs: EquipmentLeaseAbsCellRef[] }>();
      for (const ob of grp) {
        if (ob.balance === undefined) continue;
        const ok = ob.obligorName.trim().toLowerCase();
        if (ok) {
          const cur = byObligor.get(ok) ?? { display: ob.obligorName.trim(), amt: 0, refs: [] };
          cur.amt += ob.balance;
          if (ob.balRef && cur.refs.length < 4) cur.refs.push(ob.balRef);
          byObligor.set(ok, cur);
        }
        if (ob.equipmentType) {
          const ek = ob.equipmentType.trim().toLowerCase();
          if (ek) {
            const cur = byEq.get(ek) ?? { display: ob.equipmentType.trim(), amt: 0, refs: [] };
            cur.amt += ob.balance;
            if (ob.balRef && cur.refs.length < 4) cur.refs.push(ob.balRef);
            byEq.set(ek, cur);
          }
        }
      }
      for (const e of byObligor.values()) {
        const sh = (e.amt / denom) * 100;
        if (sh > worstObShare) {
          worstObShare = sh;
          worstObName = e.display;
          worstObRefs = e.refs;
        }
      }
      if (grp.length >= 2) {
        for (const e of byEq.values()) {
          const sh = (e.amt / denom) * 100;
          if (sh > worstEqShare) {
            worstEqShare = sh;
            worstEqName = e.display;
            worstEqRefs = e.refs;
          }
        }
      }
    }

    if (worstObName && worstObShare >= 0) {
      maxObligorSharePct = worstObShare;
      const obSt = maxObligorSharePct > 8.0 ? "FAIL" : maxObligorSharePct > maxObligorPct ? "WARN" : "PASS";
      checks.push({
        id: "ELABS-10B",
        kind: "ELABS_SCHEDULE_CONCENTRATION",
        category: "Capital Structure & Obligor Concentration",
        title: `Single-Obligor Concentration Cap (<= ${maxObligorPct.toFixed(1)}% / Hard Cap 8.0%)`,
        status: obSt,
        expectedValue: maxObligorPct,
        actualValue: maxObligorSharePct,
        unit: "PCT",
        detail:
          obSt === "PASS"
            ? `Largest single obligor (${worstObName}: ${fmtPct(maxObligorSharePct)}) is within granular ABS cap (${fmtPct(maxObligorPct)}).`
            : obSt === "FAIL"
              ? `SINGLE-OBLIGOR CONCENTRATION BREACH: ${worstObName} accounts for ${fmtPct(maxObligorSharePct)} (> 8.0%) of Pool ASV.`
              : `Elevated Obligor Concentration: ${worstObName} is ${fmtPct(maxObligorSharePct)} of Pool ASV (cap ${fmtPct(maxObligorPct)}).`,
        refs: worstObRefs,
      });
    }

    if (worstEqName && worstEqShare >= 0) {
      maxEquipmentTypeSharePct = worstEqShare;
      const eqSt = maxEquipmentTypeSharePct > 65.0 ? "FAIL" : maxEquipmentTypeSharePct > 45.0 ? "WARN" : "PASS";
      checks.push({
        id: "ELABS-10C",
        kind: "ELABS_SCHEDULE_CONCENTRATION",
        category: "Capital Structure & Obligor Concentration",
        title: "Single Equipment-Category Concentration Cap (<= 45.0% / Hard Cap 65.0%)",
        status: eqSt,
        expectedValue: 45.0,
        actualValue: maxEquipmentTypeSharePct,
        unit: "PCT",
        detail:
          eqSt === "PASS"
            ? `Largest equipment segment (${worstEqName}: ${fmtPct(maxEquipmentTypeSharePct)}) is well-diversified (<= 45.0%).`
            : eqSt === "FAIL"
              ? `EQUIPMENT SEGMENT CONCENTRATION BREACH: ${worstEqName} exceeds 65.0% (${fmtPct(maxEquipmentTypeSharePct)}).`
              : `Elevated Equipment-Segment Concentration: ${worstEqName} represents ${fmtPct(maxEquipmentTypeSharePct)} of Pool ASV.`,
        refs: worstEqRefs,
      });
    }

    // RT170-01: Cross-check reported Obligor "% of ASV" against Obligor Balance / Total ASV when populated!
    if (asv !== undefined && asv > 0) {
      const withShare = obligors.filter((ob) => ob.balance !== undefined && ob.sharePct !== undefined);
      if (withShare.length > 0) {
        const shareBreaks = withShare.filter((ob) => Math.abs(ob.sharePct! - (ob.balance! / asv) * 100) > Math.max(pctTol, 0.25));
        checks.push({
          id: "ELABS-10D",
          kind: "ELABS_SCHEDULE_CONCENTRATION",
          category: "Capital Structure & Obligor Concentration",
          title: "Reported Obligor % of ASV Ties to Obligor Balance / Total ASV",
          status: shareBreaks.length === 0 ? "PASS" : "FAIL",
          expectedValue: 0,
          actualValue: shareBreaks.length,
          unit: "COUNT",
          detail:
            shareBreaks.length === 0
              ? `All ${withShare.length} reported obligor pool shares tie to Obligor ASV / Total Pool ASV.`
              : `OBLIGOR SHARE MISMATCH: ${shareBreaks.map((b) => `${b.obligorName} (reported ${fmtPct(b.sharePct)} vs ${fmtPct((b.balance! / asv) * 100)})`).join("; ")}.`,
          refs: [
            f.aggregateSecuritizationValue!.ref,
            ...(shareBreaks.length > 0 ? shareBreaks : withShare).slice(0, 5).map((b) => b.balRef ?? b.ref).filter(Boolean) as EquipmentLeaseAbsCellRef[],
          ],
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
        aggregateSecuritizationValue: asv,
        totalNotesBalance: notesBal,
        trancheCount: tranches.length,
        obligorCount: obligors.length,
        elabsScore: 0,
        elabsGrade: "N/A",
      },
      tranches,
      obligors,
      checks: [],
      warnings: [...warnings, "Insufficient paired Equipment-Lease ABS metrics to execute deterministic proofs."],
    };
  }

  let score = Math.round(((passCount + 0.5 * warningCount) / totalChecks) * 100);
  // RT170-11: Any FAIL caps integrity score <= 40 (no dead redundant cap).
  if (failCount > 0) score = Math.min(score, 40);
  score = Math.max(0, Math.min(100, score));

  const grade: EquipmentLeaseAbsMetrics["elabsGrade"] =
    score >= 95 ? "A+" : score >= 90 ? "A" : score >= 80 ? "B" : score >= 70 ? "C" : score >= 60 ? "D" : "F";
  const overallStatus: EquipmentLeaseAbsReport["overallStatus"] =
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
      aggregateSecuritizationValue: asv,
      discountedLeaseReceivables: leaseRec,
      discountedResidualValue: discRes,
      residualSharePct: compResShare ?? repResShare,
      totalNotesBalance: notesBal,
      overcollateralizationAmt: effOcAmt,
      ocRatioPct: compOcPct ?? repOcPct,
      subordinationPct: subPct,
      reserveAccountBalance: resBal,
      reserveAccountPct: compResPct ?? repResPct,
      totalCreditEnhancementPct: repTotalCe,
      waLeaseYieldPct: leaseYield,
      waNoteCouponPct: noteCoupon,
      servicingFeePct: svcFee,
      netExcessSpreadPct: compExcess ?? repExcess,
      bookedResidualValue: bookedRes,
      actualResidualProceeds: actualRes,
      residualRealizationPct: compResReal ?? repResReal,
      cumulativeNetLossPct: cnlPct,
      delinquency60Pct: dq60Pct,
      fleetUtilizationPct: utilPct,
      trancheCount: tranches.length,
      obligorCount: obligors.length,
      trancheSumBalance,
      obligorSumBalance,
      maxObligorSharePct,
      maxEquipmentTypeSharePct,
      elabsScore: score,
      elabsGrade: grade,
    },
    tranches,
    obligors,
    checks,
    warnings,
  };
}

export function renderEquipmentLeaseAbsMarkdown(
  report: EquipmentLeaseAbsReport,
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
    `# Crossfoot Institutional Equipment-Lease & Fleet-Finance ABS Audit (v${report.version})`,
    "",
    `- **Securitization Trust / Issuer:** ${esc(engagement?.clientName || report.sourceName)}`,
    `- **Period / Series:** ${esc(engagement?.engagementPeriod || report.periodLabel)} | **Currency:** ${esc(ccy)}`,
    `- **Integrity Score:** **${m.elabsScore}/100 (${m.elabsGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive Pool, Residual Risk & Credit Enhancement Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Aggregate Securitization Value (ASV) | ${fmtMoney(m.aggregateSecuritizationValue, ccy)} | Total ABS Notes Balance | ${fmtMoney(m.totalNotesBalance, ccy)} |`,
    `| Discounted Lease Receivables | ${fmtMoney(m.discountedLeaseReceivables, ccy)} | Discounted Residual Value | ${fmtMoney(m.discountedResidualValue, ccy)} (${fmtPct(m.residualSharePct)}) |`,
    `| Overcollateralization (OC) | ${fmtMoney(m.overcollateralizationAmt, ccy)} (${fmtPct(m.ocRatioPct)}) | Subordination / Cash Reserve | ${fmtPct(m.subordinationPct)} / ${fmtPct(m.reserveAccountPct)} |`,
    `| Total Hard Credit Enhancement | ${fmtPct(m.totalCreditEnhancementPct)} | Net Excess Spread | ${fmtPct(m.netExcessSpreadPct)} |`,
    `| Residual Realization Ratio | ${fmtPct(m.residualRealizationPct)} | CNL / 60+ Day DQ | ${fmtPct(m.cumulativeNetLossPct)} / ${fmtPct(m.delinquency60Pct)} |`,
    `| Fleet Utilization | ${fmtPct(m.fleetUtilizationPct)} | Max Obligor / Segment | ${fmtPct(m.maxObligorSharePct)} / ${fmtPct(m.maxEquipmentTypeSharePct)} |`,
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

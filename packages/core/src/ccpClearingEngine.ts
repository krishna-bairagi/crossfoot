/**
 * Crossfoot v19.0.0 — HISTORIC 65th Enterprise Super-Engine (2,000 Canonical Functions!!):
 * Institutional Central-Counterparty (CCP) Clearinghouse Initial-Margin, Default-Fund & PFMI Cover-2 Stress Engine
 *
 * Audits institutional derivatives & securities clearinghouses (LCH, CME Clearing, ICE Clear, Eurex, OCC, DTCC/NSCC) across:
 *   - Prefunded Default Waterfall Bridge: Initial Margin (IM) + Skin-in-the-Game (SITG) + Mutualized Default Fund (DF) = Total Prefunded Resources (CCP-01A)
 *   - PFMI Principle 4 Cover-2 Stress Adequacy: Total Default Resources vs Cover-2 Stress Loss (>= 115% target / < 100% HARD PFMI BREACH · CCP-02A / CCP-02)
 *   - EMIR / CFTC Skin-in-the-Game (SITG) Floor: SITG / Minimum Regulatory Capital (>= 25.0% EMIR floor / < 25.0% FAIL · CCP-03A / CCP-03)
 *   - Initial Margin Confidence & Backtest Coverage (>= 99.0% PFMI OTC/Listed floor / < 99.0% FAIL · CCP-04)
 *   - Anti-Procyclicality (APC) Margin Buffer (>= 25.0% EMIR RTS Art. 28 / < 15.0% FAIL · CCP-04B)
 *   - PFMI Principle 7 Qualifying Liquid Resources (QLR) Cover-2 Adequacy: QLR / Cover-2 Peak Liquidity Need (>= 110% target / < 100% HARD PFMI BREACH · CCP-05A / CCP-05)
 *   - Clearing-Member Concentration Schedule: Clearing Member IM & Default-Fund Tie-Outs (CCP-06A / CCP-06C) & Single-Member Concentration Cap (<= 20.0% / > 30.0% FAIL · CCP-06B)
 *   - Formula Integrity & Non-Negative Domain Guards (CCP-ERR, CCP-NEG)
 */

import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface CcpClearingAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Minimum PFMI Cover-2 Stress Coverage (%). Default 115.0% (Hard PFMI Principle 4 Breach < 100.0%). */
  minCover2Pct?: number;
  /** Minimum EMIR Skin-in-the-Game (SITG) % of Min Capital Requirement. Default 25.0% (Hard EMIR Breach < 25.0%). */
  minSitgPct?: number;
  /** Minimum Initial Margin Confidence / Backtest Coverage (%). Default 99.5% (Hard PFMI Breach < 99.0%). */
  minImConfPct?: number;
  /** Maximum Single Clearing-Member Default Fund Share (%). Default 20.0% (Hard Concentration Breach > 30.0%). */
  maxMemberSharePct?: number;
  currency?: string;
}

export type CcpClearingCheckKind =
  | "CCP_WATERFALL_COVER2"
  | "CCP_SITG_MARGIN"
  | "CCP_LIQUIDITY_QLR"
  | "CCP_MEMBER_SCHEDULE"
  | "CCP_FORMULA_INTEGRITY";

export interface CcpClearingCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface CcpClearingCheck {
  id: string;
  kind: CcpClearingCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "COUNT";
  detail: string;
  refs: CcpClearingCellRef[];
}

export interface CcpClearingMemberRow {
  memberName: string;
  creditRating?: string;
  initialMargin?: number;
  defaultFundContrib?: number;
  stressExposure?: number;
  tableIdx?: number;
  ref?: CcpClearingCellRef;
  dfRef?: CcpClearingCellRef;
  imRef?: CcpClearingCellRef;
  stRef?: CcpClearingCellRef;
}

export interface CcpClearingMetrics {
  initialMarginTotal?: number;
  skinInTheGame?: number;
  mutualizedDefaultFund?: number;
  totalPrefundedResources?: number;
  cover2StressLoss?: number;
  cover2CoveragePct?: number;
  minRegulatoryCapital?: number;
  sitgToCapitalPct?: number;
  imBacktestCoveragePct?: number;
  apcMarginBufferPct?: number;
  qualifyingLiquidResources?: number;
  cover2LiquidityNeed?: number;
  qlrCover2Pct?: number;
  memberCount: number;
  scheduleSumDf?: number;
  scheduleSumIm?: number;
  maxMemberSharePct?: number;
  ccpScore: number;
  ccpGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface CcpClearingReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CcpClearingMetrics;
  members: CcpClearingMemberRow[];
  checks: CcpClearingCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: CcpClearingCellRef;
  rawText?: string;
}

const CCP_PRIMARY_ANCHOR_RE =
  /\bcentral[\s-]+counterparty\b|\bclearinghouse\b|\bcover[\s-]*2\b|\bskin[\s-]+in[\s-]+the[\s-]+game\b|\bsitg\b|\bmutualized\s+default\s+fund\b|\bdefault\s+fund\b|\bqualifying\s+liquid\s+resources\b|\banti[\s-]+procyclicality\b|\bclearing\s+member\b|\bpfmi\b/i;

const CCP_ANCHOR_PATTERNS: RegExp[] = [
  /\bcentral[\s-]+counterparty\b|\bclearinghouse\b|\bccp\s+(?:default|clearing|waterfall|risk|margin)\b/i,
  /\bcover[\s-]*2\b|\bpfmi\b|\bemir\b/i,
  /\bskin[\s-]+in[\s-]+the[\s-]+game\b|\bsitg\b/i,
  /\bmutualized\s+default\s+fund\b|\bdefault\s+fund\b|\bguaranty\s+fund\b/i,
  /\binitial\s+margin\b|\bim\s+backtest\b|\banti[\s-]+procyclicality\b|\bapc\s+buffer\b/i,
  /\bqualifying\s+liquid\s+resources\b|\bqlr\b|\bpeak\s+liquidity\s+need\b/i,
  /\bprefunded\s+(?:default\s+)?resources\b|\bdefault\s+waterfall\b/i,
  /\bclearing\s+member\b|\bgeneral\s+clearing\s+member\b/i,
];

const NON_CCP_EXCLUSION_PATTERNS: RegExp[] = [
  /\bcontinuation[\s-]+(?:vehicle|fund)\b|\bcrystallized\s+carry\b|\bgp\s+rollover\b/i,
  /\bplayer\s+payroll\b|\bstadium[\s-]+(?:financing|bond|dscr|ltv)\b/i,
  /\bpower\s+usage\s+effectiveness\b|\bnuclear[\s-]+colocation\b|\bppa\s+strike\b/i,
  /\beuler\s+hermes\b|\bus\s+exim\b|\boecd\s+cirr\b|\blife[\s-]+settlement\b/i,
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

interface ParsedNumMeta {
  value: number;
  inlineSuffixScaled: boolean;
  isBps: boolean;
}

function getNumericCellMeta(cell: XlsxCellModel | undefined): ParsedNumMeta | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, inlineSuffixScaled: false, isBps: false };
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || /^#/.test(s)) return null;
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
      if (c === 1 && matchCcpField(txt) && r === 1) {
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
  if (usesDecimalRatio && Math.abs(rawVal) <= 5.0) return rawVal * 100;
  return rawVal;
}

type FieldKey =
  | "initialMarginTotal"
  | "skinInTheGame"
  | "mutualizedDefaultFund"
  | "totalPrefundedResources"
  | "cover2StressLoss"
  | "cover2CoveragePct"
  | "minRegulatoryCapital"
  | "sitgToCapitalPct"
  | "imBacktestCoveragePct"
  | "apcMarginBufferPct"
  | "qualifyingLiquidResources"
  | "cover2LiquidityNeed"
  | "qlrCover2Pct";

const MONEY_KEYS = new Set<FieldKey>([
  "initialMarginTotal",
  "skinInTheGame",
  "mutualizedDefaultFund",
  "totalPrefundedResources",
  "cover2StressLoss",
  "minRegulatoryCapital",
  "qualifyingLiquidResources",
  "cover2LiquidityNeed",
]);

const PCT_KEYS = new Set<FieldKey>([
  "cover2CoveragePct",
  "sitgToCapitalPct",
  "imBacktestCoveragePct",
  "apcMarginBufferPct",
  "qlrCover2Pct",
]);

function matchCcpField(label: string): { key: FieldKey } | null {
  const l = label.trim();
  if (!l || l.length > 130) return null;
  const hasPctOrBps = /%|\b(?:pct|percent|ratio|bps|share|rate|confidence|backtest)\b/i.test(l);
  const hasMonetarySuffix =
    /\b(?:reserve|escrow|adjustment|bonus|penalty|shortfall|surplus|cushion|collateral|amount|balance|dollars?|proceeds|expense|cost|tax(?:es)?|withholding|fees?|repayment|clawback|distribution)\b|\(\s*(?:(?:us|c|a|s|hk|nz)?[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)\s*(?:m|mm|mn|bn|b|k)?\s*\)/i.test(l);
  // RT177-03: Guard against exception counts, excess/deficit, unfunded assessments, floors/caps/thresholds, calls & releases!
  const hasNonMoneyLineGuard =
    /\b(?:reserve|escrow|cushion|shortfall|adjustment|bonus|penalty|amortization|paydown|repayment|issuance|swap|covenant|payable|receivable|allowance|tax(?:es)?|withholding|fees?|clawback|distribution|term|tenor|years?|yrs?|months?|mos?|ratio|coverage|confidence|backtest|buffer|spread|yield|maturity|exceptions?|breach(?:es)?|exceedances?|count|excess|deficit|haircut|calls?|change|release|unfunded|assessments?|floor|threshold|cap|limit|additional)\b/i.test(l);

  // Dimensionless percentages FIRST (ZERO trailing \b after ) or %!)
  if (/\b(?:qlr\s+cover[\s-]*2|qualifying\s+liquid\s+resources?\s+cover(?:age)?|liquidity\s+cover[\s-]*2)\s*(?:ratio|coverage)?(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix && (hasPctOrBps || /\b(?:ratio|coverage)\b/i.test(l))) {
    return { key: "qlrCover2Pct" };
  }
  if (/\b(?:cover[\s-]*2\s+(?:stress\s+)?(?:coverage|ratio|adequacy)|pfmi\s+cover[\s-]*2\s+(?:coverage|ratio))(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "cover2CoveragePct" };
  }
  if (/\b(?:(?:sitg|skin[\s-]+in[\s-]+the[\s-]+game)(?:\s*\(\s*sitg\s*\))?\s*(?:(?:to|\/)\s*(?:min(?:imum)?\s+)?(?:reg(?:ulatory)?\s+)?capital|ratio|\(\s*%\s*\)|%|(?:pct|percent|bps)\b))/i.test(l) && !hasMonetarySuffix) {
    return { key: "sitgToCapitalPct" };
  }
  // RT177-03: Never hijack "IM Backtest Exceptions" / breach counts as IM Backtest Coverage (%)!
  if (
    /\b(?:(?:initial\s+margin|im)\s+(?:confidence(?:\s+level)?|backtest(?:ing)?(?:\s+coverage)?|coverage\s+rate)|margin\s+backtest\s+coverage)(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) &&
    !hasMonetarySuffix &&
    !/\b(?:exceptions?|breach(?:es)?|exceedances?|count|number|days?|failures?)\b/i.test(l)
  ) {
    return { key: "imBacktestCoveragePct" };
  }
  if (/\b(?:(?:anti[\s-]+procyclicality|apc)\s+(?:margin\s+)?buffer|procyclicality\s+buffer)(?:\s*(?:\(\s*%\s*\)|%|(?:pct|percent|bps)\b))?/i.test(l) && !hasMonetarySuffix) {
    return { key: "apcMarginBufferPct" };
  }

  // Monetary waterfall & liquidity fields
  if (/\b(?:total\s+initial\s+margin|initial\s+margin(?:\s+(?:held|pool|total|required|posted))?|prefunded\s+initial\s+margin)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard && !/\b(?:min(?:imum)?|add[\s-]*on|target)\b/i.test(l)) {
    return { key: "initialMarginTotal" };
  }
  if (/\b(?:skin[\s-]+in[\s-]+the[\s-]+game|ccp\s+sitg|\bsitg\b(?:\s+(?:contribution|layer|capital))?|dedicated\s+own\s+resources)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard && !/\b(?:min(?:imum)?|required|target|second[\s-]+skin|ssitg)\b/i.test(l)) {
    return { key: "skinInTheGame" };
  }
  if (/\b(?:mutualized\s+default\s+fund|default\s+fund(?:\s+(?:size|balance|pool|total|contributions?))?|guaranty\s+fund(?:\s+(?:size|balance|pool|total))?)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard && !/\b(?:min(?:imum)?|target)\b/i.test(l)) {
    return { key: "mutualizedDefaultFund" };
  }
  if (/\b(?:total\s+prefunded\s+(?:default\s+)?resources|prefunded\s+waterfall\s+resources|total\s+default\s+waterfall)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "totalPrefundedResources" };
  }
  if (/\b(?:cover[\s-]*2\s+(?:peak\s+)?liquidity\s+(?:need|requirement|outflow)|peak\s+cover[\s-]*2\s+liquidity\s+need)\b/i.test(l) && !hasPctOrBps && !/\b(?:reserve|escrow|adjustment|bonus|penalty|tax|fees?|ratio|coverage|confidence|backtest|shortfall|excess|deficit|surplus|unfunded|floor|threshold|cap|limit|additional)\b/i.test(l)) {
    return { key: "cover2LiquidityNeed" };
  }
  if (/\b(?:cover[\s-]*2\s+(?:stress\s+)?(?:loss|exposure|default\s+loss)|pfmi\s+cover[\s-]*2\s+(?:loss|stress)|largest\s+two\s+members?\s+stress\s+loss)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "cover2StressLoss" };
  }
  if (/\b(?:min(?:imum)?\s+reg(?:ulatory)?\s+capital(?:\s+requirement)?|emir\s+capital\s+requirement|ccp\s+min(?:imum)?\s+capital)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard) {
    return { key: "minRegulatoryCapital" };
  }
  if (/\b(?:qualifying\s+liquid\s+resources|total\s+qlr|\bqlr\b(?:\s+(?:pool|balance|total))?|pfmi\s+liquid\s+resources)\b/i.test(l) && !hasPctOrBps && !hasNonMoneyLineGuard && !/\b(?:min(?:imum)?|target)\b/i.test(l)) {
    return { key: "qualifyingLiquidResources" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|member|clearing|ccp|aggregate|combined|sub[\s-]*)?\s*total\b.*|consolidated\s+total\b.*|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  members: CcpClearingMemberRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: CcpClearingAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const members: CcpClearingMemberRow[] = [];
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

  const anchorHits = CCP_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = CCP_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitTitle = /\bcentral[\s-]+counterparty\b|\bclearinghouse\b|\bpfmi\s+cover[\s-]*2\b|\bccp\s+(?:clearing|default\s+waterfall)\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_CCP_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;

  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\dE?)\b/i);
  if (pm) periodLabel = pm[1]!;

  let staleCount = 0;
  let memTblIdx = 0;
  const seenMemSigs = new Set<string>();
  const nonMemberRe = /(?:^|[\s_\-/])(?:terms|advisor|fees?|expenses?|commissions?|sensitivity|scenario|opex|capex|payroll|utilities|sources|uses)(?:$|[\s_\-/])/i;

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

    // Scan cols 1..3 for decimal ratio convention
    let decPctEvidence = 0;
    let wholePctEvidence = 0;
    for (let r = 1; r <= maxR; r++) {
      let labelCol = -1;
      let m: { key: FieldKey } | null = null;
      for (let lc = 1; lc <= Math.min(3, maxC); lc++) {
        const lbl = parseCellRawString(sheet.cells.get(`${colToLetter(lc)}${r}`));
        if (!lbl) continue;
        const cand = matchCcpField(lbl);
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
          if (Math.abs(meta.value) > 0 && Math.abs(meta.value) <= 3.0) decPctEvidence++;
          else if (Math.abs(meta.value) > 3.0 && Math.abs(meta.value) <= 500) wholePctEvidence++;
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
        if (s && matchCcpField(s)) {
          label = s;
          labelCol = lc;
          break;
        }
      }
      if (!label) continue;
      const matched = matchCcpField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = maxC; c > labelCol; c--) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        const meta = getNumericCellMeta(cell);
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
          if (explicitPct && !excelPct && !litPct && !meta.isBps && !labelBps && val !== 0 && Math.abs(val) <= 2.5) {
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

    // Pass 2: Clearing Member Default-Fund & Initial-Margin Concentration Schedule
    if (!nonMemberRe.test(sheet.name)) {
      for (let r = 1; r <= maxR; r++) {
        let memCol = -1;
        let ratCol = -1;
        let imCol = -1;
        let imHdr = "";
        let dfCol = -1;
        let dfHdr = "";
        let stCol = -1;
        let stHdr = "";

        for (let c = 1; c <= Math.min(maxC, 12); c++) {
          const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
          if (!h) continue;
          if (memCol < 0 && /^(?:clearing\s+member|member(?:\s+name)?|gcm|counterparty|participant)$/i.test(h)) memCol = c;
          else if (ratCol < 0 && /^(?:credit\s+rating|rating|s&p\s*\/\s*moody'?s)$/i.test(h)) ratCol = c;
          else if (imCol < 0 && /\b(?:initial\s+margin|im\s+posted|im)\b/i.test(h) && !/%|\bpct|confidence|backtest/i.test(h)) {
            imCol = c;
            imHdr = h;
          } else if (dfCol < 0 && /\b(?:default\s+fund|df\s+contrib|guaranty\s+fund)\b/i.test(h) && !/%|\bpct/i.test(h)) {
            dfCol = c;
            dfHdr = h;
          } else if (stCol < 0 && /\b(?:stress\s+loss|stress\s+exposure|cover[\s-]*2\s+loss)\b/i.test(h) && !/%|\bpct/i.test(h)) {
            stCol = c;
            stHdr = h;
          }
        }

        if (memCol > 0 && dfCol > 0) {
          const parsed: CcpClearingMemberRow[] = [];
          for (let rr = r + 1; rr <= maxR; rr++) {
            const nm = parseCellRawString(sheet.cells.get(`${colToLetter(memCol)}${rr}`));
            if (!nm || isSummaryRowLabel(nm)) break;
            const dfAddr = `${colToLetter(dfCol)}${rr}`;
            const dfCell = sheet.cells.get(dfAddr);
            const dfMeta = getNumericCellMeta(dfCell);
            if (!dfMeta) continue;
            const defaultFundContrib = scaleMoneyValue(dfMeta.value, dfHdr, parseCellRawString(dfCell), sheetScale, dfMeta.inlineSuffixScaled);
            let initialMargin: number | undefined;
            let imRef: CcpClearingCellRef | undefined;
            if (imCol > 0) {
              const imAddr = `${colToLetter(imCol)}${rr}`;
              const ic = sheet.cells.get(imAddr);
              const imMeta = getNumericCellMeta(ic);
              if (imMeta) {
                initialMargin = scaleMoneyValue(imMeta.value, imHdr, parseCellRawString(ic), sheetScale, imMeta.inlineSuffixScaled);
                imRef = { sheet: sheet.name, address: imAddr, label: `${nm} Initial Margin`, sourceKind: "xlsx" };
              }
            }
            let stressExposure: number | undefined;
            let stRef: CcpClearingCellRef | undefined;
            if (stCol > 0) {
              const stAddr = `${colToLetter(stCol)}${rr}`;
              const sc = sheet.cells.get(stAddr);
              const sm = getNumericCellMeta(sc);
              if (sm) {
                stressExposure = scaleMoneyValue(sm.value, stHdr, parseCellRawString(sc), sheetScale, sm.inlineSuffixScaled);
                stRef = { sheet: sheet.name, address: stAddr, label: `${nm} Stress Exposure`, sourceKind: "xlsx" };
              }
            }
            const dfRef: CcpClearingCellRef = { sheet: sheet.name, address: dfAddr, label: `${nm} Default Fund`, sourceKind: "xlsx" };
            parsed.push({
              memberName: nm,
              creditRating: ratCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(ratCol)}${rr}`)) || undefined : undefined,
              initialMargin,
              defaultFundContrib,
              stressExposure,
              tableIdx: memTblIdx,
              ref: dfRef,
              dfRef,
              imRef,
              stRef,
            });
          }
          if (parsed.length > 0) {
            const sig = parsed.map((x) => `${x.memberName.toLowerCase()}:${Math.round(x.defaultFundContrib ?? 0)}`).sort().join("|");
            if (!seenMemSigs.has(sig)) {
              seenMemSigs.add(sig);
              members.push(...parsed);
              memTblIdx++;
            }
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }

  return { fields, members, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: CcpClearingAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const members: CcpClearingMemberRow[] = [];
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

  const anchorHits = CCP_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = CCP_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitTitle = /\bcentral[\s-]+counterparty\b|\bclearinghouse\b|\bpfmi\s+cover[\s-]*2\b|\bccp\s+(?:clearing|default\s+waterfall)\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_CCP_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitTitle;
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
    const isNonMember = /(?:^|[\s_\-/])(?:terms|advisor|fees?|expenses?|commissions?|sensitivity|scenario|opex|capex|payroll|utilities|sources|uses)(?:$|[\s_\-/])/i.test(tableCtx);
    const hasMemHeader =
      headers.some((h) => /^(?:clearing\s+member|member(?:\s+name)?|gcm|counterparty|participant)$/i.test(h)) ||
      /\bclearing\s+member/i.test(t.title ?? "");
    const ratCol = headers.findIndex((h) => /^(?:credit\s+rating|rating|s&p\s*\/\s*moody'?s)$/i.test(h));
    const imCol = headers.findIndex((h) => /\b(?:initial\s+margin|im\s+posted|im)\b/i.test(h) && !/%|\bpct|confidence|backtest/i.test(h));
    const dfCol = headers.findIndex((h) => /\b(?:default\s+fund|df\s+contrib|guaranty\s+fund)\b/i.test(h) && !/%|\bpct/i.test(h));
    const stCol = headers.findIndex((h) => /\b(?:stress\s+(?:loss|exposure)|sloim|cover[\s-]*2\s+exposure)\b/i.test(h) && !/%|\bpct/i.test(h));

    if (dfCol >= 0 && hasMemHeader && !isNonMember) {
      const explicitDfSc = detectLabelScale(headers[dfCol]!);
      const explicitImSc = imCol >= 0 ? detectLabelScale(headers[imCol]!) : undefined;
      const explicitStSc = stCol >= 0 ? detectLabelScale(headers[stCol]!) : undefined;
      const parsed: CcpClearingMemberRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;
        const dc = row.cells.find((c) => c.colIndex === dfCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        if (!dc) continue;
        let defaultFundContrib: number;
        if (dc.scaleSource === "banner" && explicitDfSc !== undefined && explicitDfSc !== tblScale) {
          defaultFundContrib = (Number(dc.parsed.displayedValueMicro) / 1_000_000) * explicitDfSc;
        } else {
          defaultFundContrib = Number(dc.parsed.valueMicro) / 1_000_000;
          if (dc.parsed.scaleMultiplier <= 1n && dc.scaleSource !== "row_override") {
            defaultFundContrib = scaleMoneyValue(defaultFundContrib, headers[dfCol]!, dc.rawText, tblScale, false);
          }
        }
        let initialMargin: number | undefined;
        let imRef: CcpClearingCellRef | undefined;
        if (imCol >= 0) {
          const ic = row.cells.find((c) => c.colIndex === imCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
          if (ic) {
            if (ic.scaleSource === "banner" && explicitImSc !== undefined && explicitImSc !== tblScale) {
              initialMargin = (Number(ic.parsed.displayedValueMicro) / 1_000_000) * explicitImSc;
            } else {
              initialMargin = Number(ic.parsed.valueMicro) / 1_000_000;
              if (ic.parsed.scaleMultiplier <= 1n && ic.scaleSource !== "row_override") {
                initialMargin = scaleMoneyValue(initialMargin, headers[imCol]!, ic.rawText, tblScale, false);
              }
            }
            imRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${imCol + 1}`, label: `${lbl} Initial Margin`, sourceKind: "pdf" };
          }
        }
        let stressExposure: number | undefined;
        let stRef: CcpClearingCellRef | undefined;
        if (stCol >= 0) {
          const sc = row.cells.find((c) => c.colIndex === stCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
          if (sc) {
            if (sc.scaleSource === "banner" && explicitStSc !== undefined && explicitStSc !== tblScale) {
              stressExposure = (Number(sc.parsed.displayedValueMicro) / 1_000_000) * explicitStSc;
            } else {
              stressExposure = Number(sc.parsed.valueMicro) / 1_000_000;
              if (sc.parsed.scaleMultiplier <= 1n && sc.scaleSource !== "row_override") {
                stressExposure = scaleMoneyValue(stressExposure, headers[stCol]!, sc.rawText, tblScale, false);
              }
            }
            stRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${stCol + 1}`, label: `${lbl} Stress Exposure`, sourceKind: "pdf" };
          }
        }
        const ratCell = ratCol >= 0 ? row.cells.find((c) => c.colIndex === ratCol) : undefined;
        const dfRef: CcpClearingCellRef = { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${dfCol + 1}`, label: `${lbl} Default Fund`, sourceKind: "pdf" };
        parsed.push({
          memberName: lbl,
          creditRating: ratCell?.rawText.trim() || undefined,
          initialMargin,
          defaultFundContrib,
          stressExposure,
          tableIdx: pdfTblIdx,
          ref: dfRef,
          dfRef,
          imRef,
          stRef,
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.memberName.toLowerCase()}:${Math.round(x.defaultFundContrib ?? 0)}`).sort().join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          members.push(...parsed);
          pdfTblIdx++;
        }
      }
    }

    // RT177-08: Scan PDF table for decimal-ratio pct convention (parity with extractFromWorkbook!)
    let pdfDecEvidence = 0;
    let pdfWholeEvidence = 0;
    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const lbl = row.label.trim();
      const matched = matchCcpField(lbl);
      if (!matched || !PCT_KEYS.has(matched.key)) continue;
      const cell = [...row.cells].reverse().find((c) => c.parsed != null);
      if (!cell || !cell.parsed) continue;
      const colHdr = cell.colHeader ?? headers[cell.colIndex] ?? "";
      const isBpsLbl = cell.parsed.isBps || /\bbps\b/i.test(lbl) || /\bbps\b/i.test(colHdr);
      if (cell.parsed.isPercent || isBpsLbl) continue;
      const disp = Number(cell.parsed.displayedValueMicro) / 1_000_000;
      const a = Math.abs(disp);
      if (a > 0 && a <= 3.0) pdfDecEvidence++;
      else if (a >= 10) pdfWholeEvidence++;
    }
    const tblUsesDec = pdfDecEvidence > 0 && pdfWholeEvidence === 0;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const lbl = row.label.trim();
      const matched = matchCcpField(lbl);
      if (!matched || fields[matched.key]) continue;
      const cell = MONEY_KEYS.has(matched.key)
        ? [...row.cells].reverse().find((c) => c.parsed != null && !c.parsed.isPercent && !c.parsed.isBps)
        : [...row.cells].reverse().find((c) => c.parsed != null);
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
      } else {
        const disp = Number(cell.parsed.displayedValueMicro) / 1_000_000;
        const colHdr = cell.colHeader ?? headers[cell.colIndex] ?? "";
        const isBpsField = cell.parsed.isBps || /\bbps\b/i.test(lbl) || /\bbps\b/i.test(colHdr);
        val = normalizePctValue(disp, false, cell.parsed.isPercent, isBpsField, tblUsesDec);
      }
      if (!Number.isFinite(val)) continue;
      fields[matched.key] = {
        value: val,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cell.colIndex + 1}`, label: lbl, sourceKind: "pdf" },
        rawText: cell.rawText,
      };
    }
  }

  return { fields, members, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

function finiteOpt(v: number | undefined, fallback: number): number {
  return v !== undefined && Number.isFinite(v) ? v : fallback;
}

export function runCcpClearingAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: CcpClearingAuditOptions = {},
): CcpClearingReport {
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 50_000));
  const pctTol = Math.max(0.05, finiteOpt(opts.pctTolerance, 0.25));
  const minCover2Pct = Math.max(100, Math.min(200, finiteOpt(opts.minCover2Pct, 115.0)));
  const minSitgPct = Math.max(10, Math.min(100, finiteOpt(opts.minSitgPct, 25.0)));
  const minImConfPct = Math.max(95, Math.min(99.99, finiteOpt(opts.minImConfPct, 99.5)));
  const maxMemberSharePct = Math.max(5, Math.min(50, finiteOpt(opts.maxMemberSharePct, 20.0)));

  const isXlsx = "sheets" in source;
  const bundle = isXlsx ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, members, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = bundle;

  const extractedCount = Object.keys(f).length;
  if (!hasDomainAnchor || hasExclusionSignal || (extractedCount < 3 && members.length === 0)) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      periodLabel,
      currency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { memberCount: 0, ccpScore: 0, ccpGrade: "N/A" },
      members: [],
      checks: [],
      warnings: [
        hasExclusionSignal
          ? "Workbook appears to belong to a non-CCP Clearinghouse domain."
          : "No Institutional Central-Counterparty (CCP) Clearinghouse Initial-Margin, Default-Fund or Cover-2 Stress schedule detected.",
      ],
    };
  }

  const checks: CcpClearingCheck[] = [];

  if (formulaErrors.length > 0) {
    checks.push({
      id: "CCP-ERR",
      kind: "CCP_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Formula Errors on CCP Clearinghouse & PFMI Cover-2 Sheets",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `${formulaErrors.length} Excel formula error(s) detected: ${formulaErrors.slice(0, 5).map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`,
      refs: formulaErrors.slice(0, 5).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code, sourceKind: "xlsx" })),
    });
  }

  const imTot = f.initialMarginTotal?.value;
  const sitg = f.skinInTheGame?.value;
  const df = f.mutualizedDefaultFund?.value;
  const totRes = f.totalPrefundedResources?.value;
  const c2Loss = f.cover2StressLoss?.value;
  const repC2Pct = f.cover2CoveragePct?.value;
  const minCap = f.minRegulatoryCapital?.value;
  const repSitgPct = f.sitgToCapitalPct?.value;
  const imConf = f.imBacktestCoveragePct?.value;
  const apcBuf = f.apcMarginBufferPct?.value;
  const qlr = f.qualifyingLiquidResources?.value;
  const c2Liq = f.cover2LiquidityNeed?.value;
  const repQlrPct = f.qlrCover2Pct?.value;

  // CCP-NEG: Non-negative & regulatory domain bounds
  const negItems: Array<{ name: string; val: number; ref: CcpClearingCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Initial Margin Held", f.initialMarginTotal, false],
    ["Skin-in-the-Game (SITG)", f.skinInTheGame, false],
    ["Mutualized Default Fund", f.mutualizedDefaultFund, false],
    ["Total Prefunded Resources", f.totalPrefundedResources, true],
    ["Cover-2 Stress Loss", f.cover2StressLoss, true],
    ["Cover-2 Coverage (%)", f.cover2CoveragePct, false],
    ["Minimum Regulatory Capital", f.minRegulatoryCapital, true],
    ["SITG / Capital (%)", f.sitgToCapitalPct, false],
    ["IM Backtest Coverage (%)", f.imBacktestCoveragePct, false],
    ["APC Margin Buffer (%)", f.apcMarginBufferPct, false],
    ["Qualifying Liquid Resources", f.qualifyingLiquidResources, false],
    ["Cover-2 Liquidity Need", f.cover2LiquidityNeed, true],
    ["QLR Cover-2 Coverage (%)", f.qlrCover2Pct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (!Number.isFinite(fld.value) || (strictPos ? fld.value <= 0 : fld.value < 0))) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  if (f.imBacktestCoveragePct && f.imBacktestCoveragePct.value > 100.01 && !negItems.some((x) => x.ref === f.imBacktestCoveragePct!.ref)) {
    negItems.push({ name: "IM Backtest Coverage (%) > 100%", val: f.imBacktestCoveragePct.value, ref: f.imBacktestCoveragePct.ref });
  }
  for (const m of members) {
    if (m.defaultFundContrib !== undefined && m.defaultFundContrib < 0 && m.dfRef) negItems.push({ name: `${m.memberName} Default Fund`, val: m.defaultFundContrib, ref: m.dfRef });
    if (m.initialMargin !== undefined && m.initialMargin < 0 && (m.imRef || m.dfRef)) negItems.push({ name: `${m.memberName} Initial Margin`, val: m.initialMargin, ref: (m.imRef ?? m.dfRef)! });
    if (m.stressExposure !== undefined && m.stressExposure < 0 && (m.stRef || m.dfRef)) negItems.push({ name: `${m.memberName} Stress Exposure`, val: m.stressExposure, ref: (m.stRef ?? m.dfRef)! });
  }
  if (negItems.length > 0) {
    checks.push({
      id: "CCP-NEG",
      kind: "CCP_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative & PFMI Regulatory Bounds (IM, SITG, Default Fund, QLR & Coverage)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // CCP-01A: Total Prefunded Resources = Initial Margin + SITG + Mutualized Default Fund
  const wfParts = [
    { v: imTot, r: f.initialMarginTotal?.ref },
    { v: sitg, r: f.skinInTheGame?.ref },
    { v: df, r: f.mutualizedDefaultFund?.ref },
  ].filter((x) => x.v !== undefined);
  if (totRes !== undefined && wfParts.length >= 2) {
    const sumWf = wfParts.reduce((a, b) => a + b.v!, 0);
    const diff = Math.abs(totRes - sumWf);
    const tol = Math.max(matDollars, Math.abs(sumWf) * 0.005);
    checks.push({
      id: "CCP-01A",
      kind: "CCP_WATERFALL_COVER2",
      category: "Default Waterfall & PFMI Cover-2 Stress",
      title: "Total Prefunded Resources = Initial Margin + Skin-in-the-Game + Mutualized Default Fund",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: sumWf,
      actualValue: totRes,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total Prefunded Resources (${fmtMoney(totRes, currency)}) ties to IM + SITG + Default Fund (${fmtMoney(sumWf, currency)}).`
          : `WATERFALL BRIDGE BREAK: Reported Prefunded Resources (${fmtMoney(totRes, currency)}) vs IM + SITG + DF (${fmtMoney(sumWf, currency)}).`,
      refs: [f.totalPrefundedResources!.ref, ...wfParts.map((x) => x.r!).filter(Boolean)],
    });
  }

  // CCP-02A / CCP-02: PFMI Principle 4 Cover-2 Stress Adequacy (RT177-01: NEVER mix non-mutualized survivor Initial Margin into mutualized loss-absorbing resources!)
  let mutResources: number | undefined;
  let mutResLabel = "(SITG + Default Fund)";
  let mutResRefs: CcpClearingCellRef[] = [];
  if (sitg !== undefined && df !== undefined) {
    mutResources = sitg + df;
    mutResLabel = "(SITG + Default Fund)";
    mutResRefs = [f.skinInTheGame!.ref, f.mutualizedDefaultFund!.ref];
  } else if (df !== undefined) {
    mutResources = df;
    mutResLabel = "Default Fund";
    mutResRefs = [f.mutualizedDefaultFund!.ref];
  } else if (totRes !== undefined && imTot !== undefined) {
    const implied = totRes - imTot;
    if (implied >= 0) {
      mutResources = implied;
      mutResLabel = "(Prefunded Resources - IM)";
      mutResRefs = [f.totalPrefundedResources!.ref, f.initialMarginTotal!.ref];
    } else {
      warnings.push("Total Prefunded Resources is smaller than Total Initial Margin; implied mutualized default resources are negative.");
    }
  } else if (totRes !== undefined) {
    warnings.push("Mutualized Default Fund missing; cannot derive PFMI Cover-2 mutualized resources from Total Prefunded Resources without Initial Margin.");
  }

  const badC2Denom = c2Loss !== undefined && (!Number.isFinite(c2Loss) || c2Loss <= 0);
  const rawC2Pct = mutResources !== undefined && c2Loss !== undefined && c2Loss > 0 ? (mutResources / c2Loss) * 100 : undefined;
  const compC2Pct = rawC2Pct !== undefined && Number.isFinite(rawC2Pct) ? rawC2Pct : undefined;
  if (repC2Pct !== undefined && compC2Pct !== undefined) {
    const diff = Math.abs(repC2Pct - compC2Pct);
    checks.push({
      id: "CCP-02A",
      kind: "CCP_WATERFALL_COVER2",
      category: "Default Waterfall & PFMI Cover-2 Stress",
      title: `Cover-2 Stress Coverage (%) = ${mutResLabel} / Cover-2 Stress Loss`,
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compC2Pct,
      actualValue: repC2Pct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Cover-2 Coverage (${fmtPct(repC2Pct)}) ties to ${fmtMoney(mutResources, currency)} / ${fmtMoney(c2Loss, currency)} = ${fmtPct(compC2Pct)}.`
          : `COVER-2 COVERAGE BREAK: Reported (${fmtPct(repC2Pct)}) vs computed ${fmtPct(compC2Pct)}.`,
      refs: [f.cover2CoveragePct!.ref, ...mutResRefs, f.cover2StressLoss!.ref],
    });
  }
  // RT177-02: Never trust a spoofed reported ratio when denominator <= 0!
  const worstC2Pct = badC2Denom
    ? 0
    : repC2Pct !== undefined && compC2Pct !== undefined
      ? Math.min(repC2Pct, compC2Pct)
      : (compC2Pct ?? repC2Pct);
  if (badC2Denom) {
    checks.push({
      id: "CCP-02",
      kind: "CCP_WATERFALL_COVER2",
      category: "Default Waterfall & PFMI Cover-2 Stress",
      title: `PFMI Principle 4 Cover-2 Stress Adequacy (>= ${minCover2Pct.toFixed(1)}% / Hard Breach < 100.0%)`,
      status: "FAIL",
      expectedValue: minCover2Pct,
      actualValue: 0,
      unit: "PCT",
      detail: `PFMI COVER-2 INVALID DENOMINATOR: Cover-2 Stress Loss (${c2Loss}) is <= 0; reported coverage ratio cannot pass.`,
      refs: [f.cover2StressLoss?.ref, f.cover2CoveragePct?.ref, ...mutResRefs].filter(Boolean) as CcpClearingCellRef[],
    });
  } else if (worstC2Pct !== undefined) {
    const st = worstC2Pct < 100.0 ? "FAIL" : worstC2Pct < minCover2Pct ? "WARN" : "PASS";
    checks.push({
      id: "CCP-02",
      kind: "CCP_WATERFALL_COVER2",
      category: "Default Waterfall & PFMI Cover-2 Stress",
      title: `PFMI Principle 4 Cover-2 Stress Adequacy (>= ${minCover2Pct.toFixed(1)}% / Hard Breach < 100.0%)`,
      status: st,
      expectedValue: minCover2Pct,
      actualValue: worstC2Pct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Mutualized resources cover ${fmtPct(worstC2Pct)} of simultaneous default of 2 largest clearing members (>= ${fmtPct(minCover2Pct)}).`
          : st === "FAIL"
            ? `PFMI COVER-2 BREACH: Coverage (${fmtPct(worstC2Pct)}) is below 100.0% — statutory insolvency gap under simultaneous top-2 member default.`
            : `Thin Cover-2 Cushion: Coverage (${fmtPct(worstC2Pct)}) is below ${fmtPct(minCover2Pct)} institutional stress buffer.`,
      refs: [f.cover2CoveragePct?.ref, ...mutResRefs, f.cover2StressLoss?.ref].filter(Boolean) as CcpClearingCellRef[],
    });
  }

  // CCP-03A / CCP-03: EMIR Art. 45 Skin-in-the-Game (SITG) >= 25% of Min Regulatory Capital
  const badSitgDenom = minCap !== undefined && (!Number.isFinite(minCap) || minCap <= 0);
  const rawSitgPct = sitg !== undefined && minCap !== undefined && minCap > 0 ? (sitg / minCap) * 100 : undefined;
  const compSitgPct = rawSitgPct !== undefined && Number.isFinite(rawSitgPct) ? rawSitgPct : undefined;
  if (repSitgPct !== undefined && compSitgPct !== undefined) {
    const diff = Math.abs(repSitgPct - compSitgPct);
    checks.push({
      id: "CCP-03A",
      kind: "CCP_SITG_MARGIN",
      category: "EMIR SITG, Initial Margin & Anti-Procyclicality",
      title: "SITG / Minimum Regulatory Capital (%) Reconciliation",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compSitgPct,
      actualValue: repSitgPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `SITG / Capital (${fmtPct(repSitgPct)}) ties to ${fmtMoney(sitg, currency)} / ${fmtMoney(minCap, currency)} = ${fmtPct(compSitgPct)}.`
          : `SITG RATIO BREAK: Reported (${fmtPct(repSitgPct)}) vs computed ${fmtPct(compSitgPct)}.`,
      refs: [f.sitgToCapitalPct!.ref, f.skinInTheGame!.ref, f.minRegulatoryCapital!.ref],
    });
  }
  const worstSitgPct = badSitgDenom
    ? 0
    : repSitgPct !== undefined && compSitgPct !== undefined
      ? Math.min(repSitgPct, compSitgPct)
      : (compSitgPct ?? repSitgPct);
  if (badSitgDenom) {
    checks.push({
      id: "CCP-03",
      kind: "CCP_SITG_MARGIN",
      category: "EMIR SITG, Initial Margin & Anti-Procyclicality",
      title: `EMIR Art. 45 Skin-in-the-Game (SITG) Floor (>= ${minSitgPct.toFixed(1)}% / Statutory Breach < 25.0%)`,
      status: "FAIL",
      expectedValue: minSitgPct,
      actualValue: 0,
      unit: "PCT",
      detail: `EMIR SITG INVALID DENOMINATOR: Minimum Regulatory Capital (${minCap}) is <= 0; reported SITG ratio cannot pass.`,
      refs: [f.minRegulatoryCapital?.ref, f.sitgToCapitalPct?.ref, f.skinInTheGame?.ref].filter(Boolean) as CcpClearingCellRef[],
    });
  } else if (worstSitgPct !== undefined) {
    const st = worstSitgPct < 25.0 ? "FAIL" : worstSitgPct < minSitgPct ? "WARN" : "PASS";
    checks.push({
      id: "CCP-03",
      kind: "CCP_SITG_MARGIN",
      category: "EMIR SITG, Initial Margin & Anti-Procyclicality",
      title: `EMIR Art. 45 Skin-in-the-Game (SITG) Floor (>= ${minSitgPct.toFixed(1)}% / Statutory Breach < 25.0%)`,
      status: st,
      expectedValue: minSitgPct,
      actualValue: worstSitgPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `CCP Skin-in-the-Game (${fmtPct(worstSitgPct)} of min capital) satisfies EMIR/CFTC alignment floor (>= ${fmtPct(minSitgPct)}).`
          : st === "FAIL"
            ? `EMIR SITG BREACH: Dedicated own resources (${fmtPct(worstSitgPct)}) fell below 25.0% statutory minimum.`
            : `Sub-Target SITG: ${fmtPct(worstSitgPct)} is below ${fmtPct(minSitgPct)} internal risk-committee target.`,
      refs: [f.sitgToCapitalPct?.ref, f.skinInTheGame?.ref, f.minRegulatoryCapital?.ref].filter(Boolean) as CcpClearingCellRef[],
    });
  }

  // CCP-04 / CCP-04B: Initial Margin Backtest Coverage & Anti-Procyclicality (APC) Buffer
  if (imConf !== undefined) {
    const st = imConf < 99.0 || imConf > 100.01 ? "FAIL" : imConf < minImConfPct ? "WARN" : "PASS";
    checks.push({
      id: "CCP-04",
      kind: "CCP_SITG_MARGIN",
      category: "EMIR SITG, Initial Margin & Anti-Procyclicality",
      title: `Initial Margin Confidence / Backtest Coverage (>= ${minImConfPct.toFixed(2)}% / PFMI Breach < 99.00%)`,
      status: st,
      expectedValue: minImConfPct,
      actualValue: imConf,
      unit: "PCT",
      detail:
        imConf > 100.01
          ? `IM BACKTEST INVALID COVERAGE: Reported coverage (${fmtPct(imConf)}) exceeds 100.00% — verify units/label.`
          : st === "PASS"
            ? `IM backtest coverage (${fmtPct(imConf)}) satisfies PFMI Principle 6 / EMIR 99.5% OTC single-tailed confidence.`
            : st === "FAIL"
              ? `IM BACKTEST BREACH: Coverage (${fmtPct(imConf)}) fell below 99.00% PFMI regulatory floor — immediate model recalibration required.`
              : `Sub-99.5% IM Coverage: ${fmtPct(imConf)} is below ${fmtPct(minImConfPct)} OTC derivatives target.`,
      refs: [f.imBacktestCoveragePct!.ref],
    });
  }
  if (apcBuf !== undefined) {
    const st = apcBuf < 15.0 ? "FAIL" : apcBuf < 25.0 ? "WARN" : "PASS";
    checks.push({
      id: "CCP-04B",
      kind: "CCP_SITG_MARGIN",
      category: "EMIR SITG, Initial Margin & Anti-Procyclicality",
      title: "EMIR Anti-Procyclicality (APC) Margin Buffer (>= 25.0% / Hard Breach < 15.0%)",
      status: st,
      expectedValue: 25.0,
      actualValue: apcBuf,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `APC margin buffer (${fmtPct(apcBuf)}) meets EMIR RTS Art. 28 25% procyclicality floor.`
          : st === "FAIL"
            ? `APC BUFFER BREACH: Margin buffer (${fmtPct(apcBuf)}) fell below 15.0% — acute margin-spiral risk in stress.`
            : `Below-25% APC Buffer: ${fmtPct(apcBuf)} is below standard 25.0% EMIR Option A buffer.`,
      refs: [f.apcMarginBufferPct!.ref],
    });
  }

  // CCP-05A / CCP-05: PFMI Principle 7 Qualifying Liquid Resources (QLR) Cover-2
  const badQlrDenom = c2Liq !== undefined && (!Number.isFinite(c2Liq) || c2Liq <= 0);
  const rawQlrPct = qlr !== undefined && c2Liq !== undefined && c2Liq > 0 ? (qlr / c2Liq) * 100 : undefined;
  const compQlrPct = rawQlrPct !== undefined && Number.isFinite(rawQlrPct) ? rawQlrPct : undefined;
  if (repQlrPct !== undefined && compQlrPct !== undefined) {
    const diff = Math.abs(repQlrPct - compQlrPct);
    checks.push({
      id: "CCP-05A",
      kind: "CCP_LIQUIDITY_QLR",
      category: "PFMI Principle 7 Qualifying Liquid Resources (QLR)",
      title: "QLR Cover-2 Coverage (%) = Qualifying Liquid Resources / Cover-2 Liquidity Need",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compQlrPct,
      actualValue: repQlrPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `QLR Cover-2 (${fmtPct(repQlrPct)}) ties to ${fmtMoney(qlr, currency)} / ${fmtMoney(c2Liq, currency)} = ${fmtPct(compQlrPct)}.`
          : `QLR COVERAGE BREAK: Reported (${fmtPct(repQlrPct)}) vs computed ${fmtPct(compQlrPct)}.`,
      refs: [f.qlrCover2Pct!.ref, f.qualifyingLiquidResources!.ref, f.cover2LiquidityNeed!.ref],
    });
  }
  const worstQlrPct = badQlrDenom
    ? 0
    : repQlrPct !== undefined && compQlrPct !== undefined
      ? Math.min(repQlrPct, compQlrPct)
      : (compQlrPct ?? repQlrPct);
  if (badQlrDenom) {
    checks.push({
      id: "CCP-05",
      kind: "CCP_LIQUIDITY_QLR",
      category: "PFMI Principle 7 Qualifying Liquid Resources (QLR)",
      title: "PFMI Principle 7 QLR Cover-2 Liquidity Adequacy (>= 110.0% / Hard Breach < 100.0%)",
      status: "FAIL",
      expectedValue: 110.0,
      actualValue: 0,
      unit: "PCT",
      detail: `PFMI LIQUIDITY INVALID DENOMINATOR: Cover-2 Liquidity Need (${c2Liq}) is <= 0; reported QLR ratio cannot pass.`,
      refs: [f.cover2LiquidityNeed?.ref, f.qlrCover2Pct?.ref, f.qualifyingLiquidResources?.ref].filter(Boolean) as CcpClearingCellRef[],
    });
  } else if (worstQlrPct !== undefined) {
    const st = worstQlrPct < 100.0 ? "FAIL" : worstQlrPct < 110.0 ? "WARN" : "PASS";
    checks.push({
      id: "CCP-05",
      kind: "CCP_LIQUIDITY_QLR",
      category: "PFMI Principle 7 Qualifying Liquid Resources (QLR)",
      title: "PFMI Principle 7 QLR Cover-2 Liquidity Adequacy (>= 110.0% / Hard Breach < 100.0%)",
      status: st,
      expectedValue: 110.0,
      actualValue: worstQlrPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Qualifying Liquid Resources cover ${fmtPct(worstQlrPct)} of Cover-2 peak intraday settlement liquidity need (>= 110.0%).`
          : st === "FAIL"
            ? `PFMI LIQUIDITY BREACH: QLR Cover-2 (${fmtPct(worstQlrPct)}) is below 100.0% — intraday settlement failure risk.`
            : `Tight QLR Buffer: ${fmtPct(worstQlrPct)} is below 110.0% target liquidity cushion.`,
      refs: [f.qlrCover2Pct?.ref, f.qualifyingLiquidResources?.ref, f.cover2LiquidityNeed?.ref].filter(Boolean) as CcpClearingCellRef[],
    });
  }

  // CCP-06A / CCP-06B / CCP-06C: Clearing Member Schedule Tie-Outs & Concentration
  let scheduleSumDf: number | undefined;
  let scheduleSumIm: number | undefined;
  let maxMemberSharePctFound: number | undefined;

  if (members.length > 0) {
    const groups = new Map<number, CcpClearingMemberRow[]>();
    for (const m of members) {
      const k = m.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(m);
      groups.set(k, arr);
    }
    const gList = [...groups.values()];

    let bestGrpForIm: CcpClearingMemberRow[] | undefined;
    if (df !== undefined) {
      let bestSum = 0;
      let bestDiff = Infinity;
      let bestGrp = gList[0]!;
      for (const grp of gList) {
        const s = grp.reduce((a, x) => a + (x.defaultFundContrib ?? 0), 0);
        const d = Math.abs(s - df);
        if (d < bestDiff) {
          bestDiff = d;
          bestSum = s;
          bestGrp = grp;
        }
      }
      bestGrpForIm = bestGrp;
      scheduleSumDf = bestSum;
      const tol = Math.max(matDollars, Math.abs(df) * 0.005);
      checks.push({
        id: "CCP-06A",
        kind: "CCP_MEMBER_SCHEDULE",
        category: "Clearing Member Concentration Schedule",
        title: "Clearing Member Schedule Sum Default Fund = Reported Mutualized Default Fund",
        status: bestDiff <= tol ? "PASS" : "FAIL",
        expectedValue: df,
        actualValue: bestSum,
        unit: "MONEY",
        detail:
          bestDiff <= tol
            ? `${bestGrp.length} clearing members sum to ${fmtMoney(bestSum, currency)}, tying to Mutualized Default Fund (${fmtMoney(df, currency)}).`
            : `DEFAULT FUND SCHEDULE BREAK: Sum of ${bestGrp.length} members (${fmtMoney(bestSum, currency)}) vs Mutualized Default Fund (${fmtMoney(df, currency)}).`,
        refs: [f.mutualizedDefaultFund!.ref, ...bestGrp.slice(0, 4).map((x) => x.dfRef).filter(Boolean) as CcpClearingCellRef[]],
      });
    } else {
      scheduleSumDf = gList[0]!.reduce((a, x) => a + (x.defaultFundContrib ?? 0), 0);
    }

    // RT177-07: Hoist CCP-06C outside `if (df !== undefined)` so IM schedule tie-out ALWAYS runs when IM & member IMs are present!
    if (imTot !== undefined) {
      let targetImRows: CcpClearingMemberRow[] = [];
      let bestImSum = 0;
      if (bestGrpForIm) {
        targetImRows = bestGrpForIm.filter((x) => x.initialMargin !== undefined);
        bestImSum = targetImRows.reduce((a, x) => a + (x.initialMargin ?? 0), 0);
      } else {
        let bestImDiff = Infinity;
        for (const grp of gList) {
          const rows = grp.filter((x) => x.initialMargin !== undefined);
          if (rows.length === 0) continue;
          const s = rows.reduce((a, x) => a + (x.initialMargin ?? 0), 0);
          const d = Math.abs(s - imTot);
          if (d < bestImDiff) {
            bestImDiff = d;
            bestImSum = s;
            targetImRows = rows;
          }
        }
      }
      if (targetImRows.length > 0) {
        scheduleSumIm = bestImSum;
        const imDiff = Math.abs(bestImSum - imTot);
        const imTol = Math.max(matDollars, Math.abs(imTot) * 0.005);
        checks.push({
          id: "CCP-06C",
          kind: "CCP_MEMBER_SCHEDULE",
          category: "Clearing Member Concentration Schedule",
          title: "Clearing Member Schedule Sum Initial Margin = Reported Initial Margin Held",
          status: imDiff <= imTol ? "PASS" : "FAIL",
          expectedValue: imTot,
          actualValue: bestImSum,
          unit: "MONEY",
          detail:
            imDiff <= imTol
              ? `${targetImRows.length} clearing members sum to ${fmtMoney(bestImSum, currency)} Initial Margin, tying to Total IM (${fmtMoney(imTot, currency)}).`
              : `INITIAL MARGIN SCHEDULE BREAK: Sum of ${targetImRows.length} members (${fmtMoney(bestImSum, currency)}) vs Total IM (${fmtMoney(imTot, currency)}).`,
          refs: [f.initialMarginTotal!.ref, ...targetImRows.slice(0, 4).map((x) => x.imRef ?? x.dfRef).filter(Boolean) as CcpClearingCellRef[]],
        });
      }
    }

    // Single-Clearing-Member Default Fund Concentration Cap (including 100% single-member risk!)
    let worstShare = -1;
    let worstName = "";
    let worstRefs: CcpClearingCellRef[] = [];
    for (const grp of gList) {
      const denom = df && df > 0 ? df : grp.reduce((a, x) => a + (x.defaultFundContrib ?? 0), 0);
      if (denom <= 0) continue;
      const byMem = new Map<string, { display: string; amt: number; refs: CcpClearingCellRef[] }>();
      for (const m of grp) {
        const amt = m.defaultFundContrib ?? 0;
        const disp = m.memberName.trim();
        if (!disp || amt <= 0 || /^(?:[-—–]+|n\/a|na|tbd|none|other|all\s+other|misc(?:ellaneous)?|unknown|various|multiple)$/i.test(disp)) continue;
        const key = disp.toLowerCase();
        const cur = byMem.get(key) ?? { display: disp, amt: 0, refs: [] };
        cur.amt += amt;
        if (m.dfRef && cur.refs.length < 4) cur.refs.push(m.dfRef);
        byMem.set(key, cur);
      }
      if (byMem.size >= 1) {
        for (const e of byMem.values()) {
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
      maxMemberSharePctFound = worstShare;
      const st = maxMemberSharePctFound > 30.0 ? "FAIL" : maxMemberSharePctFound > maxMemberSharePct ? "WARN" : "PASS";
      checks.push({
        id: "CCP-06B",
        kind: "CCP_MEMBER_SCHEDULE",
        category: "Clearing Member Concentration Schedule",
        title: `Single Clearing-Member Default-Fund Share Cap (<= ${maxMemberSharePct.toFixed(1)}% / Systemic Cap > 30.0%)`,
        status: st,
        expectedValue: maxMemberSharePct,
        actualValue: maxMemberSharePctFound,
        unit: "PCT",
        detail:
          st === "PASS"
            ? `Largest clearing member (${worstName}: ${fmtPct(maxMemberSharePctFound)}) is well diversified across the mutualized default fund (<= ${fmtPct(maxMemberSharePct)}).`
            : st === "FAIL"
              ? `SYSTEMIC MEMBER CONCENTRATION BREACH: ${worstName} represents ${fmtPct(maxMemberSharePctFound)} (> 30.0%) of Default Fund.`
              : `Elevated Clearing-Member Concentration: ${worstName} is ${fmtPct(maxMemberSharePctFound)} (> ${fmtPct(maxMemberSharePct)} target cap).`,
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
      metrics: { memberCount: members.length, ccpScore: 0, ccpGrade: "N/A" },
      members,
      checks: [],
      warnings: ["Detected CCP Clearinghouse keywords, but insufficient numeric metrics to evaluate PFMI/EMIR proofs."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let score = 100 - failCount * 15 - warningCount * 5;
  if (formulaErrors.length > 0 || negItems.length > 0) score = Math.min(score, 40);
  if (checks.some((c) => (c.id === "CCP-02" || c.id === "CCP-03" || c.id === "CCP-04" || c.id === "CCP-05") && c.status === "FAIL")) {
    score = Math.min(score, 50);
  }
  score = Math.max(0, Math.min(100, Math.round(score)));
  const ccpGrade: CcpClearingMetrics["ccpGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: CcpClearingReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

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
      initialMarginTotal: imTot,
      skinInTheGame: sitg,
      mutualizedDefaultFund: df,
      totalPrefundedResources: totRes,
      cover2StressLoss: c2Loss,
      cover2CoveragePct: worstC2Pct,
      minRegulatoryCapital: minCap,
      sitgToCapitalPct: worstSitgPct,
      imBacktestCoveragePct: imConf,
      apcMarginBufferPct: apcBuf,
      qualifyingLiquidResources: qlr,
      cover2LiquidityNeed: c2Liq,
      qlrCover2Pct: worstQlrPct,
      memberCount: members.length,
      scheduleSumDf,
      scheduleSumIm,
      maxMemberSharePct: maxMemberSharePctFound,
      ccpScore: score,
      ccpGrade,
    },
    members,
    checks,
    warnings,
  };
}

function escapeMd(s: string): string {
  return s
    .replace(/\r?\n|\r/g, " ")
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\\|[\]<>`]/g, (ch) => `\\${ch}`);
}

export function renderCcpClearingMarkdown(report: CcpClearingReport, engagement?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional CCP Clearinghouse Initial-Margin, Default-Fund & Cover-2 Stress Audit (v${report.version})`,
    "",
    `- **Clearinghouse / CCP:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} | **Currency:** ${escapeMd(ccy)}`,
    `- **Integrity Score:** **${m.ccpScore}/100 (${m.ccpGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## PFMI / EMIR Clearinghouse Risk Metrics",
    `- **Default Waterfall:** IM ${fmtMoney(m.initialMarginTotal, ccy)} | SITG ${fmtMoney(m.skinInTheGame, ccy)} | Default Fund ${fmtMoney(m.mutualizedDefaultFund, ccy)} | Prefunded Total ${fmtMoney(m.totalPrefundedResources, ccy)}`,
    `- **PFMI Cover-2 Stress:** Loss ${fmtMoney(m.cover2StressLoss, ccy)} | Cover-2 Coverage ${fmtPct(m.cover2CoveragePct)} | QLR Cover-2 ${fmtPct(m.qlrCover2Pct)}`,
    `- **EMIR Margin & Capital:** SITG/Capital ${fmtPct(m.sitgToCapitalPct)} | IM Backtest ${fmtPct(m.imBacktestCoveragePct)} | APC Buffer ${fmtPct(m.apcMarginBufferPct)}`,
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

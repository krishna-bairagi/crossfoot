/**
 * Crossfoot v14.9.0 — Enterprise Platform Super-Engine #27 (1,620 CANONICAL FUNCTIONS!):
 * Institutional Actuarial Reinsurance Treaty, Quota-Share / Excess-of-Loss (XoL) Catastrophe Layering,
 * Probable Maximum Loss (PML 1-in-100 / 1-in-250), Combined Ratio & NAIC RBC / Solvency II SCR Capital Adequacy Engine
 *
 * Deterministic, zero-upload verification of Reinsurance Treaty Renewal Packs, Catastrophe XoL Towers,
 * Lloyd's Syndicate / Bermuda Reinsurer Underwriting Models & Statutory Capital Filings:
 *  1. Underwriting Volume & Cession Bridge (Gross -> Ceded -> Net):
 *     NWP = GWP − Ceded Written Premium; Retention % = NWP / GWP × 100; Cession % = Ceded / GWP × 100;
 *     NEP = GEP − Ceded Earned Premium (or NWP − ΔUPR); Ceding Commission = Ceded Written × Ceding Comm Rate %
 *  2. Underwriting Profitability, Combined Ratio & Loss Reserves:
 *     Loss Ratio % = Net Incurred Losses / NEP × 100 (Attritional + Cat + PYD = Total Loss Ratio);
 *     Expense Ratio % = Net Underwriting Expenses / NEP × 100;
 *     Combined Ratio % = Loss Ratio + Expense Ratio (Watch > maxCombinedRatioPct [98%], FAIL > 105%);
 *     Underwriting Income = NEP − Net Incurred Losses − Net Underwriting Expenses;
 *     Total Loss Reserves = Case Reserves + IBNR Reserves; IBNR Share % = IBNR / Total Loss Reserves × 100
 *  3. Catastrophe Excess-of-Loss (XoL) Layering, RoL & Probable Maximum Loss (PML):
 *     Net PML = Gross PML − Ceded Catastrophe Recovery;
 *     Net PML % of Policyholders' Surplus = Net PML / Statutory Surplus × 100 (Watch > maxPmlSurplusPct [20%], CRITICAL FAIL > 35%);
 *     Blended RoL % = Cat Premium / Cat Limit × 100; Payback Period = 100 / RoL %
 *  4. Statutory Capital Adequacy — Solvency II SCR & NAIC RBC + Operating Leverage:
 *     Solvency II SCR Ratio % = Eligible Own Funds / SCR × 100 (Watch < minScrPct [150%], CRITICAL FAIL < 100%);
 *     NAIC RBC Ratio % = Total Adjusted Capital / ACL RBC × 100 (Watch < minRbcPct [300%], CRITICAL FAIL < 200%);
 *     Premium-to-Surplus Leverage = NWP / Statutory Surplus (Watch > maxPremSurplusX [2.5x], FAIL > 3.5x);
 *     Reserve-to-Surplus Leverage = Total Loss Reserves / Statutory Surplus
 *  5. Multi-Layer Reinsurance Treaty & Catastrophe XoL Tower Schedule (XLSX & PDF):
 *     Per-Layer Positive Limit/Premium & Placement (0..100%] Guard, XoL Limit = Exhaustion − Attachment,
 *     Per-Layer RoL % = Premium / Limit × 100, Cat Tower Layer Continuity (Gap) Guard,
 *     Duplicate Layer Guard, Expected PML Layer Recovery Proof & Tower Footings to Summary Ceded Premium / Cat Recovery
 */

import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export interface ReinsuranceCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type ReinsuranceCheckKind =
  | "REINS_EVAL_ERROR"
  | "REINS_UNDERWRITING"
  | "REINS_CAT_XOL_PML"
  | "REINS_STAT_CAPITAL";

export interface ReinsuranceAuditCheck {
  id: string;
  kind: ReinsuranceCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULT" | "YRS";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: ReinsuranceCellRef[];
}

export type ReinsuranceTreatyType =
  | "QUOTA_SHARE"
  | "CAT_XOL"
  | "PER_RISK_XOL"
  | "AGG_STOP_LOSS"
  | "FACULTATIVE"
  | "OTHER";

export interface ReinsuranceLayerRow {
  layerName: string;
  row: number;
  treatyType?: ReinsuranceTreatyType;
  rawTypeLabel?: string;
  attachment?: number;
  exhaustion?: number;
  limit?: number;
  placementPct?: number;
  premium?: number;
  rolPct?: number;
  cededRecovery?: number;
  refs?: Partial<
    Record<"attachment" | "exhaustion" | "limit" | "placementPct" | "premium" | "rolPct" | "cededRecovery", ReinsuranceCellRef>
  >;
}

export interface ReinsuranceMetrics {
  currency: string;
  // Volume & Cession
  grossWrittenPremium?: number;
  cededWrittenPremium?: number;
  netWrittenPremium?: number;
  retentionRatioPct?: number;
  cessionRatioPct?: number;
  grossEarnedPremium?: number;
  cededEarnedPremium?: number;
  netEarnedPremium?: number;
  changeInUpr?: number;
  cedingCommissionRatePct?: number;
  cedingCommission?: number;
  // Profitability & Reserves
  netIncurredLosses?: number;
  netUnderwritingExpenses?: number;
  underwritingIncome?: number;
  lossRatioPct?: number;
  attritionalLossRatioPct?: number;
  catLossRatioPct?: number;
  pydLossRatioPct?: number;
  expenseRatioPct?: number;
  combinedRatioPct?: number;
  caseReserves?: number;
  ibnrReserves?: number;
  totalLossReserves?: number;
  ibnrSharePct?: number;
  // Cat XoL & PML
  grossPml?: number;
  cededCatRecovery?: number;
  netPml?: number;
  netPmlSurplusPct?: number;
  catTowerLimit?: number;
  catTowerPremium?: number;
  blendedRolPct?: number;
  paybackPeriodYrs?: number;
  // Statutory Capital (Solvency II SCR & NAIC RBC)
  statutorySurplus?: number;
  eligibleOwnFunds?: number;
  solvencyCapitalReq?: number;
  scrRatioPct?: number;
  totalAdjustedCapital?: number;
  aclRbc?: number;
  rbcRatioPct?: number;
  premiumToSurplusX?: number;
  reserveToSurplusX?: number;
  // Tower Aggregates
  layerCount: number;
  towerTotalLimit?: number;
  towerTotalPremium?: number;
  towerTotalRecovery?: number;
  towerBlendedRolPct?: number;
  reinsScore: number;
  reinsGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface ReinsuranceAuditOptions {
  minScrPct?: number; // Default 150% (CRITICAL FAIL < 100%)
  minRbcPct?: number; // Default 300% (CRITICAL FAIL < 200%)
  maxCombinedRatioPct?: number; // Default 98% (FAIL > 105%)
  maxPmlSurplusPct?: number; // Default 20% (CRITICAL FAIL > 35%)
  maxPremSurplusX?: number; // Default 2.5x (FAIL > 3.5x)
  currency?: string;
  materiality?: number;
}

export interface ReinsuranceAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: ReinsuranceMetrics;
  checks: ReinsuranceAuditCheck[];
  treatyTower: ReinsuranceLayerRow[];
  warnings: string[];
}

type FieldKey =
  | "grossWrittenPremium"
  | "cededWrittenPremium"
  | "netWrittenPremium"
  | "retentionRatioPct"
  | "cessionRatioPct"
  | "grossEarnedPremium"
  | "cededEarnedPremium"
  | "netEarnedPremium"
  | "changeInUpr"
  | "cedingCommissionRatePct"
  | "cedingCommission"
  | "netIncurredLosses"
  | "netUnderwritingExpenses"
  | "underwritingIncome"
  | "lossRatioPct"
  | "attritionalLossRatioPct"
  | "catLossRatioPct"
  | "pydLossRatioPct"
  | "expenseRatioPct"
  | "combinedRatioPct"
  | "caseReserves"
  | "ibnrReserves"
  | "totalLossReserves"
  | "ibnrSharePct"
  | "grossPml"
  | "cededCatRecovery"
  | "netPml"
  | "netPmlSurplusPct"
  | "catTowerLimit"
  | "catTowerPremium"
  | "blendedRolPct"
  | "paybackPeriodYrs"
  | "statutorySurplus"
  | "eligibleOwnFunds"
  | "solvencyCapitalReq"
  | "scrRatioPct"
  | "totalAdjustedCapital"
  | "aclRbc"
  | "rbcRatioPct"
  | "premiumToSurplusX"
  | "reserveToSurplusX";

interface ExtractedField {
  value: number;
  rawIsPctFormat: boolean;
  rawIsPctLabel: boolean;
  rawIsBpsLabel: boolean;
  ref: ReinsuranceCellRef;
  score: number;
}

const KNOWN_ISO_CCY_SRC =
  "(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|KRW|BRL|MXN|TWD|SEK|NOK|DKK|ZAR|PLN|AED|SAR|NZD|BMD)";

const EXPLICIT_REINS_SHEET_RE =
  /(?:^|[\s_\-/])(?:reins(?:urance)?|treaty|xol|cat(?:[\s_-]*tower)?|catastrophe|pml|actuar(?:ial|y)|solvency|scr|rbc|combined[\s_-]*ratio|underwriting|syndicate|ceded)(?:$|[\s_\-/])/i;

const STRONG_REINS_ANCHORS = new Set<FieldKey>([
  "grossWrittenPremium",
  "cededWrittenPremium",
  "netWrittenPremium",
  "netEarnedPremium",
  "combinedRatioPct",
  "lossRatioPct",
  "expenseRatioPct",
  "grossPml",
  "netPml",
  "cededCatRecovery",
  "catTowerLimit",
  "solvencyCapitalReq",
  "scrRatioPct",
  "aclRbc",
  "rbcRatioPct",
  "ibnrReserves",
  "cedingCommission",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "retentionRatioPct",
  "cessionRatioPct",
  "cedingCommissionRatePct",
  "lossRatioPct",
  "attritionalLossRatioPct",
  "catLossRatioPct",
  "pydLossRatioPct",
  "expenseRatioPct",
  "combinedRatioPct",
  "ibnrSharePct",
  "netPmlSurplusPct",
  "blendedRolPct",
  "scrRatioPct",
  "rbcRatioPct",
]);

const SCALAR_NON_MONEY_FIELDS = new Set<FieldKey>([
  ...PCT_FIELDS,
  "paybackPeriodYrs",
  "premiumToSurplusX",
  "reserveToSurplusX",
]);

function detectCurrencyFromText(text: string): string | undefined {
  const s = text.trim();
  if (!s) return undefined;
  if (/(?:US\$|\bUSD\b)/i.test(s)) return "USD";
  if (/(?:€|\bEUR\b)/i.test(s)) return "EUR";
  if (/(?:£|\bGBP\b)/i.test(s)) return "GBP";
  if (/(?:CHF|\bCHF\b)/i.test(s)) return "CHF";
  if (/(?:C\$|\bCAD\b)/i.test(s)) return "CAD";
  if (/(?:A\$|\bAUD\b)/i.test(s)) return "AUD";
  if (/(?:¥|\bJPY\b)/i.test(s)) return "JPY";
  if (/(?:BMD|\bBMD\b)/i.test(s)) return "BMD";
  if (/\$/.test(s)) return "USD";
  return undefined;
}

function detectReinsBannerScale(text: string): { multiplier: number; currency?: string } {
  const s = text.trim();
  if (!s) return { multiplier: 1 };
  const ccy = detectCurrencyFromText(s);
  const scaleBig = detectScaleBanner(s);
  if (scaleBig > 1n) return { multiplier: Number(scaleBig), currency: ccy };
  const lower = s.toLowerCase();
  if (/\(\s*(?:[$€£¥]|usd|eur|gbp|chf|cad|aud)?\s*(?:in\s+)?(?:trillions?|tn|t)\s*\)|\bin\s+(?:[$€£¥]|usd|eur|gbp)?\s*trillions?\b/i.test(lower)) {
    return { multiplier: 1_000_000_000_000, currency: ccy };
  }
  if (/\(\s*(?:[$€£¥]|usd|eur|gbp|chf|cad|aud)?\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|\bin\s+(?:[$€£¥]|usd|eur|gbp)?\s*billions?\b/i.test(lower)) {
    return { multiplier: 1_000_000_000, currency: ccy };
  }
  if (/\(\s*(?:[$€£¥]|usd|eur|gbp|chf|cad|aud)?\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)|\bin\s+(?:[$€£¥]|usd|eur|gbp)?\s*(?:millions?|mm)\b/i.test(lower)) {
    return { multiplier: 1_000_000, currency: ccy };
  }
  if (/\(\s*(?:[$€£¥]|usd|eur|gbp|chf|cad|aud)?\s*(?:in\s+)?(?:thousands?|000'?s?|k)\s*\)|\bin\s+(?:[$€£¥]|usd|eur|gbp)?\s*(?:thousands?|000'?s?)\b/i.test(lower)) {
    return { multiplier: 1_000, currency: ccy };
  }
  return { multiplier: 1, currency: ccy };
}

function detectInlineScale(label: string): number {
  const s = label.toLowerCase();
  if (new RegExp(`\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})?\\s*(?:tn|t|trillions?)\\s*\\)`, "i").test(s)) return 1_000_000_000_000;
  if (new RegExp(`\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})?\\s*(?:bn|b|billions?)\\s*\\)`, "i").test(s)) return 1_000_000_000;
  if (new RegExp(`\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})?\\s*(?:mm|mn|m|millions?)\\s*\\)`, "i").test(s)) return 1_000_000;
  if (new RegExp(`\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})?\\s*(?:k|000'?s?|thousands?)\\s*\\)`, "i").test(s)) return 1_000;
  return 0;
}

export function formatReinsMoney(v: number, ccy: string): string {
  const sym = ccy === "EUR" ? "€" : ccy === "GBP" ? "£" : ccy === "JPY" ? "¥" : ccy === "CHF" ? "CHF " : "$";
  const sign = v < 0 ? "-" : "";
  const a = Math.abs(v);
  if (a >= 1_000_000_000) return `${sign}${sym}${(a / 1_000_000_000).toFixed(2)}B`;
  if (a >= 1_000_000) return `${sign}${sym}${(a / 1_000_000).toFixed(2)}M`;
  if (a >= 1_000) return `${sign}${sym}${(a / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${a.toFixed(0)}`;
}

function formatReinsVal(v: number | undefined, unit: ReinsuranceAuditCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  if (unit === "MONEY") return formatReinsMoney(v, ccy);
  if (unit === "PCT") return `${v.toFixed(2)}%`;
  if (unit === "MULT") return `${v.toFixed(2)}x`;
  return `${v.toFixed(2)} yrs`;
}

function getCellValue(cell: XlsxCellModel): number | string | boolean | null | undefined {
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function getCellError(cell: XlsxCellModel): string | undefined {
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#EVAL_ERROR";
  const v = getCellValue(cell);
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return undefined;
}

function parseInlineNumericValue(raw: string): { value: number; isPct: boolean; isBps: boolean; ccy?: string } | undefined {
  const s = raw.replace(/\u00a0/g, " ").trim();
  if (!s || /^[-–—]+$/.test(s) || /^(?:n\/a|na|nm|tbd|none)$/i.test(s)) return undefined;
  const ccy = detectCurrencyFromText(s);
  const isPct = /%/.test(s);
  const isBps = /\bbps?\b/i.test(s);
  const isParenNeg = /^\(.*\)$/.test(s);
  let clean = s.replace(/[()]/g, "").replace(/[%$,€£¥]/g, "").replace(/\b(?:bps?|yrs?|years?|x)\b/gi, "").trim();
  clean = clean.replace(new RegExp(`\\b${KNOWN_ISO_CCY_SRC}\\b`, "gi"), "").trim();
  let mult = 1;
  const suf = /^([+-]?\d[\d,]*(?:\.\d+)?)\s*(T|B|Bn|MM|Mn|M|K)?$/i.exec(clean);
  if (!suf) return undefined;
  const num = Number(suf[1]!.replace(/,/g, ""));
  if (!Number.isFinite(num)) return undefined;
  const tag = suf[2]?.toUpperCase();
  if (tag === "T") mult = 1_000_000_000_000;
  else if (tag === "B" || tag === "BN") mult = 1_000_000_000;
  else if (tag === "M" || tag === "MM" || tag === "MN") mult = 1_000_000;
  else if (tag === "K") mult = 1_000;
  const signed = isParenNeg ? -Math.abs(num) : num;
  return { value: signed * mult, isPct, isBps, ccy };
}

function getNumericCell(cell: XlsxCellModel): { value: number; isPctFormat: boolean; isBpsFormat: boolean } | null {
  if (cell.isDateFmt || cell.isZeroDash) return null;
  const v = getCellValue(cell);
  if (typeof v === "number" && Number.isFinite(v)) {
    const isPctFormat = Boolean(cell.isPercentFmt || (cell.numFmt && /%/.test(cell.numFmt)));
    const isBpsFormat = Boolean(cell.isBpsFmt || (cell.numFmt && /bps/i.test(cell.numFmt)));
    return { value: v, isPctFormat, isBpsFormat };
  }
  if (typeof v === "string") {
    const p = parseInlineNumericValue(v);
    if (p) return { value: p.value, isPctFormat: p.isPct, isBpsFormat: p.isBps };
  }
  return null;
}

function normalizePctValue(
  rawVal: number,
  isPctFormat: boolean,
  isBpsLabel: boolean,
  rawStr?: string,
  isBpsFormat?: boolean,
): number {
  const hasExplicitPctStr = Boolean(rawStr && /%/.test(rawStr));
  if (hasExplicitPctStr) return rawVal;
  if (isPctFormat) return rawVal * 100;
  if (isBpsLabel || isBpsFormat) return rawVal / 100;
  return rawVal;
}

function classifyReinsLabel(label: string): { key: FieldKey; priority: number; isBpsLabel: boolean } | null {
  const raw = label.replace(/\s+/g, " ").trim();
  if (!raw || raw.length > 130) return null;
  const s = raw.toLowerCase();
  const isBpsLabel = /\bbps?\b|\bbasis\s*points?\b/i.test(s);
  const isPctHint = /%|\bpct\b|\bpercent\b|\bratio\b|\brate\b|\bshare\b/i.test(s);
  // RT139-04 & RT139-12: Tightened label classification without broken `%\b` or over-broad `premium` isMoneyHint collisions!
  const isMoneyHint = new RegExp(
    `\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})\\s*(?:t|tn|b|bn|m|mm|mn|k)?\\s*\\)|\\b(?:dollars?|amount|premium(?!\\s*(?:[\\s-]*to[\\s-]*surplus|retention\\s*(?:ratio|rate)|(?:share|ratio|rate)))|income|expense(?!\\s*ratio)|losses(?!\\s*ratio)|recovery|recoveries|limit|surplus(?!(?:\\s*(?:ratio|leverage|\\(\\s*x\\s*\\)|x)|\\s*(?:$|[,;:/()\\-–])))|reserves(?!\\s*(?:[\\s-]*to[\\s-]*surplus|share|ratio|%|pct|percent)))\\b`,
    "i",
  ).test(s);

  // Statutory Capital (Solvency II SCR & NAIC RBC)
  if (/\b(?:solvency\s*ii\s*)?scr\s*(?:coverage\s*)?ratio\b|\bsolvency\s*(?:ii\s*)?(?:coverage\s*)?ratio\b/.test(s) && !isMoneyHint) {
    return { key: "scrRatioPct", priority: 14, isBpsLabel };
  }
  if (/\b(?:eligible\s*)?own\s*funds\b|\bsolvency\s*ii\s*own\s*funds\b/.test(s) && !isPctHint) {
    return { key: "eligibleOwnFunds", priority: 13, isBpsLabel: false };
  }
  if (
    (/\bsolvency\s*capital\s*requirement\b|\b(?:total\s*)?scr\b(?!\s*(?:coverage\s*)?ratio)/.test(s)) &&
    !/\b(?:floor|threshold|excess|surplus|buffer|headroom|target|minimum|cap)\b/.test(s) &&
    !isPctHint
  ) {
    return { key: "solvencyCapitalReq", priority: 13, isBpsLabel: false };
  }
  if (/\b(?:naic\s*)?rbc\s*ratio\b|\brisk[\s-]*based\s*capital\s*ratio\b/.test(s) && !isMoneyHint) {
    return { key: "rbcRatioPct", priority: 14, isBpsLabel };
  }
  if (/\btotal\s*adjusted\s*capital\b|\btac\b(?=\s*(?:\(|$|[-–:]))/.test(s) && !isPctHint) {
    return { key: "totalAdjustedCapital", priority: 13, isBpsLabel: false };
  }
  if (/\bauthorized\s*control\s*level(?:\s*rbc)?\b|\bacl\s*rbc\b/.test(s) && !isPctHint) {
    return { key: "aclRbc", priority: 13, isBpsLabel: false };
  }
  if (/\bpremium[\s-]*to[\s-]*surplus\b|\bnwp\s*\/\s*(?:statutory\s*)?surplus\b/.test(s)) {
    return { key: "premiumToSurplusX", priority: 12, isBpsLabel: false };
  }
  if (/\breserve(?:s)?[\s-]*to[\s-]*surplus\b|\bloss\s*reserves?\s*\/\s*(?:statutory\s*)?surplus\b/.test(s)) {
    return { key: "reserveToSurplusX", priority: 12, isBpsLabel: false };
  }
  if (/\b(?:net\s*)?pml\s*(?:as\s*(?:a\s*)?%\s*of|%|pct|percent|to)\s*(?:statutory\s*|policyholders?'?\s*)?surplus\b|\bpml\s*\/\s*surplus\b/.test(s)) {
    return { key: "netPmlSurplusPct", priority: 14, isBpsLabel };
  }
  if (/\b(?:statutory|policyholders?'?|shareholders?'?\s*statutory)\s*surplus\b|\btotal\s*policyholders?'?\s*surplus\b/.test(s) && !isPctHint) {
    return { key: "statutorySurplus", priority: 12, isBpsLabel: false };
  }

  // Catastrophe XoL & PML
  if (/\bgross\s*(?:1[\s-]*in[\s-]*(?:100|200|250)\s*)?(?:cat(?:astrophe)?\s*)?pml\b|\bgross\s*probable\s*maximum\s*loss\b/.test(s) && !isPctHint) {
    return { key: "grossPml", priority: 14, isBpsLabel: false };
  }
  if (
    (/\b(?:ceded\s*)?(?:cat(?:astrophe)?|xol)\s*(?:pml\s*)?recover(?:y|ies)\b|\bceded\s*(?:cat(?:astrophe)?\s*)?pml\b|\bpml\s*(?:reinsurance\s*)?recover(?:y|ies)\b/.test(s)) &&
    !/\b(?:balance\s*sheet|recoverables?|receivables?)\b/.test(s) &&
    !isPctHint
  ) {
    return { key: "cededCatRecovery", priority: 13, isBpsLabel: false };
  }
  if (/\bnet\s*(?:1[\s-]*in[\s-]*(?:100|200|250)\s*)?(?:cat(?:astrophe)?\s*)?pml\b|\bnet\s*probable\s*maximum\s*loss\b/.test(s) && !isPctHint) {
    return { key: "netPml", priority: 14, isBpsLabel: false };
  }
  if (/\b(?:blended\s*|average\s*|tower\s*|cat(?:astrophe)?\s*|xol\s*)?rate[\s-]*on[\s-]*line\b|\b(?:blended|average|tower|cat(?:astrophe)?|xol)\s*rol\b/.test(s) && !isMoneyHint) {
    return { key: "blendedRolPct", priority: 13, isBpsLabel };
  }
  if (/\b(?:cat(?:astrophe)?\s*)?(?:tower\s*)?payback\s*period\b/.test(s)) {
    return { key: "paybackPeriodYrs", priority: 12, isBpsLabel: false };
  }
  if (/\b(?:total\s*)?(?:cat(?:astrophe)?\s*(?:xol\s*)?tower|xol\s*(?:program|tower))\s*limit\b/.test(s) && !isPctHint) {
    return { key: "catTowerLimit", priority: 13, isBpsLabel: false };
  }
  if (/\b(?:total\s*)?(?:cat(?:astrophe)?\s*(?:xol\s*)?tower|xol\s*(?:program|tower))\s*premium\b/.test(s) && !isPctHint) {
    return { key: "catTowerPremium", priority: 13, isBpsLabel: false };
  }

  // Combined Ratio & Loss Ratio Decomposition
  if (/\b(?:net\s*|statutory\s*|calendar[\s-]*year\s*)?combined\s*ratio\b/.test(s) && !isMoneyHint) {
    return { key: "combinedRatioPct", priority: 15, isBpsLabel };
  }
  if (/\battritional\s*(?:net\s*)?loss\s*ratio\b|\bex[\s-]*cat\s*(?:accident[\s-]*year\s*)?loss\s*ratio\b/.test(s) && !isMoneyHint) {
    return { key: "attritionalLossRatioPct", priority: 13, isBpsLabel };
  }
  if (/\bcat(?:astrophe)?\s*(?:net\s*)?loss\s*ratio\b/.test(s) && !isMoneyHint) {
    return { key: "catLossRatioPct", priority: 13, isBpsLabel };
  }
  if (/\b(?:pyd|prior[\s-]*year\s*(?:reserve\s*)?dev(?:elopment)?)\s*(?:loss\s*)?ratio\b/.test(s) && !isMoneyHint) {
    return { key: "pydLossRatioPct", priority: 13, isBpsLabel };
  }
  if (/\b(?:net\s*|total\s*)?loss(?:\s*(?:&|and)\s*lae)?\s*ratio\b/.test(s) && !isMoneyHint) {
    return { key: "lossRatioPct", priority: 14, isBpsLabel };
  }
  if (/\b(?:net\s*|underwriting\s*)?expense\s*ratio\b/.test(s) && !isMoneyHint) {
    return { key: "expenseRatioPct", priority: 14, isBpsLabel };
  }

  // Reserves (RT139-04 & RT139-12: Fix trailing `%\b` bug & exclude reserve change / prior-year IBNR!)
  if (/\bibnr\s*(?:reserve\s*)?(?:share\b|ratio\b|pct\b|percent\b|%|\(\s*%\s*\))/.test(s) && !isMoneyHint) {
    return { key: "ibnrSharePct", priority: 13, isBpsLabel };
  }
  if (/\b(?:total\s*)?(?:net\s*)?(?:loss(?:\s*(?:&|and)\s*lae)?\s*reserves?|unpaid\s*losses?(?:\s*(?:&|and)\s*lae)?)\b/.test(s) && !/\b(?:case|ibnr|to[\s-]*surplus|change|development|prior[\s-]*year)\b/.test(s) && !isPctHint) {
    return { key: "totalLossReserves", priority: 13, isBpsLabel: false };
  }
  if (/\bcase\s*(?:loss\s*)?reserves?\b/.test(s) && !/\b(?:change|development|prior[\s-]*year)\b/.test(s) && !isPctHint) {
    return { key: "caseReserves", priority: 12, isBpsLabel: false };
  }
  if (/\bibnr(?:\s*(?:loss\s*)?reserves?)?\b/.test(s) && !/\b(?:change|development|prior[\s-]*year|release|movement)\b/.test(s) && !isPctHint) {
    return { key: "ibnrReserves", priority: 12, isBpsLabel: false };
  }

  // Underwriting Volume, Cession & Income
  if (/\b(?:net\s*)?underwriting\s*(?:income|profit|gain|loss|result)\b/.test(s) && !isPctHint) {
    return { key: "underwritingIncome", priority: 13, isBpsLabel: false };
  }
  if (/\bnet\s*(?:incurred\s*)?losses?(?:\s*(?:&|and)\s*lae)?\b|\bnet\s*losses?\s*(?:and\s*loss\s*adjustment\s*expenses?|incurred)\b/.test(s) && !isPctHint) {
    return { key: "netIncurredLosses", priority: 13, isBpsLabel: false };
  }
  if (/\bnet\s*(?:underwriting|policy\s*acquisition\s*(?:&|and)\s*(?:other\s*)?underwriting)\s*expenses?\b/.test(s) && !isPctHint) {
    return { key: "netUnderwritingExpenses", priority: 13, isBpsLabel: false };
  }
  if (/\bceding\s*commission\s*(?:rate\b|pct\b|percent\b|%|\(\s*%\s*\))/.test(s) && !isMoneyHint) {
    return { key: "cedingCommissionRatePct", priority: 13, isBpsLabel };
  }
  if (/\bceding\s*commission(?:s)?\b/.test(s) && !isPctHint) {
    return { key: "cedingCommission", priority: 12, isBpsLabel: false };
  }
  if (/\b(?:premium\s*)?retention\s*(?:ratio|rate)\b|\bretained\s*premium\s*(?:share\b|ratio\b|rate\b|%|\(\s*%\s*\))/.test(s)) {
    return { key: "retentionRatioPct", priority: 13, isBpsLabel };
  }
  if (/\b(?:reinsurance\s*)?cession\s*(?:ratio|rate)\b|\bceded\s*premium\s*(?:share\b|ratio\b|rate\b|%|\(\s*%\s*\))/.test(s)) {
    return { key: "cessionRatioPct", priority: 13, isBpsLabel };
  }
  if (/\bgross\s*written\s*premium(?:s)?\b|\bgwp\b/.test(s) && !isPctHint) {
    return { key: "grossWrittenPremium", priority: 14, isBpsLabel: false };
  }
  if (/\bceded\s*written\s*premium(?:s)?\b|\bpremiums?\s*ceded\b|\bcwp\b/.test(s) && !isPctHint) {
    return { key: "cededWrittenPremium", priority: 14, isBpsLabel: false };
  }
  if (/\bnet\s*written\s*premium(?:s)?\b|\bnwp\b/.test(s) && !isPctHint && !/surplus/.test(s)) {
    return { key: "netWrittenPremium", priority: 14, isBpsLabel: false };
  }
  if (/\bgross\s*earned\s*premium(?:s)?\b|\bgep\b/.test(s) && !isPctHint) {
    return { key: "grossEarnedPremium", priority: 13, isBpsLabel: false };
  }
  if (/\bceded\s*earned\s*premium(?:s)?\b|\bcep\b/.test(s) && !isPctHint) {
    return { key: "cededEarnedPremium", priority: 13, isBpsLabel: false };
  }
  if (/\bnet\s*earned\s*premium(?:s)?\b|\bnep\b/.test(s) && !isPctHint) {
    return { key: "netEarnedPremium", priority: 14, isBpsLabel: false };
  }
  if (/\b(?:change\s*in|delta|Δ)\s*(?:net\s*)?(?:unearned\s*premium(?:\s*reserves?)?|upr)\b/.test(s) && !isPctHint) {
    return { key: "changeInUpr", priority: 12, isBpsLabel: false };
  }
  return null;
}

function classifyTreatyType(text: string): ReinsuranceTreatyType {
  const s = text.toLowerCase();
  if (/\b(?:quota[\s-]*share|\bqs\b|proportional|surplus[\s-]*share)\b/.test(s)) return "QUOTA_SHARE";
  if (/\b(?:agg(?:regate)?\s*stop[\s-]*loss|stop[\s-]*loss|agg(?:regate)?\s*xol)\b/.test(s)) return "AGG_STOP_LOSS";
  if (/\b(?:per[\s-]*risk|risk\s*xol|working\s*layer)\b/.test(s)) return "PER_RISK_XOL";
  if (/\b(?:cat(?:astrophe)?|xol|excess[\s-]*of[\s-]*loss|layer\s*\d|xs\b|top[\s-]*and[\s-]*drop)\b/.test(s)) return "CAT_XOL";
  if (/\b(?:fac(?:ultative)?)\b/.test(s)) return "FACULTATIVE";
  return "OTHER";
}

function isSummaryTotalRowLabel(label: string): boolean {
  const s = label.replace(/\s+/g, " ").trim().toLowerCase();
  return /^(?:total|subtotal|sub-total|grand\s*total|summary|tower\s*total|program\s*total|blended|weighted\s*avg)\b/.test(s);
}

function scoreSheetForReins(sheet: XlsxSheetModel): number {
  let score = EXPLICIT_REINS_SHEET_RE.test(sheet.name) ? 20 : 0;
  const seen = new Set<FieldKey>();
  for (const c of sheet.cells.values()) {
    const v = getCellValue(c);
    if (typeof v !== "string") continue;
    const cls = classifyReinsLabel(v);
    if (cls && !seen.has(cls.key)) {
      seen.add(cls.key);
      score += STRONG_REINS_ANCHORS.has(cls.key) ? 6 : 2;
    }
  }
  return score;
}

function extractTreatyTowerFromSheet(sheet: XlsxSheetModel, sheetScale: number): ReinsuranceLayerRow[] {
  const byRow = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    const arr = byRow.get(c.row) ?? [];
    arr.push(c);
    byRow.set(c.row, arr);
  }
  const rowNums = Array.from(byRow.keys()).sort((a, b) => a - b);

  type ColRole = "name" | "type" | "attachment" | "exhaustion" | "limit" | "placement" | "premium" | "rol" | "recovery";
  const classifyHeader = (h: string): { role: ColRole; scale: number; isBps: boolean } | null => {
    const s = h.replace(/\s+/g, " ").trim().toLowerCase();
    if (!s) return null;
    const scale = detectInlineScale(h);
    const isBps = /\bbps?\b/.test(s);
    if (/^(?:treaty|layer|program|contract|reinsurance\s*layer|tranche)\b/.test(s)) return { role: "name", scale: 0, isBps: false };
    if (/^(?:type|structure|class|treaty\s*type|coverage)\b/.test(s)) return { role: "type", scale: 0, isBps: false };
    if (/\b(?:attach(?:ment)?|retention|excess\s*of|xs\b)\b/.test(s)) return { role: "attachment", scale, isBps: false };
    if (/\b(?:exhaust(?:ion)?|detach(?:ment)?|cap|ceiling)\b/.test(s)) return { role: "exhaustion", scale, isBps: false };
    if (/\b(?:limit|capacity|layer\s*size)\b/.test(s)) return { role: "limit", scale, isBps: false };
    if (/\b(?:place(?:ment|d)?|signed\s*line|share\s*placed)\b/.test(s)) return { role: "placement", scale: 0, isBps };
    if (/\b(?:rate[\s-]*on[\s-]*line|\brol\b)\b/.test(s)) return { role: "rol", scale: 0, isBps };
    if (/\b(?:ceded\s*)?recover(?:y|ies)\b|\bceded\s*loss\b/.test(s)) return { role: "recovery", scale, isBps: false };
    if (/\b(?:ceded\s*)?premium\b/.test(s)) return { role: "premium", scale, isBps: false };
    return null;
  };

  let headerRow = -1;
  const colRoles = new Map<number, { role: ColRole; scale: number; isBps: boolean }>();
  for (const r of rowNums) {
    const cells = byRow.get(r)!;
    const found = new Map<number, { role: ColRole; scale: number; isBps: boolean }>();
    const roles = new Set<ColRole>();
    for (const c of cells) {
      const v = getCellValue(c);
      if (typeof v !== "string") continue;
      const cls = classifyHeader(v);
      if (cls && !roles.has(cls.role)) {
        found.set(c.col, cls);
        roles.add(cls.role);
      }
    }
    if (roles.has("name") && (roles.has("limit") || roles.has("premium")) && roles.size >= 3) {
      headerRow = r;
      for (const [col, info] of found.entries()) colRoles.set(col, info);
      break;
    }
  }
  if (headerRow < 0) return [];

  const nameCol = Array.from(colRoles.entries()).find(([, v]) => v.role === "name")![0];
  const rows: ReinsuranceLayerRow[] = [];
  for (const r of rowNums) {
    if (r <= headerRow) continue;
    const cells = byRow.get(r)!;
    const cellByCol = new Map<number, XlsxCellModel>();
    for (const c of cells) cellByCol.set(c.col, c);
    const nameCell = cellByCol.get(nameCol);
    const nameVal = nameCell ? getCellValue(nameCell) : undefined;
    if (typeof nameVal !== "string") {
      if (rows.length > 0) break;
      continue;
    }
    const nameStr = nameVal.replace(/\s+/g, " ").trim();
    if (!nameStr || isSummaryTotalRowLabel(nameStr)) {
      if (rows.length > 0) break;
      continue;
    }

    const rowObj: ReinsuranceLayerRow = {
      layerName: nameStr,
      row: r,
      treatyType: classifyTreatyType(nameStr),
      refs: {},
    };
    let numHits = 0;
    for (const [col, info] of colRoles.entries()) {
      if (info.role === "name") continue;
      const cell = cellByCol.get(col);
      if (!cell) continue;
      const rawV = getCellValue(cell);
      if (info.role === "type") {
        if (typeof rawV === "string" && rawV.trim()) {
          rowObj.rawTypeLabel = rawV.trim();
          const fromType = classifyTreatyType(rawV);
          rowObj.treatyType = fromType !== "OTHER" ? fromType : classifyTreatyType(nameStr);
        }
        continue;
      }
      const num = getNumericCell(cell);
      if (!num) continue;
      numHits++;
      const ref: ReinsuranceCellRef = { sheet: sheet.name, address: cell.address, label: `${nameStr} ${info.role}`, sourceKind: "xlsx" };
      const rawStr = typeof rawV === "string" ? rawV : undefined;
      const effScale = info.scale > 0 ? info.scale : sheetScale;
      const moneyVal =
        cell.inlineSuffixScaled || (rawStr && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(rawStr)) ? num.value : num.value * effScale;

      switch (info.role) {
        case "attachment":
          rowObj.attachment = moneyVal;
          rowObj.refs!.attachment = ref;
          break;
        case "exhaustion":
          rowObj.exhaustion = moneyVal;
          rowObj.refs!.exhaustion = ref;
          break;
        case "limit":
          rowObj.limit = moneyVal;
          rowObj.refs!.limit = ref;
          break;
        case "placement":
          rowObj.placementPct = normalizePctValue(num.value, num.isPctFormat, info.isBps, rawStr, num.isBpsFormat);
          rowObj.refs!.placementPct = ref;
          break;
        case "premium":
          rowObj.premium = moneyVal;
          rowObj.refs!.premium = ref;
          break;
        case "rol":
          rowObj.rolPct = normalizePctValue(num.value, num.isPctFormat, info.isBps, rawStr, num.isBpsFormat);
          rowObj.refs!.rolPct = ref;
          break;
        case "recovery":
          rowObj.cededRecovery = moneyVal;
          rowObj.refs!.cededRecovery = ref;
          break;
      }
    }
    if (numHits >= 2) rows.push(rowObj);
  }
  return rows;
}

function extractTreatyTowerFromPdf(pdfModel: PdfExtractionResult, docScale: number): ReinsuranceLayerRow[] {
  const results: ReinsuranceLayerRow[] = [];
  for (let tblIdx = 0; tblIdx < pdfModel.tables.length; tblIdx++) {
    const tbl = pdfModel.tables[tblIdx]!;
    if (!tbl.headers || tbl.headers.length < 3 || !tbl.rows || tbl.rows.length < 2) continue;
    type ColRole = "name" | "type" | "attachment" | "exhaustion" | "limit" | "placement" | "premium" | "rol" | "recovery";
    const classify = (h: string): { role: ColRole; scale: number; isBps: boolean } | null => {
      const s = h.replace(/\s+/g, " ").trim().toLowerCase();
      const scale = detectInlineScale(h);
      const isBps = /\bbps?\b/.test(s);
      if (/^(?:treaty|layer|program|contract|tranche)\b/.test(s)) return { role: "name", scale: 0, isBps: false };
      if (/^(?:type|structure|class|treaty\s*type|coverage)\b/.test(s)) return { role: "type", scale: 0, isBps: false };
      if (/\b(?:attach(?:ment)?|retention|excess\s*of|xs\b)\b/.test(s)) return { role: "attachment", scale, isBps: false };
      if (/\b(?:exhaust(?:ion)?|detach(?:ment)?|cap|ceiling)\b/.test(s)) return { role: "exhaustion", scale, isBps: false };
      if (/\b(?:limit|capacity|layer\s*size)\b/.test(s)) return { role: "limit", scale, isBps: false };
      if (/\b(?:place(?:ment|d)?|signed\s*line|share\s*placed)\b/.test(s)) return { role: "placement", scale: 0, isBps };
      if (/\b(?:rate[\s-]*on[\s-]*line|\brol\b)\b/.test(s)) return { role: "rol", scale: 0, isBps };
      if (/\b(?:ceded\s*)?recover(?:y|ies)\b|\bceded\s*loss\b/.test(s)) return { role: "recovery", scale, isBps: false };
      if (/\b(?:ceded\s*)?premium\b/.test(s)) return { role: "premium", scale, isBps: false };
      return null;
    };
    const roleByIdx = new Map<number, { role: ColRole; scale: number; isBps: boolean }>();
    const roles = new Set<ColRole>();
    tbl.headers.forEach((h, idx) => {
      const c = classify(h);
      if (c && !roles.has(c.role)) {
        roleByIdx.set(idx, c);
        roles.add(c.role);
      }
    });
    if (!(roles.has("limit") || roles.has("premium")) || roles.size < 3) continue;

    const firstHeaderIsLabel = roleByIdx.get(0)?.role === "name";
    const firstRowMinColIdx = tbl.rows.reduce((min, r) => {
      for (const c of r.cells) if (c.colIndex < min) min = c.colIndex;
      return min;
    }, Number.POSITIVE_INFINITY);
    const colOffset = firstHeaderIsLabel && firstRowMinColIdx === 0 ? 1 : 0;
    const tblScale = Math.max(docScale, Number(tbl.bannerScale) || 1);

    for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
      const r = tbl.rows[rIdx]!;
      if (r.isTotal || r.isSubtotal) continue;
      const nameStr = r.label.replace(/\s+/g, " ").trim();
      if (!nameStr || isSummaryTotalRowLabel(nameStr)) continue;
      const rowObj: ReinsuranceLayerRow = {
        layerName: nameStr,
        row: rIdx + 1,
        treatyType: classifyTreatyType(nameStr),
        refs: {},
      };
      let hits = 0;
      for (const cell of r.cells) {
        const info = roleByIdx.get(cell.colIndex + colOffset);
        if (!info || info.role === "name") continue;
        if (info.role === "type") {
          const t = cell.rawText.replace(/\s+/g, " ").trim();
          if (t) {
            rowObj.rawTypeLabel = t;
            const fromType = classifyTreatyType(t);
            rowObj.treatyType = fromType !== "OTHER" ? fromType : classifyTreatyType(nameStr);
          }
          continue;
        }
        if (cell.parsed.isZeroDash || /^(?:[-–—]+|n\/a|na)$/i.test(cell.rawText.trim())) continue;
        const parsed = parseInlineNumericValue(cell.rawText);
        const rawVal = parsed ? parsed.value : Number(cell.parsed.valueMicro) / 1_000_000;
        if (!Number.isFinite(rawVal)) continue;
        const scaledMoneyVal =
          info.scale > 0 && cell.scaleSource === "banner"
            ? rawVal * info.scale
            : cell.scaleSource !== "none"
              ? Number(cell.parsed.valueMicro) / 1_000_000
              : /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(cell.rawText)
                ? rawVal
                : rawVal * (info.scale > 0 ? info.scale : tblScale);
        hits++;
        const ref: ReinsuranceCellRef = {
          sheet: `Page ${tbl.page}`,
          address: `T${tblIdx + 1}R${rIdx + 1}C${cell.colIndex + 1}`,
          label: `${nameStr} ${info.role}`,
          sourceKind: "pdf",
        };
        switch (info.role) {
          case "attachment":
            rowObj.attachment = scaledMoneyVal;
            rowObj.refs!.attachment = ref;
            break;
          case "exhaustion":
            rowObj.exhaustion = scaledMoneyVal;
            rowObj.refs!.exhaustion = ref;
            break;
          case "limit":
            rowObj.limit = scaledMoneyVal;
            rowObj.refs!.limit = ref;
            break;
          case "placement":
            rowObj.placementPct = (info.isBps || parsed?.isBps) && !(parsed?.isPct) ? rawVal / 100 : rawVal;
            rowObj.refs!.placementPct = ref;
            break;
          case "premium":
            rowObj.premium = scaledMoneyVal;
            rowObj.refs!.premium = ref;
            break;
          case "rol":
            rowObj.rolPct = (info.isBps || parsed?.isBps) && !(parsed?.isPct) ? rawVal / 100 : rawVal;
            rowObj.refs!.rolPct = ref;
            break;
          case "recovery":
            rowObj.cededRecovery = scaledMoneyVal;
            rowObj.refs!.cededRecovery = ref;
            break;
        }
      }
      if (hits >= 2) results.push(rowObj);
    }
    if (results.length >= 2) break;
  }
  return results;
}

export function runReinsuranceCatXolAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: ReinsuranceAuditOptions = {},
): ReinsuranceAuditReport {
  const minScrPct = options.minScrPct !== undefined && Number.isFinite(options.minScrPct) ? options.minScrPct : 150.0;
  const minRbcPct = options.minRbcPct !== undefined && Number.isFinite(options.minRbcPct) ? options.minRbcPct : 300.0;
  const maxCombinedRatioPct =
    options.maxCombinedRatioPct !== undefined && Number.isFinite(options.maxCombinedRatioPct) ? options.maxCombinedRatioPct : 98.0;
  const maxPmlSurplusPct =
    options.maxPmlSurplusPct !== undefined && Number.isFinite(options.maxPmlSurplusPct) ? options.maxPmlSurplusPct : 20.0;
  const maxPremSurplusX =
    options.maxPremSurplusX !== undefined && Number.isFinite(options.maxPremSurplusX) ? options.maxPremSurplusX : 2.5;

  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];
  const mergedFields = new Map<FieldKey, ExtractedField>();
  const currencyVotes = new Map<string, number>();
  const allEvalErrors: Array<{ sheet: string; address: string; error: string }> = [];
  let treatyTower: ReinsuranceLayerRow[] = [];
  let primarySheetName = "Reinsurance & Cat XoL";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Untitled Reinsurance Pack";
  let sourceKind: "xlsx" | "pdf" | "none" = "none";

  const addCurrencyVote = (ccy: string | undefined, weight = 1) => {
    if (!ccy) return;
    const u = ccy.toUpperCase();
    currencyVotes.set(u, (currencyVotes.get(u) ?? 0) + weight);
  };

  const upsertField = (key: FieldKey, ef: ExtractedField) => {
    const prev = mergedFields.get(key);
    if (!prev || ef.score > prev.score) mergedFields.set(key, ef);
  };

  const ingestXlsx = (wb: XlsxWorkbookModel) => {
    sourceKind = "xlsx";
    sourceName = wb.fileName;

    const scoredSheets = wb.sheets.map((s) => ({ sheet: s, score: scoreSheetForReins(s) }));
    const hasExplicitSheet = scoredSheets.some((x) => EXPLICIT_REINS_SHEET_RE.test(x.sheet.name));
    const candidateSheets = scoredSheets
      .filter((x) => (hasExplicitSheet ? EXPLICIT_REINS_SHEET_RE.test(x.sheet.name) || x.score >= 15 : x.score >= 10))
      .sort((a, b) => b.score - a.score);
    const sheetsToScan = candidateSheets.length > 0 ? candidateSheets : scoredSheets.filter((x) => x.score > 0);
    if (sheetsToScan[0]) primarySheetName = sheetsToScan[0].sheet.name;

    for (const { sheet, score: sheetScore } of sheetsToScan) {
      let sheetScale = 1;
      let sheetCcy: string | undefined;
      for (const c of sheet.cells.values()) {
        const cv = getCellValue(c);
        if (c.row <= 8 && typeof cv === "string") {
          const b = detectReinsBannerScale(cv);
          if (b.multiplier > sheetScale) sheetScale = b.multiplier;
          if (b.currency && !sheetCcy) sheetCcy = b.currency;
        }
        const cerr = getCellError(c);
        if (cerr) allEvalErrors.push({ sheet: sheet.name, address: c.address, error: cerr });
      }
      if (sheetCcy) addCurrencyVote(sheetCcy, 3);

      if (treatyTower.length === 0) {
        const tower = extractTreatyTowerFromSheet(sheet, sheetScale);
        if (tower.length > 0) treatyTower = tower;
      }

      const byRow = new Map<number, XlsxCellModel[]>();
      for (const c of sheet.cells.values()) {
        const list = byRow.get(c.row) ?? [];
        list.push(c);
        byRow.set(c.row, list);
      }
      const noteCols = new Set<number>();
      for (const [colIdx, hdr] of sheet.headersByCol.entries()) {
        if (/^(?:note|notes|ref|refs|footnote|#|no\.?|id)$/i.test(hdr.trim())) noteCols.add(colIdx);
      }

      for (const cells of byRow.values()) {
        cells.sort((a, b) => a.col - b.col);
        for (let i = 0; i < cells.length; i++) {
          const labelCell = cells[i]!;
          const lv = getCellValue(labelCell);
          if (typeof lv !== "string") continue;
          const labelText = lv.replace(/\s+/g, " ").trim();
          const cls = classifyReinsLabel(labelText);
          if (!cls) continue;

          let valCell: XlsxCellModel | undefined;
          let numInfo: { value: number; isPctFormat: boolean; isBpsFormat: boolean } | null = null;
          for (let j = i + 1; j < cells.length; j++) {
            const cand = cells[j]!;
            if (noteCols.has(cand.col)) continue;
            if (cand.isZeroDash || (typeof getCellValue(cand) === "string" && /^[-–—]+$/.test(String(getCellValue(cand)).trim()))) {
              break;
            }
            const parsed = getNumericCell(cand);
            if (!parsed) continue;
            valCell = cand;
            numInfo = parsed;
            break;
          }
          if (!valCell || !numInfo) continue;

          const vcv = getCellValue(valCell);
          const rawStr = typeof vcv === "string" ? vcv : undefined;
          const rowCcy =
            detectCurrencyFromText(labelText) ??
            (rawStr ? detectCurrencyFromText(rawStr) : undefined) ??
            (valCell.numFmt ? detectCurrencyFromText(valCell.numFmt) : undefined);
          if (rowCcy) addCurrencyVote(rowCcy, 2);

          let finalVal = numInfo.value;
          if (!SCALAR_NON_MONEY_FIELDS.has(cls.key)) {
            const inlineScale = detectInlineScale(labelText);
            const effScale = inlineScale > 0 ? inlineScale : sheetScale;
            if (!valCell.inlineSuffixScaled && !(rawStr && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(rawStr))) {
              finalVal *= effScale;
            }
          } else if (PCT_FIELDS.has(cls.key)) {
            finalVal = normalizePctValue(numInfo.value, numInfo.isPctFormat, cls.isBpsLabel, rawStr, numInfo.isBpsFormat);
          }

          upsertField(cls.key, {
            value: finalVal,
            rawIsPctFormat: numInfo.isPctFormat,
            rawIsPctLabel: /%|\bpct\b|\bpercent\b/i.test(labelText),
            rawIsBpsLabel: cls.isBpsLabel || numInfo.isBpsFormat,
            ref: { sheet: sheet.name, address: valCell.address, label: labelText, sourceKind: "xlsx" },
            score: sheetScore + cls.priority,
          });
        }
      }
    }
  };

  const ingestPdf = (pdf: PdfExtractionResult) => {
    sourceKind = "pdf";
    sourceName = pdf.fileName;
    primarySheetName = "Page 1";

    let docScale = 1;
    for (const tbl of pdf.tables) {
      const b = detectReinsBannerScale([tbl.title, tbl.bannerText ?? ""].join(" "));
      const tScale = Math.max(b.multiplier, Number(tbl.bannerScale) || 1);
      if (tScale > docScale) docScale = tScale;
      if (b.currency) addCurrencyVote(b.currency, 3);
    }

    treatyTower = extractTreatyTowerFromPdf(pdf, docScale);

    for (let tblIdx = 0; tblIdx < pdf.tables.length; tblIdx++) {
      const tbl = pdf.tables[tblIdx]!;
      let tblScale = Math.max(docScale, Number(tbl.bannerScale) || 1);
      const tb = detectReinsBannerScale([tbl.title, tbl.bannerText ?? "", ...tbl.headers].join(" "));
      if (tb.multiplier > 1) tblScale = tb.multiplier;
      if (tb.currency) addCurrencyVote(tb.currency, 2);

      for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
        const r = tbl.rows[rIdx]!;
        const cls = classifyReinsLabel(r.label);
        if (!cls) continue;
        const firstCell = r.cells.find((c) => {
          if (c.parsed.isZeroDash || /^(?:[-–—]+|n\/a|na)$/i.test(c.rawText.trim())) return false;
          const p = parseInlineNumericValue(c.rawText);
          return p !== undefined || Number.isFinite(Number(c.parsed.valueMicro));
        });
        if (!firstCell) continue;
        const parsed = parseInlineNumericValue(firstCell.rawText);
        let val = parsed ? parsed.value : Number(firstCell.parsed.valueMicro) / 1_000_000;
        if (!Number.isFinite(val)) continue;
        const rowCcy = detectCurrencyFromText(r.label) ?? parsed?.ccy ?? firstCell.parsed.currency;
        if (rowCcy) addCurrencyVote(rowCcy, 2);

        if (!SCALAR_NON_MONEY_FIELDS.has(cls.key)) {
          const inlineScale = detectInlineScale(r.label);
          const effScale = inlineScale > 0 ? inlineScale : tblScale;
          if (inlineScale > 0 && firstCell.scaleSource === "banner") {
            val = (parsed ? parsed.value : Number(firstCell.parsed.displayedValueMicro) / 1_000_000) * inlineScale;
          } else if (firstCell.scaleSource !== "none") {
            val = Number(firstCell.parsed.valueMicro) / 1_000_000;
          } else if (!(parsed && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(firstCell.rawText))) {
            val *= effScale;
          }
        } else if (PCT_FIELDS.has(cls.key)) {
          const isCellPct = Boolean(parsed?.isPct || firstCell.parsed.isPercent);
          if ((cls.isBpsLabel || parsed?.isBps || firstCell.parsed.isBps) && !isCellPct) val = val / 100;
        }
        upsertField(cls.key, {
          value: val,
          rawIsPctFormat: Boolean(parsed?.isPct || firstCell.parsed.isPercent),
          rawIsPctLabel: /%|\bpct\b|\bpercent\b/i.test(r.label),
          rawIsBpsLabel: cls.isBpsLabel || Boolean(parsed?.isBps || firstCell.parsed.isBps),
          ref: { sheet: `Page ${tbl.page}`, address: `T${tblIdx + 1}R${rIdx + 1}C${firstCell.colIndex + 1}`, label: r.label, sourceKind: "pdf" },
          score: 20 + cls.priority,
        });
      }
    }

    for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
      const nc = pdf.narrativeClaims[ni]!;
      if (nc.parsed.isZeroDash) continue;
      const cls = classifyReinsLabel(nc.label);
      if (!cls) continue;
      // RT139-12: Use displayedValueMicro for non-monetary scalar narrative claims so banner scale never inflates ratios/years/multiples!
      let val = Number(SCALAR_NON_MONEY_FIELDS.has(cls.key) ? nc.parsed.displayedValueMicro : nc.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(val)) continue;
      const rowCcy = detectCurrencyFromText(nc.label) ?? nc.parsed.currency;
      if (rowCcy) addCurrencyVote(rowCcy, 2);
      if (PCT_FIELDS.has(cls.key) && (cls.isBpsLabel || nc.parsed.isBps) && !nc.parsed.isPercent) val = val / 100;
      upsertField(cls.key, {
        value: val,
        rawIsPctFormat: nc.parsed.isPercent,
        rawIsPctLabel: /%|\bpct\b|\bpercent\b/i.test(nc.label),
        rawIsBpsLabel: cls.isBpsLabel || nc.parsed.isBps,
        ref: { sheet: `Page ${nc.page}`, address: `N${ni + 1}`, label: nc.label, sourceKind: "pdf" },
        score: 12 + cls.priority,
      });
    }
  };

  if (input.xlsxModel) ingestXlsx(input.xlsxModel);
  const hasStrongXlsx = Array.from(mergedFields.keys()).some((k) => STRONG_REINS_ANCHORS.has(k));
  const hasXlsxAnchors = (mergedFields.size >= 2 && hasStrongXlsx) || treatyTower.length >= 2;
  if (!hasXlsxAnchors && input.pdfModel) {
    mergedFields.clear();
    currencyVotes.clear();
    allEvalErrors.length = 0;
    warnings.length = 0;
    treatyTower = [];
    ingestPdf(input.pdfModel);
  } else if (hasXlsxAnchors && input.pdfModel) {
    warnings.push(`Audited primary XLSX workbook (${sourceName}); companion PDF (${input.pdfModel.fileName}) was not merged into scalar Reinsurance totals.`);
  }

  const hasStrongAnchor = Array.from(mergedFields.keys()).some((k) => STRONG_REINS_ANCHORS.has(k));
  const hasAnchorSignals =
    (mergedFields.size >= 2 && hasStrongAnchor) ||
    treatyTower.length >= 2 ||
    (hasStrongAnchor && allEvalErrors.length > 0);

  let currency = options.currency?.trim().toUpperCase() || "";
  if (!currency) {
    let bestCcy = "USD";
    let bestVotes = 0;
    for (const [ccy, votes] of currencyVotes.entries()) {
      if (votes > bestVotes) {
        bestVotes = votes;
        bestCcy = ccy;
      }
    }
    currency = bestCcy;
  }

  if (!hasAnchorSignals) {
    warnings.push(
      "No Institutional Reinsurance Treaty, Catastrophe Excess-of-Loss (XoL), Probable Maximum Loss (PML), Combined Ratio, or Solvency II SCR / NAIC RBC anchors were detected.",
    );
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, layerCount: 0, reinsScore: 0, reinsGrade: "F" },
      checks: [],
      treatyTower: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => mergedFields.get(k)?.value;
  const getRef = (k: FieldKey): ReinsuranceCellRef[] => {
    const f = mergedFields.get(k);
    return f ? [f.ref] : [];
  };
  const dedupeRefs = (refs: ReinsuranceCellRef[]): ReinsuranceCellRef[] => {
    const seen = new Set<string>();
    const out: ReinsuranceCellRef[] = [];
    for (const r of refs) {
      const k = `${r.sourceKind ?? "xlsx"}:${r.sheet}!${r.address}`;
      if (!seen.has(k)) {
        seen.add(k);
        out.push(r);
      }
    }
    return out;
  };

  const checks: ReinsuranceAuditCheck[] = [];
  let seq = 0;
  let criticalBreach = false;
  const pushCheck = (
    kind: ReinsuranceCheckKind,
    category: string,
    title: string,
    unit: ReinsuranceAuditCheck["unit"],
    status: "PASS" | "WARNING" | "FAIL",
    detail: string,
    refs: ReinsuranceCellRef[],
    expectedValue?: number,
    actualValue?: number,
    isCritical = false,
  ) => {
    seq++;
    if (status === "FAIL" && isCritical) criticalBreach = true;
    const variance =
      expectedValue !== undefined && actualValue !== undefined && Number.isFinite(expectedValue) && Number.isFinite(actualValue)
        ? actualValue - expectedValue
        : undefined;
    checks.push({
      id: `RE-${String(seq).padStart(2, "0")}`,
      kind,
      sheetName: refs[0]?.sheet ?? primarySheetName,
      category,
      title,
      expectedValue,
      actualValue,
      variance,
      unit,
      currency,
      status,
      severity: status === "PASS" ? "GREEN" : status === "WARNING" ? "AMBER" : "RED",
      detail,
      refs: dedupeRefs(refs),
    });
  };

  // 0. Formula Integrity Gate
  if (allEvalErrors.length > 0) {
    const first = allEvalErrors.slice(0, 6);
    pushCheck(
      "REINS_EVAL_ERROR",
      "Formula Integrity Gate",
      "Spreadsheet Formula Error Gate (Zero #DIV/0! / #VALUE! / #REF!)",
      "MULT",
      "FAIL",
      `Detected ${allEvalErrors.length} spreadsheet formula evaluation error(s) on Reinsurance sheet(s): ${first.map((e) => `${e.sheet}!${e.address} (${e.error})`).join(", ")}.`,
      first.map((e) => ({ sheet: e.sheet, address: e.address, label: e.error, sourceKind: "xlsx" })),
      0,
      allEvalErrors.length,
      true,
    );
  }

  const grossWrittenPremium = getVal("grossWrittenPremium");
  const cededWrittenPremium = getVal("cededWrittenPremium");
  const netWrittenPremium = getVal("netWrittenPremium");
  const retentionRatioPct = getVal("retentionRatioPct");
  const cessionRatioPct = getVal("cessionRatioPct");
  const grossEarnedPremium = getVal("grossEarnedPremium");
  const cededEarnedPremium = getVal("cededEarnedPremium");
  const netEarnedPremium = getVal("netEarnedPremium");
  const changeInUpr = getVal("changeInUpr");
  const cedingCommissionRatePct = getVal("cedingCommissionRatePct");
  const cedingCommission = getVal("cedingCommission");

  const netIncurredLosses = getVal("netIncurredLosses");
  const netUnderwritingExpenses = getVal("netUnderwritingExpenses");
  const underwritingIncome = getVal("underwritingIncome");
  const lossRatioPct = getVal("lossRatioPct");
  const attritionalLossRatioPct = getVal("attritionalLossRatioPct");
  const catLossRatioPct = getVal("catLossRatioPct");
  const pydLossRatioPct = getVal("pydLossRatioPct");
  const expenseRatioPct = getVal("expenseRatioPct");
  const combinedRatioPct = getVal("combinedRatioPct");
  const caseReserves = getVal("caseReserves");
  const ibnrReserves = getVal("ibnrReserves");
  const totalLossReserves = getVal("totalLossReserves");
  const ibnrSharePct = getVal("ibnrSharePct");

  const grossPml = getVal("grossPml");
  const cededCatRecovery = getVal("cededCatRecovery");
  const netPml = getVal("netPml");
  const netPmlSurplusPct = getVal("netPmlSurplusPct");
  const catTowerLimit = getVal("catTowerLimit");
  const catTowerPremium = getVal("catTowerPremium");
  const blendedRolPct = getVal("blendedRolPct");
  const paybackPeriodYrs = getVal("paybackPeriodYrs");

  const statutorySurplus = getVal("statutorySurplus");
  const eligibleOwnFunds = getVal("eligibleOwnFunds");
  const solvencyCapitalReq = getVal("solvencyCapitalReq");
  const scrRatioPct = getVal("scrRatioPct");
  const totalAdjustedCapital = getVal("totalAdjustedCapital");
  const aclRbc = getVal("aclRbc");
  const rbcRatioPct = getVal("rbcRatioPct");
  const premiumToSurplusX = getVal("premiumToSurplusX");
  const reserveToSurplusX = getVal("reserveToSurplusX");

  const scaleAnchor = Math.max(
    Math.abs(grossWrittenPremium ?? 0),
    Math.abs(netEarnedPremium ?? 0),
    Math.abs(statutorySurplus ?? 0),
    Math.abs(eligibleOwnFunds ?? 0),
    1,
  );
  const moneyTol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : Math.max(1000, scaleAnchor * 0.001);
  const pctTol = 0.08;

  // RT139-03: Comprehensive non-negative domain guards (reserves, losses, expenses, recoveries, capital & premiums)
  const nonNegChecks: Array<[FieldKey, string, number | undefined, ReinsuranceCheckKind]> = [
    ["grossWrittenPremium", "Gross Written Premium (GWP)", grossWrittenPremium, "REINS_UNDERWRITING"],
    ["netWrittenPremium", "Net Written Premium (NWP)", netWrittenPremium, "REINS_UNDERWRITING"],
    ["netEarnedPremium", "Net Earned Premium (NEP)", netEarnedPremium, "REINS_UNDERWRITING"],
    ["netIncurredLosses", "Net Incurred Losses", netIncurredLosses, "REINS_UNDERWRITING"],
    ["netUnderwritingExpenses", "Net Underwriting Expenses", netUnderwritingExpenses, "REINS_UNDERWRITING"],
    ["caseReserves", "Case Reserves", caseReserves, "REINS_UNDERWRITING"],
    ["ibnrReserves", "IBNR Reserves", ibnrReserves, "REINS_UNDERWRITING"],
    ["totalLossReserves", "Total Loss Reserves", totalLossReserves, "REINS_UNDERWRITING"],
    ["grossPml", "Gross PML", grossPml, "REINS_CAT_XOL_PML"],
    ["cededCatRecovery", "Ceded Catastrophe Recovery", cededCatRecovery, "REINS_CAT_XOL_PML"],
    ["netPml", "Net PML", netPml, "REINS_CAT_XOL_PML"],
    ["catTowerLimit", "Cat XoL Tower Limit", catTowerLimit, "REINS_CAT_XOL_PML"],
    ["statutorySurplus", "Statutory Surplus", statutorySurplus, "REINS_STAT_CAPITAL"],
    ["solvencyCapitalReq", "Solvency Capital Requirement (SCR)", solvencyCapitalReq, "REINS_STAT_CAPITAL"],
    ["aclRbc", "NAIC ACL RBC", aclRbc, "REINS_STAT_CAPITAL"],
  ];
  for (const [k, lbl, v, ck] of nonNegChecks) {
    if (v !== undefined && v < 0) {
      pushCheck(
        ck,
        "Input Domain Integrity",
        `Non-Negative Domain Guard (${lbl})`,
        "MONEY",
        "FAIL",
        `${lbl} is reported as negative (${formatReinsMoney(v, currency)}), violating actuarial domain constraints.`,
        getRef(k),
        0,
        v,
        true,
      );
    }
  }

  // ── 1. Underwriting Volume & Cession Bridge ──
  const absCededWp = cededWrittenPremium !== undefined ? Math.abs(cededWrittenPremium) : undefined;
  const resolvedNwp =
    netWrittenPremium ?? (grossWrittenPremium !== undefined && absCededWp !== undefined ? grossWrittenPremium - absCededWp : undefined);
  if (grossWrittenPremium !== undefined && absCededWp !== undefined && netWrittenPremium !== undefined) {
    const expNwp = grossWrittenPremium - absCededWp;
    const diff = Math.abs(netWrittenPremium - expNwp);
    pushCheck(
      "REINS_UNDERWRITING",
      "Underwriting & Cession Bridge",
      "Net Written Premium Bridge (GWP − Ceded Written)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected NWP ${formatReinsMoney(expNwp, currency)} (${formatReinsMoney(grossWrittenPremium, currency)} − ${formatReinsMoney(absCededWp, currency)}) vs Reported ${formatReinsMoney(netWrittenPremium, currency)}.`,
      [...getRef("grossWrittenPremium"), ...getRef("cededWrittenPremium"), ...getRef("netWrittenPremium")],
      expNwp,
      netWrittenPremium,
      diff > moneyTol * 5,
    );
  }

  let resolvedRetPct = retentionRatioPct;
  if ((retentionRatioPct !== undefined || cessionRatioPct !== undefined) && grossWrittenPremium !== undefined && grossWrittenPremium <= 0) {
    pushCheck(
      "REINS_UNDERWRITING",
      "Underwriting & Cession Bridge",
      "GWP Ratio Denominator Guard (GWP > 0)",
      "MONEY",
      "FAIL",
      `Retention/Cession ratio is reported while Gross Written Premium (${formatReinsMoney(grossWrittenPremium, currency)}) is zero or negative.`,
      [...getRef("grossWrittenPremium"), ...getRef("retentionRatioPct"), ...getRef("cessionRatioPct")],
      1,
      grossWrittenPremium,
      true,
    );
  } else if (resolvedNwp !== undefined && grossWrittenPremium !== undefined && grossWrittenPremium > 0) {
    const expRet = (resolvedNwp / grossWrittenPremium) * 100;
    if (retentionRatioPct !== undefined) {
      const diff = Math.abs(retentionRatioPct - expRet);
      pushCheck(
        "REINS_UNDERWRITING",
        "Underwriting & Cession Bridge",
        "Premium Retention Ratio Proof (NWP / GWP)",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Retention Ratio ${expRet.toFixed(2)}% (${formatReinsMoney(resolvedNwp, currency)} / ${formatReinsMoney(grossWrittenPremium, currency)}) vs Reported ${retentionRatioPct.toFixed(2)}%.`,
        [...getRef("netWrittenPremium"), ...getRef("grossWrittenPremium"), ...getRef("retentionRatioPct")],
        expRet,
        retentionRatioPct,
        diff > 0.5,
      );
    } else {
      resolvedRetPct = expRet;
    }
  }

  let resolvedCessPct = cessionRatioPct;
  if (absCededWp !== undefined && grossWrittenPremium !== undefined && grossWrittenPremium > 0) {
    const expCess = (absCededWp / grossWrittenPremium) * 100;
    if (cessionRatioPct !== undefined) {
      const diff = Math.abs(cessionRatioPct - expCess);
      pushCheck(
        "REINS_UNDERWRITING",
        "Underwriting & Cession Bridge",
        "Reinsurance Cession Ratio Proof (Ceded / GWP)",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Cession Ratio ${expCess.toFixed(2)}% (${formatReinsMoney(absCededWp, currency)} / ${formatReinsMoney(grossWrittenPremium, currency)}) vs Reported ${cessionRatioPct.toFixed(2)}%.`,
        [...getRef("cededWrittenPremium"), ...getRef("grossWrittenPremium"), ...getRef("cessionRatioPct")],
        expCess,
        cessionRatioPct,
        diff > 0.5,
      );
    } else {
      resolvedCessPct = expCess;
    }
  }

  const absCededEp = cededEarnedPremium !== undefined ? Math.abs(cededEarnedPremium) : undefined;
  const resolvedNep =
    netEarnedPremium ??
    (grossEarnedPremium !== undefined && absCededEp !== undefined
      ? grossEarnedPremium - absCededEp
      : resolvedNwp !== undefined && changeInUpr !== undefined
        ? resolvedNwp - changeInUpr
        : undefined);
  if (grossEarnedPremium !== undefined && absCededEp !== undefined && netEarnedPremium !== undefined) {
    const expNep = grossEarnedPremium - absCededEp;
    const diff = Math.abs(netEarnedPremium - expNep);
    pushCheck(
      "REINS_UNDERWRITING",
      "Underwriting & Cession Bridge",
      "Net Earned Premium Bridge (GEP − Ceded Earned)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected NEP ${formatReinsMoney(expNep, currency)} (${formatReinsMoney(grossEarnedPremium, currency)} − ${formatReinsMoney(absCededEp, currency)}) vs Reported ${formatReinsMoney(netEarnedPremium, currency)}.`,
      [...getRef("grossEarnedPremium"), ...getRef("cededEarnedPremium"), ...getRef("netEarnedPremium")],
      expNep,
      netEarnedPremium,
      diff > moneyTol * 5,
    );
  } else if (resolvedNwp !== undefined && changeInUpr !== undefined && netEarnedPremium !== undefined) {
    const expNep = resolvedNwp - changeInUpr;
    const diff = Math.abs(netEarnedPremium - expNep);
    pushCheck(
      "REINS_UNDERWRITING",
      "Underwriting & Cession Bridge",
      "Net Earned Premium UPR Roll-Forward (NWP − ΔUPR)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected NEP ${formatReinsMoney(expNep, currency)} (${formatReinsMoney(resolvedNwp, currency)} − ${formatReinsMoney(changeInUpr, currency)}) vs Reported ${formatReinsMoney(netEarnedPremium, currency)}.`,
      [...getRef("netWrittenPremium"), ...getRef("changeInUpr"), ...getRef("netEarnedPremium")],
      expNep,
      netEarnedPremium,
      diff > moneyTol * 5,
    );
  }

  if (absCededWp !== undefined && cedingCommissionRatePct !== undefined && cedingCommission !== undefined) {
    // RT139-13: Scope Ceding Commission proof when non-proportional XoL layers are present alongside/without Quota-Share!
    const qsTowerPrem = treatyTower
      .filter((r) => r.treatyType === "QUOTA_SHARE" && r.premium !== undefined)
      .reduce((s, r) => s + Math.abs(r.premium!), 0);
    const hasNonPropTower = treatyTower.some((r) => r.treatyType === "CAT_XOL" || r.treatyType === "PER_RISK_XOL" || r.treatyType === "AGG_STOP_LOSS");
    const commBase = qsTowerPrem > 0 ? qsTowerPrem : absCededWp;
    const expComm = commBase * (cedingCommissionRatePct / 100);
    const diff = Math.abs(Math.abs(cedingCommission) - expComm);
    const mixedFallback = qsTowerPrem === 0 && hasNonPropTower && diff > moneyTol;
    pushCheck(
      "REINS_UNDERWRITING",
      "Underwriting & Cession Bridge",
      "Quota-Share Ceding Commission Proof (Ceded WP × Comm Rate)",
      "MONEY",
      diff <= moneyTol ? "PASS" : mixedFallback ? "WARNING" : "FAIL",
      mixedFallback
        ? `Ceding Commission (${formatReinsMoney(Math.abs(cedingCommission), currency)}) differs from Total CWP × ${cedingCommissionRatePct.toFixed(2)}% (${formatReinsMoney(expComm, currency)}); total CWP includes non-proportional XoL treaties that do not pay ceding commission.`
        : `Expected Ceding Commission ${formatReinsMoney(expComm, currency)} (${formatReinsMoney(commBase, currency)} × ${cedingCommissionRatePct.toFixed(2)}%) vs Reported ${formatReinsMoney(Math.abs(cedingCommission), currency)}.`,
      [...getRef("cededWrittenPremium"), ...getRef("cedingCommissionRatePct"), ...getRef("cedingCommission")],
      expComm,
      Math.abs(cedingCommission),
      !mixedFallback && diff > moneyTol * 5,
    );
  }

  // ── 2. Underwriting Profitability, Combined Ratio & Loss Reserves ──
  const absLosses = netIncurredLosses !== undefined && netIncurredLosses >= 0 ? netIncurredLosses : undefined;
  const absExpenses = netUnderwritingExpenses !== undefined && netUnderwritingExpenses >= 0 ? netUnderwritingExpenses : undefined;
  if ((lossRatioPct !== undefined || expenseRatioPct !== undefined) && resolvedNep !== undefined && resolvedNep <= 0) {
    pushCheck(
      "REINS_UNDERWRITING",
      "Combined Ratio & Reserves",
      "NEP Ratio Denominator Guard (NEP > 0)",
      "MONEY",
      "FAIL",
      `Loss/Expense ratio is reported while Net Earned Premium (${formatReinsMoney(resolvedNep, currency)}) is zero or negative.`,
      [...getRef("netEarnedPremium"), ...getRef("lossRatioPct"), ...getRef("expenseRatioPct")],
      1,
      resolvedNep,
      true,
    );
  }
  let resolvedLossRatio = lossRatioPct;
  if (absLosses !== undefined && resolvedNep !== undefined && resolvedNep > 0) {
    const expLr = (absLosses / resolvedNep) * 100;
    if (lossRatioPct !== undefined) {
      const diff = Math.abs(lossRatioPct - expLr);
      pushCheck(
        "REINS_UNDERWRITING",
        "Combined Ratio & Reserves",
        "Net Loss & LAE Ratio Proof (Net Incurred Losses / NEP)",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Loss Ratio ${expLr.toFixed(2)}% (${formatReinsMoney(absLosses, currency)} / ${formatReinsMoney(resolvedNep, currency)}) vs Reported ${lossRatioPct.toFixed(2)}%.`,
        [...getRef("netIncurredLosses"), ...getRef("netEarnedPremium"), ...getRef("lossRatioPct")],
        expLr,
        lossRatioPct,
        diff > 0.5,
      );
    } else {
      resolvedLossRatio = expLr;
    }
  }

  if (attritionalLossRatioPct !== undefined && catLossRatioPct !== undefined && resolvedLossRatio !== undefined) {
    const expTotalLr = attritionalLossRatioPct + catLossRatioPct + (pydLossRatioPct ?? 0);
    const diff = Math.abs(resolvedLossRatio - expTotalLr);
    pushCheck(
      "REINS_UNDERWRITING",
      "Combined Ratio & Reserves",
      "Loss Ratio Actuarial Decomposition (Attritional + Cat + PYD)",
      "PCT",
      diff <= pctTol ? "PASS" : "FAIL",
      `Expected Total Loss Ratio ${expTotalLr.toFixed(2)}% (Attritional ${attritionalLossRatioPct.toFixed(2)}% + Cat ${catLossRatioPct.toFixed(2)}%${pydLossRatioPct !== undefined ? ` + PYD ${pydLossRatioPct.toFixed(2)}%` : ""}) vs Reported ${resolvedLossRatio.toFixed(2)}%.`,
      [...getRef("attritionalLossRatioPct"), ...getRef("catLossRatioPct"), ...getRef("pydLossRatioPct"), ...getRef("lossRatioPct")],
      expTotalLr,
      resolvedLossRatio,
      diff > 0.5,
    );
  }

  let resolvedExpRatio = expenseRatioPct;
  if (absExpenses !== undefined && resolvedNep !== undefined && resolvedNep > 0) {
    const expEr = (absExpenses / resolvedNep) * 100;
    if (expenseRatioPct !== undefined) {
      const diff = Math.abs(expenseRatioPct - expEr);
      pushCheck(
        "REINS_UNDERWRITING",
        "Combined Ratio & Reserves",
        "Net Underwriting Expense Ratio Proof (Net UW Expenses / NEP)",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Expense Ratio ${expEr.toFixed(2)}% (${formatReinsMoney(absExpenses, currency)} / ${formatReinsMoney(resolvedNep, currency)}) vs Reported ${expenseRatioPct.toFixed(2)}%.`,
        [...getRef("netUnderwritingExpenses"), ...getRef("netEarnedPremium"), ...getRef("expenseRatioPct")],
        expEr,
        expenseRatioPct,
        diff > 0.5,
      );
    } else {
      resolvedExpRatio = expEr;
    }
  }

  let resolvedCombRatio = combinedRatioPct;
  if (resolvedLossRatio !== undefined && resolvedExpRatio !== undefined) {
    const expCr = resolvedLossRatio + resolvedExpRatio;
    if (combinedRatioPct !== undefined) {
      const diff = Math.abs(combinedRatioPct - expCr);
      pushCheck(
        "REINS_UNDERWRITING",
        "Combined Ratio & Reserves",
        "Combined Ratio Identity (Loss Ratio + Expense Ratio)",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Combined Ratio ${expCr.toFixed(2)}% (${resolvedLossRatio.toFixed(2)}% + ${resolvedExpRatio.toFixed(2)}%) vs Reported ${combinedRatioPct.toFixed(2)}%.`,
        [...getRef("lossRatioPct"), ...getRef("expenseRatioPct"), ...getRef("combinedRatioPct")],
        expCr,
        combinedRatioPct,
        diff > 0.5,
      );
    } else {
      resolvedCombRatio = expCr;
    }
  }

  if (resolvedCombRatio !== undefined) {
    const failCap = Math.max(105, maxCombinedRatioPct + 7);
    const isFail = resolvedCombRatio > failCap;
    const status = isFail ? "FAIL" : resolvedCombRatio > maxCombinedRatioPct ? "WARNING" : "PASS";
    pushCheck(
      "REINS_UNDERWRITING",
      "Combined Ratio & Reserves",
      `Underwriting Combined Ratio Profitability Cap (<= ${maxCombinedRatioPct.toFixed(1)}%)`,
      "PCT",
      status,
      `Combined Ratio is ${resolvedCombRatio.toFixed(2)}% vs underwriting discipline cap ${maxCombinedRatioPct.toFixed(1)}% (FAIL > ${failCap.toFixed(1)}%).`,
      getRef("combinedRatioPct").length > 0 ? getRef("combinedRatioPct") : [...getRef("lossRatioPct"), ...getRef("expenseRatioPct")],
      maxCombinedRatioPct,
      resolvedCombRatio,
      isFail,
    );
  }

  const resolvedUwIncome =
    underwritingIncome ??
    (resolvedNep !== undefined && absLosses !== undefined && absExpenses !== undefined ? resolvedNep - absLosses - absExpenses : undefined);
  if (resolvedNep !== undefined && absLosses !== undefined && absExpenses !== undefined && underwritingIncome !== undefined) {
    const expUw = resolvedNep - absLosses - absExpenses;
    const diff = Math.abs(underwritingIncome - expUw);
    pushCheck(
      "REINS_UNDERWRITING",
      "Combined Ratio & Reserves",
      "Underwriting Income Bridge (NEP − Net Losses − Net UW Expenses)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Underwriting Income ${formatReinsMoney(expUw, currency)} vs Reported ${formatReinsMoney(underwritingIncome, currency)}.`,
      [...getRef("netEarnedPremium"), ...getRef("netIncurredLosses"), ...getRef("netUnderwritingExpenses"), ...getRef("underwritingIncome")],
      expUw,
      underwritingIncome,
      diff > moneyTol * 5,
    );
  }

  const resolvedTotalReserves =
    totalLossReserves ?? (caseReserves !== undefined && ibnrReserves !== undefined ? caseReserves + ibnrReserves : undefined);
  if (caseReserves !== undefined && ibnrReserves !== undefined && totalLossReserves !== undefined) {
    const expRes = caseReserves + ibnrReserves;
    const diff = Math.abs(totalLossReserves - expRes);
    pushCheck(
      "REINS_UNDERWRITING",
      "Combined Ratio & Reserves",
      "Total Loss Reserves Identity (Case Reserves + IBNR)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Total Loss Reserves ${formatReinsMoney(expRes, currency)} (Case ${formatReinsMoney(caseReserves, currency)} + IBNR ${formatReinsMoney(ibnrReserves, currency)}) vs Reported ${formatReinsMoney(totalLossReserves, currency)}.`,
      [...getRef("caseReserves"), ...getRef("ibnrReserves"), ...getRef("totalLossReserves")],
      expRes,
      totalLossReserves,
      diff > moneyTol * 5,
    );
  }

  let resolvedIbnrShare = ibnrSharePct;
  if (ibnrReserves !== undefined && resolvedTotalReserves !== undefined && resolvedTotalReserves > 0) {
    const expIbnrPct = (ibnrReserves / resolvedTotalReserves) * 100;
    if (ibnrSharePct !== undefined) {
      const diff = Math.abs(ibnrSharePct - expIbnrPct);
      pushCheck(
        "REINS_UNDERWRITING",
        "Combined Ratio & Reserves",
        "IBNR Reserve Share Proof (IBNR / Total Loss Reserves)",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected IBNR Share ${expIbnrPct.toFixed(2)}% (${formatReinsMoney(ibnrReserves, currency)} / ${formatReinsMoney(resolvedTotalReserves, currency)}) vs Reported ${ibnrSharePct.toFixed(2)}%.`,
        [...getRef("ibnrReserves"), ...getRef("totalLossReserves"), ...getRef("ibnrSharePct")],
        expIbnrPct,
        ibnrSharePct,
        diff > 0.5,
      );
    } else {
      resolvedIbnrShare = expIbnrPct;
    }
  }

  // ── 3. Catastrophe Excess-of-Loss (XoL) Layering, RoL & PML ──
  const absCatRec = cededCatRecovery !== undefined && cededCatRecovery >= 0 ? cededCatRecovery : undefined;
  const resolvedNetPml = netPml ?? (grossPml !== undefined && absCatRec !== undefined ? grossPml - absCatRec : undefined);
  // RT139-02: Over-recovery guard (Ceded Cat Recovery cannot exceed Gross PML) & resolvedNetPml non-negative check!
  if (grossPml !== undefined && grossPml >= 0 && absCatRec !== undefined && absCatRec > grossPml + moneyTol) {
    pushCheck(
      "REINS_CAT_XOL_PML",
      "Catastrophe XoL & PML",
      "Catastrophe Recovery Cap Guard (Ceded Recovery <= Gross PML)",
      "MONEY",
      "FAIL",
      `Impossible catastrophe over-recovery: Ceded Cat Recovery (${formatReinsMoney(absCatRec, currency)}) exceeds Gross PML (${formatReinsMoney(grossPml, currency)}).`,
      [...getRef("grossPml"), ...getRef("cededCatRecovery")],
      grossPml,
      absCatRec,
      true,
    );
  }
  if (netPml === undefined && resolvedNetPml !== undefined && resolvedNetPml < -moneyTol) {
    pushCheck(
      "REINS_CAT_XOL_PML",
      "Catastrophe XoL & PML",
      "Derived Net PML Non-Negative Domain Guard",
      "MONEY",
      "FAIL",
      `Derived Net PML (${formatReinsMoney(resolvedNetPml, currency)}) is negative because Ceded Cat Recovery exceeds Gross PML.`,
      [...getRef("grossPml"), ...getRef("cededCatRecovery")],
      0,
      resolvedNetPml,
      true,
    );
  }
  if (grossPml !== undefined && absCatRec !== undefined && netPml !== undefined) {
    const expNetPml = grossPml - absCatRec;
    const diff = Math.abs(netPml - expNetPml);
    pushCheck(
      "REINS_CAT_XOL_PML",
      "Catastrophe XoL & PML",
      "Net Catastrophe PML Bridge (Gross PML − Ceded Cat Recovery)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Net PML ${formatReinsMoney(expNetPml, currency)} (${formatReinsMoney(grossPml, currency)} − ${formatReinsMoney(absCatRec, currency)}) vs Reported ${formatReinsMoney(netPml, currency)}.`,
      [...getRef("grossPml"), ...getRef("cededCatRecovery"), ...getRef("netPml")],
      expNetPml,
      netPml,
      diff > moneyTol * 5,
    );
  }

  let resolvedPmlSurplusPct = netPmlSurplusPct;
  if (resolvedNetPml !== undefined && statutorySurplus !== undefined && statutorySurplus > 0) {
    const expPmlPct = (resolvedNetPml / statutorySurplus) * 100;
    if (netPmlSurplusPct !== undefined) {
      const diff = Math.abs(netPmlSurplusPct - expPmlPct);
      pushCheck(
        "REINS_CAT_XOL_PML",
        "Catastrophe XoL & PML",
        "Net PML % of Policyholders' Surplus Proof",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Net PML / Surplus ${expPmlPct.toFixed(2)}% (${formatReinsMoney(resolvedNetPml, currency)} / ${formatReinsMoney(statutorySurplus, currency)}) vs Reported ${netPmlSurplusPct.toFixed(2)}%.`,
        [...getRef("netPml"), ...getRef("statutorySurplus"), ...getRef("netPmlSurplusPct")],
        expPmlPct,
        netPmlSurplusPct,
        diff > 0.5,
      );
    } else {
      resolvedPmlSurplusPct = expPmlPct;
    }
  }
  if (resolvedPmlSurplusPct !== undefined) {
    const critical = resolvedPmlSurplusPct > Math.max(35, maxPmlSurplusPct * 1.5);
    const status = critical ? "FAIL" : resolvedPmlSurplusPct > maxPmlSurplusPct ? "WARNING" : "PASS";
    pushCheck(
      "REINS_CAT_XOL_PML",
      "Catastrophe XoL & PML",
      `Catastrophe Net PML Risk Appetite Cap (<= ${maxPmlSurplusPct.toFixed(1)}% of Surplus)`,
      "PCT",
      status,
      `Net Catastrophe PML consumes ${resolvedPmlSurplusPct.toFixed(2)}% of Statutory Surplus vs risk appetite cap ${maxPmlSurplusPct.toFixed(1)}% (CRITICAL FAIL > ${Math.max(35, maxPmlSurplusPct * 1.5).toFixed(1)}%).`,
      getRef("netPmlSurplusPct").length > 0 ? getRef("netPmlSurplusPct") : [...getRef("netPml"), ...getRef("statutorySurplus")],
      maxPmlSurplusPct,
      resolvedPmlSurplusPct,
      critical,
    );
  }

  let resolvedBlendedRol = blendedRolPct;
  if (catTowerPremium !== undefined && catTowerLimit !== undefined && catTowerLimit > 0) {
    const expRol = (Math.abs(catTowerPremium) / catTowerLimit) * 100;
    if (blendedRolPct !== undefined) {
      const diff = Math.abs(blendedRolPct - expRol);
      pushCheck(
        "REINS_CAT_XOL_PML",
        "Catastrophe XoL & PML",
        "Blended Cat XoL Rate-on-Line Proof (Tower Premium / Tower Limit)",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Blended RoL ${expRol.toFixed(2)}% (${formatReinsMoney(Math.abs(catTowerPremium), currency)} / ${formatReinsMoney(catTowerLimit, currency)}) vs Reported ${blendedRolPct.toFixed(2)}%.`,
        [...getRef("catTowerPremium"), ...getRef("catTowerLimit"), ...getRef("blendedRolPct")],
        expRol,
        blendedRolPct,
        diff > 0.5,
      );
    } else {
      resolvedBlendedRol = expRol;
    }
  }
  if (paybackPeriodYrs !== undefined && resolvedBlendedRol !== undefined && resolvedBlendedRol > 0) {
    const expPayback = 100 / resolvedBlendedRol;
    const diff = Math.abs(paybackPeriodYrs - expPayback);
    pushCheck(
      "REINS_CAT_XOL_PML",
      "Catastrophe XoL & PML",
      "Cat XoL Payback Period Proof (100% / Rate-on-Line)",
      "YRS",
      diff <= Math.max(0.15, expPayback * 0.02) ? "PASS" : "FAIL",
      `Expected Payback Period ${expPayback.toFixed(2)} yrs (100 / ${resolvedBlendedRol.toFixed(2)}%) vs Reported ${paybackPeriodYrs.toFixed(2)} yrs.`,
      [...getRef("blendedRolPct"), ...getRef("paybackPeriodYrs")],
      expPayback,
      paybackPeriodYrs,
      diff > Math.max(0.5, expPayback * 0.1),
    );
  }

  // ── 4. Statutory Capital Adequacy (Solvency II SCR & NAIC RBC) ──
  // RT139-14: Zero/non-positive denominator guards for Statutory Surplus, SCR & NAIC ACL RBC!
  if (statutorySurplus !== undefined && statutorySurplus <= 0 && (netPmlSurplusPct !== undefined || premiumToSurplusX !== undefined || reserveToSurplusX !== undefined)) {
    pushCheck(
      "REINS_STAT_CAPITAL",
      "Statutory Capital (SCR / RBC)",
      "Statutory Surplus Denominator Guard (Surplus > 0)",
      "MONEY",
      "FAIL",
      `Surplus-based leverage/PML ratio is reported while Statutory Surplus (${formatReinsMoney(statutorySurplus, currency)}) is zero or negative.`,
      [...getRef("statutorySurplus"), ...getRef("netPmlSurplusPct"), ...getRef("premiumToSurplusX")],
      1,
      statutorySurplus,
      true,
    );
  }

  let resolvedScrPct = scrRatioPct;
  if (solvencyCapitalReq !== undefined && solvencyCapitalReq <= 0 && (eligibleOwnFunds !== undefined || scrRatioPct !== undefined)) {
    pushCheck(
      "REINS_STAT_CAPITAL",
      "Statutory Capital (SCR / RBC)",
      "Solvency II SCR Denominator Guard (SCR > 0)",
      "MONEY",
      "FAIL",
      `Solvency II SCR coverage cannot be certified while Solvency Capital Requirement (${formatReinsMoney(solvencyCapitalReq, currency)}) is zero or negative.`,
      [...getRef("solvencyCapitalReq"), ...getRef("eligibleOwnFunds"), ...getRef("scrRatioPct")],
      1,
      solvencyCapitalReq,
      true,
    );
    resolvedScrPct = undefined;
  } else if (eligibleOwnFunds !== undefined && solvencyCapitalReq !== undefined && solvencyCapitalReq > 0) {
    const expScr = (eligibleOwnFunds / solvencyCapitalReq) * 100;
    if (scrRatioPct !== undefined) {
      const diff = Math.abs(scrRatioPct - expScr);
      pushCheck(
        "REINS_STAT_CAPITAL",
        "Statutory Capital (SCR / RBC)",
        "Solvency II SCR Coverage Ratio Proof (Own Funds / SCR)",
        "PCT",
        diff <= 0.15 ? "PASS" : "FAIL",
        `Expected Solvency II SCR Ratio ${expScr.toFixed(2)}% (${formatReinsMoney(eligibleOwnFunds, currency)} / ${formatReinsMoney(solvencyCapitalReq, currency)}) vs Reported ${scrRatioPct.toFixed(2)}%.`,
        [...getRef("eligibleOwnFunds"), ...getRef("solvencyCapitalReq"), ...getRef("scrRatioPct")],
        expScr,
        scrRatioPct,
        diff > 1.0,
      );
    } else {
      resolvedScrPct = expScr;
    }
  }
  if (resolvedScrPct !== undefined) {
    const critical = resolvedScrPct < 100.0;
    const status = critical ? "FAIL" : resolvedScrPct < minScrPct ? "WARNING" : "PASS";
    pushCheck(
      "REINS_STAT_CAPITAL",
      "Statutory Capital (SCR / RBC)",
      `Solvency II SCR Regulatory Floor (>= ${minScrPct.toFixed(0)}%, Hard Floor 100%)`,
      "PCT",
      status,
      critical
        ? `REGULATORY INSOLVENCY BREACH: Solvency II SCR Ratio (${resolvedScrPct.toFixed(2)}%) falls below the 100% statutory intervention floor!`
        : `Solvency II SCR Coverage Ratio is ${resolvedScrPct.toFixed(2)}% vs board target ${minScrPct.toFixed(0)}%.`,
      getRef("scrRatioPct").length > 0 ? getRef("scrRatioPct") : [...getRef("eligibleOwnFunds"), ...getRef("solvencyCapitalReq")],
      critical ? 100 : minScrPct,
      resolvedScrPct,
      critical,
    );
  }

  let resolvedRbcPct = rbcRatioPct;
  if (aclRbc !== undefined && aclRbc <= 0 && (totalAdjustedCapital !== undefined || rbcRatioPct !== undefined)) {
    pushCheck(
      "REINS_STAT_CAPITAL",
      "Statutory Capital (SCR / RBC)",
      "NAIC ACL RBC Denominator Guard (ACL RBC > 0)",
      "MONEY",
      "FAIL",
      `NAIC RBC coverage cannot be certified while Authorized Control Level RBC (${formatReinsMoney(aclRbc, currency)}) is zero or negative.`,
      [...getRef("aclRbc"), ...getRef("totalAdjustedCapital"), ...getRef("rbcRatioPct")],
      1,
      aclRbc,
      true,
    );
    resolvedRbcPct = undefined;
  } else if (totalAdjustedCapital !== undefined && aclRbc !== undefined && aclRbc > 0) {
    const expRbc = (totalAdjustedCapital / aclRbc) * 100;
    if (rbcRatioPct !== undefined) {
      const diff = Math.abs(rbcRatioPct - expRbc);
      pushCheck(
        "REINS_STAT_CAPITAL",
        "Statutory Capital (SCR / RBC)",
        "NAIC RBC Ratio Proof (Total Adjusted Capital / ACL RBC)",
        "PCT",
        diff <= 0.2 ? "PASS" : "FAIL",
        `Expected NAIC RBC Ratio ${expRbc.toFixed(2)}% (${formatReinsMoney(totalAdjustedCapital, currency)} / ${formatReinsMoney(aclRbc, currency)}) vs Reported ${rbcRatioPct.toFixed(2)}%.`,
        [...getRef("totalAdjustedCapital"), ...getRef("aclRbc"), ...getRef("rbcRatioPct")],
        expRbc,
        rbcRatioPct,
        diff > 1.0,
      );
    } else {
      resolvedRbcPct = expRbc;
    }
  }
  if (resolvedRbcPct !== undefined) {
    const critical = resolvedRbcPct < 200.0;
    const status = critical ? "FAIL" : resolvedRbcPct < minRbcPct ? "WARNING" : "PASS";
    pushCheck(
      "REINS_STAT_CAPITAL",
      "Statutory Capital (SCR / RBC)",
      `NAIC RBC Capital Adequacy Floor (>= ${minRbcPct.toFixed(0)}%, CAL Breach < 200%)`,
      "PCT",
      status,
      critical
        ? `NAIC COMPANY ACTION LEVEL BREACH: RBC Ratio (${resolvedRbcPct.toFixed(2)}%) falls below 200% Company Action Level!`
        : `NAIC RBC Ratio is ${resolvedRbcPct.toFixed(2)}% vs rating-agency target ${minRbcPct.toFixed(0)}%.`,
      getRef("rbcRatioPct").length > 0 ? getRef("rbcRatioPct") : [...getRef("totalAdjustedCapital"), ...getRef("aclRbc")],
      critical ? 200 : minRbcPct,
      resolvedRbcPct,
      critical,
    );
  }

  let resolvedPremSurp = premiumToSurplusX;
  if (resolvedNwp !== undefined && statutorySurplus !== undefined && statutorySurplus > 0) {
    const expPs = resolvedNwp / statutorySurplus;
    if (premiumToSurplusX !== undefined) {
      const diff = Math.abs(premiumToSurplusX - expPs);
      pushCheck(
        "REINS_STAT_CAPITAL",
        "Statutory Capital (SCR / RBC)",
        "Premium-to-Surplus Leverage Proof (NWP / Statutory Surplus)",
        "MULT",
        diff <= 0.03 ? "PASS" : "FAIL",
        `Expected Premium-to-Surplus ${expPs.toFixed(2)}x (${formatReinsMoney(resolvedNwp, currency)} / ${formatReinsMoney(statutorySurplus, currency)}) vs Reported ${premiumToSurplusX.toFixed(2)}x.`,
        [...getRef("netWrittenPremium"), ...getRef("statutorySurplus"), ...getRef("premiumToSurplusX")],
        expPs,
        premiumToSurplusX,
        diff > 0.15,
      );
    } else {
      resolvedPremSurp = expPs;
    }
  }
  if (resolvedPremSurp !== undefined) {
    const failCap = Math.max(3.5, maxPremSurplusX + 1.0);
    const isFail = resolvedPremSurp > failCap;
    const status = isFail ? "FAIL" : resolvedPremSurp > maxPremSurplusX ? "WARNING" : "PASS";
    pushCheck(
      "REINS_STAT_CAPITAL",
      "Statutory Capital (SCR / RBC)",
      `IRIS Premium-to-Surplus Operating Leverage Cap (<= ${maxPremSurplusX.toFixed(2)}x)`,
      "MULT",
      status,
      `Premium-to-Surplus Leverage is ${resolvedPremSurp.toFixed(2)}x vs IRIS threshold ${maxPremSurplusX.toFixed(2)}x (FAIL > ${failCap.toFixed(2)}x).`,
      getRef("premiumToSurplusX").length > 0 ? getRef("premiumToSurplusX") : [...getRef("netWrittenPremium"), ...getRef("statutorySurplus")],
      maxPremSurplusX,
      resolvedPremSurp,
      isFail,
    );
  }

  let resolvedResSurp = reserveToSurplusX;
  if (resolvedTotalReserves !== undefined && statutorySurplus !== undefined && statutorySurplus > 0) {
    const expRs = resolvedTotalReserves / statutorySurplus;
    if (reserveToSurplusX !== undefined) {
      const diff = Math.abs(reserveToSurplusX - expRs);
      pushCheck(
        "REINS_STAT_CAPITAL",
        "Statutory Capital (SCR / RBC)",
        "Reserve-to-Surplus Leverage Proof (Total Reserves / Surplus)",
        "MULT",
        diff <= 0.03 ? "PASS" : "FAIL",
        `Expected Reserve-to-Surplus ${expRs.toFixed(2)}x vs Reported ${reserveToSurplusX.toFixed(2)}x.`,
        [...getRef("totalLossReserves"), ...getRef("statutorySurplus"), ...getRef("reserveToSurplusX")],
        expRs,
        reserveToSurplusX,
        diff > 0.15,
      );
    } else {
      resolvedResSurp = expRs;
    }
  }

  // ── 5. Multi-Layer Reinsurance Treaty & Catastrophe XoL Tower Verification ──
  let towerTotalLimit: number | undefined;
  let towerTotalPremium: number | undefined;
  let towerTotalRecovery: number | undefined;
  let towerBlendedRolPct: number | undefined;

  if (treatyTower.length > 0) {
    // RT139-07: Positive Attachment/Exhaustion/Limit/Premium, Placement (0..100%] & Recovery <= Placed Limit Guard
    const badBounds: string[] = [];
    for (const r of treatyTower) {
      if (r.attachment !== undefined && r.attachment < 0) badBounds.push(`${r.layerName} Attachment < 0`);
      if (r.exhaustion !== undefined && r.exhaustion < 0) badBounds.push(`${r.layerName} Exhaustion < 0`);
      if (r.limit !== undefined && r.limit <= 0) badBounds.push(`${r.layerName} Limit <= 0`);
      if (r.premium !== undefined && r.premium < 0) badBounds.push(`${r.layerName} Premium < 0`);
      if (r.placementPct !== undefined && (r.placementPct <= 0 || r.placementPct > 100.01)) {
        badBounds.push(`${r.layerName} Placement ${r.placementPct.toFixed(1)}% outside (0%, 100%]`);
      }
      if (r.cededRecovery !== undefined && r.cededRecovery < 0) {
        badBounds.push(`${r.layerName} Ceded Recovery < 0`);
      }
      if (r.cededRecovery !== undefined && r.limit !== undefined && r.limit > 0) {
        const placeFrac = r.placementPct !== undefined && r.placementPct > 0 ? r.placementPct / 100 : 1;
        const maxRec = r.limit * placeFrac;
        if (r.cededRecovery > maxRec + moneyTol) {
          badBounds.push(`${r.layerName} Ceded Recovery (${formatReinsMoney(r.cededRecovery, currency)}) exceeds Placed Limit (${formatReinsMoney(maxRec, currency)})`);
        }
      }
    }
    if (badBounds.length > 0) {
      pushCheck(
        "REINS_CAT_XOL_PML",
        "Catastrophe XoL Tower Schedule",
        "Per-Layer Bounds & Placed-Limit Recovery Cap Guard",
        "MULT",
        "FAIL",
        `Invalid tower layer bounds on ${badBounds.length} item(s): ${badBounds.join("; ")}.`,
        treatyTower.flatMap((r) => [r.refs?.attachment, r.refs?.exhaustion, r.refs?.limit, r.refs?.premium, r.refs?.placementPct, r.refs?.cededRecovery].filter((x): x is ReinsuranceCellRef => Boolean(x))).slice(0, 6),
        0,
        badBounds.length,
        true,
      );
    }

    // Duplicate layer guard
    const seenLayers = new Map<string, number>();
    const dupes: string[] = [];
    for (const r of treatyTower) {
      const k = r.layerName.toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
      const prev = seenLayers.get(k) ?? 0;
      seenLayers.set(k, prev + 1);
      if (prev === 1) dupes.push(r.layerName);
    }
    if (dupes.length > 0) {
      pushCheck(
        "REINS_CAT_XOL_PML",
        "Catastrophe XoL Tower Schedule",
        "Duplicate Treaty / Layer Row Integrity Guard",
        "MULT",
        "FAIL",
        `Detected duplicate treaty/layer row(s) in schedule: ${dupes.join(", ")}.`,
        treatyTower.flatMap((r) => Object.values(r.refs ?? {}).filter((x): x is ReinsuranceCellRef => Boolean(x))).slice(0, 6),
        0,
        dupes.length,
        true,
      );
    }

    // RT139-05: Per-Layer XoL Limit = Exhaustion - Attachment restricted strictly to XoL/Stop-Loss layers!
    const badLimits: string[] = [];
    let limitChecked = 0;
    for (const r of treatyTower) {
      const isXol = r.treatyType === "CAT_XOL" || r.treatyType === "PER_RISK_XOL" || r.treatyType === "AGG_STOP_LOSS";
      if (isXol && r.attachment !== undefined && r.exhaustion !== undefined && r.limit !== undefined) {
        limitChecked++;
        const expLim = r.exhaustion - r.attachment;
        if (r.exhaustion <= r.attachment || Math.abs(r.limit - expLim) > Math.max(moneyTol, Math.abs(expLim) * 0.005)) {
          badLimits.push(`${r.layerName} (exp ${formatReinsMoney(expLim, currency)} vs ${formatReinsMoney(r.limit, currency)})`);
        }
      }
    }
    if (limitChecked >= 1) {
      pushCheck(
        "REINS_CAT_XOL_PML",
        "Catastrophe XoL Tower Schedule",
        "Per-Layer XoL Limit Proof (Exhaustion − Attachment)",
        "MONEY",
        badLimits.length === 0 ? "PASS" : "FAIL",
        badLimits.length === 0
          ? `All ${limitChecked} XoL layer(s) reconcile exactly on Limit = Exhaustion − Attachment.`
          : `XoL layer limit break on ${badLimits.length} layer(s): ${badLimits.join("; ")}.`,
        treatyTower.map((r) => r.refs?.limit).filter((x): x is ReinsuranceCellRef => Boolean(x)),
        0,
        badLimits.length,
        badLimits.length > 0,
      );
    }

    // RT139-08: Per-Layer RoL Proof enforces Placed-Limit basis (emits WARNING if partial-placement layer only ties on 100% limit basis!)
    const badRol: string[] = [];
    const warnRol100: string[] = [];
    let rolChecked = 0;
    for (const r of treatyTower) {
      if (r.limit !== undefined && r.limit > 0 && r.premium !== undefined && r.rolPct !== undefined) {
        rolChecked++;
        const placeFrac = r.placementPct !== undefined && r.placementPct > 0 ? r.placementPct / 100 : 1;
        const expRolPlaced = (r.premium / (r.limit * placeFrac)) * 100;
        const expRol100 = (r.premium / r.limit) * 100;
        const matchPlaced = Math.abs(r.rolPct - expRolPlaced) <= 0.15;
        const match100 = Math.abs(r.rolPct - expRol100) <= 0.15;
        if (!matchPlaced) {
          if (placeFrac < 0.999 && match100) {
            warnRol100.push(`${r.layerName} (reported ${r.rolPct.toFixed(2)}% on 100% limit vs placed-basis ${expRolPlaced.toFixed(2)}% at ${(placeFrac * 100).toFixed(0)}% placed)`);
          } else {
            badRol.push(`${r.layerName} (exp ${expRolPlaced.toFixed(2)}% vs ${r.rolPct.toFixed(2)}%)`);
          }
        }
      }
    }
    if (rolChecked >= 1) {
      pushCheck(
        "REINS_CAT_XOL_PML",
        "Catastrophe XoL Tower Schedule",
        "Per-Layer Rate-on-Line (RoL %) Proof (Premium / Placed Limit)",
        "PCT",
        badRol.length > 0 ? "FAIL" : warnRol100.length > 0 ? "WARNING" : "PASS",
        badRol.length > 0
          ? `Rate-on-Line mismatch on ${badRol.length} layer(s): ${badRol.join("; ")}.`
          : warnRol100.length > 0
            ? `RoL basis warning on partially placed layer(s): ${warnRol100.join("; ")}.`
            : `All ${rolChecked} tower layer(s) reconcile exactly on Placed-Basis Rate-on-Line (RoL %).`,
        treatyTower.map((r) => r.refs?.rolPct).filter((x): x is ReinsuranceCellRef => Boolean(x)),
        0,
        badRol.length + warnRol100.length,
        badRol.length > 0,
      );
    }

    // RT139-06: Cat XoL Tower Continuity checks BOTH Coverage Gaps AND Vertical Layer Overlaps!
    const catLayers = treatyTower
      .filter((r) => r.treatyType === "CAT_XOL" && r.attachment !== undefined && r.exhaustion !== undefined)
      .sort((a, b) => a.attachment! - b.attachment!);
    if (catLayers.length >= 2) {
      const gaps: string[] = [];
      const overlaps: string[] = [];
      for (let i = 1; i < catLayers.length; i++) {
        const prev = catLayers[i - 1]!;
        const curr = catLayers[i]!;
        if (curr.attachment! > prev.exhaustion! + moneyTol) {
          gaps.push(`Gap between ${prev.layerName} (exhausts ${formatReinsMoney(prev.exhaustion!, currency)}) and ${curr.layerName} (attaches ${formatReinsMoney(curr.attachment!, currency)})`);
        } else if (curr.attachment! < prev.exhaustion! - moneyTol) {
          overlaps.push(`Overlap between ${prev.layerName} (exhausts ${formatReinsMoney(prev.exhaustion!, currency)}) and ${curr.layerName} (attaches ${formatReinsMoney(curr.attachment!, currency)})`);
        }
      }
      const defects = [...gaps, ...overlaps];
      pushCheck(
        "REINS_CAT_XOL_PML",
        "Catastrophe XoL Tower Schedule",
        "Catastrophe XoL Tower Continuity (Zero Uninsured Gap or Duplicate Overlap)",
        "MULT",
        overlaps.length > 0 ? "FAIL" : gaps.length > 0 ? "WARNING" : "PASS",
        defects.length === 0
          ? `All ${catLayers.length} Cat XoL layers stack continuously with zero uninsured coverage gaps or overlaps.`
          : `Detected ${gaps.length} gap(s) and ${overlaps.length} overlap(s) in Cat XoL tower: ${defects.join("; ")}.`,
        catLayers.flatMap((r) => [r.refs?.attachment, r.refs?.exhaustion].filter((x): x is ReinsuranceCellRef => Boolean(x))),
        0,
        defects.length,
        overlaps.length > 0,
      );
    }

    // Per-Layer Cat PML Recovery Verification when grossPml is present
    if (grossPml !== undefined && grossPml > 0) {
      const badRec: string[] = [];
      let recChecked = 0;
      for (const r of catLayers) {
        if (r.limit !== undefined && r.cededRecovery !== undefined) {
          recChecked++;
          const placeFrac = r.placementPct !== undefined && r.placementPct > 0 ? r.placementPct / 100 : 1;
          const expRec = Math.max(0, Math.min(r.limit, grossPml - r.attachment!)) * placeFrac;
          if (Math.abs(r.cededRecovery - expRec) > Math.max(moneyTol, Math.abs(expRec) * 0.01)) {
            badRec.push(`${r.layerName} (exp ${formatReinsMoney(expRec, currency)} vs ${formatReinsMoney(r.cededRecovery, currency)})`);
          }
        }
      }
      if (recChecked >= 1) {
        pushCheck(
          "REINS_CAT_XOL_PML",
          "Catastrophe XoL Tower Schedule",
          "Per-Layer Gross PML Catastrophe Recovery Proof [min(Limit, max(0, PML−Attach)) × Placed%]",
          "MONEY",
          badRec.length === 0 ? "PASS" : "FAIL",
          badRec.length === 0
            ? `All ${recChecked} Cat XoL layer(s) reconcile exactly on Gross PML (${formatReinsMoney(grossPml, currency)}) recovery payout.`
            : `Catastrophe PML recovery break on ${badRec.length} layer(s): ${badRec.join("; ")}.`,
          catLayers.map((r) => r.refs?.cededRecovery).filter((x): x is ReinsuranceCellRef => Boolean(x)),
          0,
          badRec.length,
          badRec.length > 0,
        );
      }
    }

    // Tower Aggregates & Footings
    const catOnly = treatyTower.filter((r) => r.treatyType === "CAT_XOL");
    const limitRows = catOnly.length > 0 ? catOnly : treatyTower;
    if (limitRows.some((r) => r.limit !== undefined)) {
      towerTotalLimit = limitRows.reduce((s, r) => s + (r.limit ?? 0), 0);
      if (catTowerLimit !== undefined) {
        const diff = Math.abs(towerTotalLimit - catTowerLimit);
        pushCheck(
          "REINS_CAT_XOL_PML",
          "Catastrophe XoL Tower Schedule",
          "Tower Layer Limits Foot to Summary Cat Tower Limit",
          "MONEY",
          diff <= moneyTol ? "PASS" : "FAIL",
          `Sum of ${limitRows.length} layer limit(s) (${formatReinsMoney(towerTotalLimit, currency)}) vs Summary Cat Tower Limit (${formatReinsMoney(catTowerLimit, currency)}).`,
          [...getRef("catTowerLimit"), ...limitRows.map((r) => r.refs?.limit).filter((x): x is ReinsuranceCellRef => Boolean(x))],
          catTowerLimit,
          towerTotalLimit,
          diff > moneyTol * 5,
        );
      }
    }
    if (limitRows.some((r) => r.premium !== undefined)) {
      towerTotalPremium = limitRows.reduce((s, r) => s + (r.premium ?? 0), 0);
      if (catTowerPremium !== undefined) {
        const diff = Math.abs(towerTotalPremium - Math.abs(catTowerPremium));
        pushCheck(
          "REINS_CAT_XOL_PML",
          "Catastrophe XoL Tower Schedule",
          "Tower Layer Premiums Foot to Summary Cat Tower Premium",
          "MONEY",
          diff <= moneyTol ? "PASS" : "FAIL",
          `Sum of ${limitRows.length} layer premium(s) (${formatReinsMoney(towerTotalPremium, currency)}) vs Summary Cat Tower Premium (${formatReinsMoney(Math.abs(catTowerPremium), currency)}).`,
          [...getRef("catTowerPremium"), ...limitRows.map((r) => r.refs?.premium).filter((x): x is ReinsuranceCellRef => Boolean(x))],
          Math.abs(catTowerPremium),
          towerTotalPremium,
          diff > moneyTol * 5,
        );
      }
    }
    if (limitRows.some((r) => r.cededRecovery !== undefined)) {
      towerTotalRecovery = limitRows.reduce((s, r) => s + (r.cededRecovery ?? 0), 0);
      if (absCatRec !== undefined) {
        const diff = Math.abs(towerTotalRecovery - absCatRec);
        pushCheck(
          "REINS_CAT_XOL_PML",
          "Catastrophe XoL Tower Schedule",
          "Tower Cat Recoveries Foot to Summary Ceded Catastrophe Recovery",
          "MONEY",
          diff <= moneyTol ? "PASS" : "FAIL",
          `Sum of ${limitRows.length} layer recoveries (${formatReinsMoney(towerTotalRecovery, currency)}) vs Summary Ceded Cat Recovery (${formatReinsMoney(absCatRec, currency)}).`,
          [...getRef("cededCatRecovery"), ...limitRows.map((r) => r.refs?.cededRecovery).filter((x): x is ReinsuranceCellRef => Boolean(x))],
          absCatRec,
          towerTotalRecovery,
          diff > moneyTol * 5,
        );
      }
    }
    if (towerTotalLimit && towerTotalLimit > 0 && towerTotalPremium !== undefined) {
      // RT139-08: Compute towerBlendedRolPct on Placed-Limit basis when layers have placementPct < 100%!
      const towerPlacedLimit = limitRows.reduce(
        (s, r) => s + (r.limit !== undefined ? r.limit * ((r.placementPct ?? 100) / 100) : 0),
        0,
      );
      towerBlendedRolPct = towerPlacedLimit > 0 ? (towerTotalPremium / towerPlacedLimit) * 100 : (towerTotalPremium / towerTotalLimit) * 100;
    }
  }

  if (checks.length === 0) {
    warnings.push("Insufficient paired Reinsurance / Cat XoL / Statutory Capital fields to run cross-checking identities.");
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, layerCount: treatyTower.length, reinsScore: 0, reinsGrade: "F" },
      checks: [],
      treatyTower,
      warnings,
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ReinsuranceAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let rawScore = Math.round(((passCount + warningCount * 0.5) / checks.length) * 100);
  if (criticalBreach) rawScore = Math.min(rawScore, 40);
  else if (failCount > 0) rawScore = Math.min(rawScore, 69);
  const reinsScore = Math.max(0, Math.min(100, rawScore));
  const reinsGrade: ReinsuranceMetrics["reinsGrade"] =
    reinsScore >= 97 ? "A+" : reinsScore >= 90 ? "A" : reinsScore >= 85 ? "B+" : reinsScore >= 80 ? "B" : reinsScore >= 70 ? "C" : reinsScore >= 55 ? "D" : "F";

  return {
    version: CROSSFOOT_VERSION,
    sourceName,
    sourceKind,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      grossWrittenPremium,
      cededWrittenPremium: absCededWp,
      netWrittenPremium: resolvedNwp,
      retentionRatioPct: resolvedRetPct,
      cessionRatioPct: resolvedCessPct,
      grossEarnedPremium,
      cededEarnedPremium: absCededEp,
      netEarnedPremium: resolvedNep,
      changeInUpr,
      cedingCommissionRatePct,
      cedingCommission,
      netIncurredLosses: absLosses,
      netUnderwritingExpenses: absExpenses,
      underwritingIncome: resolvedUwIncome,
      lossRatioPct: resolvedLossRatio,
      attritionalLossRatioPct,
      catLossRatioPct,
      pydLossRatioPct,
      expenseRatioPct: resolvedExpRatio,
      combinedRatioPct: resolvedCombRatio,
      caseReserves,
      ibnrReserves,
      totalLossReserves: resolvedTotalReserves,
      ibnrSharePct: resolvedIbnrShare,
      grossPml,
      cededCatRecovery: absCatRec,
      netPml: resolvedNetPml,
      netPmlSurplusPct: resolvedPmlSurplusPct,
      catTowerLimit,
      catTowerPremium,
      blendedRolPct: resolvedBlendedRol,
      paybackPeriodYrs,
      statutorySurplus,
      eligibleOwnFunds,
      solvencyCapitalReq,
      scrRatioPct: resolvedScrPct,
      totalAdjustedCapital,
      aclRbc,
      rbcRatioPct: resolvedRbcPct,
      premiumToSurplusX: resolvedPremSurp,
      reserveToSurplusX: resolvedResSurp,
      layerCount: treatyTower.length,
      towerTotalLimit,
      towerTotalPremium,
      towerTotalRecovery,
      towerBlendedRolPct,
      reinsScore,
      reinsGrade,
    },
    checks,
    treatyTower,
    warnings,
  };
}

export function renderReinsuranceMarkdown(
  report: ReinsuranceAuditReport,
  engagement?: EngagementMetadata,
): string {
  const cleanMd = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\|/g, "\\|")
      .replace(/\r?\n/g, " ")
      .trim();

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatReinsMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const fy = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)} yrs` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Reinsurance Treaty, Catastrophe XoL & Statutory Capital Audit`,
    ``,
    `- **Source:** ${cleanMd(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
    `- **Engine:** Crossfoot v${report.version}`,
    ...(engagement?.clientName ? [`- **Cedant / Syndicate:** ${cleanMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Treaty Year / Period:** ${cleanMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${cleanMd(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${cleanMd(engagement.reviewer)}`] : []),
    `- **Verdict:** **${report.overallStatus}** · Score **${m.reinsScore}/100 (${m.reinsGrade})** · ${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail`,
    ``,
    `## Key Underwriting, Catastrophe XoL & Statutory Capital Metrics (${ccy})`,
    `- **GWP / Ceded WP / NWP / Retention %:** ${fm(m.grossWrittenPremium)} / ${fm(m.cededWrittenPremium)} / ${fm(m.netWrittenPremium)} / ${fp(m.retentionRatioPct)}`,
    `- **NEP / Loss Ratio / Expense Ratio / Combined Ratio / UW Income:** ${fm(m.netEarnedPremium)} / ${fp(m.lossRatioPct)} / ${fp(m.expenseRatioPct)} / ${fp(m.combinedRatioPct)} / ${fm(m.underwritingIncome)}`,
    `- **Gross PML / Ceded Cat Recovery / Net PML / Net PML % Surplus:** ${fm(m.grossPml)} / ${fm(m.cededCatRecovery)} / ${fm(m.netPml)} / ${fp(m.netPmlSurplusPct)}`,
    `- **Cat Tower Limit / Premium / Blended RoL / Payback:** ${fm(m.catTowerLimit ?? m.towerTotalLimit)} / ${fm(m.catTowerPremium ?? m.towerTotalPremium)} / ${fp(m.blendedRolPct ?? m.towerBlendedRolPct)} / ${fy(m.paybackPeriodYrs)}`,
    `- **Statutory Surplus / Solvency II SCR Ratio / NAIC RBC Ratio / Prem-to-Surplus:** ${fm(m.statutorySurplus)} / ${fp(m.scrRatioPct)} / ${fp(m.rbcRatioPct)} / ${fx(m.premiumToSurplusX)}`,
    `- **Loss Reserves (Case / IBNR / Total / IBNR Share):** ${fm(m.caseReserves)} / ${fm(m.ibnrReserves)} / ${fm(m.totalLossReserves)} / ${fp(m.ibnrSharePct)}`,
    ``,
    `## Deterministic Audit Proofs`,
    `| ID | Category | Proof | Expected | Actual | Status | Cells | Detail |`,
    `| --- | --- | --- | ---: | ---: | :---: | --- | --- |`,
  ];

  for (const c of report.checks) {
    const refs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    ).join(", ");
    lines.push(
      `| ${cleanMd(c.id)} | ${cleanMd(c.category)} | ${cleanMd(c.title)} | ${cleanMd(formatReinsVal(c.expectedValue, c.unit, ccy))} | ${cleanMd(formatReinsVal(c.actualValue, c.unit, ccy))} | ${c.status} | ${cleanMd(refs || "—")} | ${cleanMd(c.detail)} |`,
    );
  }

  if (report.treatyTower.length > 0) {
    lines.push(
      ``,
      `## Reinsurance Treaty & Catastrophe XoL Tower (${report.treatyTower.length} Layers)`,
      `| Layer / Treaty | Type | Attachment | Exhaustion | Limit | Placed % | Premium | RoL % | Ceded Recovery |`,
      `| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |`,
    );
    for (const r of report.treatyTower) {
      lines.push(
        `| ${cleanMd(r.layerName)} | ${cleanMd(r.rawTypeLabel ?? r.treatyType ?? "—")} | ${fm(r.attachment)} | ${fm(r.exhaustion)} | ${fm(r.limit)} | ${fp(r.placementPct)} | ${fm(r.premium)} | ${fp(r.rolPct)} | ${fm(r.cededRecovery)} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Scope Notes & Warnings`);
    for (const w of report.warnings) lines.push(`- ${cleanMd(w)}`);
  }

  return lines.join("\n");
}

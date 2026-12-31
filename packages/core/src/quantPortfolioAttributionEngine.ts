/**
 * Crossfoot v14.7.0 — HISTORIC 25th ENTERPRISE PLATFORM SUPER-ENGINE (1,600 CANONICAL FUNCTIONS!):
 * Institutional Quantitative Multi-Factor Portfolio Attribution, Brinson-Hood-Beebower (BHB / BF)
 * Allocation / Selection / Interaction, Sharpe / Sortino / Information Ratio, Tracking Error,
 * Active Share (Cremers & Petajisto) & CAPM / Jensen's Alpha Verification Engine
 *
 * Deterministic, zero-upload verification of Institutional Asset Management / Quant Equity /
 * Hedge Fund / Endowment Attribution Reports, GIPS 2020 Performance Presentations & Factor Decks:
 *  1. Portfolio Return, Active Return & GIPS Gross-to-Net Fee Bridge:
 *     Active Return = Portfolio Return − Benchmark Return;
 *     Net Portfolio Return = Gross Portfolio Return − Management Fee − Performance Fee (CRITICAL FAIL if Net > Gross);
 *     Brinson-Hood-Beebower (BHB) Exact Identity: Allocation + Selection + Interaction = Active Return
 *     (or Brinson-Fachler 2-factor: Allocation + Selection = Active Return when Interaction omitted)
 *  2. Risk-Adjusted Performance, Volatility Coherence & Drawdown Gates:
 *     Sharpe Ratio = (R_p − R_f) / σ_p (Watch < minSharpe [0.50]);
 *     Sortino Ratio = (R_p − MAR) / σ_downside;
 *     Volatility Coherence Guard: Downside Deviation <= Total Annualized Volatility (when MAR <= R_p -> CRITICAL FAIL if violated!);
 *     Information Ratio = Active Return / Tracking Error (Watch < minIr [0.25]);
 *     Tracking Error Gate: Watch > maxTePct [8.0%], CRITICAL FAIL > 1.5× maxTePct;
 *     Treynor Ratio = (R_p − R_f) / β_p;
 *     Calmar Ratio = R_p / |Max Drawdown|; Max Drawdown Gate (Watch > maxDrawdownPct [20%], CRITICAL FAIL > 1.5× maxDrawdownPct);
 *     Up/Down Capture Ratio = Upside Capture / Downside Capture
 *  3. CAPM, Jensen's Alpha, Active Share & Multi-Factor Excess Return Bridge:
 *     CAPM Expected Return = R_f + β_p × (R_b − R_f);
 *     Jensen's Alpha = R_p − [R_f + β_p × (R_b − R_f)];
 *     R-Squared Bounds: 0% <= R² <= 100% (CRITICAL FAIL outside bounds);
 *     Active Share (Cremers & Petajisto): 0% <= Active Share <= 100%, >= Sector-Level Lower Bound 0.5×Σ|w_p − w_b|,
 *     Closet Indexing Gate: Watch < minActiveSharePct [60%], CRITICAL FAIL < 20%;
 *     Multi-Factor Excess Return Bridge (Fama-French-Carhart / Barra):
 *     Market + Size (SMB) + Value (HML) + Momentum (WML) + Quality (RMW) + Low-Vol/Inv (CMA) + Residual Alpha = Portfolio Excess Return
 *  4. Multi-Sector Brinson Attribution Schedule (XLSX & PDF):
 *     Weight Footing (Σ w_p = 100%, Σ w_b = 100%, Σ Active Weights = 0%);
 *     Weighted Return Footing (Σ w_p·r_p = R_p, Σ w_b·r_b = R_b);
 *     Per-Sector BHB / Brinson-Fachler Allocation, Selection, Interaction & Total Effect Proofs +
 *     Consistent Convention Check across sectors + Schedule-to-Summary Footings + Duplicate Sector Guard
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

export interface QuantAttribCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type QuantAttribCheckKind =
  | "ATTRIB_EVAL_ERROR"
  | "ATTRIB_BRINSON_BHB"
  | "ATTRIB_RISK_RATIOS"
  | "ATTRIB_FACTOR_ALPHA";

export interface QuantAttribAuditCheck {
  id: string;
  kind: QuantAttribCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULT" | "BPS";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: QuantAttribCellRef[];
}

export interface BrinsonSectorRow {
  sectorName: string;
  row: number;
  portfolioWeightPct?: number;
  benchmarkWeightPct?: number;
  activeWeightPct?: number;
  portfolioReturnPct?: number;
  benchmarkReturnPct?: number;
  allocationEffectPct?: number;
  selectionEffectPct?: number;
  interactionEffectPct?: number;
  totalEffectPct?: number;
  refs?: Partial<
    Record<
      | "portfolioWeightPct"
      | "benchmarkWeightPct"
      | "activeWeightPct"
      | "portfolioReturnPct"
      | "benchmarkReturnPct"
      | "allocationEffectPct"
      | "selectionEffectPct"
      | "interactionEffectPct"
      | "totalEffectPct",
      QuantAttribCellRef
    >
  >;
}

export interface QuantAttribMetrics {
  currency: string;
  // Portfolio Scale & GIPS Return Bridge
  portfolioAum?: number;
  grossReturnPct?: number;
  netReturnPct?: number;
  managementFeePct?: number;
  performanceFeePct?: number;
  totalFeeDragPct?: number;
  portfolioReturnPct?: number;
  benchmarkReturnPct?: number;
  activeReturnPct?: number;
  riskFreeRatePct?: number;
  targetMarPct?: number;
  // Brinson-Hood-Beebower Attribution
  allocationEffectPct?: number;
  selectionEffectPct?: number;
  interactionEffectPct?: number;
  totalAttributionPct?: number;
  // Risk-Adjusted Ratios & Volatility
  annualizedVolPct?: number;
  benchmarkVolPct?: number;
  downsideDeviationPct?: number;
  trackingErrorPct?: number;
  sharpeRatio?: number;
  sortinoRatio?: number;
  informationRatio?: number;
  treynorRatio?: number;
  calmarRatio?: number;
  maxDrawdownPct?: number;
  upsideCapturePct?: number;
  downsideCapturePct?: number;
  captureRatio?: number;
  // CAPM, Active Share & Multi-Factor Bridge
  portfolioBeta?: number;
  capmExpectedReturnPct?: number;
  jensensAlphaPct?: number;
  rSquaredPct?: number;
  activeSharePct?: number;
  sectorActiveShareLowerBoundPct?: number;
  turnoverPct?: number;
  marketFactorPct?: number;
  sizeFactorSmbPct?: number;
  valueFactorHmlPct?: number;
  momentumFactorWmlPct?: number;
  qualityFactorRmwPct?: number;
  lowVolInvFactorCmaPct?: number;
  factorResidualAlphaPct?: number;
  // Schedule aggregates
  sectorCount: number;
  totalPortfolioWeightPct?: number;
  totalBenchmarkWeightPct?: number;
  weightedPortfolioReturnPct?: number;
  weightedBenchmarkReturnPct?: number;
  sumAllocationEffectPct?: number;
  sumSelectionEffectPct?: number;
  sumInteractionEffectPct?: number;
  sumTotalEffectPct?: number;
  brinsonConvention?: "BHB" | "BF";
  // Composite Score
  attribScore: number;
  attribGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface QuantAttribAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: QuantAttribMetrics;
  checks: QuantAttribAuditCheck[];
  sectorSchedule: BrinsonSectorRow[];
  warnings: string[];
}

export interface QuantAttribAuditOptions {
  /** Max annualized Tracking Error % watch threshold (default 8.0%) */
  maxTePct?: number;
  /** Min Sharpe Ratio watch threshold (default 0.50) */
  minSharpe?: number;
  /** Min Information Ratio watch threshold (default 0.25) */
  minIr?: number;
  /** Min Active Share % watch threshold (default 60.0%; <20% CRITICAL closet-indexer) */
  minActiveSharePct?: number;
  /** Max Drawdown magnitude % watch threshold (default 20.0%) */
  maxDrawdownPct?: number;
  /** Monetary materiality tolerance (default max($1, 0.05% of AUM)) */
  materiality?: number;
  /** Explicit ISO currency override */
  currency?: string;
}

const ZERO_DEC_CURRENCIES = new Set(["JPY", "KRW", "VND", "CLP", "IDR", "HUF", "ISK", "TWD"]);
const KNOWN_ISO_CCY_SRC =
  "(?:USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|HKD|SGD|SEK|NOK|DKK|CNY|KRW|INR|BRL|MXN|ZAR|TRY|PLN|AED|SAR|TWD)";
const KNOWN_ISO_CCY_RE = new RegExp(`\\b(${KNOWN_ISO_CCY_SRC})\\b`, "i");
const MONEY_HINT_PAREN_RE = new RegExp(
  `\\(\\s*(?:${KNOWN_ISO_CCY_SRC}|[$€£¥₹])(?:\\s*(?:k|m|mm|mn|bn|tn|thousands?|millions?|billions?|trillions?))?\\s*\\)`,
  "i",
);

function currencySymbol(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "USD":
      return "$";
    case "EUR":
      return "€";
    case "GBP":
      return "£";
    case "JPY":
      return "¥";
    case "CHF":
      return "CHF ";
    case "CAD":
      return "C$";
    case "AUD":
      return "A$";
    case "INR":
      return "₹";
    default:
      return `${ccy.toUpperCase()} `;
  }
}

export function formatQuantMoney(v: number, ccy: string): string {
  if (!Number.isFinite(v)) return "—";
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const sym = currencySymbol(ccy);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  const dec = ZERO_DEC_CURRENCIES.has(ccy.toUpperCase()) ? 0 : 2;
  return `${sign}${sym}${abs.toFixed(dec)}`;
}

function formatQuantVal(v: number | undefined, unit: QuantAttribAuditCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  if (unit === "MONEY") return formatQuantMoney(v, ccy);
  if (unit === "PCT") return `${v.toFixed(2)}%`;
  if (unit === "BPS") return `${v.toFixed(1)} bps`;
  return `${v.toFixed(2)}x`;
}

function detectCurrencyFromText(text: string): string | undefined {
  const iso = text.match(KNOWN_ISO_CCY_RE);
  if (iso?.[1]) return iso[1].toUpperCase();
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/C\$/.test(text)) return "CAD";
  if (/A\$/.test(text)) return "AUD";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectQuantBannerScale(text: string): { multiplier: number; currency?: string } {
  const trimmed = text.trim();
  const ccy = detectCurrencyFromText(trimmed);
  // RT137-11: Respect length and prose guards ("millions of shares/dollars") just like detectScaleBanner!
  if (trimmed.length > 120 || /\b(?:trillions?|billions?|millions?|thousands?)\s+of\b/i.test(trimmed)) {
    return { multiplier: 1, currency: ccy };
  }
  const baseScale = Number(detectScaleBanner(trimmed));
  if (/\b(?:in|amounts?\s+in|expressed\s+in|aum\s+in|values?\s+in)\s+(?:[A-Z]{3}\s+|[$€£¥₹]\s*)?trillions?\b|\(\s*(?:[A-Z]{3}\s+|[$€£¥₹]\s*)?trillions?\s*\)|[$€£¥₹]\s*in\s+trillions?\b/i.test(trimmed)) {
    return { multiplier: 1_000_000_000_000, currency: ccy };
  }
  if (Number.isFinite(baseScale) && baseScale > 1) return { multiplier: baseScale, currency: ccy };
  if (/\(\s*(?:(?:in\s+)?(?:[A-Z]{3}|[$€£¥₹])\s*(?:in\s+)?(?:bn|billions?))\s*\)|\bin\s+(?:[A-Z]{3}\s+)?billions?\b/i.test(trimmed)) {
    return { multiplier: 1_000_000_000, currency: ccy };
  }
  if (/\(\s*(?:(?:in\s+)?(?:[A-Z]{3}|[$€£¥₹])\s*(?:in\s+)?(?:mm|mn|m|millions?))\s*\)|\bin\s+(?:[A-Z]{3}\s+)?millions?\b/i.test(trimmed)) {
    return { multiplier: 1_000_000, currency: ccy };
  }
  if (/\(\s*(?:(?:in\s+)?(?:[A-Z]{3}|[$€£¥₹])\s*(?:in\s+)?(?:k|thousands?))\s*\)|\bin\s+(?:[A-Z]{3}\s+)?thousands?\b/i.test(trimmed)) {
    return { multiplier: 1_000, currency: ccy };
  }
  return { multiplier: 1, currency: ccy };
}

function detectInlineScale(label: string): number {
  const ccyOpt = `(?:(?:in\\s+)?(?:${KNOWN_ISO_CCY_SRC}|[$€£¥₹])\\s*(?:in\\s+)?|(?:in\\s+))?`;
  if (new RegExp(`\\(\\s*${ccyOpt}(?:tn|trillions?)\\s*\\)`, "i").test(label)) return 1_000_000_000_000;
  if (new RegExp(`\\(\\s*${ccyOpt}(?:bn|billions?)\\s*\\)`, "i").test(label)) return 1_000_000_000;
  if (new RegExp(`\\(\\s*${ccyOpt}(?:mm|mn|m|millions?)\\s*\\)`, "i").test(label)) return 1_000_000;
  if (new RegExp(`\\(\\s*${ccyOpt}(?:k|thousands?)\\s*\\)`, "i").test(label)) return 1_000;
  if (new RegExp(`\\(\\s*(?:${KNOWN_ISO_CCY_SRC}|[$€£¥₹])\\s*\\)`, "i").test(label)) return 1;
  return 0;
}

function parseInlineNumericValue(raw: string): { value: number; isPct: boolean; isBps: boolean; isMult: boolean; ccy?: string } | undefined {
  const s = raw.trim();
  if (!s) return undefined;
  // RT137-03: Reject dash/N/A placeholders before coercing to 0, and support parenthesized multiples like "(0.45x)" and singular "bp"!
  if (/^(?:[-–—]+|n\/a|na|n\.a\.|nm|n\/m)$/i.test(s)) return undefined;
  const isBps = /\bbps?\b/i.test(s);
  const isPct = /%/.test(s);
  const isMult = /\d\s*[x×](?:\)|\b|$)/i.test(s);
  const ccy = detectCurrencyFromText(s);
  const cleaned = s
    .replace(/^\(\s*([^)]*?)\s*(?:bps?|x|×)\s*\)$/i, "($1)")
    .replace(/\s*(?:bps?|x|×)\s*$/i, "")
    .trim();
  const parsed = parseFinancialNumber(cleaned);
  if (parsed === null || parsed.isZeroDash) return undefined;
  const numVal = Number(parsed.valueMicro) / 1_000_000;
  if (!Number.isFinite(numVal)) return undefined;
  return { value: numVal, isPct: isPct || parsed.isPercent, isBps: isBps || parsed.isBps, isMult, ccy: ccy ?? parsed.currency };
}

type FieldKey =
  | "portfolioAum"
  | "grossReturnPct"
  | "netReturnPct"
  | "managementFeePct"
  | "performanceFeePct"
  | "totalFeeDragPct"
  | "portfolioReturnPct"
  | "benchmarkReturnPct"
  | "activeReturnPct"
  | "riskFreeRatePct"
  | "targetMarPct"
  | "allocationEffectPct"
  | "selectionEffectPct"
  | "interactionEffectPct"
  | "totalAttributionPct"
  | "annualizedVolPct"
  | "benchmarkVolPct"
  | "downsideDeviationPct"
  | "trackingErrorPct"
  | "sharpeRatio"
  | "sortinoRatio"
  | "informationRatio"
  | "treynorRatio"
  | "calmarRatio"
  | "maxDrawdownPct"
  | "upsideCapturePct"
  | "downsideCapturePct"
  | "captureRatio"
  | "portfolioBeta"
  | "capmExpectedReturnPct"
  | "jensensAlphaPct"
  | "rSquaredPct"
  | "activeSharePct"
  | "turnoverPct"
  | "marketFactorPct"
  | "sizeFactorSmbPct"
  | "valueFactorHmlPct"
  | "momentumFactorWmlPct"
  | "qualityFactorRmwPct"
  | "lowVolInvFactorCmaPct"
  | "factorResidualAlphaPct";

interface ExtractedField {
  value: number;
  rawIsPctFormat: boolean;
  rawIsPctLabel: boolean;
  rawIsBpsLabel: boolean;
  ref: QuantAttribCellRef;
  score: number;
}

const MONEY_FIELDS = new Set<FieldKey>(["portfolioAum"]);
// RT137-04: Treynor Ratio is expressed in percentage points (or % format), so keep it out of RATIO_FIELDS!
const RATIO_FIELDS = new Set<FieldKey>([
  "sharpeRatio",
  "sortinoRatio",
  "informationRatio",
  "calmarRatio",
  "captureRatio",
  "portfolioBeta",
]);

const STRONG_ATTRIB_ANCHORS = new Set<FieldKey>([
  "allocationEffectPct",
  "selectionEffectPct",
  "interactionEffectPct",
  "totalAttributionPct",
  "activeReturnPct",
  "benchmarkReturnPct",
  "portfolioReturnPct",
  "grossReturnPct",
  "netReturnPct",
  "trackingErrorPct",
  "sharpeRatio",
  "sortinoRatio",
  "informationRatio",
  "treynorRatio",
  "calmarRatio",
  "activeSharePct",
  "jensensAlphaPct",
  "capmExpectedReturnPct",
  "portfolioBeta",
  "downsideDeviationPct",
  "upsideCapturePct",
  "downsideCapturePct",
  "marketFactorPct",
  "sizeFactorSmbPct",
  "valueFactorHmlPct",
  "momentumFactorWmlPct",
  "qualityFactorRmwPct",
]);

function isPctField(k: FieldKey): boolean {
  return !MONEY_FIELDS.has(k) && !RATIO_FIELDS.has(k);
}

function classifyQuantLabel(rawLabel: string): { key: FieldKey; priority: number; isBpsLabel: boolean } | null {
  const s = rawLabel.replace(/\s+/g, " ").trim();
  if (!s || s.length > 140) return null;
  const lower = s.toLowerCase();
  const isBpsLabel = /\(\s*bps\s*\)|\bbps\b|\bbasis\s+points?\b/i.test(s);
  const isMoneyHint =
    MONEY_HINT_PAREN_RE.test(s) ||
    /\b(?:aum|assets?\s+under\s+management|market\s+value|nav|net\s+asset\s+value)\b/i.test(s);

  // AUM (monetary)
  if (
    /\b(?:portfolio\s+aum|total\s+aum|assets?\s+under\s+management|fund\s+aum|strategy\s+aum|portfolio\s+nav|total\s+portfolio\s+value)\b/i.test(lower) &&
    !/(?:%|pct|ratio|return|alpha|beta|weight)/i.test(lower)
  ) {
    return { key: "portfolioAum", priority: 10, isBpsLabel: false };
  }

  // Brinson Attribution Effects (place before generic return rules)
  if (/\b(?:total\s+allocation\s+effect|allocation\s+effect|brinson\s+allocation|asset\s+allocation\s+effect|sector\s+allocation\s+effect)\b/i.test(lower) && !isMoneyHint) {
    return { key: "allocationEffectPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:total\s+selection\s+effect|selection\s+effect|security\s+selection\s+effect|stock\s+selection\s+effect|brinson\s+selection)\b/i.test(lower) && !isMoneyHint) {
    return { key: "selectionEffectPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:total\s+interaction\s+effect|interaction\s+effect|brinson\s+interaction)\b/i.test(lower) && !isMoneyHint) {
    return { key: "interactionEffectPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:total\s+attribution\s+effect|total\s+brinson\s+effect|total\s+active\s+attribution|total\s+attribution)\b/i.test(lower) && !isMoneyHint) {
    return { key: "totalAttributionPct", priority: 10, isBpsLabel };
  }

  // Multi-Factor Contributions (place before generic alpha/beta/return rules)
  if (/\b(?:market\s+factor|mkt\s+factor|market\s+risk\s+premium\s+contribution|mkt-rf\s+contribution)\b/i.test(lower) && !isMoneyHint) {
    return { key: "marketFactorPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:size\s+factor|smb\s+factor|size\s*\(\s*smb\s*\)|smb\s+contribution)\b/i.test(lower) && !isMoneyHint) {
    return { key: "sizeFactorSmbPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:value\s+factor|hml\s+factor|value\s*\(\s*hml\s*\)|hml\s+contribution)\b/i.test(lower) && !isMoneyHint) {
    return { key: "valueFactorHmlPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:momentum\s+factor|wml\s+factor|umd\s+factor|momentum\s*\(\s*(?:wml|umd)\s*\)|momentum\s+contribution)\b/i.test(lower) && !isMoneyHint) {
    return { key: "momentumFactorWmlPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:quality\s+factor|profitability\s+factor|rmw\s+factor|quality\s*\(\s*rmw\s*\)|quality\s+contribution)\b/i.test(lower) && !isMoneyHint) {
    return { key: "qualityFactorRmwPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:low[\s-]?vol(?:atility)?\s+factor|investment\s+factor|cma\s+factor|low[\s-]?vol\s*\/\s*inv|cma\s+contribution)\b/i.test(lower) && !isMoneyHint) {
    return { key: "lowVolInvFactorCmaPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:factor\s+alpha|residual\s+alpha|idiosyncratic\s+alpha|specific\s+return|unexplained\s+alpha|selection\s+alpha)\b/i.test(lower) && !isMoneyHint) {
    return { key: "factorResidualAlphaPct", priority: 10, isBpsLabel };
  }

  // CAPM / Jensen's Alpha / Beta / R^2 / Active Share / Turnover
  if (/\b(?:jensen'?s?\s+alpha|capm\s+alpha|annualized\s+alpha|portfolio\s+alpha|ex-post\s+alpha)\b/i.test(lower) && !isMoneyHint) {
    return { key: "jensensAlphaPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:capm\s+expected\s+return|expected\s+return\s*\(\s*capm\s*\)|required\s+return\s*\(\s*capm\s*\)|capm\s+return)\b/i.test(lower) && !isMoneyHint) {
    return { key: "capmExpectedReturnPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:portfolio\s+beta|market\s+beta|capm\s+beta|ex-post\s+beta|strategy\s+beta|beta\s+vs\.?\s+benchmark|^beta$)\b/i.test(lower) && !isMoneyHint) {
    return { key: "portfolioBeta", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:r-?squared|r\^2|r²|coefficient\s+of\s+determination)\b/i.test(lower) && !isMoneyHint) {
    return { key: "rSquaredPct", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:active\s+share)\b/i.test(lower) && !isMoneyHint) {
    return { key: "activeSharePct", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:portfolio\s+turnover|fund\s+turnover|strategy\s+turnover|annual(?:ized)?\s+(?:portfolio\s+)?turnover)\b/i.test(lower) && !/\b(?:employee|staff|headcount|inventory|asset|customer|receivables?|payables?|working\s+capital|sales|revenue)\b/i.test(lower) && !isMoneyHint) {
    return { key: "turnoverPct", priority: 8, isBpsLabel: false };
  }

  // Risk-Adjusted Ratios (exact ratios, NOT percentages)
  if (/\b(?:sharpe\s+ratio|annualized\s+sharpe|^sharpe$)\b/i.test(lower) && !isMoneyHint) {
    return { key: "sharpeRatio", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:sortino\s+ratio|annualized\s+sortino|^sortino$)\b/i.test(lower) && !isMoneyHint) {
    return { key: "sortinoRatio", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:information\s+ratio|annualized\s+ir|^ir$)\b/i.test(lower) && !isMoneyHint) {
    return { key: "informationRatio", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:treynor\s+ratio|^treynor$)\b/i.test(lower) && !isMoneyHint) {
    return { key: "treynorRatio", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:calmar\s+ratio|^calmar$)\b/i.test(lower) && !isMoneyHint) {
    return { key: "calmarRatio", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:upside\s+capture(?:\s+ratio)?|up[\s-]?market\s+capture)\b/i.test(lower) && !isMoneyHint) {
    return { key: "upsideCapturePct", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:downside\s+capture(?:\s+ratio)?|down[\s-]?market\s+capture)\b/i.test(lower) && !isMoneyHint) {
    return { key: "downsideCapturePct", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:capture\s+ratio|up\s*\/\s*down\s+capture(?:\s+ratio)?)\b/i.test(lower) && !isMoneyHint) {
    return { key: "captureRatio", priority: 10, isBpsLabel: false };
  }

  // Volatility, Tracking Error, Downside Deviation & Drawdown
  if (/\b(?:tracking\s+error|ex-post\s+tracking\s+error|ex-ante\s+tracking\s+error|active\s+risk)\b/i.test(lower) && !isMoneyHint) {
    return { key: "trackingErrorPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:downside\s+deviation|downside\s+volatility|downside\s+risk|semi-?deviation)\b/i.test(lower) && !isMoneyHint) {
    return { key: "downsideDeviationPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:benchmark\s+volatility|benchmark\s+std\.?\s*dev|benchmark\s+annualized\s+volatility)\b/i.test(lower) && !isMoneyHint) {
    return { key: "benchmarkVolPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:annualized\s+volatility|portfolio\s+volatility|total\s+volatility|portfolio\s+std\.?\s*dev|annualized\s+standard\s+deviation|return\s+standard\s+deviation)\b/i.test(lower) && !isMoneyHint) {
    return { key: "annualizedVolPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:max(?:imum)?\s+drawdown|peak-to-trough\s+drawdown)\b/i.test(lower) && !/\b(?:revolver|credit|loan|debt|facility|commitment|borrowing|line|tranche|capex)\b/i.test(lower) && !isMoneyHint) {
    return { key: "maxDrawdownPct", priority: 10, isBpsLabel };
  }

  // Fees & Risk-Free / MAR (RT137-11: exclude corporate/SaaS/operating fee & expense noise)
  if (/\b(?:management\s+fee(?:\s+drag|\s+rate)?|base\s+fee\s+drag)\b/i.test(lower) && !/\b(?:revenue|income|expense|property|hotel|franchise|corporate|operating)\b/i.test(lower) && !isMoneyHint) {
    return { key: "managementFeePct", priority: 10, isBpsLabel };
  }
  if (/\b(?:performance\s+fee(?:\s+drag)?|incentive\s+fee(?:\s+drag)?|carry\s+drag)\b/i.test(lower) && !/\b(?:revenue|income|expense|corporate|operating)\b/i.test(lower) && !isMoneyHint) {
    return { key: "performanceFeePct", priority: 10, isBpsLabel };
  }
  if (/\b(?:total\s+fee\s+drag|total\s+fees?\s*(?:\(%|\(bps|%)|fee\s+drag|(?:fund|portfolio|net|gross)\s+expense\s+ratio)\b/i.test(lower) && !/\b(?:operating|sga|sg&a|insurance|underwriting|combined|loss)\b/i.test(lower) && !isMoneyHint) {
    return { key: "totalFeeDragPct", priority: 9, isBpsLabel };
  }
  if (/\b(?:risk[\s-]?free\s+rate|t-?bill\s+rate|rf\s+rate)\b/i.test(lower) && !isMoneyHint) {
    return { key: "riskFreeRatePct", priority: 10, isBpsLabel };
  }
  if (/\b(?:minimum\s+acceptable\s+return|target\s+mar|mar\s+rate|sortino\s+target)\b/i.test(lower) && !isMoneyHint) {
    return { key: "targetMarPct", priority: 10, isBpsLabel };
  }

  // Portfolio / Benchmark / Active / Gross / Net Returns
  if (/\b(?:active\s+return|excess\s+return\s+(?:vs\.?|over)\s+benchmark|relative\s+return|outperformance|value\s+added\s+return)\b/i.test(lower) && !isMoneyHint) {
    return { key: "activeReturnPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:gross\s+portfolio\s+return|gross\s+return|gross\s+of\s+fees?\s+return|portfolio\s+return\s*\(\s*gross\s*\)|gips\s+gross\s+return)\b/i.test(lower) && !isMoneyHint) {
    return { key: "grossReturnPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:net\s+portfolio\s+return|net\s+return|net\s+of\s+fees?\s+return|portfolio\s+return\s*\(\s*net\s*\)|gips\s+net\s+return)\b/i.test(lower) && !isMoneyHint) {
    return { key: "netReturnPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:benchmark\s+(?:total\s+)?return|index\s+(?:total\s+)?return|policy\s+benchmark\s+return)\b/i.test(lower) && !isMoneyHint) {
    return { key: "benchmarkReturnPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:portfolio\s+(?:total\s+)?return|fund\s+(?:total\s+)?return|strategy\s+(?:total\s+)?return|total\s+portfolio\s+return|composite\s+return)\b/i.test(lower) && !isMoneyHint) {
    return { key: "portfolioReturnPct", priority: 9, isBpsLabel };
  }

  return null;
}

// RT137-11: Narrow explicit sheet matcher to true portfolio/quant attribution sheets (never marketing/revenue/corporate summaries!)
const EXPLICIT_ATTRIB_SHEET_RE =
  /(?:brinson|quant[\s_-]?attrib|portfolio[\s_-]?attrib|factor[\s_-]?attrib|return[\s_-]?attrib|sharpe|sortino|active[\s_-]?share|gips|jensen|multi[\s_-]?factor|portfolio[\s_-]?perf)/i;

// RT137-05: Catch fund/strategy/composite/net/gross totals and standalone Portfolio/Benchmark/Overall summary rows!
function isSummaryTotalRowLabel(label: string): boolean {
  const s = label.trim().toLowerCase();
  if (!s) return true;
  if (
    /^(?:total|grand\s+total|portfolio\s+total|benchmark\s+total|fund\s+total|strategy\s+total|composite\s+total|net\s+total|gross\s+total|all\s+sectors|subtotal|sum|check|reconciliation|variance|unexplained|plug|residual)\b/.test(s) ||
    /\btotals?\s*:?$/.test(s) ||
    /^(?:portfolio|benchmark|overall|total\s+portfolio|total\s+benchmark|total\s+fund)$/.test(s)
  ) {
    return true;
  }
  return false;
}

const EXCEL_ERR_RE = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function getCellValue(cell: XlsxCellModel): number | string | boolean | null | undefined {
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function getCellError(cell: XlsxCellModel): string | undefined {
  const v = getCellValue(cell);
  if (typeof v === "string" && EXCEL_ERR_RE.test(v.trim())) return v.trim().toUpperCase();
  if (cell.rawType === "error") return typeof v === "string" && v.trim() ? v.trim() : "#ERROR!";
  if (cell.staleCheckStatus === "EVAL_ERROR") return typeof v === "string" && v.trim() ? v.trim() : "#ERROR!";
  return undefined;
}

function getNumericCell(cell: XlsxCellModel): { value: number; isPctFormat: boolean; isBpsFormat: boolean } | null {
  if (getCellError(cell) || cell.isZeroDash) return null;
  const v = getCellValue(cell);
  if (typeof v === "number" && Number.isFinite(v)) {
    const isPct = cell.isPercentFmt || Boolean(cell.numFmt && /%/.test(cell.numFmt));
    const isBps = Boolean(cell.isBpsFmt || (cell.numFmt && /\bbps?\b/i.test(cell.numFmt)));
    return { value: v, isPctFormat: isPct, isBpsFormat: isBps };
  }
  if (typeof v === "string") {
    const parsed = parseInlineNumericValue(v);
    if (parsed && Number.isFinite(parsed.value)) {
      return { value: parsed.value, isPctFormat: parsed.isPct, isBpsFormat: parsed.isBps };
    }
  }
  return null;
}

// RT137-02: Always honor cell-level `%` format BEFORE row/column `(bps)` label so `0.008` formatted `0.00%` becomes `0.80%`, NOT `0.00008%`!
function normalizePctValue(
  rawVal: number,
  isPctFormat: boolean,
  isBpsLabel: boolean,
  rawStr?: string,
  cellIsBpsFormat = false,
): number {
  if (isPctFormat && !cellIsBpsFormat) {
    if (rawStr && /%/.test(rawStr)) return rawVal;
    return rawVal * 100;
  }
  if (cellIsBpsFormat || isBpsLabel) {
    if (rawStr && /%/.test(rawStr)) return rawVal;
    return rawVal / 100;
  }
  return rawVal;
}

function scoreSheetForAttrib(sheet: XlsxSheetModel): number {
  let score = EXPLICIT_ATTRIB_SHEET_RE.test(sheet.name) ? 30 : 0;
  const rows = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    const list = rows.get(c.row) ?? [];
    list.push(c);
    rows.set(c.row, list);
  }
  const seen = new Set<FieldKey>();
  for (const cells of rows.values()) {
    cells.sort((a, b) => a.col - b.col);
    for (const c of cells) {
      const v = getCellValue(c);
      if (typeof v !== "string") continue;
      const cls = classifyQuantLabel(v);
      if (cls) seen.add(cls.key);
    }
  }
  score += seen.size * 5;
  return score;
}

function extractBrinsonScheduleFromSheet(sheet: XlsxSheetModel): BrinsonSectorRow[] {
  const byRow = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    const list = byRow.get(c.row) ?? [];
    list.push(c);
    byRow.set(c.row, list);
  }
  const sortedRowNums = Array.from(byRow.keys()).sort((a, b) => a - b);

  type ColRole =
    | "sector"
    | "wp"
    | "wb"
    | "wa"
    | "rp"
    | "rb"
    | "alloc"
    | "select"
    | "inter"
    | "total";

  const classifyColHeader = (h: string): { role: ColRole; isBps: boolean } | null => {
    const s = h.replace(/\s+/g, " ").trim().toLowerCase();
    if (!s) return null;
    const isBps = /\bbps\b|\bbasis\s+points?\b/.test(s);
    if (/^(?:sector|gics\s+sector|asset\s+class|sleeve|region|country|segment|bucket|factor\s+group|category)\b/.test(s)) {
      return { role: "sector", isBps: false };
    }
    if (/\b(?:port(?:folio)?\s*(?:wt|weight)|w_?p|fund\s*(?:wt|weight))\b/.test(s)) return { role: "wp", isBps: false };
    if (/\b(?:bench(?:mark)?\s*(?:wt|weight)|bmk\s*(?:wt|weight)|index\s*(?:wt|weight)|w_?b)\b/.test(s)) return { role: "wb", isBps: false };
    if (/\b(?:active\s*(?:wt|weight)|over\s*\/?\s*under|w_?p\s*-\s*w_?b)\b/.test(s)) return { role: "wa", isBps: false };
    if (/\b(?:port(?:folio)?\s*ret(?:urn)?|fund\s*ret(?:urn)?|r_?p)\b/.test(s)) return { role: "rp", isBps };
    if (/\b(?:bench(?:mark)?\s*ret(?:urn)?|bmk\s*ret(?:urn)?|index\s*ret(?:urn)?|r_?b)\b/.test(s)) return { role: "rb", isBps };
    if (/\b(?:alloc(?:ation)?(?:\s+effect)?)\b/.test(s)) return { role: "alloc", isBps };
    if (/\b(?:select(?:ion)?(?:\s+effect)?)\b/.test(s)) return { role: "select", isBps };
    if (/\b(?:inter(?:action)?(?:\s+effect)?)\b/.test(s)) return { role: "inter", isBps };
    if (/\b(?:total\s+(?:effect|attrib(?:ution)?|active)|net\s+effect)\b/.test(s)) return { role: "total", isBps };
    return null;
  };

  let headerRowNum = -1;
  let colMap = new Map<number, { role: ColRole; isBps: boolean }>();

  for (const rNum of sortedRowNums) {
    const cells = (byRow.get(rNum) ?? []).slice().sort((a, b) => a.col - b.col);
    const candidate = new Map<number, { role: ColRole; isBps: boolean }>();
    const rolesSeen = new Set<ColRole>();
    for (const c of cells) {
      const v = getCellValue(c);
      if (typeof v !== "string") continue;
      const cls = classifyColHeader(v);
      if (cls && !rolesSeen.has(cls.role)) {
        candidate.set(c.col, cls);
        rolesSeen.add(cls.role);
      }
    }
    const hasWeightsOrReturns =
      (rolesSeen.has("wp") && rolesSeen.has("wb")) ||
      (rolesSeen.has("alloc") && rolesSeen.has("select"));
    if (rolesSeen.has("sector") && hasWeightsOrReturns && rolesSeen.size >= 3) {
      headerRowNum = rNum;
      colMap = candidate;
      break;
    }
  }

  if (headerRowNum < 0) return [];

  let sectorCol = -1;
  for (const [col, info] of colMap.entries()) {
    if (info.role === "sector") {
      sectorCol = col;
      break;
    }
  }
  if (sectorCol < 0) return [];

  const rows: BrinsonSectorRow[] = [];
  const rowFormattedFlags: Array<Record<string, boolean>> = [];
  let consecutiveBlanks = 0;

  for (const rNum of sortedRowNums) {
    if (rNum <= headerRowNum) continue;
    const cells = byRow.get(rNum) ?? [];
    const byCol = new Map<number, XlsxCellModel>();
    for (const c of cells) byCol.set(c.col, c);

    const secCell = byCol.get(sectorCol);
    const secVal = secCell ? getCellValue(secCell) : undefined;
    const secLabel = typeof secVal === "string" ? secVal.replace(/\s+/g, " ").trim() : "";
    if (!secLabel) {
      consecutiveBlanks++;
      if (consecutiveBlanks >= 2 && rows.length > 0) break;
      continue;
    }
    consecutiveBlanks = 0;

    if (isSummaryTotalRowLabel(secLabel)) {
      if (rows.length > 0) break;
      continue;
    }

    const rowObj: BrinsonSectorRow = {
      sectorName: secLabel,
      row: rNum,
      refs: {},
    };
    const rowMeta: Record<string, boolean> = {};
    let numericHits = 0;

    for (const [col, info] of colMap.entries()) {
      if (info.role === "sector") continue;
      const cell = byCol.get(col);
      if (!cell) continue;
      const num = getNumericCell(cell);
      if (!num) continue;
      numericHits++;
      const cv = getCellValue(cell);
      const rawStr = typeof cv === "string" ? cv : undefined;
      const val = normalizePctValue(num.value, num.isPctFormat, info.isBps, rawStr, num.isBpsFormat);
      const wasExplicitlyFormatted = num.isPctFormat || info.isBps || num.isBpsFormat;
      rowMeta[info.role] = wasExplicitlyFormatted;
      const ref: QuantAttribCellRef = {
        sheet: sheet.name,
        address: cell.address,
        label: `${secLabel} ${info.role}`,
        sourceKind: "xlsx",
      };
      switch (info.role) {
        case "wp":
          rowObj.portfolioWeightPct = val;
          rowObj.refs!.portfolioWeightPct = ref;
          break;
        case "wb":
          rowObj.benchmarkWeightPct = val;
          rowObj.refs!.benchmarkWeightPct = ref;
          break;
        case "wa":
          rowObj.activeWeightPct = val;
          rowObj.refs!.activeWeightPct = ref;
          break;
        case "rp":
          rowObj.portfolioReturnPct = val;
          rowObj.refs!.portfolioReturnPct = ref;
          break;
        case "rb":
          rowObj.benchmarkReturnPct = val;
          rowObj.refs!.benchmarkReturnPct = ref;
          break;
        case "alloc":
          rowObj.allocationEffectPct = val;
          rowObj.refs!.allocationEffectPct = ref;
          break;
        case "select":
          rowObj.selectionEffectPct = val;
          rowObj.refs!.selectionEffectPct = ref;
          break;
        case "inter":
          rowObj.interactionEffectPct = val;
          rowObj.refs!.interactionEffectPct = ref;
          break;
        case "total":
          rowObj.totalEffectPct = val;
          rowObj.refs!.totalEffectPct = ref;
          break;
      }
    }

    if (numericHits >= 2) {
      rows.push(rowObj);
      rowFormattedFlags.push(rowMeta);
    } else if (rows.length > 0) {
      break;
    }
  }

  // RT137-04: If unformatted decimal weights sum to ~1.0, consistently scale ALL unformatted decimal schedule columns (weights, returns, effects) by 100!
  if (rows.length >= 2) {
    const wpRowsAll = rows.filter((r) => r.portfolioWeightPct !== undefined);
    const wbRowsAll = rows.filter((r) => r.benchmarkWeightPct !== undefined);
    const sumWp = wpRowsAll.reduce((s, r) => s + r.portfolioWeightPct!, 0);
    const sumWb = wbRowsAll.reduce((s, r) => s + r.benchmarkWeightPct!, 0);
    const wpLooksDecimal = wpRowsAll.length >= 2 && sumWp > 0.5 && sumWp <= 1.5;
    const wbLooksDecimal = wbRowsAll.length === 0 || (sumWb > 0.5 && sumWb <= 1.5);
    if (wpLooksDecimal && wbLooksDecimal) {
      rows.forEach((r, idx) => {
        const meta = rowFormattedFlags[idx] ?? {};
        if (r.portfolioWeightPct !== undefined && !meta.wp) r.portfolioWeightPct *= 100;
        if (r.benchmarkWeightPct !== undefined && !meta.wb) r.benchmarkWeightPct *= 100;
        if (r.activeWeightPct !== undefined && !meta.wa) r.activeWeightPct *= 100;
        if (r.portfolioReturnPct !== undefined && !meta.rp) r.portfolioReturnPct *= 100;
        if (r.benchmarkReturnPct !== undefined && !meta.rb) r.benchmarkReturnPct *= 100;
        if (r.allocationEffectPct !== undefined && !meta.alloc) r.allocationEffectPct *= 100;
        if (r.selectionEffectPct !== undefined && !meta.select) r.selectionEffectPct *= 100;
        if (r.interactionEffectPct !== undefined && !meta.inter) r.interactionEffectPct *= 100;
        if (r.totalEffectPct !== undefined && !meta.total) r.totalEffectPct *= 100;
      });
    }
  }

  return rows;
}

function extractBrinsonScheduleFromPdf(pdfModel: PdfExtractionResult): BrinsonSectorRow[] {
  const results: BrinsonSectorRow[] = [];
  for (let tblIdx = 0; tblIdx < pdfModel.tables.length; tblIdx++) {
    const tbl = pdfModel.tables[tblIdx]!;
    if (!tbl.headers || tbl.headers.length < 3 || !tbl.rows || tbl.rows.length < 2) continue;
    type ColRole = "sector" | "wp" | "wb" | "wa" | "rp" | "rb" | "alloc" | "select" | "inter" | "total";
    const classify = (h: string): { role: ColRole; isBps: boolean } | null => {
      const s = h.replace(/\s+/g, " ").trim().toLowerCase();
      const isBps = /\bbps\b|\bbasis\s+points?\b/.test(s);
      if (/^(?:sector|gics\s+sector|asset\s+class|sleeve|region|segment|bucket|category)\b/.test(s)) return { role: "sector", isBps: false };
      if (/\b(?:port(?:folio)?\s*(?:wt|weight)|w_?p)\b/.test(s)) return { role: "wp", isBps: false };
      if (/\b(?:bench(?:mark)?\s*(?:wt|weight)|bmk\s*(?:wt|weight)|w_?b)\b/.test(s)) return { role: "wb", isBps: false };
      if (/\b(?:active\s*(?:wt|weight))\b/.test(s)) return { role: "wa", isBps: false };
      if (/\b(?:port(?:folio)?\s*ret(?:urn)?|r_?p)\b/.test(s)) return { role: "rp", isBps };
      if (/\b(?:bench(?:mark)?\s*ret(?:urn)?|bmk\s*ret(?:urn)?|r_?b)\b/.test(s)) return { role: "rb", isBps };
      if (/\b(?:alloc(?:ation)?)\b/.test(s)) return { role: "alloc", isBps };
      if (/\b(?:select(?:ion)?)\b/.test(s)) return { role: "select", isBps };
      if (/\b(?:inter(?:action)?)\b/.test(s)) return { role: "inter", isBps };
      if (/\b(?:total\s+(?:effect|attrib(?:ution)?|active))\b/.test(s)) return { role: "total", isBps };
      return null;
    };

    const roleByHeaderIdx = new Map<number, { role: ColRole; isBps: boolean }>();
    const rolesSeen = new Set<ColRole>();
    tbl.headers.forEach((h, idx) => {
      const c = classify(h);
      if (c && !rolesSeen.has(c.role)) {
        roleByHeaderIdx.set(idx, c);
        rolesSeen.add(c.role);
      }
    });
    const hasCore = (rolesSeen.has("wp") && rolesSeen.has("wb")) || (rolesSeen.has("alloc") && rolesSeen.has("select"));
    if (!hasCore || rolesSeen.size < 3) continue;

    // Align colOffset when headers[0] is a label column ("Sector") and row.cells starts at colIndex 0
    const firstHeaderIsLabel = roleByHeaderIdx.get(0)?.role === "sector";
    const firstRowMinColIdx = tbl.rows.reduce((min, r) => {
      for (const c of r.cells) if (c.colIndex < min) min = c.colIndex;
      return min;
    }, Number.POSITIVE_INFINITY);
    const colOffset = firstHeaderIsLabel && firstRowMinColIdx === 0 ? 1 : 0;

    const tblRows: BrinsonSectorRow[] = [];
    const tblFmtFlags: Array<Record<string, boolean>> = [];
    for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
      const r = tbl.rows[rIdx]!;
      if (r.isTotal || r.isSubtotal) continue;
      const secLabel = r.label.replace(/\s+/g, " ").trim();
      if (!secLabel || isSummaryTotalRowLabel(secLabel)) continue;

      const rowObj: BrinsonSectorRow = { sectorName: secLabel, row: rIdx + 1, refs: {} };
      const rowMeta: Record<string, boolean> = {};
      let hits = 0;
      for (const cell of r.cells) {
        const mappedHeaderIdx = cell.colIndex + colOffset;
        const info = roleByHeaderIdx.get(mappedHeaderIdx);
        if (!info || info.role === "sector") continue;
        // RT137-03: Skip zero-dash placeholder cells in PDF tables!
        if (cell.parsed.isZeroDash || /^(?:[-–—]+|n\/a|na)$/i.test(cell.rawText.trim())) continue;
        const parsed = parseInlineNumericValue(cell.rawText);
        const rawVal = parsed ? parsed.value : Number(cell.parsed.valueMicro) / 1_000_000;
        if (!Number.isFinite(rawVal)) continue;
        hits++;
        // RT137-02: Respect BOTH column-header bps AND cell-level bps ("80 bps"), while honoring `%`!
        const isCellPct = Boolean(parsed?.isPct || cell.parsed.isPercent);
        const isCellBps = Boolean(parsed?.isBps || cell.parsed.isBps);
        const val = (info.isBps || isCellBps) && !isCellPct ? rawVal / 100 : rawVal;
        rowMeta[info.role] = isCellPct || info.isBps || isCellBps;
        const ref: QuantAttribCellRef = {
          sheet: `Page ${tbl.page}`,
          address: `T${tblIdx + 1}R${rIdx + 1}C${cell.colIndex + 1}`,
          label: `${secLabel} ${info.role}`,
          sourceKind: "pdf",
        };
        switch (info.role) {
          case "wp":
            rowObj.portfolioWeightPct = val;
            rowObj.refs!.portfolioWeightPct = ref;
            break;
          case "wb":
            rowObj.benchmarkWeightPct = val;
            rowObj.refs!.benchmarkWeightPct = ref;
            break;
          case "wa":
            rowObj.activeWeightPct = val;
            rowObj.refs!.activeWeightPct = ref;
            break;
          case "rp":
            rowObj.portfolioReturnPct = val;
            rowObj.refs!.portfolioReturnPct = ref;
            break;
          case "rb":
            rowObj.benchmarkReturnPct = val;
            rowObj.refs!.benchmarkReturnPct = ref;
            break;
          case "alloc":
            rowObj.allocationEffectPct = val;
            rowObj.refs!.allocationEffectPct = ref;
            break;
          case "select":
            rowObj.selectionEffectPct = val;
            rowObj.refs!.selectionEffectPct = ref;
            break;
          case "inter":
            rowObj.interactionEffectPct = val;
            rowObj.refs!.interactionEffectPct = ref;
            break;
          case "total":
            rowObj.totalEffectPct = val;
            rowObj.refs!.totalEffectPct = ref;
            break;
        }
      }
      if (hits >= 2) {
        tblRows.push(rowObj);
        tblFmtFlags.push(rowMeta);
      }
    }
    // RT137-04: Consistent decimal-weight scaling for unformatted PDF schedules too!
    if (tblRows.length >= 2) {
      const wpRowsAll = tblRows.filter((r) => r.portfolioWeightPct !== undefined);
      const wbRowsAll = tblRows.filter((r) => r.benchmarkWeightPct !== undefined);
      const sumWp = wpRowsAll.reduce((s, r) => s + r.portfolioWeightPct!, 0);
      const sumWb = wbRowsAll.reduce((s, r) => s + r.benchmarkWeightPct!, 0);
      if (wpRowsAll.length >= 2 && sumWp > 0.5 && sumWp <= 1.5 && (wbRowsAll.length === 0 || (sumWb > 0.5 && sumWb <= 1.5))) {
        tblRows.forEach((r, idx) => {
          const meta = tblFmtFlags[idx] ?? {};
          if (r.portfolioWeightPct !== undefined && !meta.wp) r.portfolioWeightPct *= 100;
          if (r.benchmarkWeightPct !== undefined && !meta.wb) r.benchmarkWeightPct *= 100;
          if (r.activeWeightPct !== undefined && !meta.wa) r.activeWeightPct *= 100;
          if (r.portfolioReturnPct !== undefined && !meta.rp) r.portfolioReturnPct *= 100;
          if (r.benchmarkReturnPct !== undefined && !meta.rb) r.benchmarkReturnPct *= 100;
          if (r.allocationEffectPct !== undefined && !meta.alloc) r.allocationEffectPct *= 100;
          if (r.selectionEffectPct !== undefined && !meta.select) r.selectionEffectPct *= 100;
          if (r.interactionEffectPct !== undefined && !meta.inter) r.interactionEffectPct *= 100;
          if (r.totalEffectPct !== undefined && !meta.total) r.totalEffectPct *= 100;
        });
      }
      results.push(...tblRows);
      break;
    }
  }
  return results;
}

export function runQuantPortfolioAttributionAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: QuantAttribAuditOptions = {},
): QuantAttribAuditReport {
  const maxTePct = options.maxTePct !== undefined && Number.isFinite(options.maxTePct) ? options.maxTePct : 8.0;
  const minSharpe = options.minSharpe !== undefined && Number.isFinite(options.minSharpe) ? options.minSharpe : 0.5;
  const minIr = options.minIr !== undefined && Number.isFinite(options.minIr) ? options.minIr : 0.25;
  const minActiveSharePct =
    options.minActiveSharePct !== undefined && Number.isFinite(options.minActiveSharePct) ? options.minActiveSharePct : 60.0;
  const maxDrawdownLimitPct =
    options.maxDrawdownPct !== undefined && Number.isFinite(options.maxDrawdownPct) ? options.maxDrawdownPct : 20.0;

  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];
  const mergedFields = new Map<FieldKey, ExtractedField>();
  const currencyVotes = new Map<string, number>();
  const allEvalErrors: Array<{ sheet: string; address: string; error: string }> = [];
  let sectorSchedule: BrinsonSectorRow[] = [];
  let primarySheetName = "Portfolio Attribution";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Untitled Portfolio";
  let sourceKind: "xlsx" | "pdf" | "none" = "none";

  const addCurrencyVote = (ccy: string | undefined, weight = 1) => {
    if (!ccy) return;
    const u = ccy.toUpperCase();
    currencyVotes.set(u, (currencyVotes.get(u) ?? 0) + weight);
  };

  const upsertField = (key: FieldKey, ef: ExtractedField) => {
    const prev = mergedFields.get(key);
    if (!prev || ef.score > prev.score) {
      mergedFields.set(key, ef);
    }
  };

  const ingestXlsx = (wb: XlsxWorkbookModel) => {
    sourceKind = "xlsx";
    sourceName = wb.fileName;

    const scoredSheets = wb.sheets.map((s) => ({ sheet: s, score: scoreSheetForAttrib(s) }));
    const hasExplicitSheet = scoredSheets.some((x) => EXPLICIT_ATTRIB_SHEET_RE.test(x.sheet.name));
    const candidateSheets = scoredSheets
      .filter((x) => (hasExplicitSheet ? EXPLICIT_ATTRIB_SHEET_RE.test(x.sheet.name) || x.score >= 15 : x.score >= 10))
      .sort((a, b) => b.score - a.score);

    const sheetsToScan = candidateSheets.length > 0 ? candidateSheets : scoredSheets.filter((x) => x.score > 0);
    if (sheetsToScan[0]) primarySheetName = sheetsToScan[0].sheet.name;

    for (const { sheet, score: sheetScore } of sheetsToScan) {
      // Detect sheet banner scale & currency
      let sheetScale = 1;
      let sheetCcy: string | undefined;
      for (const c of sheet.cells.values()) {
        const cv = getCellValue(c);
        if (c.row <= 8 && typeof cv === "string") {
          const b = detectQuantBannerScale(cv);
          if (b.multiplier > sheetScale) sheetScale = b.multiplier;
          if (b.currency && !sheetCcy) sheetCcy = b.currency;
        }
        const cerr = getCellError(c);
        if (cerr) {
          allEvalErrors.push({ sheet: sheet.name, address: c.address, error: cerr });
        }
      }
      if (sheetCcy) addCurrencyVote(sheetCcy, 3);

      // Extract Brinson multi-sector schedule
      if (sectorSchedule.length === 0) {
        const sched = extractBrinsonScheduleFromSheet(sheet);
        if (sched.length > 0) sectorSchedule = sched;
      }

      // Extract row-level scalar metrics
      const byRow = new Map<number, XlsxCellModel[]>();
      for (const c of sheet.cells.values()) {
        const list = byRow.get(c.row) ?? [];
        list.push(c);
        byRow.set(c.row, list);
      }

      // RT137-11: Detect Note/Ref footnote columns so ingestXlsx skips footnote indices!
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
          const cls = classifyQuantLabel(labelText);
          if (!cls) continue;

          // Find first valid numeric cell to the right on the same row, skipping Note/Ref columns
          let valCell: XlsxCellModel | undefined;
          let numInfo: { value: number; isPctFormat: boolean; isBpsFormat: boolean } | null = null;
          for (let j = i + 1; j < cells.length; j++) {
            const cand = cells[j]!;
            if (noteCols.has(cand.col)) continue;
            const parsed = getNumericCell(cand);
            if (!parsed) continue;
            // Also skip small unformatted integer note markers (1..25) when another numeric cell sits right next to it
            const nextCand = j + 1 < cells.length ? cells[j + 1] : undefined;
            if (
              !parsed.isPctFormat &&
              !parsed.isBpsFormat &&
              Number.isInteger(parsed.value) &&
              parsed.value >= 1 &&
              parsed.value <= 25 &&
              nextCand &&
              getNumericCell(nextCand) &&
              (nextCand.isPercentFmt || Boolean(nextCand.numFmt && /[%$€£¥₹,.]/.test(nextCand.numFmt)))
            ) {
              continue;
            }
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
          if (MONEY_FIELDS.has(cls.key)) {
            const inlineScale = detectInlineScale(labelText);
            const effScale = inlineScale > 0 ? inlineScale : sheetScale;
            if (!valCell.inlineSuffixScaled && !(rawStr && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(rawStr))) {
              finalVal *= effScale;
            }
          } else if (isPctField(cls.key)) {
            finalVal = normalizePctValue(numInfo.value, numInfo.isPctFormat, cls.isBpsLabel, rawStr, numInfo.isBpsFormat);
          }

          upsertField(cls.key, {
            value: finalVal,
            rawIsPctFormat: numInfo.isPctFormat,
            rawIsPctLabel: /%|\bpct\b|\bpercent\b/i.test(labelText),
            rawIsBpsLabel: cls.isBpsLabel || numInfo.isBpsFormat,
            ref: {
              sheet: sheet.name,
              address: valCell.address,
              label: labelText,
              sourceKind: "xlsx",
            },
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
      const bText = [tbl.title, tbl.bannerText ?? ""].join(" ");
      const b = detectQuantBannerScale(bText);
      const tScale = Math.max(b.multiplier, Number(tbl.bannerScale) || 1);
      if (tScale > docScale) docScale = tScale;
      if (b.currency) addCurrencyVote(b.currency, 3);
    }

    // Extract multi-sector Brinson schedule from PDF tables
    sectorSchedule = extractBrinsonScheduleFromPdf(pdf);

    // Extract scalar fields from PDF tables
    for (let tblIdx = 0; tblIdx < pdf.tables.length; tblIdx++) {
      const tbl = pdf.tables[tblIdx]!;
      let tblScale = Math.max(docScale, Number(tbl.bannerScale) || 1);
      const hdrJoined = [tbl.title, tbl.bannerText ?? "", ...tbl.headers].join(" ");
      const tb = detectQuantBannerScale(hdrJoined);
      if (tb.multiplier > 1) tblScale = tb.multiplier;
      if (tb.currency) addCurrencyVote(tb.currency, 2);

      for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
        const r = tbl.rows[rIdx]!;
        const cls = classifyQuantLabel(r.label);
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

        if (MONEY_FIELDS.has(cls.key)) {
          const inlineScale = detectInlineScale(r.label);
          const effScale = inlineScale > 0 ? inlineScale : tblScale;
          if (firstCell.scaleSource === "none" && !(parsed && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(firstCell.rawText))) {
            val *= effScale;
          }
        } else if (isPctField(cls.key)) {
          const cellIsPct = Boolean(parsed?.isPct || firstCell.parsed.isPercent);
          if ((cls.isBpsLabel || parsed?.isBps || firstCell.parsed.isBps) && !cellIsPct) {
            val = val / 100;
          }
        }
        upsertField(cls.key, {
          value: val,
          rawIsPctFormat: Boolean(parsed?.isPct || firstCell.parsed.isPercent),
          rawIsPctLabel: /%|\bpct\b|\bpercent\b/i.test(r.label),
          rawIsBpsLabel: cls.isBpsLabel || Boolean(parsed?.isBps || firstCell.parsed.isBps),
          ref: {
            sheet: `Page ${tbl.page}`,
            address: `T${tblIdx + 1}R${rIdx + 1}C${firstCell.colIndex + 1}`,
            label: r.label,
            sourceKind: "pdf",
          },
          score: 20 + cls.priority,
        });
      }
    }

    // Also parse structured narrative claims from PDF
    for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
      const nc = pdf.narrativeClaims[ni]!;
      if (nc.parsed.isZeroDash) continue;
      const cls = classifyQuantLabel(nc.label);
      if (!cls) continue;
      let val = Number(nc.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(val)) continue;
      const rowCcy = detectCurrencyFromText(nc.label) ?? nc.parsed.currency;
      if (rowCcy) addCurrencyVote(rowCcy, 2);
      if (isPctField(cls.key) && (cls.isBpsLabel || nc.parsed.isBps) && !nc.parsed.isPercent) {
        val = val / 100;
      }
      upsertField(cls.key, {
        value: val,
        rawIsPctFormat: nc.parsed.isPercent,
        rawIsPctLabel: /%|\bpct\b|\bpercent\b/i.test(nc.label),
        rawIsBpsLabel: cls.isBpsLabel || nc.parsed.isBps,
        ref: {
          sheet: `Page ${nc.page}`,
          address: `N${ni + 1}`,
          label: nc.label,
          sourceKind: "pdf",
        },
        score: 12 + cls.priority,
      });
    }
  };

  if (input.xlsxModel) {
    ingestXlsx(input.xlsxModel);
  }
  const hasStrongXlsxAnchor = Array.from(mergedFields.keys()).some((k) => STRONG_ATTRIB_ANCHORS.has(k));
  const hasXlsxQuantAnchors = (mergedFields.size >= 2 && hasStrongXlsxAnchor) || sectorSchedule.length >= 2;
  if (!hasXlsxQuantAnchors && input.pdfModel) {
    // Clean fallback reset so two different portfolios/currencies never merge
    mergedFields.clear();
    currencyVotes.clear();
    allEvalErrors.length = 0;
    warnings.length = 0;
    sectorSchedule = [];
    ingestPdf(input.pdfModel);
  } else if (hasXlsxQuantAnchors && input.pdfModel) {
    // RT137-11: Document when XLSX takes precedence over a companion PDF
    warnings.push(`Audited primary XLSX workbook (${sourceName}); companion PDF (${input.pdfModel.fileName}) was not merged into scalar attribution totals.`);
  }

  const hasStrongAnchor = Array.from(mergedFields.keys()).some((k) => STRONG_ATTRIB_ANCHORS.has(k));
  const hasAnchorSignals =
    (mergedFields.size >= 2 && hasStrongAnchor) ||
    sectorSchedule.length >= 2 ||
    (hasStrongAnchor && allEvalErrors.length > 0);

  // Determine currency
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
      "No Institutional Quantitative Portfolio Attribution, Brinson-Hood-Beebower, Sharpe/Sortino/Information Ratio, Active Share, or CAPM/Multi-Factor anchors were detected.",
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
      metrics: {
        currency,
        sectorCount: 0,
        attribScore: 0,
        attribGrade: "F",
      },
      checks: [],
      sectorSchedule: [],
      warnings,
    };
  }

  const getField = (k: FieldKey): ExtractedField | undefined => mergedFields.get(k);
  const getVal = (k: FieldKey): number | undefined => mergedFields.get(k)?.value;
  const getRef = (k: FieldKey): QuantAttribCellRef[] => {
    const f = mergedFields.get(k);
    return f ? [f.ref] : [];
  };
  const dedupeRefs = (refs: QuantAttribCellRef[]): QuantAttribCellRef[] => {
    const seen = new Set<string>();
    const out: QuantAttribCellRef[] = [];
    for (const r of refs) {
      const k = `${r.sourceKind ?? "xlsx"}:${r.sheet}!${r.address}`;
      if (!seen.has(k)) {
        seen.add(k);
        out.push(r);
      }
    }
    return out;
  };

  const checks: QuantAttribAuditCheck[] = [];
  let checkSeq = 0;
  let criticalBreach = false;

  const pushCheck = (
    kind: QuantAttribCheckKind,
    category: string,
    title: string,
    unit: QuantAttribAuditCheck["unit"],
    status: "PASS" | "WARNING" | "FAIL",
    detail: string,
    refs: QuantAttribCellRef[],
    expectedValue?: number,
    actualValue?: number,
    isCritical = false,
  ) => {
    checkSeq++;
    const severity = status === "PASS" ? "GREEN" : status === "WARNING" ? "AMBER" : "RED";
    if (status === "FAIL" && isCritical) criticalBreach = true;
    const variance =
      expectedValue !== undefined &&
      actualValue !== undefined &&
      Number.isFinite(expectedValue) &&
      Number.isFinite(actualValue)
        ? actualValue - expectedValue
        : undefined;
    checks.push({
      id: `QA-${String(checkSeq).padStart(2, "0")}`,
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
      severity,
      detail,
      refs: dedupeRefs(refs),
    });
  };

  // 0. Formula Integrity Gate (Fail-Closed)
  if (allEvalErrors.length > 0) {
    const firstErrs = allEvalErrors.slice(0, 6);
    pushCheck(
      "ATTRIB_EVAL_ERROR",
      "Formula Integrity Gate",
      "Spreadsheet Formula Error Gate (Zero #DIV/0! / #VALUE! / #REF!)",
      "MULT",
      "FAIL",
      `Detected ${allEvalErrors.length} spreadsheet formula evaluation error(s) on portfolio attribution sheet(s): ${firstErrs
        .map((e) => `${e.sheet}!${e.address} (${e.error})`)
        .join(", ")}.`,
      firstErrs.map((e) => ({ sheet: e.sheet, address: e.address, label: e.error, sourceKind: "xlsx" })),
      0,
      allEvalErrors.length,
      true,
    );
  }

  // Extract raw metrics (with fallback between portfolioReturnPct and grossReturnPct/netReturnPct)
  const portfolioAum = getVal("portfolioAum");
  const grossReturnPct = getVal("grossReturnPct");
  const netReturnPct = getVal("netReturnPct");
  const managementFeePct = getVal("managementFeePct");
  const performanceFeePct = getVal("performanceFeePct");
  const totalFeeDragPct = getVal("totalFeeDragPct");
  const portfolioReturnField = getField("portfolioReturnPct") ?? getField("grossReturnPct") ?? getField("netReturnPct");
  const portfolioReturnPct = portfolioReturnField?.value;
  const benchmarkReturnPct = getVal("benchmarkReturnPct");
  const activeReturnField = getField("activeReturnPct");
  const riskFreeRatePct = getVal("riskFreeRatePct");
  const targetMarPct = getVal("targetMarPct");
  const allocationEffectField = getField("allocationEffectPct");
  const selectionEffectField = getField("selectionEffectPct");
  const interactionEffectField = getField("interactionEffectPct");
  const totalAttributionField = getField("totalAttributionPct");
  const annualizedVolPct = getVal("annualizedVolPct");
  const benchmarkVolPct = getVal("benchmarkVolPct");
  const downsideDeviationPct = getVal("downsideDeviationPct");
  const trackingErrorPct = getVal("trackingErrorPct");
  const sharpeRatio = getVal("sharpeRatio");
  const sortinoRatio = getVal("sortinoRatio");
  const informationRatio = getVal("informationRatio");
  const treynorRatio = getVal("treynorRatio");
  const calmarRatio = getVal("calmarRatio");
  const maxDrawdownPct = getVal("maxDrawdownPct");
  const upsideCapturePct = getVal("upsideCapturePct");
  const downsideCapturePct = getVal("downsideCapturePct");
  const captureRatio = getVal("captureRatio");
  const portfolioBeta = getVal("portfolioBeta");
  const capmExpectedReturnPct = getVal("capmExpectedReturnPct");
  const jensensAlphaPct = getVal("jensensAlphaPct");
  const rSquaredField = getField("rSquaredPct");
  const activeShareField = getField("activeSharePct");
  const turnoverPct = getVal("turnoverPct");
  const marketFactorPct = getVal("marketFactorPct");
  const sizeFactorSmbPct = getVal("sizeFactorSmbPct");
  const valueFactorHmlPct = getVal("valueFactorHmlPct");
  const momentumFactorWmlPct = getVal("momentumFactorWmlPct");
  const qualityFactorRmwPct = getVal("qualityFactorRmwPct");
  const lowVolInvFactorCmaPct = getVal("lowVolInvFactorCmaPct");
  const factorResidualAlphaPct = getVal("factorResidualAlphaPct");

  const pctTol = 0.05; // 5 bps tolerance for percentage identities
  const ratioTol = 0.03;
  // RT137-12: Honor options.materiality for monetary AUM tolerance / audit transparency
  const monetaryMat =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : portfolioAum !== undefined && portfolioAum > 0
        ? Math.max(1, portfolioAum * 0.0005)
        : 1;
  // RT137-09: Detect long/short or leveraged portfolios from sector schedule weights
  const isLongShortOrLeveraged =
    sectorSchedule.some((r) => (r.portfolioWeightPct ?? 0) < -0.05) ||
    (sectorSchedule.length >= 2 &&
      sectorSchedule.every((r) => r.portfolioWeightPct !== undefined) &&
      sectorSchedule.reduce((s, r) => s + Math.abs(r.portfolioWeightPct!), 0) > 105);

  // RT137-08: Note if both Gross & Net return exist without an explicit Portfolio Return basis
  if (!getField("portfolioReturnPct") && grossReturnPct !== undefined && netReturnPct !== undefined) {
    warnings.push(
      `Both Gross (${grossReturnPct.toFixed(2)}%) and Net (${netReturnPct.toFixed(2)}%) returns reported without an explicit Portfolio Return row; using Gross Return as the attribution & Sharpe basis.`,
    );
  }

  // Guard negative AUM
  if (portfolioAum !== undefined && portfolioAum <= -monetaryMat) {
    pushCheck(
      "ATTRIB_BRINSON_BHB",
      "Portfolio Scale & GIPS",
      "Portfolio AUM Non-Negative Guard",
      "MONEY",
      "FAIL",
      `Reported Portfolio AUM (${formatQuantMoney(portfolioAum, currency)}) must be strictly positive (materiality ${formatQuantMoney(monetaryMat, currency)}).`,
      getRef("portfolioAum"),
      1,
      portfolioAum,
      true,
    );
  } else if (portfolioAum !== undefined && portfolioAum <= 0) {
    pushCheck(
      "ATTRIB_BRINSON_BHB",
      "Portfolio Scale & GIPS",
      "Portfolio AUM Non-Negative Guard",
      "MONEY",
      "FAIL",
      `Reported Portfolio AUM (${formatQuantMoney(portfolioAum, currency)}) must be strictly positive.`,
      getRef("portfolioAum"),
      1,
      portfolioAum,
      true,
    );
  }

  // 1. GIPS Gross-to-Net Fee Bridge (RT137-08: preserve fee rebate signs & cross-check mgmt + perf === totalFeeDrag!)
  if (managementFeePct !== undefined && performanceFeePct !== undefined && totalFeeDragPct !== undefined) {
    const sumComp = managementFeePct + performanceFeePct;
    const diffFee = Math.abs(sumComp - totalFeeDragPct);
    const diffAbsFee = Math.abs(Math.abs(sumComp) - Math.abs(totalFeeDragPct));
    const bestDiff = Math.min(diffFee, diffAbsFee);
    pushCheck(
      "ATTRIB_BRINSON_BHB",
      "GIPS Gross-to-Net Bridge",
      "Fee Component Footing (Mgmt + Perf = Total Fee Drag)",
      "PCT",
      bestDiff <= pctTol ? "PASS" : "FAIL",
      `Management Fee (${managementFeePct.toFixed(2)}%) + Performance Fee (${performanceFeePct.toFixed(2)}%) = ${sumComp.toFixed(2)}% vs Total Fee Drag ${totalFeeDragPct.toFixed(2)}%.`,
      [...getRef("managementFeePct"), ...getRef("performanceFeePct"), ...getRef("totalFeeDragPct")],
      sumComp,
      totalFeeDragPct,
      bestDiff > 0.25,
    );
  }

  if (grossReturnPct !== undefined && netReturnPct !== undefined) {
    const refs = [...getRef("grossReturnPct"), ...getRef("netReturnPct")];
    const hasFeeRebate = (managementFeePct ?? 0) < 0 || (performanceFeePct ?? 0) < 0;
    if (netReturnPct > grossReturnPct + 0.01 && !hasFeeRebate) {
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "GIPS Gross-to-Net Bridge",
        "GIPS Net Return <= Gross Return Coherence",
        "PCT",
        "FAIL",
        `Reported Net Return (${netReturnPct.toFixed(2)}%) exceeds Gross Return (${grossReturnPct.toFixed(2)}%) — GIPS fee-bridge contradiction!`,
        refs,
        grossReturnPct,
        netReturnPct,
        true,
      );
    } else {
      let feeDrag: number | undefined;
      if (totalFeeDragPct !== undefined) {
        // Support negative outflow presentation ONLY when totalFeeDragPct <= 0 and gross + totalFeeDrag ties to net
        feeDrag = totalFeeDragPct < 0 && Math.abs(grossReturnPct + totalFeeDragPct - netReturnPct) <= pctTol ? -totalFeeDragPct : totalFeeDragPct;
      } else if (managementFeePct !== undefined || performanceFeePct !== undefined) {
        const rawSum = (managementFeePct ?? 0) + (performanceFeePct ?? 0);
        const allNonPositive = (managementFeePct ?? 0) <= 0 && (performanceFeePct ?? 0) <= 0;
        feeDrag = allNonPositive && Math.abs(grossReturnPct + rawSum - netReturnPct) <= pctTol ? -rawSum : rawSum;
      }
      if (feeDrag !== undefined) {
        const expectedNet = grossReturnPct - feeDrag;
        const diff = Math.abs(netReturnPct - expectedNet);
        const feeRefs = [...refs, ...getRef("totalFeeDragPct"), ...getRef("managementFeePct"), ...getRef("performanceFeePct")];
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "GIPS Gross-to-Net Bridge",
          "GIPS Gross-to-Net Fee Bridge (Net = Gross − Fees)",
          "PCT",
          diff <= pctTol ? "PASS" : "FAIL",
          `Expected Net Return ${expectedNet.toFixed(2)}% (Gross ${grossReturnPct.toFixed(2)}% − Fee Drag ${feeDrag.toFixed(2)}%) vs Reported ${netReturnPct.toFixed(2)}% (Δ ${(netReturnPct - expectedNet).toFixed(2)}%).`,
          feeRefs,
          expectedNet,
          netReturnPct,
          diff > 0.25,
        );
      } else {
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "GIPS Gross-to-Net Bridge",
          "GIPS Net Return <= Gross Return Coherence",
          "PCT",
          "PASS",
          `Net Return (${netReturnPct.toFixed(2)}%) is properly below Gross Return (${grossReturnPct.toFixed(2)}%), implying ${(grossReturnPct - netReturnPct).toFixed(2)}% fee drag.`,
          refs,
          grossReturnPct,
          netReturnPct,
        );
      }
    }
  }

  // 2. Active Return Proof (R_p - R_b) — RT137-04: no opportunistic 100x flipping that masks real 100x bugs!
  let resolvedActiveReturnPct: number | undefined = activeReturnField?.value;
  if (portfolioReturnPct !== undefined && benchmarkReturnPct !== undefined) {
    const expectedActive = portfolioReturnPct - benchmarkReturnPct;
    if (activeReturnField !== undefined) {
      resolvedActiveReturnPct = activeReturnField.value;
      const diff = Math.abs(activeReturnField.value - expectedActive);
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "Brinson-Hood-Beebower Attribution",
        "Active Return Identity (R_p − R_b)",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Active Return ${expectedActive.toFixed(2)}% (Portfolio ${portfolioReturnPct.toFixed(2)}% − Benchmark ${benchmarkReturnPct.toFixed(2)}%) vs Reported ${activeReturnField.value.toFixed(2)}% (Δ ${(activeReturnField.value - expectedActive).toFixed(2)}%).`,
        [...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...getRef("benchmarkReturnPct"), ...getRef("activeReturnPct")],
        expectedActive,
        activeReturnField.value,
        diff > 0.25,
      );
    } else {
      resolvedActiveReturnPct = expectedActive;
    }
  }

  // 3. Brinson-Hood-Beebower (BHB) Summary Attribution Identity: Allocation + Selection + Interaction = Active Return
  const schedAllocFallback = sectorSchedule.some((r) => r.allocationEffectPct !== undefined)
    ? sectorSchedule.reduce((s, r) => s + (r.allocationEffectPct ?? 0), 0)
    : undefined;
  const schedSelectFallback = sectorSchedule.some((r) => r.selectionEffectPct !== undefined)
    ? sectorSchedule.reduce((s, r) => s + (r.selectionEffectPct ?? 0), 0)
    : undefined;
  const schedInterFallback = sectorSchedule.some((r) => r.interactionEffectPct !== undefined)
    ? sectorSchedule.reduce((s, r) => s + (r.interactionEffectPct ?? 0), 0)
    : undefined;

  const allocationPct = allocationEffectField?.value ?? schedAllocFallback;
  const selectionPct = selectionEffectField?.value ?? schedSelectFallback;
  const interactionPct = interactionEffectField?.value ?? schedInterFallback;
  const totalAttribPct = totalAttributionField?.value;

  // Derive Active Return from sector schedule weighted returns when summary returns are absent (RT137-05)
  if (resolvedActiveReturnPct === undefined && sectorSchedule.length >= 2) {
    const allPR = sectorSchedule.every((r) => r.portfolioWeightPct !== undefined && r.portfolioReturnPct !== undefined);
    const allBR = sectorSchedule.every((r) => r.benchmarkWeightPct !== undefined && r.benchmarkReturnPct !== undefined);
    if (allPR && allBR) {
      const wRp = sectorSchedule.reduce((s, r) => s + (r.portfolioWeightPct! / 100) * r.portfolioReturnPct!, 0);
      const wRb = sectorSchedule.reduce((s, r) => s + (r.benchmarkWeightPct! / 100) * r.benchmarkReturnPct!, 0);
      resolvedActiveReturnPct = wRp - wRb;
    }
  }

  if (allocationPct !== undefined && selectionPct !== undefined) {
    const sumBHB = allocationPct + selectionPct + (interactionPct ?? 0);
    const bhbRefs = [
      ...getRef("allocationEffectPct"),
      ...getRef("selectionEffectPct"),
      ...getRef("interactionEffectPct"),
      ...getRef("totalAttributionPct"),
    ];
    if (totalAttribPct !== undefined) {
      const diffTotal = Math.abs(totalAttribPct - sumBHB);
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "Brinson-Hood-Beebower Attribution",
        "BHB Total Attribution Sum (Alloc + Select + Inter)",
        "PCT",
        diffTotal <= pctTol ? "PASS" : "FAIL",
        `Sum of Attribution Effects = ${sumBHB.toFixed(2)}% (Alloc ${allocationPct.toFixed(2)}% + Select ${selectionPct.toFixed(2)}%${interactionPct !== undefined ? ` + Inter ${interactionPct.toFixed(2)}%` : ""}) vs Reported Total Attribution ${totalAttribPct.toFixed(2)}% (Plug ${(totalAttribPct - sumBHB).toFixed(2)}%).`,
        bhbRefs,
        sumBHB,
        totalAttribPct,
        diffTotal > 0.15,
      );
    }

    if (resolvedActiveReturnPct !== undefined) {
      const diffAct = Math.abs(sumBHB - resolvedActiveReturnPct);
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "Brinson-Hood-Beebower Attribution",
        "Brinson Attribution Ties to Active Return (Zero Plug)",
        "PCT",
        diffAct <= pctTol ? "PASS" : "FAIL",
        `Attribution Components Sum (${sumBHB.toFixed(2)}%) vs Active Return (${resolvedActiveReturnPct.toFixed(2)}%) — Unexplained Attribution Plug: ${(resolvedActiveReturnPct - sumBHB).toFixed(2)}%.`,
        [...bhbRefs, ...getRef("activeReturnPct"), ...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...getRef("benchmarkReturnPct")],
        resolvedActiveReturnPct,
        sumBHB,
        diffAct > 0.15,
      );
    }
  }

  // 4. Risk-Adjusted Performance & Volatility Coherence Checks
  if (annualizedVolPct !== undefined && annualizedVolPct <= 0) {
    pushCheck(
      "ATTRIB_RISK_RATIOS",
      "Risk-Adjusted Performance",
      "Annualized Volatility Positive Guard",
      "PCT",
      "FAIL",
      `Annualized Volatility (${annualizedVolPct.toFixed(2)}%) must be strictly positive.`,
      getRef("annualizedVolPct"),
      0.01,
      annualizedVolPct,
      true,
    );
  }

  // Sharpe Ratio Proof (RT137-08: downgrade mismatch to WARNING if R_f was omitted rather than assuming 0% as hard FAIL!)
  if (sharpeRatio !== undefined && portfolioReturnPct !== undefined && annualizedVolPct !== undefined) {
    const rfMissing = riskFreeRatePct === undefined;
    const rf = riskFreeRatePct ?? 0;
    const refs = [...getRef("sharpeRatio"), ...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...getRef("riskFreeRatePct"), ...getRef("annualizedVolPct")];
    if (annualizedVolPct <= 0) {
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Risk-Adjusted Performance",
        "Sharpe Ratio Formula Reconciliation",
        "MULT",
        "FAIL",
        `Cannot compute Sharpe Ratio with non-positive Annualized Volatility (${annualizedVolPct.toFixed(2)}%).`,
        refs,
        undefined,
        sharpeRatio,
        true,
      );
    } else {
      const expSharpe = (portfolioReturnPct - rf) / annualizedVolPct;
      const diff = Math.abs(sharpeRatio - expSharpe);
      const st = diff <= ratioTol ? "PASS" : rfMissing ? "WARNING" : "FAIL";
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Risk-Adjusted Performance",
        "Sharpe Ratio Proof [(R_p − R_f) / σ_p]",
        "MULT",
        st,
        `Expected Sharpe ${expSharpe.toFixed(2)}x [(${portfolioReturnPct.toFixed(2)}% − ${rf.toFixed(2)}%${rfMissing ? " assumed R_f" : ""}) / ${annualizedVolPct.toFixed(2)}%] vs Reported ${sharpeRatio.toFixed(2)}x (Δ ${(sharpeRatio - expSharpe).toFixed(2)}x).`,
        refs,
        expSharpe,
        sharpeRatio,
        st === "FAIL" && diff > 0.15,
      );
    }
  }
  const effectiveSharpe =
    sharpeRatio ??
    (portfolioReturnPct !== undefined && annualizedVolPct !== undefined && annualizedVolPct > 0
      ? (portfolioReturnPct - (riskFreeRatePct ?? 0)) / annualizedVolPct
      : undefined);
  if (effectiveSharpe !== undefined) {
    const status = effectiveSharpe < 0 ? "FAIL" : effectiveSharpe < minSharpe ? "WARNING" : "PASS";
    pushCheck(
      "ATTRIB_RISK_RATIOS",
      "Risk-Adjusted Performance",
      `Sharpe Ratio Floor Gate (>= ${minSharpe.toFixed(2)}x)`,
      "MULT",
      status,
      `Portfolio Sharpe Ratio is ${effectiveSharpe.toFixed(2)}x vs minimum institutional threshold ${minSharpe.toFixed(2)}x.`,
      getRef("sharpeRatio").length > 0
        ? getRef("sharpeRatio")
        : [...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...getRef("riskFreeRatePct"), ...getRef("annualizedVolPct")],
      minSharpe,
      effectiveSharpe,
      false,
    );
  }

  // Downside Deviation <= Total Volatility Coherence Guard (RT137-08: require portfolioReturnPct defined & mar <= Rp; WARNING on slight conditional 1/N_down excess!)
  if (downsideDeviationPct !== undefined && annualizedVolPct !== undefined) {
    const mar = targetMarPct ?? riskFreeRatePct ?? 0;
    const refs = [...getRef("downsideDeviationPct"), ...getRef("annualizedVolPct")];
    if (downsideDeviationPct <= 0) {
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Risk-Adjusted Performance",
        "Downside Deviation Positive Guard",
        "PCT",
        "FAIL",
        `Downside Deviation (${downsideDeviationPct.toFixed(2)}%) must be strictly positive when Sortino risk is reported.`,
        refs,
        0.01,
        downsideDeviationPct,
        true,
      );
    } else if (portfolioReturnPct !== undefined && mar <= portfolioReturnPct) {
      const ok = downsideDeviationPct <= annualizedVolPct + 0.05;
      const severe = downsideDeviationPct > annualizedVolPct * 1.15;
      const st = ok ? "PASS" : severe ? "FAIL" : "WARNING";
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Risk-Adjusted Performance",
        "Volatility Coherence (Downside Deviation <= Total Volatility)",
        "PCT",
        st,
        ok
          ? `Downside Deviation (${downsideDeviationPct.toFixed(2)}%) is mathematically consistent with Total Annualized Volatility (${annualizedVolPct.toFixed(2)}%).`
          : severe
            ? `Mathematical contradiction: Downside Deviation (${downsideDeviationPct.toFixed(2)}%) materially exceeds Total Annualized Volatility (${annualizedVolPct.toFixed(2)}%) while MAR (${mar.toFixed(2)}%) <= Portfolio Return.`
            : `Downside Deviation (${downsideDeviationPct.toFixed(2)}%) slightly exceeds Total Volatility (${annualizedVolPct.toFixed(2)}%) — verify whether conditional 1/N_down semi-deviation convention is used.`,
        refs,
        annualizedVolPct,
        downsideDeviationPct,
        severe,
      );
    }
  }

  // Sortino Ratio Proof (RT137-08: accept MAR = targetMar ?? rf OR MAR = 0% fallback when targetMar omitted!)
  if (sortinoRatio !== undefined && portfolioReturnPct !== undefined && downsideDeviationPct !== undefined) {
    const mar = targetMarPct ?? riskFreeRatePct ?? 0;
    const refs = [...getRef("sortinoRatio"), ...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...getRef("targetMarPct"), ...getRef("riskFreeRatePct"), ...getRef("downsideDeviationPct")];
    if (downsideDeviationPct <= 0) {
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Risk-Adjusted Performance",
        "Sortino Ratio Formula Reconciliation",
        "MULT",
        "FAIL",
        `Cannot compute Sortino Ratio with non-positive Downside Deviation (${downsideDeviationPct.toFixed(2)}%).`,
        refs,
        undefined,
        sortinoRatio,
        true,
      );
    } else {
      const expSortino = (portfolioReturnPct - mar) / downsideDeviationPct;
      const expSortinoZeroMar = targetMarPct === undefined && mar !== 0 ? portfolioReturnPct / downsideDeviationPct : undefined;
      const useZeroMar =
        expSortinoZeroMar !== undefined &&
        Math.abs(sortinoRatio - expSortinoZeroMar) <= ratioTol &&
        Math.abs(sortinoRatio - expSortino) > ratioTol;
      const finalExp = useZeroMar ? expSortinoZeroMar! : expSortino;
      const usedMar = useZeroMar ? 0 : mar;
      const diff = Math.abs(sortinoRatio - finalExp);
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Risk-Adjusted Performance",
        "Sortino Ratio Proof [(R_p − MAR) / σ_down]",
        "MULT",
        diff <= ratioTol ? "PASS" : "FAIL",
        `Expected Sortino ${finalExp.toFixed(2)}x [(${portfolioReturnPct.toFixed(2)}% − ${usedMar.toFixed(2)}%${useZeroMar ? " MAR=0%" : ""}) / ${downsideDeviationPct.toFixed(2)}%] vs Reported ${sortinoRatio.toFixed(2)}x (Δ ${(sortinoRatio - finalExp).toFixed(2)}x).`,
        refs,
        finalExp,
        sortinoRatio,
        diff > 0.2,
      );
    }
  }

  // Tracking Error Gate & Information Ratio Proof
  if (trackingErrorPct !== undefined) {
    const teRefs = getRef("trackingErrorPct");
    if (trackingErrorPct < 0 || (trackingErrorPct === 0 && resolvedActiveReturnPct !== undefined && Math.abs(resolvedActiveReturnPct) > 0.05)) {
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Active Risk & Tracking Error",
        "Tracking Error Positive Guard",
        "PCT",
        "FAIL",
        `Tracking Error (${trackingErrorPct.toFixed(2)}%) cannot be negative or zero when Active Return is non-zero (${resolvedActiveReturnPct?.toFixed(2) ?? "—"}%).`,
        teRefs,
        0.01,
        trackingErrorPct,
        true,
      );
    } else {
      const severeTe = trackingErrorPct > maxTePct * 1.5;
      const status = severeTe ? "FAIL" : trackingErrorPct > maxTePct ? "WARNING" : "PASS";
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Active Risk & Tracking Error",
        `Tracking Error Mandate Cap (<= ${maxTePct.toFixed(1)}%)`,
        "PCT",
        status,
        `Annualized Tracking Error is ${trackingErrorPct.toFixed(2)}% vs mandate cap ${maxTePct.toFixed(1)}% (FAIL > ${(maxTePct * 1.5).toFixed(1)}%).`,
        teRefs,
        maxTePct,
        trackingErrorPct,
        severeTe,
      );
    }
  }

  if (informationRatio !== undefined && resolvedActiveReturnPct !== undefined && trackingErrorPct !== undefined) {
    const irActiveRefs =
      getRef("activeReturnPct").length > 0
        ? getRef("activeReturnPct")
        : [...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...getRef("benchmarkReturnPct")];
    const refs = [...getRef("informationRatio"), ...irActiveRefs, ...getRef("trackingErrorPct")];
    if (trackingErrorPct <= 0) {
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Active Risk & Tracking Error",
        "Information Ratio Formula Reconciliation",
        "MULT",
        "FAIL",
        `Cannot compute Information Ratio with non-positive Tracking Error (${trackingErrorPct.toFixed(2)}%).`,
        refs,
        undefined,
        informationRatio,
        true,
      );
    } else {
      const expIr = resolvedActiveReturnPct / trackingErrorPct;
      const diff = Math.abs(informationRatio - expIr);
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Active Risk & Tracking Error",
        "Information Ratio Proof (Active Return / TE)",
        "MULT",
        diff <= ratioTol ? "PASS" : "FAIL",
        `Expected Information Ratio ${expIr.toFixed(2)}x (${resolvedActiveReturnPct.toFixed(2)}% / ${trackingErrorPct.toFixed(2)}%) vs Reported ${informationRatio.toFixed(2)}x (Δ ${(informationRatio - expIr).toFixed(2)}x).`,
        refs,
        expIr,
        informationRatio,
        diff > 0.15,
      );
    }
  }

  const effectiveIr =
    informationRatio ??
    (resolvedActiveReturnPct !== undefined && trackingErrorPct !== undefined && trackingErrorPct > 0
      ? resolvedActiveReturnPct / trackingErrorPct
      : undefined);
  if (effectiveIr !== undefined) {
    const status = effectiveIr < -0.5 ? "FAIL" : effectiveIr < minIr ? "WARNING" : "PASS";
    const irRefs =
      getRef("informationRatio").length > 0
        ? getRef("informationRatio")
        : [
            ...(getRef("activeReturnPct").length > 0
              ? getRef("activeReturnPct")
              : [...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...getRef("benchmarkReturnPct")]),
            ...getRef("trackingErrorPct"),
          ];
    pushCheck(
      "ATTRIB_RISK_RATIOS",
      "Active Risk & Tracking Error",
      `Information Ratio Hurdle (>= ${minIr.toFixed(2)}x)`,
      "MULT",
      status,
      `Information Ratio is ${effectiveIr.toFixed(2)}x vs active manager hurdle ${minIr.toFixed(2)}x.`,
      irRefs,
      minIr,
      effectiveIr,
      false,
    );
  }

  // Treynor Ratio Proof (RT137-04 & RT137-08: clean pct normalization, no opportunistic 100x mask on (%)-labeled cells!)
  if (treynorRatio !== undefined && portfolioReturnPct !== undefined && portfolioBeta !== undefined) {
    const rfMissing = riskFreeRatePct === undefined;
    const rf = riskFreeRatePct ?? 0;
    const treynorField = getField("treynorRatio");
    const refs = [...getRef("treynorRatio"), ...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...getRef("riskFreeRatePct"), ...getRef("portfolioBeta")];
    if (Math.abs(portfolioBeta) < 1e-6) {
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Risk-Adjusted Performance",
        "Treynor Ratio Zero-Beta Guard",
        "PCT",
        "FAIL",
        `Cannot compute Treynor Ratio with zero Portfolio Beta (${portfolioBeta}).`,
        refs,
        undefined,
        treynorRatio,
        true,
      );
    } else {
      const expTreynorPct = (portfolioReturnPct - rf) / portfolioBeta;
      // Only allow decimal ratio Treynor (e.g. 0.0952 = 9.52%) when neither formatted as % nor labeled (%)
      const canInterpretDecimal = !treynorField?.rawIsPctFormat && !treynorField?.rawIsPctLabel;
      const reportedTreynor =
        canInterpretDecimal && Math.abs(treynorRatio) <= 1.0 && Math.abs(treynorRatio * 100 - expTreynorPct) <= 0.1
          ? treynorRatio * 100
          : treynorRatio;
      const diff = Math.abs(reportedTreynor - expTreynorPct);
      const st = diff <= 0.1 ? "PASS" : rfMissing ? "WARNING" : "FAIL";
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Risk-Adjusted Performance",
        "Treynor Ratio Proof [(R_p − R_f) / β_p]",
        "PCT",
        st,
        `Expected Treynor ${expTreynorPct.toFixed(2)}% [(${portfolioReturnPct.toFixed(2)}% − ${rf.toFixed(2)}%${rfMissing ? " assumed R_f" : ""}) / ${portfolioBeta.toFixed(2)}] vs Reported ${reportedTreynor.toFixed(2)}% (Δ ${(reportedTreynor - expTreynorPct).toFixed(2)}%).`,
        refs,
        expTreynorPct,
        reportedTreynor,
        st === "FAIL" && diff > 0.5,
      );
    }
  }

  // Max Drawdown & Calmar Ratio Proof (RT137-09: relax <=100% physical bound for leveraged/short portfolios!)
  if (maxDrawdownPct !== undefined) {
    const ddMag = Math.abs(maxDrawdownPct);
    const ddRefs = getRef("maxDrawdownPct");
    if (ddMag > 100 && !isLongShortOrLeveraged) {
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Drawdown & Tail Risk",
        "Max Drawdown Physical Bound (<= 100%)",
        "PCT",
        "FAIL",
        `Reported Max Drawdown magnitude (${ddMag.toFixed(2)}%) exceeds 100% for an unlevered long portfolio.`,
        ddRefs,
        100,
        ddMag,
        true,
      );
    } else {
      const severeDd = ddMag > maxDrawdownLimitPct * 1.5;
      const status = severeDd ? "FAIL" : ddMag > maxDrawdownLimitPct ? "WARNING" : "PASS";
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Drawdown & Tail Risk",
        `Maximum Drawdown Mandate Limit (<= ${maxDrawdownLimitPct.toFixed(1)}%)`,
        "PCT",
        status,
        `Maximum Drawdown magnitude is ${ddMag.toFixed(2)}% vs mandate limit ${maxDrawdownLimitPct.toFixed(1)}% (FAIL > ${(maxDrawdownLimitPct * 1.5).toFixed(1)}%).`,
        ddRefs,
        maxDrawdownLimitPct,
        ddMag,
        severeDd,
      );
    }

    if (calmarRatio !== undefined && portfolioReturnPct !== undefined) {
      const refs = [...getRef("calmarRatio"), ...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...ddRefs];
      if (ddMag <= 0) {
        pushCheck(
          "ATTRIB_RISK_RATIOS",
          "Drawdown & Tail Risk",
          "Calmar Ratio Zero-Drawdown Guard",
          "MULT",
          "FAIL",
          `Cannot compute Calmar Ratio with zero Max Drawdown.`,
          refs,
          undefined,
          calmarRatio,
          true,
        );
      } else {
        const expCalmar = portfolioReturnPct / ddMag;
        const diff = Math.abs(calmarRatio - expCalmar);
        pushCheck(
          "ATTRIB_RISK_RATIOS",
          "Drawdown & Tail Risk",
          "Calmar Ratio Proof (R_p / |Max Drawdown|)",
          "MULT",
          diff <= ratioTol ? "PASS" : "FAIL",
          `Expected Calmar ${expCalmar.toFixed(2)}x (${portfolioReturnPct.toFixed(2)}% / ${ddMag.toFixed(2)}%) vs Reported ${calmarRatio.toFixed(2)}x.`,
          refs,
          expCalmar,
          calmarRatio,
          diff > 0.2,
        );
      }
    }
  }

  // Up/Down Capture Ratio Proof
  if (upsideCapturePct !== undefined && downsideCapturePct !== undefined && captureRatio !== undefined) {
    const refs = [...getRef("upsideCapturePct"), ...getRef("downsideCapturePct"), ...getRef("captureRatio")];
    if (Math.abs(downsideCapturePct) < 1e-6) {
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Drawdown & Tail Risk",
        "Up/Down Capture Ratio Zero-Denominator Guard",
        "MULT",
        "FAIL",
        `Cannot compute Capture Ratio with zero Downside Capture.`,
        refs,
        undefined,
        captureRatio,
        true,
      );
    } else {
      const expCap = upsideCapturePct / downsideCapturePct;
      const diff = Math.abs(captureRatio - expCap);
      pushCheck(
        "ATTRIB_RISK_RATIOS",
        "Drawdown & Tail Risk",
        "Up/Down Capture Ratio Proof (Upside / Downside)",
        "MULT",
        diff <= ratioTol ? "PASS" : "FAIL",
        `Expected Capture Ratio ${expCap.toFixed(2)}x (${upsideCapturePct.toFixed(1)}% / ${downsideCapturePct.toFixed(1)}%) vs Reported ${captureRatio.toFixed(2)}x.`,
        refs,
        expCap,
        captureRatio,
        diff > 0.15,
      );
    }
  }

  // 5. CAPM Expected Return, Jensen's Alpha, R-Squared & Multi-Factor Excess Return Bridge
  let computedCapmExpected: number | undefined;
  let computedJensensAlpha: number | undefined;
  if (portfolioReturnPct !== undefined && benchmarkReturnPct !== undefined && portfolioBeta !== undefined) {
    const rfMissing = riskFreeRatePct === undefined;
    const rf = riskFreeRatePct ?? 0;
    computedCapmExpected = rf + portfolioBeta * (benchmarkReturnPct - rf);
    computedJensensAlpha = portfolioReturnPct - computedCapmExpected;
    const capmRefs = [
      ...(portfolioReturnField ? [portfolioReturnField.ref] : []),
      ...getRef("benchmarkReturnPct"),
      ...getRef("riskFreeRatePct"),
      ...getRef("portfolioBeta"),
    ];

    if (capmExpectedReturnPct !== undefined) {
      const diff = Math.abs(capmExpectedReturnPct - computedCapmExpected);
      const st = diff <= pctTol ? "PASS" : rfMissing ? "WARNING" : "FAIL";
      pushCheck(
        "ATTRIB_FACTOR_ALPHA",
        "CAPM & Multi-Factor Alpha",
        "CAPM Expected Return [R_f + β(R_b − R_f)]",
        "PCT",
        st,
        `Expected CAPM Return ${computedCapmExpected.toFixed(2)}% [${rf.toFixed(2)}%${rfMissing ? " assumed R_f" : ""} + ${portfolioBeta.toFixed(2)}×(${benchmarkReturnPct.toFixed(2)}% − ${rf.toFixed(2)}%)] vs Reported ${capmExpectedReturnPct.toFixed(2)}%.`,
        [...capmRefs, ...getRef("capmExpectedReturnPct")],
        computedCapmExpected,
        capmExpectedReturnPct,
        st === "FAIL" && diff > 0.25,
      );
    }

    if (jensensAlphaPct !== undefined) {
      const diff = Math.abs(jensensAlphaPct - computedJensensAlpha);
      const st = diff <= pctTol ? "PASS" : rfMissing ? "WARNING" : "FAIL";
      pushCheck(
        "ATTRIB_FACTOR_ALPHA",
        "CAPM & Multi-Factor Alpha",
        "Jensen's Alpha Proof [R_p − (R_f + β(R_b − R_f))]",
        "PCT",
        st,
        `Expected Jensen's Alpha ${computedJensensAlpha.toFixed(2)}% (${portfolioReturnPct.toFixed(2)}% − ${computedCapmExpected.toFixed(2)}%${rfMissing ? ", assumed R_f=0%" : ""}) vs Reported ${jensensAlphaPct.toFixed(2)}% (Δ ${(jensensAlphaPct - computedJensensAlpha).toFixed(2)}%).`,
        [...capmRefs, ...getRef("jensensAlphaPct")],
        computedJensensAlpha,
        jensensAlphaPct,
        st === "FAIL" && diff > 0.2,
      );
    }
  }

  // R-Squared Bounds [0%, 100%] (RT137-04: do NOT auto-multiply when label explicitly says (%)/pct!)
  let normalizedRSquaredPct: number | undefined;
  if (rSquaredField !== undefined) {
    let r2 = rSquaredField.value;
    if (!rSquaredField.rawIsPctFormat && !rSquaredField.rawIsPctLabel && r2 >= 0 && r2 <= 1.0) {
      r2 = r2 * 100;
    }
    normalizedRSquaredPct = r2;
    const valid = r2 >= 0 && r2 <= 100;
    pushCheck(
      "ATTRIB_FACTOR_ALPHA",
      "CAPM & Multi-Factor Alpha",
      "R-Squared Regression Bound (0% <= R² <= 100%)",
      "PCT",
      valid ? "PASS" : "FAIL",
      valid
        ? `Regression R² is ${r2.toFixed(1)}%, within valid [0%, 100%] statistical bounds.`
        : `Invalid R² (${r2.toFixed(1)}%): coefficient of determination must lie in [0%, 100%].`,
      getRef("rSquaredPct"),
      100,
      r2,
      !valid,
    );
  }

  // Multi-Factor Excess Return Bridge (Fama-French-Carhart / Barra) — RT137-08: handle both Total Excess (R_p - R_f) & Active Beta-Timing (R_p - R_b)!
  const rawFactorItems: Array<{ label: string; key: FieldKey; val?: number }> = [
    { label: "Market", key: "marketFactorPct", val: marketFactorPct },
    { label: "Size (SMB)", key: "sizeFactorSmbPct", val: sizeFactorSmbPct },
    { label: "Value (HML)", key: "valueFactorHmlPct", val: valueFactorHmlPct },
    { label: "Momentum (WML)", key: "momentumFactorWmlPct", val: momentumFactorWmlPct },
    { label: "Quality (RMW)", key: "qualityFactorRmwPct", val: qualityFactorRmwPct },
    { label: "Low-Vol/Inv (CMA)", key: "lowVolInvFactorCmaPct", val: lowVolInvFactorCmaPct },
    { label: "Factor Alpha", key: "factorResidualAlphaPct", val: factorResidualAlphaPct },
  ];
  const factorItems = rawFactorItems.filter((x) => x.val !== undefined);

  if (factorItems.length >= 2 && portfolioReturnPct !== undefined) {
    const sumFactors = factorItems.reduce((s, x) => s + (x.val ?? 0), 0);
    const rf = riskFreeRatePct ?? 0;
    const excessOverRf = portfolioReturnPct - rf;
    const hasMarket = marketFactorPct !== undefined;
    let useActiveTarget = !hasMarket && resolvedActiveReturnPct !== undefined;
    if (hasMarket && resolvedActiveReturnPct !== undefined) {
      // Barra benchmark-relative active beta-timing factor model ties to R_p - R_b instead of R_p - R_f
      if (Math.abs(sumFactors - resolvedActiveReturnPct) <= 0.08 && Math.abs(sumFactors - excessOverRf) > 0.08) {
        useActiveTarget = true;
      }
    }
    const targetReturn = useActiveTarget ? resolvedActiveReturnPct! : excessOverRf;
    const targetLabel = useActiveTarget ? "Active Return (R_p − R_b)" : "Portfolio Excess Return (R_p − R_f)";
    const diff = Math.abs(sumFactors - targetReturn);
    const factorRefs = [
      ...factorItems.flatMap((x) => getRef(x.key)),
      ...(portfolioReturnField ? [portfolioReturnField.ref] : []),
      ...(useActiveTarget ? getRef("benchmarkReturnPct") : getRef("riskFreeRatePct")),
    ];
    pushCheck(
      "ATTRIB_FACTOR_ALPHA",
      "CAPM & Multi-Factor Alpha",
      `Multi-Factor Return Bridge Ties to ${targetLabel}`,
      "PCT",
      diff <= 0.08 ? "PASS" : "FAIL",
      `Sum of ${factorItems.length} factor contributions (${factorItems.map((x) => `${x.label} ${x.val!.toFixed(2)}%`).join(" + ")}) = ${sumFactors.toFixed(2)}% vs ${targetLabel} ${targetReturn.toFixed(2)}% (Residual Plug ${(targetReturn - sumFactors).toFixed(2)}%).`,
      factorRefs,
      targetReturn,
      sumFactors,
      diff > 0.25,
    );
  }

  // 6. Multi-Sector Brinson Attribution Schedule Verification
  let totalPortfolioWeightPct: number | undefined;
  let totalBenchmarkWeightPct: number | undefined;
  let weightedPortfolioReturnPct: number | undefined;
  let weightedBenchmarkReturnPct: number | undefined;
  let sumAllocationEffectPct: number | undefined;
  let sumSelectionEffectPct: number | undefined;
  let sumInteractionEffectPct: number | undefined;
  let sumTotalEffectPct: number | undefined;
  let sectorActiveShareLowerBoundPct: number | undefined;
  let brinsonConvention: "BHB" | "BF" | undefined;

  if (sectorSchedule.length > 0) {
    // Duplicate sector guard
    const seenSectors = new Map<string, number>();
    const dupes: string[] = [];
    for (const sr of sectorSchedule) {
      const norm = sr.sectorName.toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
      const prev = seenSectors.get(norm) ?? 0;
      seenSectors.set(norm, prev + 1);
      if (prev === 1) dupes.push(sr.sectorName);
    }
    if (dupes.length > 0) {
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "Brinson Sector Schedule",
        "Duplicate Sector Row Integrity Guard",
        "MULT",
        "FAIL",
        `Detected duplicate sector row(s) in Brinson attribution schedule: ${dupes.join(", ")} (double-counts portfolio/benchmark weights and attribution effects).`,
        sectorSchedule.flatMap((s) => Object.values(s.refs ?? {}).filter((x): x is QuantAttribCellRef => Boolean(x))).slice(0, 6),
        0,
        dupes.length,
        true,
      );
    }

    const wpRows = sectorSchedule.filter((r) => r.portfolioWeightPct !== undefined);
    const wbRows = sectorSchedule.filter((r) => r.benchmarkWeightPct !== undefined);
    if (wpRows.length === sectorSchedule.length && wpRows.length >= 2) {
      totalPortfolioWeightPct = wpRows.reduce((s, r) => s + r.portfolioWeightPct!, 0);
      if (isLongShortOrLeveraged) {
        // RT137-09: Long/short or market-neutral portfolio — accept 0% net (market-neutral) or 100% net (130/30 extension) cleanly!
        const grossExp = wpRows.reduce((s, r) => s + Math.abs(r.portfolioWeightPct!), 0);
        const isMarketNeutral = Math.abs(totalPortfolioWeightPct) <= 0.5;
        const isExt100 = Math.abs(totalPortfolioWeightPct - 100) <= 0.5;
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "Brinson Sector Schedule",
          "Long/Short Portfolio Net Exposure Check",
          "PCT",
          isMarketNeutral || isExt100 ? "PASS" : "WARNING",
          `Long/Short schedule across ${wpRows.length} sectors: Net Weight ${totalPortfolioWeightPct.toFixed(2)}% (Gross Exposure ${grossExp.toFixed(1)}%).`,
          wpRows.map((r) => r.refs?.portfolioWeightPct).filter((x): x is QuantAttribCellRef => Boolean(x)),
          isMarketNeutral ? 0 : 100,
          totalPortfolioWeightPct,
          false,
        );
      } else {
        const diffWp = Math.abs(totalPortfolioWeightPct - 100);
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "Brinson Sector Schedule",
          "Portfolio Sector Weights Sum to 100.0%",
          "PCT",
          diffWp <= 0.2 ? "PASS" : "FAIL",
          `Sum of ${wpRows.length} portfolio sector weights is ${totalPortfolioWeightPct.toFixed(2)}% vs 100.00% (Δ ${(totalPortfolioWeightPct - 100).toFixed(2)}%).`,
          wpRows.map((r) => r.refs?.portfolioWeightPct).filter((x): x is QuantAttribCellRef => Boolean(x)),
          100,
          totalPortfolioWeightPct,
          diffWp > 1.0,
        );
      }
    }

    if (wbRows.length === sectorSchedule.length && wbRows.length >= 2) {
      totalBenchmarkWeightPct = wbRows.reduce((s, r) => s + r.benchmarkWeightPct!, 0);
      const diffWb = Math.abs(totalBenchmarkWeightPct - 100);
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "Brinson Sector Schedule",
        "Benchmark Sector Weights Sum to 100.0%",
        "PCT",
        diffWb <= 0.2 ? "PASS" : "FAIL",
        `Sum of ${wbRows.length} benchmark sector weights is ${totalBenchmarkWeightPct.toFixed(2)}% vs 100.00% (Δ ${(totalBenchmarkWeightPct - 100).toFixed(2)}%).`,
        wbRows.map((r) => r.refs?.benchmarkWeightPct).filter((x): x is QuantAttribCellRef => Boolean(x)),
        100,
        totalBenchmarkWeightPct,
        diffWb > 1.0,
      );
    }

    // Sector-Level Active Share Lower Bound = 0.5 * sum(|w_p - w_b|)
    if (wpRows.length === sectorSchedule.length && wbRows.length === sectorSchedule.length && sectorSchedule.length >= 2) {
      sectorActiveShareLowerBoundPct =
        0.5 * sectorSchedule.reduce((s, r) => s + Math.abs(r.portfolioWeightPct! - r.benchmarkWeightPct!), 0);
    }

    // Per-sector active weight check (if activeWeightPct column present)
    const waMismatches: string[] = [];
    const waRefs: QuantAttribCellRef[] = [];
    let waChecked = 0;
    for (const r of sectorSchedule) {
      if (r.portfolioWeightPct !== undefined && r.benchmarkWeightPct !== undefined && r.activeWeightPct !== undefined) {
        waChecked++;
        const expWa = r.portfolioWeightPct - r.benchmarkWeightPct;
        if (Math.abs(r.activeWeightPct - expWa) > 0.08) {
          waMismatches.push(`${r.sectorName} (exp ${expWa.toFixed(2)}% vs ${r.activeWeightPct.toFixed(2)}%)`);
          if (r.refs?.activeWeightPct) waRefs.push(r.refs.activeWeightPct);
        }
      }
    }
    if (waChecked >= 2) {
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "Brinson Sector Schedule",
        "Per-Sector Active Weight Proof (w_p − w_b)",
        "PCT",
        waMismatches.length === 0 ? "PASS" : "FAIL",
        waMismatches.length === 0
          ? `All ${waChecked} sectors satisfy Active Weight = w_p − w_b cleanly.`
          : `Active weight mismatch in ${waMismatches.length} sector(s): ${waMismatches.join("; ")}.`,
        waRefs.length > 0 ? waRefs : sectorSchedule.map((r) => r.refs?.activeWeightPct).filter((x): x is QuantAttribCellRef => Boolean(x)),
        0,
        waMismatches.length,
        waMismatches.length > 0,
      );
    }

    // Weighted Portfolio Return = sum(w_p * r_p) & Weighted Benchmark Return = sum(w_b * r_b)
    const portRetRows = sectorSchedule.filter((r) => r.portfolioWeightPct !== undefined && r.portfolioReturnPct !== undefined);
    if (portRetRows.length === sectorSchedule.length && portRetRows.length >= 2) {
      weightedPortfolioReturnPct = portRetRows.reduce((s, r) => s + (r.portfolioWeightPct! / 100) * r.portfolioReturnPct!, 0);
      if (portfolioReturnPct !== undefined) {
        const diff = Math.abs(weightedPortfolioReturnPct - portfolioReturnPct);
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "Brinson Sector Schedule",
          "Weighted Portfolio Return Footing (Σ w_p·r_p = R_p)",
          "PCT",
          diff <= 0.08 ? "PASS" : "FAIL",
          `Schedule weighted return Σ(w_p·r_p) = ${weightedPortfolioReturnPct.toFixed(2)}% vs Summary Portfolio Return ${portfolioReturnPct.toFixed(2)}% (Δ ${(weightedPortfolioReturnPct - portfolioReturnPct).toFixed(2)}%).`,
          [...(portfolioReturnField ? [portfolioReturnField.ref] : []), ...portRetRows.map((r) => r.refs?.portfolioReturnPct).filter((x): x is QuantAttribCellRef => Boolean(x))],
          portfolioReturnPct,
          weightedPortfolioReturnPct,
          diff > 0.25,
        );
      }
    }

    const benchRetRows = sectorSchedule.filter((r) => r.benchmarkWeightPct !== undefined && r.benchmarkReturnPct !== undefined);
    if (benchRetRows.length === sectorSchedule.length && benchRetRows.length >= 2) {
      weightedBenchmarkReturnPct = benchRetRows.reduce((s, r) => s + (r.benchmarkWeightPct! / 100) * r.benchmarkReturnPct!, 0);
      if (benchmarkReturnPct !== undefined) {
        const diff = Math.abs(weightedBenchmarkReturnPct - benchmarkReturnPct);
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "Brinson Sector Schedule",
          "Weighted Benchmark Return Footing (Σ w_b·r_b = R_b)",
          "PCT",
          diff <= 0.08 ? "PASS" : "FAIL",
          `Schedule weighted return Σ(w_b·r_b) = ${weightedBenchmarkReturnPct.toFixed(2)}% vs Summary Benchmark Return ${benchmarkReturnPct.toFixed(2)}% (Δ ${(weightedBenchmarkReturnPct - benchmarkReturnPct).toFixed(2)}%).`,
          [...getRef("benchmarkReturnPct"), ...benchRetRows.map((r) => r.refs?.benchmarkReturnPct).filter((x): x is QuantAttribCellRef => Boolean(x))],
          benchmarkReturnPct,
          weightedBenchmarkReturnPct,
          diff > 0.25,
        );
      }
    }

    // Per-Sector Brinson Allocation, Selection & Interaction Proofs (supports BOTH BHB 1986 & Brinson-Fachler!)
    const rbTotal = benchmarkReturnPct ?? weightedBenchmarkReturnPct;
    const allocRows = sectorSchedule.filter(
      (r) =>
        r.portfolioWeightPct !== undefined &&
        r.benchmarkWeightPct !== undefined &&
        r.benchmarkReturnPct !== undefined &&
        r.allocationEffectPct !== undefined,
    );
    if (allocRows.length >= 2 && rbTotal !== undefined) {
      let bhbErrSum = 0;
      let bfErrSum = 0;
      for (const r of allocRows) {
        const dw = (r.portfolioWeightPct! - r.benchmarkWeightPct!) / 100;
        const expBhb = dw * r.benchmarkReturnPct!;
        const expBf = dw * (r.benchmarkReturnPct! - rbTotal);
        bhbErrSum += Math.abs(r.allocationEffectPct! - expBhb);
        bfErrSum += Math.abs(r.allocationEffectPct! - expBf);
      }
      brinsonConvention = bfErrSum <= bhbErrSum ? "BF" : "BHB";
      const allocBad: string[] = [];
      const allocBadRefs: QuantAttribCellRef[] = [];
      for (const r of allocRows) {
        const dw = (r.portfolioWeightPct! - r.benchmarkWeightPct!) / 100;
        const exp = brinsonConvention === "BF" ? dw * (r.benchmarkReturnPct! - rbTotal) : dw * r.benchmarkReturnPct!;
        if (Math.abs(r.allocationEffectPct! - exp) > 0.06) {
          allocBad.push(`${r.sectorName} (exp ${exp.toFixed(2)}% vs ${r.allocationEffectPct!.toFixed(2)}%)`);
          if (r.refs?.allocationEffectPct) allocBadRefs.push(r.refs.allocationEffectPct);
        }
      }
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "Brinson Sector Schedule",
        `Per-Sector Allocation Effect Proof (${brinsonConvention === "BF" ? "Brinson-Fachler" : "BHB 1986"})`,
        "PCT",
        allocBad.length === 0 ? "PASS" : "FAIL",
        allocBad.length === 0
          ? `All ${allocRows.length} sectors tie exactly under ${brinsonConvention === "BF" ? "Brinson-Fachler (w_p−w_b)(r_b−R_b)" : "BHB (w_p−w_b)·r_b"} convention.`
          : `Allocation formula break in ${allocBad.length} sector(s) under ${brinsonConvention} convention: ${allocBad.join("; ")}.`,
        allocBadRefs.length > 0 ? allocBadRefs : allocRows.map((r) => r.refs?.allocationEffectPct).filter((x): x is QuantAttribCellRef => Boolean(x)),
        0,
        allocBad.length,
        allocBad.length > 0,
      );
    }

    // RT137-05: Determine 2-factor vs 3-factor selection convention ONCE at schedule level (never per row!) and require majority non-null interaction cells!
    const interPopulatedCount = sectorSchedule.filter((r) => r.interactionEffectPct !== undefined).length;
    const hasInteractionCol = interPopulatedCount >= Math.ceil(sectorSchedule.length / 2);
    const selectRows = sectorSchedule.filter(
      (r) =>
        r.portfolioWeightPct !== undefined &&
        r.benchmarkWeightPct !== undefined &&
        r.portfolioReturnPct !== undefined &&
        r.benchmarkReturnPct !== undefined &&
        r.selectionEffectPct !== undefined,
    );
    if (selectRows.length >= 2) {
      let use2FactorSelect = false;
      if (!hasInteractionCol) {
        let err2 = 0;
        let err3 = 0;
        for (const r of selectRows) {
          const dr = r.portfolioReturnPct! - r.benchmarkReturnPct!;
          err2 += Math.abs(r.selectionEffectPct! - (r.portfolioWeightPct! / 100) * dr);
          err3 += Math.abs(r.selectionEffectPct! - (r.benchmarkWeightPct! / 100) * dr);
        }
        use2FactorSelect = err2 <= err3;
      }
      const selBad: string[] = [];
      const selBadRefs: QuantAttribCellRef[] = [];
      for (const r of selectRows) {
        const dr = r.portfolioReturnPct! - r.benchmarkReturnPct!;
        const exp = use2FactorSelect ? (r.portfolioWeightPct! / 100) * dr : (r.benchmarkWeightPct! / 100) * dr;
        if (Math.abs(r.selectionEffectPct! - exp) > 0.06) {
          selBad.push(`${r.sectorName} (exp ${exp.toFixed(2)}% vs ${r.selectionEffectPct!.toFixed(2)}%)`);
          if (r.refs?.selectionEffectPct) selBadRefs.push(r.refs.selectionEffectPct);
        }
      }
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "Brinson Sector Schedule",
        "Per-Sector Security Selection Effect Proof",
        "PCT",
        selBad.length === 0 ? "PASS" : "FAIL",
        selBad.length === 0
          ? `All ${selectRows.length} sectors tie consistently on Security Selection (${use2FactorSelect ? "2-Factor BF w_p·(r_p−r_b)" : "3-Factor BHB w_b·(r_p−r_b)"}).`
          : `Selection effect break in ${selBad.length} sector(s) under ${use2FactorSelect ? "2-Factor BF" : "3-Factor BHB"} convention: ${selBad.join("; ")}.`,
        selBadRefs.length > 0 ? selBadRefs : selectRows.map((r) => r.refs?.selectionEffectPct).filter((x): x is QuantAttribCellRef => Boolean(x)),
        0,
        selBad.length,
        selBad.length > 0,
      );
    }

    const interRows = sectorSchedule.filter(
      (r) =>
        r.portfolioWeightPct !== undefined &&
        r.benchmarkWeightPct !== undefined &&
        r.portfolioReturnPct !== undefined &&
        r.benchmarkReturnPct !== undefined &&
        r.interactionEffectPct !== undefined,
    );
    if (interRows.length >= 2) {
      const intBad: string[] = [];
      const intBadRefs: QuantAttribCellRef[] = [];
      for (const r of interRows) {
        const exp = ((r.portfolioWeightPct! - r.benchmarkWeightPct!) / 100) * (r.portfolioReturnPct! - r.benchmarkReturnPct!);
        if (Math.abs(r.interactionEffectPct! - exp) > 0.06) {
          intBad.push(`${r.sectorName} (exp ${exp.toFixed(2)}% vs ${r.interactionEffectPct!.toFixed(2)}%)`);
          if (r.refs?.interactionEffectPct) intBadRefs.push(r.refs.interactionEffectPct);
        }
      }
      pushCheck(
        "ATTRIB_BRINSON_BHB",
        "Brinson Sector Schedule",
        "Per-Sector Interaction Effect Proof [(w_p−w_b)(r_p−r_b)]",
        "PCT",
        intBad.length === 0 ? "PASS" : "FAIL",
        intBad.length === 0
          ? `All ${interRows.length} sectors tie exactly on Interaction Effect (w_p−w_b)·(r_p−r_b).`
          : `Interaction effect break in ${intBad.length} sector(s): ${intBad.join("; ")}.`,
        intBadRefs.length > 0 ? intBadRefs : interRows.map((r) => r.refs?.interactionEffectPct).filter((x): x is QuantAttribCellRef => Boolean(x)),
        0,
        intBad.length,
        intBad.length > 0,
      );
    }

    // Schedule Sums to Summary Attribution Effects Footings
    if (sectorSchedule.some((r) => r.allocationEffectPct !== undefined)) {
      sumAllocationEffectPct = sectorSchedule.reduce((s, r) => s + (r.allocationEffectPct ?? 0), 0);
      if (allocationPct !== undefined) {
        const diff = Math.abs(sumAllocationEffectPct - allocationPct);
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "Brinson Sector Schedule",
          "Schedule Allocation Sum Ties to Summary Allocation",
          "PCT",
          diff <= 0.06 ? "PASS" : "FAIL",
          `Σ Sector Allocation (${sumAllocationEffectPct.toFixed(2)}%) vs Summary Allocation Effect (${allocationPct.toFixed(2)}%).`,
          [...getRef("allocationEffectPct"), ...sectorSchedule.map((r) => r.refs?.allocationEffectPct).filter((x): x is QuantAttribCellRef => Boolean(x))],
          allocationPct,
          sumAllocationEffectPct,
          diff > 0.15,
        );
      }
    }
    if (sectorSchedule.some((r) => r.selectionEffectPct !== undefined)) {
      sumSelectionEffectPct = sectorSchedule.reduce((s, r) => s + (r.selectionEffectPct ?? 0), 0);
      if (selectionPct !== undefined) {
        const diff = Math.abs(sumSelectionEffectPct - selectionPct);
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "Brinson Sector Schedule",
          "Schedule Selection Sum Ties to Summary Selection",
          "PCT",
          diff <= 0.06 ? "PASS" : "FAIL",
          `Σ Sector Selection (${sumSelectionEffectPct.toFixed(2)}%) vs Summary Selection Effect (${selectionPct.toFixed(2)}%).`,
          [...getRef("selectionEffectPct"), ...sectorSchedule.map((r) => r.refs?.selectionEffectPct).filter((x): x is QuantAttribCellRef => Boolean(x))],
          selectionPct,
          sumSelectionEffectPct,
          diff > 0.15,
        );
      }
    }
    if (sectorSchedule.some((r) => r.interactionEffectPct !== undefined)) {
      sumInteractionEffectPct = sectorSchedule.reduce((s, r) => s + (r.interactionEffectPct ?? 0), 0);
      if (interactionPct !== undefined) {
        const diff = Math.abs(sumInteractionEffectPct - interactionPct);
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "Brinson Sector Schedule",
          "Schedule Interaction Sum Ties to Summary Interaction",
          "PCT",
          diff <= 0.06 ? "PASS" : "FAIL",
          `Σ Sector Interaction (${sumInteractionEffectPct.toFixed(2)}%) vs Summary Interaction Effect (${interactionPct.toFixed(2)}%).`,
          [...getRef("interactionEffectPct"), ...sectorSchedule.map((r) => r.refs?.interactionEffectPct).filter((x): x is QuantAttribCellRef => Boolean(x))],
          interactionPct,
          sumInteractionEffectPct,
          diff > 0.15,
        );
      }
    }
    if (sectorSchedule.some((r) => r.totalEffectPct !== undefined)) {
      sumTotalEffectPct = sectorSchedule.reduce((s, r) => s + (r.totalEffectPct ?? 0), 0);
      // RT137-05: Verify per-row Total Effect = Alloc + Select + Inter AND emit PASS when all rows tie, plus tie sumTotalEffectPct to summary/Active Return!
      const totBad: string[] = [];
      let totChecked = 0;
      for (const r of sectorSchedule) {
        if (r.totalEffectPct !== undefined && r.allocationEffectPct !== undefined && r.selectionEffectPct !== undefined) {
          if (hasInteractionCol && r.interactionEffectPct === undefined) {
            totBad.push(`${r.sectorName} (missing interaction cell)`);
            totChecked++;
            continue;
          }
          totChecked++;
          const exp = r.allocationEffectPct + r.selectionEffectPct + (hasInteractionCol ? r.interactionEffectPct! : 0);
          if (Math.abs(r.totalEffectPct - exp) > 0.06) {
            totBad.push(`${r.sectorName} (exp ${exp.toFixed(2)}% vs ${r.totalEffectPct.toFixed(2)}%)`);
          }
        }
      }
      if (totChecked >= 2) {
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "Brinson Sector Schedule",
          "Per-Sector Total Effect Identity (Alloc + Select + Inter)",
          "PCT",
          totBad.length === 0 ? "PASS" : "FAIL",
          totBad.length === 0
            ? `All ${totChecked} sectors satisfy Total Effect = Allocation + Selection${hasInteractionCol ? " + Interaction" : ""} cleanly.`
            : `Per-sector Total Effect mismatch in ${totBad.length} sector(s): ${totBad.join("; ")}.`,
          sectorSchedule.map((r) => r.refs?.totalEffectPct).filter((x): x is QuantAttribCellRef => Boolean(x)),
          0,
          totBad.length,
          totBad.length > 0,
        );
      }
      const totalTarget = totalAttribPct ?? resolvedActiveReturnPct;
      if (totalTarget !== undefined) {
        const diffSumTot = Math.abs(sumTotalEffectPct - totalTarget);
        pushCheck(
          "ATTRIB_BRINSON_BHB",
          "Brinson Sector Schedule",
          "Schedule Total Effect Sum Ties to Active Return / Summary Total",
          "PCT",
          diffSumTot <= 0.06 ? "PASS" : "FAIL",
          `Σ Sector Total Effect (${sumTotalEffectPct.toFixed(2)}%) vs ${totalAttribPct !== undefined ? "Summary Total Attribution" : "Active Return"} (${totalTarget.toFixed(2)}%).`,
          [...getRef("totalAttributionPct"), ...getRef("activeReturnPct"), ...sectorSchedule.map((r) => r.refs?.totalEffectPct).filter((x): x is QuantAttribCellRef => Boolean(x))],
          totalTarget,
          sumTotalEffectPct,
          diffSumTot > 0.15,
        );
      }
    }
  }

  // 7. Active Share (Cremers & Petajisto) Bounds, Sector Lower-Bound & Closet-Indexing Gate
  // RT137-04 & RT137-09: Do NOT auto-multiply when label explicitly says (%), relax 100% cap on L/S, and cap critical closet-indexer floor at Math.min(20, minActiveSharePct)!
  let normalizedActiveSharePct: number | undefined;
  if (activeShareField !== undefined) {
    let asVal = activeShareField.value;
    if (!activeShareField.rawIsPctFormat && !activeShareField.rawIsPctLabel && asVal > 0 && asVal <= 1.0) {
      asVal = asVal * 100;
    }
    normalizedActiveSharePct = asVal;
    const asRefs = getRef("activeSharePct");
    if (asVal < 0 || (!isLongShortOrLeveraged && asVal > 100)) {
      pushCheck(
        "ATTRIB_FACTOR_ALPHA",
        "Active Share & Closet Indexing",
        "Active Share Physical Bound (0% <= Active Share <= 100%)",
        "PCT",
        "FAIL",
        `Reported Active Share (${asVal.toFixed(1)}%) lies outside valid [0%, 100%] long-only bounds.`,
        asRefs,
        100,
        asVal,
        true,
      );
    } else {
      if (sectorActiveShareLowerBoundPct !== undefined && asVal + 0.15 < sectorActiveShareLowerBoundPct) {
        pushCheck(
          "ATTRIB_FACTOR_ALPHA",
          "Active Share & Closet Indexing",
          "Active Share >= Sector-Level Lower Bound (0.5·Σ|w_p−w_b|)",
          "PCT",
          "FAIL",
          `Mathematical contradiction: Reported Active Share (${asVal.toFixed(1)}%) is BELOW the sector-level mathematical lower bound 0.5×Σ|w_p−w_b| (${sectorActiveShareLowerBoundPct.toFixed(1)}%).`,
          [...asRefs, ...sectorSchedule.map((r) => r.refs?.portfolioWeightPct).filter((x): x is QuantAttribCellRef => Boolean(x))],
          sectorActiveShareLowerBoundPct,
          asVal,
          true,
        );
      } else if (sectorActiveShareLowerBoundPct !== undefined) {
        pushCheck(
          "ATTRIB_FACTOR_ALPHA",
          "Active Share & Closet Indexing",
          "Active Share >= Sector-Level Lower Bound (0.5·Σ|w_p−w_b|)",
          "PCT",
          "PASS",
          `Reported Active Share (${asVal.toFixed(1)}%) satisfies Cremers-Petajisto lower bound >= sector Active Share (${sectorActiveShareLowerBoundPct.toFixed(1)}%).`,
          asRefs,
          sectorActiveShareLowerBoundPct,
          asVal,
        );
      }

      const criticalFloor = Math.min(20.0, minActiveSharePct);
      const isClosetIndexer = asVal < criticalFloor;
      const status = isClosetIndexer ? "FAIL" : asVal < minActiveSharePct ? "WARNING" : "PASS";
      pushCheck(
        "ATTRIB_FACTOR_ALPHA",
        "Active Share & Closet Indexing",
        `Active Share Closet-Indexing Gate (>= ${minActiveSharePct.toFixed(0)}%)`,
        "PCT",
        status,
        isClosetIndexer
          ? `CRITICAL CLOSET INDEXING ALERT: Active Share is ${asVal.toFixed(1)}% (< ${criticalFloor.toFixed(0)}% threshold) — portfolio closely hugs its benchmark while potentially charging active fees!`
          : `Active Share is ${asVal.toFixed(1)}% vs active mandate threshold ${minActiveSharePct.toFixed(0)}%.`,
        asRefs,
        minActiveSharePct,
        asVal,
        isClosetIndexer,
      );
    }
  }

  // Fallback if anchors were found but no check triggered (e.g. only 2 unconnected fields)
  if (checks.length === 0) {
    warnings.push("Insufficient paired portfolio attribution fields to run cross-checking identities.");
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency,
        portfolioAum,
        portfolioReturnPct,
        benchmarkReturnPct,
        activeReturnPct: resolvedActiveReturnPct,
        sectorCount: sectorSchedule.length,
        attribScore: 0,
        attribGrade: "F",
      },
      checks: [],
      sectorSchedule,
      warnings,
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: QuantAttribAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let rawScore = Math.round(((passCount + warningCount * 0.5) / checks.length) * 100);
  if (criticalBreach) rawScore = Math.min(rawScore, 40);
  else if (failCount > 0) rawScore = Math.min(rawScore, 69);
  const attribScore = Math.max(0, Math.min(100, rawScore));

  const attribGrade: QuantAttribMetrics["attribGrade"] =
    attribScore >= 97
      ? "A+"
      : attribScore >= 90
        ? "A"
        : attribScore >= 85
          ? "B+"
          : attribScore >= 80
            ? "B"
            : attribScore >= 70
              ? "C"
              : attribScore >= 55
                ? "D"
                : "F";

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
      portfolioAum,
      grossReturnPct,
      netReturnPct,
      managementFeePct,
      performanceFeePct,
      totalFeeDragPct,
      portfolioReturnPct,
      benchmarkReturnPct,
      activeReturnPct: resolvedActiveReturnPct,
      riskFreeRatePct,
      targetMarPct,
      allocationEffectPct: allocationPct ?? sumAllocationEffectPct,
      selectionEffectPct: selectionPct ?? sumSelectionEffectPct,
      interactionEffectPct: interactionPct ?? sumInteractionEffectPct,
      totalAttributionPct: totalAttribPct ?? sumTotalEffectPct,
      annualizedVolPct,
      benchmarkVolPct,
      downsideDeviationPct,
      trackingErrorPct,
      sharpeRatio: effectiveSharpe,
      sortinoRatio,
      informationRatio: effectiveIr,
      treynorRatio,
      calmarRatio,
      maxDrawdownPct,
      upsideCapturePct,
      downsideCapturePct,
      captureRatio,
      portfolioBeta,
      capmExpectedReturnPct: capmExpectedReturnPct ?? computedCapmExpected,
      jensensAlphaPct: jensensAlphaPct ?? computedJensensAlpha,
      rSquaredPct: normalizedRSquaredPct,
      activeSharePct: normalizedActiveSharePct,
      sectorActiveShareLowerBoundPct,
      turnoverPct,
      marketFactorPct,
      sizeFactorSmbPct,
      valueFactorHmlPct,
      momentumFactorWmlPct,
      qualityFactorRmwPct,
      lowVolInvFactorCmaPct,
      factorResidualAlphaPct,
      sectorCount: sectorSchedule.length,
      totalPortfolioWeightPct,
      totalBenchmarkWeightPct,
      weightedPortfolioReturnPct,
      weightedBenchmarkReturnPct,
      sumAllocationEffectPct,
      sumSelectionEffectPct,
      sumInteractionEffectPct,
      sumTotalEffectPct,
      brinsonConvention,
      attribScore,
      attribGrade,
    },
    checks,
    sectorSchedule,
    warnings,
  };
}

export function renderQuantAttributionMarkdown(
  report: QuantAttribAuditReport,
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
  const lines: string[] = [
    `# Crossfoot Institutional Quantitative Portfolio Attribution & Brinson-Hood-Beebower Audit`,
    ``,
    `- **Source:** ${cleanMd(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
    `- **Engine:** Crossfoot v${report.version}`,
    ...(engagement?.clientName ? [`- **Strategy / Mandate:** ${cleanMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Period:** ${cleanMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${cleanMd(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${cleanMd(engagement.reviewer)}`] : []),
    `- **Verdict:** **${report.overallStatus}** · Score **${m.attribScore}/100 (${m.attribGrade})** · ${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail`,
    ``,
    `## Key Attribution & Risk-Adjusted Performance Metrics`,
    `- **Portfolio Return / Benchmark / Active:** ${m.portfolioReturnPct !== undefined ? `${m.portfolioReturnPct.toFixed(2)}%` : "—"} / ${m.benchmarkReturnPct !== undefined ? `${m.benchmarkReturnPct.toFixed(2)}%` : "—"} / ${m.activeReturnPct !== undefined ? `${m.activeReturnPct.toFixed(2)}%` : "—"}`,
    `- **Brinson BHB (Alloc / Select / Inter):** ${m.allocationEffectPct !== undefined ? `${m.allocationEffectPct.toFixed(2)}%` : "—"} / ${m.selectionEffectPct !== undefined ? `${m.selectionEffectPct.toFixed(2)}%` : "—"} / ${m.interactionEffectPct !== undefined ? `${m.interactionEffectPct.toFixed(2)}%` : "—"}`,
    `- **Sharpe / Sortino / Information Ratio:** ${m.sharpeRatio !== undefined ? `${m.sharpeRatio.toFixed(2)}x` : "—"} / ${m.sortinoRatio !== undefined ? `${m.sortinoRatio.toFixed(2)}x` : "—"} / ${m.informationRatio !== undefined ? `${m.informationRatio.toFixed(2)}x` : "—"}`,
    `- **Tracking Error / Active Share / Max Drawdown:** ${m.trackingErrorPct !== undefined ? `${m.trackingErrorPct.toFixed(2)}%` : "—"} / ${m.activeSharePct !== undefined ? `${m.activeSharePct.toFixed(1)}%` : "—"} / ${m.maxDrawdownPct !== undefined ? `${Math.abs(m.maxDrawdownPct).toFixed(2)}%` : "—"}`,
    `- **CAPM Beta / Jensen's Alpha / R²:** ${m.portfolioBeta !== undefined ? m.portfolioBeta.toFixed(2) : "—"} / ${m.jensensAlphaPct !== undefined ? `${m.jensensAlphaPct.toFixed(2)}%` : "—"} / ${m.rSquaredPct !== undefined ? `${m.rSquaredPct.toFixed(1)}%` : "—"}`,
    ...(m.portfolioAum !== undefined ? [`- **Portfolio AUM:** ${formatQuantMoney(m.portfolioAum, ccy)}`] : []),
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
      `| ${cleanMd(c.id)} | ${cleanMd(c.category)} | ${cleanMd(c.title)} | ${cleanMd(formatQuantVal(c.expectedValue, c.unit, ccy))} | ${cleanMd(formatQuantVal(c.actualValue, c.unit, ccy))} | ${c.status} | ${cleanMd(refs || "—")} | ${cleanMd(c.detail)} |`,
    );
  }

  if (report.sectorSchedule.length > 0) {
    lines.push(
      ``,
      `## Brinson Multi-Sector Attribution Schedule (${report.sectorSchedule.length} Sectors)`,
      `| Sector | Port Wt % | Bmk Wt % | Port Ret % | Bmk Ret % | Alloc % | Select % | Inter % | Total % |`,
      `| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |`,
    );
    const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
    for (const s of report.sectorSchedule) {
      lines.push(
        `| ${cleanMd(s.sectorName)} | ${fp(s.portfolioWeightPct)} | ${fp(s.benchmarkWeightPct)} | ${fp(s.portfolioReturnPct)} | ${fp(s.benchmarkReturnPct)} | ${fp(s.allocationEffectPct)} | ${fp(s.selectionEffectPct)} | ${fp(s.interactionEffectPct)} | ${fp(s.totalEffectPct)} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Scope Notes & Warnings`);
    for (const w of report.warnings) lines.push(`- ${cleanMd(w)}`);
  }

  return lines.join("\n");
}

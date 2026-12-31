/**
 * Crossfoot v15.3.0 — Enterprise Platform Super-Engine #31 (1,660 CANONICAL FUNCTIONS!):
 * Institutional FX Derivatives, Cross-Currency Swap (XCCY), Covered Interest Parity (CIP) Basis,
 * Garman-Kohlhagen FX Options Greeks (Delta / Gamma / Vega) & Volatility Smile (25Δ RR & BF) Engine
 *
 * Deterministic, zero-upload verification of FX Options Desks, Corporate FX Hedging & Cross-Currency
 * Swap Valuation Models, Volatility Surface Tapes & Multi-Trade FX Derivatives Books:
 *  1. FX Forward, Covered Interest Parity (CIP) & Cross-Currency Basis Proofs:
 *     CIP Implied Forward = Spot × exp((r_dom − r_for) × T) [or discrete Spot × (1 + r_dom·T)/(1 + r_for·T)];
 *     Forward Points (pips) = (Forward Rate − Spot Rate) × pipMultiplier (10,000 standard / 100 JPY pairs);
 *     CIP Basis Dislocation Gate (Watch |basis| > maxXccyBasisBps [75 bps], FAIL > 200 bps)
 *  2. Garman-Kohlhagen FX Option Valuation, Put-Call Parity & Greeks Proofs:
 *     C = S·e^(−r_f·T)·Φ(d1) − K·e^(−r_d·T)·Φ(d2); P = K·e^(−r_d·T)·Φ(−d2) − S·e^(−r_f·T)·Φ(−d1);
 *     Exact Put-Call Parity: C − P = S·e^(−r_f·T) − K·e^(−r_d·T);
 *     Call Spot Delta = e^(−r_f·T)·Φ(d1), Put Spot Delta = −e^(−r_f·T)·Φ(−d1),
 *     Gamma = e^(−r_f·T)·φ(d1)/(S·σ·√T), Vega (per 1% vol) = S·e^(−r_f·T)·φ(d1)·√T / 100
 *  3. FX Volatility Smile & No-Arbitrage Convexity Proofs:
 *     25Δ Risk Reversal (RR25 %) = σ_25C − σ_25P;
 *     25Δ Butterfly (BF25 %) = 0.5·(σ_25C + σ_25P) − σ_ATM;
 *     Butterfly Wing Convexity No-Arbitrage Gate (Watch BF25 < 0%, CRITICAL FAIL BF25 < −0.50%!)
 *  4. Cross-Currency Swap (XCCY) Notional Exchange & PV MTM Bridge:
 *     Foreign Notional = Domestic Notional / Initial FX Spot;
 *     XCCY Swap MTM = Receive Leg PV − Pay Leg PV
 *  5. Multi-Trade FX Derivatives & Option Book Schedule (XLSX & PDF):
 *     Per-Trade Notional, Implied Vol & Delta Bounds, Duplicate Trade Guard,
 *     Single-Pair Concentration Gate & Schedule Total Notional / MTM Footings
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

export interface FxdCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type FxdCheckKind =
  | "FXD_EVAL_ERROR"
  | "FXD_FORWARD_CIP"
  | "FXD_GK_VALUATION"
  | "FXD_VOL_SMILE"
  | "FXD_XCCY_SWAP"
  | "FXD_TRADE_BOOK";

export interface FxdAuditCheck {
  id: string;
  kind: FxdCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "BPS" | "RATE" | "PIPS" | "GREEK";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: FxdCellRef[];
}

export interface FxdTradeRow {
  tradeId: string;
  row: number;
  pair?: string;
  instrumentType?: string;
  notional?: number;
  strikeOrRate?: number;
  tenorYrs?: number;
  impliedVolPct?: number;
  delta?: number;
  mtmPv?: number;
  refs?: Partial<
    Record<"notional" | "strikeOrRate" | "tenorYrs" | "impliedVolPct" | "delta" | "mtmPv", FxdCellRef>
  >;
}

export interface FxDerivativesMetrics {
  currency: string;
  fxPair?: string;
  // Spot / Forward / CIP
  spotRate?: number;
  forwardRate?: number;
  forwardPointsPips?: number;
  tenorYrs?: number;
  domesticRatePct?: number;
  foreignRatePct?: number;
  xccyBasisBps?: number;
  cipImpliedForward?: number;
  // Garman-Kohlhagen Option & Greeks
  strikeRate?: number;
  impliedVolPct?: number;
  callPrice?: number;
  putPrice?: number;
  callDelta?: number;
  putDelta?: number;
  optionGamma?: number;
  optionVega?: number;
  // Volatility Smile
  atmVolPct?: number;
  vol25CallPct?: number;
  vol25PutPct?: number;
  rr25Pct?: number;
  bf25Pct?: number;
  // Cross-Currency Swap (XCCY)
  domesticNotional?: number;
  foreignNotional?: number;
  receiveLegPv?: number;
  payLegPv?: number;
  xccySwapMtm?: number;
  // Trade Book Aggregates
  tradeCount: number;
  bookTotalNotional?: number;
  bookTotalMtm?: number;
  maxSinglePairSharePct?: number;
  // Score
  fxdScore: number;
  fxdGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface FxDerivativesAuditOptions {
  maxXccyBasisBps?: number; // Default 75 bps (FAIL > 200 bps)
  minBf25Pct?: number; // Default 0.0% (FAIL < -0.50% wing convexity arbitrage!)
  maxVolPct?: number; // Default 200%
  maxSinglePairPct?: number; // Default 60% (FAIL > 85%)
  currency?: string;
  materiality?: number;
}

export interface FxDerivativesAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: FxDerivativesMetrics;
  checks: FxdAuditCheck[];
  trades: FxdTradeRow[];
  warnings: string[];
}

type FieldKey =
  | "spotRate"
  | "forwardRate"
  | "forwardPointsPips"
  | "tenorYrs"
  | "domesticRatePct"
  | "foreignRatePct"
  | "xccyBasisBps"
  | "strikeRate"
  | "impliedVolPct"
  | "callPrice"
  | "putPrice"
  | "callDelta"
  | "putDelta"
  | "optionGamma"
  | "optionVega"
  | "atmVolPct"
  | "vol25CallPct"
  | "vol25PutPct"
  | "rr25Pct"
  | "bf25Pct"
  | "domesticNotional"
  | "foreignNotional"
  | "receiveLegPv"
  | "payLegPv"
  | "xccySwapMtm";

interface ExtractedField {
  value: number;
  ref: FxdCellRef;
  score: number;
}

const KNOWN_ISO_CCY_SRC =
  "(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|KRW|BRL|MXN|TWD|SEK|NOK|DKK|ZAR|PLN|AED|SAR|NZD)";

const EXPLICIT_FXD_SHEET_RE =
  /(?:^|[\s_\-/])(?:fx[\s_-]*(?:opt(?:ion)?s?|deriv(?:ative)?s?|vol|smile|fwd|forward|hedge|swap|book)|xccy|cross[\s_-]*currency|garman[\s_-]*kohlhagen|cip[\s_-]*basis|vol[\s_-]*(?:surface|smile))(?:$|[\s_\-/])/i;

const CORE_UNAMBIGUOUS_FXD_ANCHORS = new Set<FieldKey>([
  "spotRate",
  "forwardRate",
  "forwardPointsPips",
  "xccyBasisBps",
  "callPrice",
  "putPrice",
  "callDelta",
  "putDelta",
  "optionGamma",
  "optionVega",
  "atmVolPct",
  "vol25CallPct",
  "vol25PutPct",
  "rr25Pct",
  "bf25Pct",
  "xccySwapMtm",
  "domesticNotional",
  "foreignNotional",
  "receiveLegPv",
  "payLegPv",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "domesticRatePct",
  "foreignRatePct",
  "impliedVolPct",
  "atmVolPct",
  "vol25CallPct",
  "vol25PutPct",
  "rr25Pct",
  "bf25Pct",
]);

const BPS_FIELDS = new Set<FieldKey>(["xccyBasisBps"]);

const MONETARY_FIELDS = new Set<FieldKey>([
  "domesticNotional",
  "foreignNotional",
  "receiveLegPv",
  "payLegPv",
  "xccySwapMtm",
]);

const FIELD_PATTERNS: Array<{ key: FieldKey; patterns: RegExp[]; anti?: RegExp }> = [
  // Smile & Vol fields
  {
    key: "rr25Pct",
    patterns: [
      /\b25[\s-]*(?:delta|d|Δ)\s*risk\s*reversal\b/i,
      /\b(?:fx\s*)?risk\s*reversal\s*\(?25(?:d|Δ)?\)?\b/i,
      /\brr\s*25\b/i,
    ],
  },
  {
    key: "bf25Pct",
    patterns: [
      /\b25[\s-]*(?:delta|d|Δ)\s*butterfly\b/i,
      /\b(?:fx\s*)?butterfly\s*\(?25(?:d|Δ)?\)?\b/i,
      /\bbf\s*25\b/i,
    ],
  },
  {
    key: "vol25CallPct",
    patterns: [
      /\b25[\s-]*(?:delta|d|Δ)\s*call\s*(?:implied\s*)?vol(?:atility)?\b/i,
      /\bcall\s*25(?:d|Δ)\s*vol(?:atility)?\b/i,
    ],
  },
  {
    key: "vol25PutPct",
    patterns: [
      /\b25[\s-]*(?:delta|d|Δ)\s*put\s*(?:implied\s*)?vol(?:atility)?\b/i,
      /\bput\s*25(?:d|Δ)\s*vol(?:atility)?\b/i,
    ],
  },
  {
    key: "atmVolPct",
    patterns: [
      /\batm\s*(?:fx\s*)?(?:implied\s*)?vol(?:atility)?\b/i,
      /\bat[\s-]*the[\s-]*money\s*vol(?:atility)?\b/i,
    ],
  },
  {
    key: "impliedVolPct",
    patterns: [
      /\b(?:fx\s*|option\s*)?implied\s*vol(?:atility)?\b/i,
      /^vol(?:atility)?(?:\s*\(%?\)|\s*%|\s*pct)?$/i,
    ],
    anti: /\b(?:atm|25|call|put|rr|bf|butterfly|reversal)\b/i,
  },
  // CIP / Rates / Basis
  {
    key: "xccyBasisBps",
    patterns: [
      /\b(?:xccy|cross[\s-]*currency|cip)\s*basis(?:\s*spread)?\b/i,
      /\bfx\s*swap\s*basis\b/i,
    ],
  },
  {
    key: "domesticRatePct",
    patterns: [
      /\bdomestic\s*(?:risk[\s-]*free\s*|interest\s*|discount\s*|zero\s*)?rate\b/i,
      /\bquote\s*(?:ccy|currency)\s*rate\b/i,
      /\busd\s*(?:ois|sofr|risk[\s-]*free)\s*rate\b/i,
    ],
  },
  {
    key: "foreignRatePct",
    patterns: [
      /\bforeign\s*(?:risk[\s-]*free\s*|interest\s*|discount\s*|zero\s*)?rate\b/i,
      /\bbase\s*(?:ccy|currency)\s*rate\b/i,
      /\b(?:eur|gbp|jpy|chf)\s*(?:ois|estr|sonia|risk[\s-]*free)\s*rate\b/i,
    ],
  },
  {
    key: "forwardPointsPips",
    patterns: [
      /\b(?:fx\s*)?forward\s*points?\b/i,
      /\bswap\s*points?\s*\(?pips?\)?\b/i,
    ],
  },
  {
    key: "spotRate",
    patterns: [
      /\b(?:fx\s*|initial\s*)?spot\s*(?:fx\s*)?rate\b/i,
      /^fx\s*spot(?:\s*\([^)]*\))?$/i,
      /^spot(?:\s*\([^)]*\))?$/i,
    ],
    anti: /\b(?:forward|strike|delta|vol|notional|price)\b/i,
  },
  {
    key: "forwardRate",
    patterns: [
      /\b(?:fx\s*|outright\s*|market\s*)?forward\s*(?:fx\s*)?rate\b/i,
      /^fx\s*forward(?:\s*\([^)]*\))?$/i,
    ],
    anti: /\b(?:points?|pips?|implied|cip|notional)\b/i,
  },
  {
    key: "strikeRate",
    patterns: [
      /\b(?:option\s*|fx\s*)?strike(?:\s*(?:rate|price))?\b/i,
    ],
    anti: /\b(?:delta|vol|notional)\b/i,
  },
  {
    key: "tenorYrs",
    patterns: [
      /\b(?:option\s*|fx\s*|swap\s*)?(?:tenor|time\s*to\s*(?:expiry|maturity)|maturity\s*(?:in\s*)?years?)\b/i,
    ],
  },
  // GK Option Prices & Greeks
  {
    key: "callPrice",
    patterns: [
      /\b(?:fx\s*|gk\s*)?call\s*(?:option\s*)?(?:price|premium|value)\b/i,
    ],
    anti: /\b(?:delta|gamma|vega|vol|25|put[\s-]*call|notional)\b/i,
  },
  {
    key: "putPrice",
    patterns: [
      /\b(?:fx\s*|gk\s*)?put\s*(?:option\s*)?(?:price|premium|value)\b/i,
    ],
    anti: /\b(?:delta|gamma|vega|vol|25|put[\s-]*call|notional)\b/i,
  },
  {
    key: "callDelta",
    patterns: [
      /\bcall\s*(?:spot\s*|fx\s*)?delta\b/i,
    ],
    anti: /\b(?:25|vol|notional|dollar|hedge)\b/i,
  },
  {
    key: "putDelta",
    patterns: [
      /\bput\s*(?:spot\s*|fx\s*)?delta\b/i,
    ],
    anti: /\b(?:25|vol|notional|dollar|hedge)\b/i,
  },
  {
    key: "optionGamma",
    patterns: [
      /\b(?:fx\s*|option\s*|gk\s*)?gamma\b/i,
    ],
    anti: /\b(?:notional|dollar|pnl|p&l)\b/i,
  },
  {
    key: "optionVega",
    patterns: [
      /\b(?:fx\s*|option\s*|gk\s*)?vega(?:\s*\(?(?:per\s*1%|1%)\)?|\s*per\s*1%)?\b/i,
    ],
    anti: /\b(?:notional|dollar|pnl|p&l|book|portfolio)\b/i,
  },
  // XCCY Swap Monetary Fields
  {
    key: "domesticNotional",
    patterns: [
      /\b(?:domestic|quote|usd)\s*(?:leg\s*)?(?:swap\s*)?notional\b/i,
    ],
    anti: /\b(?:rate|%|pct|bps|pv)\b/i,
  },
  {
    key: "foreignNotional",
    patterns: [
      /\b(?:foreign|base|eur|gbp|jpy)\s*(?:leg\s*)?(?:swap\s*)?notional\b/i,
    ],
    anti: /\b(?:rate|%|pct|bps|pv)\b/i,
  },
  {
    key: "receiveLegPv",
    patterns: [
      /\b(?:xccy\s*|swap\s*)?receive\s*leg\s*(?:pv|present\s*value|fair\s*value)\b/i,
    ],
    anti: /\b(?:rate|%|pct|bps)\b/i,
  },
  {
    key: "payLegPv",
    patterns: [
      /\b(?:xccy\s*|swap\s*)?pay\s*leg\s*(?:pv|present\s*value|fair\s*value)\b/i,
    ],
    anti: /\b(?:rate|%|pct|bps)\b/i,
  },
  {
    key: "xccySwapMtm",
    patterns: [
      /\b(?:xccy|cross[\s-]*currency)\s*(?:swap\s*)?(?:mtm|mark[\s-]*to[\s-]*market|fair\s*value|net\s*pv)\b/i,
      /\bnet\s*(?:xccy|fx\s*swap)\s*(?:mtm|pv)\b/i,
    ],
    anti: /\b(?:rate|%|pct|bps)\b/i,
  },
];

// High-precision normal PDF & CDF (Abramowitz & Stegun 7.1.26 / Hart rational accuracy ~1e-9)
function stdNormPdf(x: number): number {
  return Math.exp(-0.5 * x * x) / Math.sqrt(2 * Math.PI);
}

function stdNormCdf(x: number): number {
  const z = x / Math.SQRT2;
  const t = 1 / (1 + 0.5 * Math.abs(z));
  const tau =
    t *
    Math.exp(
      -z * z -
        1.26551223 +
        t *
          (1.00002368 +
            t *
              (0.37409196 +
                t *
                  (0.09678418 +
                    t *
                      (-0.18628806 +
                        t *
                          (0.27886807 +
                            t *
                              (-1.13520398 +
                                t * (1.48851587 + t * (-0.82215223 + t * 0.17087277)))))))),
    );
  const erfcAbs = tau;
  return z >= 0 ? 1 - 0.5 * erfcAbs : 0.5 * erfcAbs;
}

function colIndexToLetter(idx: number): string {
  let n = idx;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function normalizeLabel(s: string): string {
  return s
    .replace(/[\u00A0\u2007\u202F]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

interface CellNumericParse {
  value: number;
  isPercent: boolean;
  isBps: boolean;
  hasExplicitScale: boolean;
  isZeroDash: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): CellNumericParse | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, isPercent: false, isBps: false, hasExplicitScale: false, isZeroDash: false };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return undefined;
    const parsed = parseFinancialNumber(trimmed, { allowYearLikeNumber: true });
    if (!parsed) return undefined;
    const val = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(val)) return undefined;
    const isBps = /\bbps\b|\bbasis\s*points?\b/i.test(trimmed);
    return {
      value: val,
      isPercent: Boolean(parsed.isPercent),
      isBps,
      hasExplicitScale: parsed.scaleMultiplier > 1n,
      isZeroDash: Boolean(parsed.isZeroDash),
    };
  }
  return undefined;
}

function cellHasError(cell: XlsxCellModel | undefined): string | undefined {
  if (!cell) return undefined;
  if (cell.staleCheckStatus === "STALE_CHECK_UNSUPPORTED") return "UNSUPPORTED";
  if (cell.staleCheckStatus === "EVAL_ERROR") return "EVAL_ERROR";
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return undefined;
}

function isPercentFormat(numFmt?: string): boolean {
  if (!numFmt) return false;
  return /%/.test(numFmt.replace(/"[^"]*"/g, ""));
}

function normalizePctValue(
  rawVal: number,
  numFmt: string | undefined,
  label: string,
  key: FieldKey,
  parsedIsPercent = false,
): number {
  if (parsedIsPercent) return rawVal;
  if (isPercentFormat(numFmt)) return rawVal * 100;
  // RT143-03: Match bare "%" as well as "(%)", "pct", "percent" so "Domestic Rate %" / "25D Butterfly %" are never inflated 100x!
  const labelSaysPct = /%|\bpct\b|\bpercent/i.test(label);
  // RR25 / BF25 can be tiny like 0.35% or -0.50%; never auto-multiply if label declares %, or keep small values unless decimal-quoted (< 0.05 without % label)
  if (key === "rr25Pct" || key === "bf25Pct") {
    if (!labelSaysPct && Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 0.05) return rawVal * 100;
    return rawVal;
  }
  // Rates & Vols: if !labelSaysPct and in (-1, 1] -> multiply by 100
  if (!labelSaysPct && Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 1.0) return rawVal * 100;
  return rawVal;
}

function normalizeBpsValue(
  rawVal: number,
  numFmt: string | undefined,
  label: string,
  parsedIsPercent = false,
  parsedIsBps = false,
): number {
  if (parsedIsBps) return rawVal;
  if (parsedIsPercent) return rawVal * 100;
  if (isPercentFormat(numFmt)) return rawVal * 10000;
  if (/\bbps\b|\bbasis\s*points?\b/i.test(label)) return rawVal;
  if (/%|\bpct\b|\bpercent/i.test(label)) return rawVal * 100;
  if (Math.abs(rawVal) > 0 && Math.abs(rawVal) < 0.2) return rawVal * 10000;
  return rawVal;
}

function detectCurrencyFromNumFmt(numFmt: string): string | undefined {
  const cleaned = numFmt.replace(/"[^"]*"/g, "");
  const bracketMatches = cleaned.matchAll(/\[\$([^-\]]+)/g);
  for (const bm of bracketMatches) {
    const sym = bm[1]!.trim().toUpperCase();
    if (/^[A-Z]{3}$/.test(sym) && new RegExp(`^${KNOWN_ISO_CCY_SRC}$`).test(sym)) return sym;
    if (sym === "€") return "EUR";
    if (sym === "£") return "GBP";
    if (sym === "¥") return "JPY";
    if (sym === "C$" || sym === "CA$") return "CAD";
    if (sym === "A$" || sym === "AU$") return "AUD";
    if (sym === "CHF") return "CHF";
  }
  if (/€/.test(cleaned)) return "EUR";
  if (/£/.test(cleaned)) return "GBP";
  if (/\$/.test(cleaned)) return "USD";
  return undefined;
}

function detectCurrencyFromTextStrict(txt: string): string | undefined {
  const unitCtx = txt.match(
    new RegExp(
      `(?:\\(\\s*|\\bin\\s+|\\bcurrency[:\\s]+|\\bdenominated\\s+in\\s+)(${KNOWN_ISO_CCY_SRC})\\b|\\b(${KNOWN_ISO_CCY_SRC})\\s*(?:in\\s+)?(?:billions?|millions?|thousands?|bn|mm|mn|k|m|b)\\b`,
      "i",
    ),
  );
  const code = (unitCtx?.[1] ?? unitCtx?.[2])?.toUpperCase();
  if (code) return code;
  if (/€/.test(txt)) return "EUR";
  if (/£/.test(txt)) return "GBP";
  return undefined;
}

function detectFxPair(wb?: XlsxWorkbookModel, pdf?: PdfExtractionResult): string | undefined {
  const pairRe = new RegExp(`\\b(${KNOWN_ISO_CCY_SRC})\\s*\\/\\s*(${KNOWN_ISO_CCY_SRC})\\b`, "i");
  const checkText = (s: string): string | undefined => {
    const m = s.match(pairRe);
    if (m?.[1] && m?.[2] && m[1].toUpperCase() !== m[2].toUpperCase()) {
      return `${m[1].toUpperCase()}/${m[2].toUpperCase()}`;
    }
    return undefined;
  };
  if (wb) {
    // RT143-17: Never scan Crossfoot's own exported _Crossfoot_* tabs for FX pair or currency!
    for (const s of wb.sheets) {
      if (/^_crossfoot_/i.test(s.name)) continue;
      for (const c of s.cells.values()) {
        if (typeof c.cachedValue === "string") {
          const p = checkText(c.cachedValue);
          if (p) return p;
        }
      }
    }
  }
  if (pdf) {
    for (const t of pdf.tables) {
      const p = checkText(`${t.title} ${t.bannerText ?? ""} ${t.headers.join(" ")}`);
      if (p) return p;
    }
  }
  return undefined;
}

function detectCurrency(wb?: XlsxWorkbookModel, pdf?: PdfExtractionResult, override?: string): string {
  if (override && /^[A-Z]{3}$/.test(override.trim().toUpperCase())) return override.trim().toUpperCase();
  if (wb) {
    const ordered = wb.sheets
      .filter((s) => !/^_crossfoot_/i.test(s.name))
      .sort((a, b) => (EXPLICIT_FXD_SHEET_RE.test(b.name) ? 1 : 0) - (EXPLICIT_FXD_SHEET_RE.test(a.name) ? 1 : 0));
    for (const sheet of ordered) {
      for (const cell of sheet.cells.values()) {
        if (typeof cell.cachedValue === "string") {
          const t = detectCurrencyFromTextStrict(cell.cachedValue);
          if (t) return t;
        }
        if (cell.numFmt) {
          const f = detectCurrencyFromNumFmt(cell.numFmt);
          if (f) return f;
        }
      }
    }
  }
  if (pdf) {
    const joined = [
      ...pdf.tables.flatMap((t) => [t.title, t.bannerText ?? "", ...t.headers]),
      ...pdf.narrativeClaims.map((n) => `${n.label} ${n.rawText}`),
    ].join("\n");
    const t = detectCurrencyFromTextStrict(joined);
    if (t) return t;
  }
  return "USD";
}

function detectRowScaleMultiplier(label: string, sheetBannerScale: number): number {
  const bannerFromLbl = Number(detectScaleBanner(label));
  if (Number.isFinite(bannerFromLbl) && bannerFromLbl > 1) return bannerFromLbl;
  const l = label.toLowerCase();
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:bn|b|billions?)\s*\)/i.test(l)) return 1e9;
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:mm|m|mn|millions?)\s*\)/i.test(l)) return 1e6;
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:k|thousands?|'000)\s*\)/i.test(l)) return 1e3;
  return sheetBannerScale;
}

function matchFieldKey(label: string): FieldKey | undefined {
  const clean = normalizeLabel(label);
  if (!clean || clean.length > 110) return undefined;
  for (const spec of FIELD_PATTERNS) {
    if (spec.anti && spec.anti.test(clean)) continue;
    for (const re of spec.patterns) {
      if (re.test(clean)) return spec.key;
    }
  }
  return undefined;
}

function parsePeriodSortRank(header: string): number | undefined {
  const s = normalizeLabel(header);
  if (!s) return undefined;
  const q1 = s.match(/\bQ([1-4])[\s'\-]*(?:20)?(\d{2})\b/i) ?? s.match(/\b([1-4])Q[\s'\-]*(?:20)?(\d{2})\b/i);
  if (q1) return (2000 + Number(q1[2])) * 10 + Number(q1[1]);
  const fy = s.match(/\b(?:FY|CY|YE)[\s'\-]*(?:20)?(\d{2})(?:E|A|P)?\b/i);
  if (fy) return (2000 + Number(fy[1])) * 10 + 5;
  const yr = s.match(/\b(20\d{2}|199\d)\b/);
  if (yr) return Number(yr[1]) * 10 + 5;
  return undefined;
}

const TRADE_TOTAL_STOP_RE =
  /^(?:total(?:\s+(?:fx|derivatives?|book|trades?|portfolio|notional|mtm|all))?|subtotal|grand\s*total|sum(?:\s+of\s+trades)?|consolidated\s*total)(?:\s*\([^)]*\))?$/i;

interface TradeBookTableFooting {
  sheet: string;
  tradeStart: number;
  tradeEnd: number;
  notional?: ExtractedField;
  mtm?: ExtractedField;
}

function parseSheetFieldsAndTrades(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  trades: FxdTradeRow[],
  tableFootings: TradeBookTableFooting[],
  isExplicitSheet: boolean,
  warnings: string[],
): void {
  const rawRowCount = sheet.rowCount || 200;
  const rawColCount = sheet.colCount || 20;
  const maxRow = Math.min(rawRowCount, 300);
  const maxCol = Math.min(rawColCount, 26);
  if (rawRowCount > 300 || rawColCount > 26) {
    warnings.push(`Sheet "${sheet.name}" (${rawRowCount}×${rawColCount}) exceeded scan bounds (300×26); rows/columns beyond 300×26 were not inspected.`);
  }

  let bannerScale = 1;
  for (let r = 1; r <= Math.min(8, maxRow); r++) {
    for (let c = 1; c <= Math.min(8, maxCol); c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof cell?.cachedValue === "string") {
        const sc = Math.max(Number(detectScaleBanner(cell.cachedValue)) || 1, detectRowScaleMultiplier(cell.cachedValue, 1));
        if (Number.isFinite(sc) && sc > 1) {
          bannerScale = sc;
          break;
        }
      }
    }
    if (bannerScale > 1) break;
  }

  const tradeRowSet = new Set<number>();
  type TradeColsMap = Partial<
    Record<"id" | "pair" | "type" | "notional" | "strike" | "tenor" | "vol" | "delta" | "mtm", number>
  >;

  let rScan = 1;
  while (rScan <= maxRow) {
    const cand: TradeColsMap = {};
    let hits = 0;
    let idCol: number | undefined;
    let pairCol: number | undefined;
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${rScan}`);
      const txt = typeof cell?.cachedValue === "string" ? normalizeLabel(cell.cachedValue) : "";
      if (!txt || txt.length > 60) continue;
      if (idCol === undefined && /\b(?:trade(?:\s*id)?|deal(?:\s*id)?|ticket|contract|position)\b/i.test(txt)) {
        idCol = c;
      } else if (pairCol === undefined && /\b(?:ccy\s*pair|fx\s*pair|pair|currency\s*pair)\b/i.test(txt)) {
        pairCol = c;
      } else if (cand.type === undefined && /\b(?:type|instrument|product|structure|call\/put)\b/i.test(txt)) {
        cand.type = c;
      } else if (cand.notional === undefined && /\b(?:notional|face|principal)\b/i.test(txt) && !/(?:%|pct|ratio)/i.test(txt)) {
        cand.notional = c;
        hits++;
      } else if (cand.strike === undefined && /\b(?:strike|fwd\s*rate|forward\s*rate|rate)\b/i.test(txt) && !/\b(?:vol|delta|mtm)\b/i.test(txt)) {
        cand.strike = c;
        hits++;
      } else if (cand.tenor === undefined && /\b(?:tenor|maturity|expiry|yrs|years)\b/i.test(txt)) {
        cand.tenor = c;
        hits++;
      } else if (cand.vol === undefined && /\b(?:implied\s*vol|vol(?:atility)?|iv)\b/i.test(txt)) {
        cand.vol = c;
        hits++;
      } else if (cand.delta === undefined && /\b(?:delta|Δ)\b/i.test(txt)) {
        cand.delta = c;
        hits++;
      } else if (cand.mtm === undefined && /\b(?:mtm|mark[\s-]*to[\s-]*market|fair\s*value|pv|npv)\b/i.test(txt)) {
        cand.mtm = c;
        hits++;
      }
    }
    if (idCol !== undefined) {
      cand.id = idCol;
      if (pairCol !== undefined) cand.pair = pairCol;
    } else if (pairCol !== undefined) {
      cand.id = pairCol;
      cand.pair = pairCol;
    }

    // RT143-05: Require FX-specific headers or explicit FX sheet context before parsing generic tables as FX trades!
    const strikeHdrTxt =
      cand.strike !== undefined && typeof sheet.cells.get(`${colIndexToLetter(cand.strike)}${rScan}`)?.cachedValue === "string"
        ? normalizeLabel(String(sheet.cells.get(`${colIndexToLetter(cand.strike)}${rScan}`)!.cachedValue))
        : "";
    const volHdrTxt =
      cand.vol !== undefined && typeof sheet.cells.get(`${colIndexToLetter(cand.vol)}${rScan}`)?.cachedValue === "string"
        ? normalizeLabel(String(sheet.cells.get(`${colIndexToLetter(cand.vol)}${rScan}`)!.cachedValue))
        : "";
    const deltaHdrTxt =
      cand.delta !== undefined && typeof sheet.cells.get(`${colIndexToLetter(cand.delta)}${rScan}`)?.cachedValue === "string"
        ? normalizeLabel(String(sheet.cells.get(`${colIndexToLetter(cand.delta)}${rScan}`)!.cachedValue))
        : "";
    const hasFxSpecificTradeHeader =
      isExplicitSheet ||
      cand.pair !== undefined ||
      cand.vol !== undefined ||
      cand.delta !== undefined ||
      /\bstrike|fwd\s*rate|forward\s*rate\b/i.test(strikeHdrTxt);

    if (cand.id !== undefined && hits >= 2 && (cand.notional !== undefined || cand.mtm !== undefined) && hasFxSpecificTradeHeader) {
      const hdrRow = rScan;
      tradeRowSet.add(hdrRow);
      const colScale = (colIdx?: number): number => {
        if (colIdx === undefined) return bannerScale;
        const hCell = sheet.cells.get(`${colIndexToLetter(colIdx)}${hdrRow}`);
        const hTxt = typeof hCell?.cachedValue === "string" ? hCell.cachedValue : "";
        return detectRowScaleMultiplier(hTxt, bannerScale);
      };
      const notScale = colScale(cand.notional);
      const mtmScale = colScale(cand.mtm);
      const tradeStart = trades.length;
      let reportedNotional: ExtractedField | undefined;
      let reportedMtm: ExtractedField | undefined;

      let blankStreak = 0;
      let r = hdrRow + 1;
      for (; r <= maxRow; r++) {
        const idCell = sheet.cells.get(`${colIndexToLetter(cand.id)}${r}`);
        const rawId = typeof idCell?.cachedValue === "string" ? normalizeLabel(idCell.cachedValue) : "";
        if (!rawId) {
          blankStreak++;
          if (blankStreak >= 2) break;
          continue;
        }
        blankStreak = 0;
        if (TRADE_TOTAL_STOP_RE.test(rawId)) {
          tradeRowSet.add(r);
          // RT143-07: Capture per-table reported Total Notional & Total MTM without overwriting other tables!
          const readTotalMoney = (colIdx: number | undefined, scale: number): ExtractedField | undefined => {
            if (colIdx === undefined) return undefined;
            const addr = `${colIndexToLetter(colIdx)}${r}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p) return undefined;
            const val = p.isZeroDash ? 0 : p.hasExplicitScale ? p.value : p.value * scale;
            return {
              value: val,
              ref: { sheet: sheet.name, address: addr, label: rawId, sourceKind: "xlsx" },
              score: 10,
            };
          };
          reportedNotional = readTotalMoney(cand.notional, notScale);
          reportedMtm = readTotalMoney(cand.mtm, mtmScale);
          break;
        }
        tradeRowSet.add(r);

        const readMoney = (colIdx: number | undefined, scale: number) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawId, sourceKind: "xlsx" as const } };
          return {
            val: p.hasExplicitScale ? p.value : p.value * scale,
            ref: { sheet: sheet.name, address: addr, label: rawId, sourceKind: "xlsx" as const },
          };
        };
        const readNum = (
          colIdx: number | undefined,
          mode: "plain" | "pct" | "delta" = "plain",
          hdrText = "",
          allowZeroDash = false,
        ) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          // RT143-13: Preserve zero-dash ("-") as 0 on delta / flat fields instead of dropping!
          if (p.isZeroDash) {
            if (!allowZeroDash) return { val: undefined, ref: undefined };
            return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawId, sourceKind: "xlsx" as const } };
          }
          let val = p.value;
          if (mode === "pct") {
            // RT143-03: Respect header "%" / "(%)" / "pct" so 0.5% under "Implied Vol (%)" is not inflated 100x!
            const hdrSaysPct = /%|\bpct\b|\bpercent/i.test(hdrText);
            val = p.isPercent
              ? val
              : isPercentFormat(cell?.numFmt)
                ? val * 100
                : !hdrSaysPct && val > 0 && val <= 1.0
                  ? val * 100
                  : val;
          } else if (mode === "delta") {
            if (p.isPercent || isPercentFormat(cell?.numFmt) || /%|\bpct\b/i.test(hdrText)) {
              val = p.isPercent || /%|\bpct\b/i.test(hdrText) ? val / 100 : val;
            }
          }
          return { val, ref: { sheet: sheet.name, address: addr, label: rawId, sourceKind: "xlsx" as const } };
        };

        const notional = readMoney(cand.notional, notScale);
        const strike = readNum(cand.strike, "plain", strikeHdrTxt, false);
        const tenor = readNum(cand.tenor, "plain", "", false);
        const vol = readNum(cand.vol, "pct", volHdrTxt, false);
        const delta = readNum(cand.delta, "delta", deltaHdrTxt, true);
        const mtm = readMoney(cand.mtm, mtmScale);
        const pairCell = cand.pair !== undefined ? sheet.cells.get(`${colIndexToLetter(cand.pair)}${r}`) : undefined;
        const typeCell = cand.type !== undefined ? sheet.cells.get(`${colIndexToLetter(cand.type)}${r}`) : undefined;
        const pair = typeof pairCell?.cachedValue === "string" ? normalizeLabel(pairCell.cachedValue) : undefined;
        const instrumentType = typeof typeCell?.cachedValue === "string" ? normalizeLabel(typeCell.cachedValue) : undefined;

        if (notional.val !== undefined || mtm.val !== undefined || vol.val !== undefined) {
          const refs: FxdTradeRow["refs"] = {};
          if (notional.ref) refs.notional = notional.ref;
          if (strike.ref) refs.strikeOrRate = strike.ref;
          if (tenor.ref) refs.tenorYrs = tenor.ref;
          if (vol.ref) refs.impliedVolPct = vol.ref;
          if (delta.ref) refs.delta = delta.ref;
          if (mtm.ref) refs.mtmPv = mtm.ref;
          trades.push({
            tradeId: rawId,
            row: r,
            pair,
            instrumentType,
            notional: notional.val,
            strikeOrRate: strike.val,
            tenorYrs: tenor.val,
            impliedVolPct: vol.val,
            delta: delta.val,
            mtmPv: mtm.val,
            refs,
          });
        }
      }
      if (trades.length > tradeStart && (reportedNotional || reportedMtm)) {
        tableFootings.push({
          sheet: sheet.name,
          tradeStart,
          tradeEnd: trades.length,
          notional: reportedNotional,
          mtm: reportedMtm,
        });
      }
      rScan = r + 1;
      continue;
    }
    rScan++;
  }

  // Latest-period column detection
  let preferredPeriodCol: number | undefined;
  let bestPeriodCount = 0;
  for (let r = 1; r <= Math.min(12, maxRow); r++) {
    if (tradeRowSet.has(r)) continue;
    let pCount = 0;
    let maxRank = -1;
    let maxColIdx = -1;
    for (let c = 2; c <= Math.min(maxCol, 15); c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      const raw = cell?.cachedValue !== undefined ? String(cell.cachedValue) : "";
      const rank = parsePeriodSortRank(raw);
      if (rank !== undefined) {
        pCount++;
        if (rank > maxRank) {
          maxRank = rank;
          maxColIdx = c;
        }
      }
    }
    if (pCount >= 2 && pCount > bestPeriodCount && maxColIdx > 0) {
      bestPeriodCount = pCount;
      preferredPeriodCol = maxColIdx;
    }
  }

  // Pass 2: Key-value summary rows
  for (let r = 1; r <= maxRow; r++) {
    if (tradeRowSet.has(r)) continue;
    for (let c = 1; c <= Math.min(maxCol - 1, 10); c++) {
      const labelCell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof labelCell?.cachedValue !== "string") continue;
      const label = normalizeLabel(labelCell.cachedValue);
      const key = matchFieldKey(label);
      if (!key) continue;

      let valCell: XlsxCellModel | undefined;
      let valAddr = "";
      let parsedVal: CellNumericParse | undefined;

      if (preferredPeriodCol !== undefined && preferredPeriodCol > c) {
        const pAddr = `${colIndexToLetter(preferredPeriodCol)}${r}`;
        const pCell = sheet.cells.get(pAddr);
        const pParsed = getParsedCellVal(pCell);
        if (pParsed) {
          valCell = pCell;
          valAddr = pAddr;
          parsedVal = pParsed.isZeroDash ? { ...pParsed, value: 0 } : pParsed;
        } else {
          // RT143-11: Do NOT silently pull stale prior-period values when the latest period column cell is blank!
          continue;
        }
      }

      if (!valCell || !parsedVal) {
        let zeroDashFallback: { cell: XlsxCellModel; addr: string; parsed: CellNumericParse } | undefined;
        for (let dc = 1; dc <= 4 && c + dc <= maxCol; dc++) {
          const candAddr = `${colIndexToLetter(c + dc)}${r}`;
          const cand = sheet.cells.get(candAddr);
          const p = getParsedCellVal(cand);
          if (p && !p.isZeroDash) {
            valCell = cand;
            valAddr = candAddr;
            parsedVal = p;
            break;
          }
          if (p?.isZeroDash) {
            if (!zeroDashFallback && cand) zeroDashFallback = { cell: cand, addr: candAddr, parsed: { ...p, value: 0 } };
            continue;
          }
          if (typeof cand?.cachedValue === "string" && cand.cachedValue.trim().length > 1 && !/^[-—–n\/a]+$/i.test(cand.cachedValue.trim())) {
            if (!/^(?:\$|€|£|%|bps|pips?|yrs?|x|\$m|\$b|\$bn|\$mm|usd|eur|gbp|jpy)$/i.test(cand.cachedValue.trim())) break;
          }
        }
        if ((!valCell || !parsedVal) && zeroDashFallback) {
          valCell = zeroDashFallback.cell;
          valAddr = zeroDashFallback.addr;
          parsedVal = zeroDashFallback.parsed;
        }
      }
      if (!parsedVal || !valCell) continue;

      if (MONETARY_FIELDS.has(key) && (isPercentFormat(valCell.numFmt) || parsedVal.isPercent || parsedVal.isBps)) continue;

      let finalVal = parsedVal.value;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(parsedVal.value, valCell.numFmt, label, key, parsedVal.isPercent);
      } else if (BPS_FIELDS.has(key)) {
        finalVal = normalizeBpsValue(parsedVal.value, valCell.numFmt, label, parsedVal.isPercent, parsedVal.isBps);
      } else if (key === "callDelta" || key === "putDelta") {
        // RT143-14: Honor explicit % format/suffix ("0.9%" -> 0.009) instead of heuristic > 1.5 division!
        if (parsedVal.isPercent || /%|\bpct\b/i.test(label)) {
          finalVal = parsedVal.value / 100;
        }
      } else if (MONETARY_FIELDS.has(key)) {
        const scale = parsedVal.hasExplicitScale ? 1 : detectRowScaleMultiplier(label, bannerScale);
        finalVal = parsedVal.value * scale;
      }

      const score = (isExplicitSheet ? 10 : 4) + (valCell.formula ? 2 : 0) + (c <= 2 ? 2 : 0);
      const existing = fields.get(key);
      if (!existing || score > existing.score) {
        fields.set(key, {
          value: finalVal,
          ref: { sheet: sheet.name, address: valAddr, label, sourceKind: "xlsx" },
          score,
        });
      }
    }
  }
}

// RT143-01: Real extractPdfFinancials multiplies table bannerScale into cell.parsed.valueMicro for EVERY cell!
// Use displayedValueMicro for non-monetary FX ratios/rates/vols/deltas/pips so "$ in millions" never multiplies Spot/Forward/Tenor by 1e6!
function pdfCellUnscaledValue(
  cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number],
): number {
  if (cell.parsed.isZeroDash) return 0;
  if (cell.scaleSource === "banner" || (cell.appliedScale > 1n && cell.parsed.scaleMultiplier === cell.appliedScale)) {
    return Number(cell.parsed.displayedValueMicro) / 1_000_000;
  }
  return Number(cell.parsed.valueMicro) / 1_000_000;
}

function pdfCellMonetaryValue(
  cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number],
  rowLabel: string,
  tblScale: number,
): number {
  const raw = Number(cell.parsed.valueMicro) / 1_000_000;
  // RT143-01: Never double-scale cells whose valueMicro is already scaled by suffix, banner, or row_override!
  if (cell.parsed.scaleMultiplier > 1n || cell.scaleSource !== "none") return raw;
  if (cell.appliedScale > 1n) return raw * Number(cell.appliedScale);
  return raw * detectRowScaleMultiplier(rowLabel, tblScale);
}

function parsePdfFxd(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  trades: FxdTradeRow[],
): void {
  let docScale = 1;
  for (const tbl of pdf.tables) {
    const s = Math.max(Number(tbl.bannerScale) || 1, Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1);
    if (s > docScale) docScale = s;
  }

  for (const tbl of pdf.tables) {
    const pageLabel = `Page ${tbl.page}`;
    const ownTblScale = Math.max(Number(tbl.bannerScale) || 1, Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1);
    const tblScale = ownTblScale > 1 ? ownTblScale : docScale;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const allCols = tbl.rows.flatMap((r) => r.cells.map((c) => c.colIndex));
    const minCol = allCols.length > 0 ? Math.min(...allCols) : 0;
    const firstIsLabel = hdrs.length > 0 && /\b(?:trade|deal|pair|metric|parameter|instrument)\b/i.test(hdrs[0]!);
    const offset = firstIsLabel && minCol === 0 ? -1 : 0;

    let notCol = -1;
    let strCol = -1;
    let volCol = -1;
    let delCol = -1;
    let mtmCol = -1;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      const ci = hi + offset;
      if (ci < 0) continue;
      if (notCol < 0 && /\b(?:notional|face|principal)\b/i.test(h)) notCol = ci;
      else if (strCol < 0 && /\b(?:strike|fwd\s*rate|rate)\b/i.test(h)) strCol = ci;
      else if (volCol < 0 && /\b(?:vol(?:atility)?|iv)\b/i.test(h)) volCol = ci;
      else if (delCol < 0 && /\b(?:delta|Δ)\b/i.test(h)) delCol = ci;
      else if (mtmCol < 0 && /\b(?:mtm|pv|fair\s*value)\b/i.test(h)) mtmCol = ci;
    }

    if ((notCol >= 0 || mtmCol >= 0) && (strCol >= 0 || volCol >= 0 || delCol >= 0 || (notCol >= 0 && mtmCol >= 0))) {
      for (const r of tbl.rows) {
        const tId = normalizeLabel(r.label);
        if (!tId || r.isTotal || r.isSubtotal || TRADE_TOTAL_STOP_RE.test(tId)) continue;
        const byCol = new Map<number, (typeof r.cells)[number]>();
        for (const c of r.cells) byCol.set(c.colIndex, c);
        const readM = (ci: number) => {
          if (ci < 0) return undefined;
          const cell = byCol.get(ci);
          if (!cell) return undefined;
          return cell.parsed.isZeroDash ? 0 : pdfCellMonetaryValue(cell, tId, tblScale);
        };
        const readN = (ci: number, mode: "plain" | "pct" | "delta" = "plain", hdrText = "", allowZeroDash = false) => {
          if (ci < 0) return undefined;
          const cell = byCol.get(ci);
          if (!cell) return undefined;
          if (cell.parsed.isZeroDash) return allowZeroDash ? 0 : undefined;
          const v = pdfCellUnscaledValue(cell);
          if (!Number.isFinite(v)) return undefined;
          if (mode === "pct") {
            const hdrSaysPct = /%|\bpct\b|\bpercent/i.test(hdrText);
            return cell.parsed.isPercent || /%/.test(cell.rawText) || hdrSaysPct ? v : v > 0 && v <= 1 ? v * 100 : v;
          }
          if (mode === "delta") {
            return cell.parsed.isPercent || /%/.test(cell.rawText) || /%|\bpct\b/i.test(hdrText) ? v / 100 : v;
          }
          return v;
        };
        const notional = readM(notCol);
        const strike = readN(strCol, "plain", strCol >= 0 ? hdrs[strCol - offset] ?? "" : "", false);
        const vol = readN(volCol, "pct", volCol >= 0 ? hdrs[volCol - offset] ?? "" : "", false);
        const delta = readN(delCol, "delta", delCol >= 0 ? hdrs[delCol - offset] ?? "" : "", true);
        const mtm = readM(mtmCol);
        if (notional !== undefined || mtm !== undefined || vol !== undefined) {
          const refBase: FxdCellRef = { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: tId, sourceKind: "pdf" };
          trades.push({
            tradeId: tId,
            row: r.rowIndex + 1,
            notional,
            strikeOrRate: strike,
            impliedVolPct: vol,
            delta,
            mtmPv: mtm,
            refs: {
              ...(notional !== undefined ? { notional: refBase } : {}),
              ...(strike !== undefined ? { strikeOrRate: refBase } : {}),
              ...(vol !== undefined ? { impliedVolPct: refBase } : {}),
              ...(delta !== undefined ? { delta: refBase } : {}),
              ...(mtm !== undefined ? { mtmPv: refBase } : {}),
            },
          });
        }
      }
      continue;
    }

    let targetPdfCol: number | undefined;
    let bestRank = -1;
    let pCount = 0;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const rank = parsePeriodSortRank(hdrs[hi]!);
      if (rank !== undefined) {
        pCount++;
        const ci = hi + offset;
        if (ci >= 0 && rank > bestRank) {
          bestRank = rank;
          targetPdfCol = ci;
        }
      }
    }
    if (pCount < 2) targetPdfCol = undefined;

    for (const r of tbl.rows) {
      const lbl = normalizeLabel(r.label);
      const key = matchFieldKey(lbl);
      if (!key || r.cells.length === 0) continue;
      const cell = targetPdfCol !== undefined ? r.cells.find((c) => c.colIndex === targetPdfCol) : (r.cells.find((c) => !c.parsed.isZeroDash) ?? r.cells[0]);
      if (!cell) continue;
      const rawNum = MONETARY_FIELDS.has(key)
        ? (cell.parsed.isZeroDash ? 0 : Number(cell.parsed.valueMicro) / 1_000_000)
        : pdfCellUnscaledValue(cell);
      if (!Number.isFinite(rawNum)) continue;
      const rawIsBps = /\bbps\b|\bbasis\s*points?\b/i.test(cell.rawText);
      if (MONETARY_FIELDS.has(key) && (cell.parsed.isPercent || /%/.test(cell.rawText) || rawIsBps)) continue;

      let finalVal = rawNum;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)));
      } else if (BPS_FIELDS.has(key)) {
        finalVal = normalizeBpsValue(rawNum, undefined, `${lbl} ${cell.rawText}`, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)), rawIsBps);
      } else if (key === "callDelta" || key === "putDelta") {
        if (cell.parsed.isPercent || /%/.test(cell.rawText) || /%|\bpct\b/i.test(lbl)) {
          finalVal = rawNum / 100;
        }
      } else if (MONETARY_FIELDS.has(key)) {
        finalVal = pdfCellMonetaryValue(cell, lbl, tblScale);
      }

      const score = 7;
      const existing = fields.get(key);
      if (!existing || score > existing.score) {
        fields.set(key, {
          value: finalVal,
          ref: { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: lbl, sourceKind: "pdf" },
          score,
        });
      }
    }
  }

  for (const nc of pdf.narrativeClaims) {
    const lbl = normalizeLabel(nc.label || nc.contextSnippet);
    const key = matchFieldKey(lbl);
    if (!key || nc.parsed.isZeroDash) continue;
    const rawNum = Number(nc.parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(rawNum)) continue;
    const rawIsBps = /\bbps\b|\bbasis\s*points?\b/i.test(nc.rawText);
    if (MONETARY_FIELDS.has(key) && (nc.parsed.isPercent || /%/.test(nc.rawText) || rawIsBps)) continue;
    let finalVal = rawNum;
    if (PCT_FIELDS.has(key)) {
      finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)));
    } else if (BPS_FIELDS.has(key)) {
      finalVal = normalizeBpsValue(rawNum, undefined, `${lbl} ${nc.rawText}`, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)), rawIsBps);
    } else if (MONETARY_FIELDS.has(key)) {
      finalVal = nc.parsed.scaleMultiplier > 1n ? rawNum : rawNum * detectRowScaleMultiplier(lbl, 1);
    }
    const score = 5;
    const existing = fields.get(key);
    if (!existing || score > existing.score) {
      fields.set(key, {
        value: finalVal,
        ref: { sheet: `Page ${nc.page}`, address: nc.id, label: lbl, sourceKind: "pdf" },
        score,
      });
    }
  }
}

export function formatFxdMoney(value: number | undefined, currency = "USD"): string {
  if (value === undefined || !Number.isFinite(value)) return "—";
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  const sym = currency === "USD" ? "$" : currency === "EUR" ? "€" : currency === "GBP" ? "£" : `${currency} `;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function scoreToGrade(score: number): "A+" | "A" | "B+" | "B" | "C" | "D" | "F" {
  if (score >= 97) return "A+";
  if (score >= 90) return "A";
  if (score >= 83) return "B+";
  if (score >= 75) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

export function runFxDerivativesVolAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: FxDerivativesAuditOptions = {},
): FxDerivativesAuditReport {
  const safeOpt = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) && v >= lo && v <= hi ? v : def;
  // RT143-06: Align engine safeOpt bounds identically with CLI parseFxdOpt bounds!
  const maxXccyBasisBps = safeOpt(options.maxXccyBasisBps, 75, 1, 2000);
  const minBf25Pct = safeOpt(options.minBf25Pct, 0.0, -10, 20);
  const maxVolPct = safeOpt(options.maxVolPct, 200, 10, 500);
  const maxSinglePairPct = safeOpt(options.maxSinglePairPct, 60, 10, 100);

  let sourceKind: "xlsx" | "pdf" | "none" = input.xlsxModel ? "xlsx" : input.pdfModel ? "pdf" : "none";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "No source";
  let currency = detectCurrency(input.xlsxModel, input.pdfModel, options.currency);
  let fxPair = detectFxPair(input.xlsxModel, input.pdfModel);
  const warnings: string[] = [];
  const checks: FxdAuditCheck[] = [];
  const fields = new Map<FieldKey, ExtractedField>();
  const trades: FxdTradeRow[] = [];
  const tableFootings: TradeBookTableFooting[] = [];

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets
      .filter((s) => !/^_crossfoot_/i.test(s.name))
      .sort((a, b) => (EXPLICIT_FXD_SHEET_RE.test(b.name) ? 1 : 0) - (EXPLICIT_FXD_SHEET_RE.test(a.name) ? 1 : 0));
    const explicitSheets = sheets.filter((s) => EXPLICIT_FXD_SHEET_RE.test(s.name));
    const sheetsToScanErrors = explicitSheets.length > 0 ? explicitSheets : sheets;

    for (const s of sheets) {
      parseSheetFieldsAndTrades(s, fields, trades, tableFootings, EXPLICIT_FXD_SHEET_RE.test(s.name), warnings);
    }

    let errIdx = 0;
    for (const s of sheetsToScanErrors) {
      for (const [addr, cell] of s.cells.entries()) {
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `FXD-ERR-${errIdx}`,
              kind: "FXD_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. FX option pricing, CIP basis & swap MTM cannot rely on broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
    if (errIdx > 20) warnings.push(`Formula Integrity Gate truncated after 20 errors (${errIdx} total broken cells detected).`);
  }

  const countCoreAnchors = (map: Map<FieldKey, ExtractedField> = fields): number => {
    let n = 0;
    for (const k of CORE_UNAMBIGUOUS_FXD_ANCHORS) if (map.has(k)) n++;
    return n;
  };
  let coreAnchorCount = countCoreAnchors();

  // RT143-04: Parse PDF into temporary buffers first; NEVER wipe XLSX FXD-ERR-* checks if PDF also lacks FX anchors!
  if (input.pdfModel && (!input.xlsxModel || (coreAnchorCount < 2 && trades.length === 0))) {
    const pdfFields = new Map<FieldKey, ExtractedField>();
    const pdfTrades: FxdTradeRow[] = [];
    parsePdfFxd(input.pdfModel, pdfFields, pdfTrades);
    const pdfCoreCount = countCoreAnchors(pdfFields);
    if (pdfCoreCount >= 2 || pdfTrades.length > 0 || !input.xlsxModel) {
      fields.clear();
      for (const [k, v] of pdfFields.entries()) fields.set(k, v);
      trades.length = 0;
      trades.push(...pdfTrades);
      tableFootings.length = 0;
      if (pdfCoreCount >= 2 || pdfTrades.length > 0) checks.length = 0;
      coreAnchorCount = pdfCoreCount;
      if (coreAnchorCount >= 2 || trades.length > 0) {
        sourceKind = "pdf";
        sourceName = input.pdfModel.fileName;
        currency = detectCurrency(undefined, input.pdfModel, options.currency);
        fxPair = detectFxPair(undefined, input.pdfModel);
      }
    }
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): FxdCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): FxdCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is FxdCellRef => r !== undefined);

  if (coreAnchorCount < 2 && !(trades.length > 0 && coreAnchorCount >= 1) && trades.length < 2) {
    warnings.push(
      "Insufficient FX Derivatives / Volatility Smile / XCCY anchors detected (need >= 2 among Spot/Forward Rate, CIP Basis, Garman-Kohlhagen Option Price/Greeks, 25Δ RR/BF Vol Smile, XCCY Swap Notional/PV, or a multi-trade FX derivatives schedule).",
    );
    const hasErrors = checks.some((c) => c.status === "FAIL");
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: hasErrors ? "FAIL" : "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: checks.filter((c) => c.status === "FAIL").length,
      metrics: {
        currency,
        fxPair,
        tradeCount: 0,
        fxdScore: 0,
        fxdGrade: "F",
      },
      checks,
      trades: [],
      warnings,
    };
  }

  const scaleBase = Math.max(
    Math.abs(getVal("domesticNotional") ?? 0),
    Math.abs(getVal("foreignNotional") ?? 0),
    Math.abs(getVal("receiveLegPv") ?? 0),
    Math.abs(getVal("payLegPv") ?? 0),
    1,
  );
  const moneyTol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : Math.max(1000, scaleBase * 0.001);

  const addCheck = (chk: Omit<FxdAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  const spotRate = getVal("spotRate");
  const forwardRate = getVal("forwardRate");
  const forwardPointsPips = getVal("forwardPointsPips");
  const tenorYrs = getVal("tenorYrs");
  const domesticRatePct = getVal("domesticRatePct");
  const foreignRatePct = getVal("foreignRatePct");
  const xccyBasisBps = getVal("xccyBasisBps");
  const strikeRate = getVal("strikeRate");
  const impliedVolPct = getVal("impliedVolPct") ?? getVal("atmVolPct");
  const callPrice = getVal("callPrice");
  const putPrice = getVal("putPrice");
  const callDelta = getVal("callDelta");
  const putDelta = getVal("putDelta");
  const optionGamma = getVal("optionGamma");
  const optionVega = getVal("optionVega");
  const atmVolPct = getVal("atmVolPct");
  const vol25CallPct = getVal("vol25CallPct");
  const vol25PutPct = getVal("vol25PutPct");
  const rr25Pct = getVal("rr25Pct");
  const bf25Pct = getVal("bf25Pct");
  const domesticNotional = getVal("domesticNotional");
  const foreignNotional = getVal("foreignNotional");
  const receiveLegPv = getVal("receiveLegPv");
  const payLegPv = getVal("payLegPv");
  const xccySwapMtm = getVal("xccySwapMtm");

  const primarySheet =
    getRef("spotRate")?.sheet ??
    getRef("callPrice")?.sheet ??
    getRef("atmVolPct")?.sheet ??
    getRef("xccySwapMtm")?.sheet ??
    trades[0]?.refs?.notional?.sheet ??
    "FX_Deriv";

  // RT143-08: Key 2-decimal pip multiplier strictly on 2-decimal quote currencies (JPY, HUF, KRW, ISK, CLP, IDR, VND) when fxPair is known, NOT spotRate >= 20 (which broke USD/MXN, USD/CZK, USD/THB, USD/TWD)!
  const quoteCcy = fxPair ? fxPair.split("/")[1]?.toUpperCase() : undefined;
  const isTwoDecPipPair = quoteCcy
    ? /^(?:JPY|HUF|KRW|ISK|CLP|IDR|VND)$/.test(quoteCcy)
    : (spotRate !== undefined && spotRate >= 50);
  const pipMult = isTwoDecPipPair ? 100 : 10000;

  // ── 1. FX FORWARD, COVERED INTEREST PARITY (CIP) & XCCY BASIS ──
  if (spotRate !== undefined && spotRate <= 0) {
    addCheck({
      id: "FXD-SPOT-NONPOS",
      kind: "FXD_FORWARD_CIP",
      sheetName: getRef("spotRate")?.sheet ?? primarySheet,
      category: "FX Forward & CIP Parity",
      title: "FX Spot Rate Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: spotRate,
      variance: spotRate,
      unit: "RATE",
      currency,
      status: "FAIL",
      detail: `FX Spot Rate (${spotRate}) is <= 0.`,
      refs: collectRefs("spotRate"),
    });
  }
  // RT143-12: Explicitly FAIL non-positive Forward Rate & Option Strike Rate instead of silently skipping!
  if (forwardRate !== undefined && forwardRate <= 0) {
    addCheck({
      id: "FXD-FWD-NONPOS",
      kind: "FXD_FORWARD_CIP",
      sheetName: getRef("forwardRate")?.sheet ?? primarySheet,
      category: "FX Forward & CIP Parity",
      title: "FX Forward Rate Must Be Strictly Positive",
      expectedValue: spotRate && spotRate > 0 ? spotRate : 1,
      actualValue: forwardRate,
      variance: forwardRate,
      unit: "RATE",
      currency,
      status: "FAIL",
      detail: `FX Forward Rate (${forwardRate}) is <= 0.`,
      refs: collectRefs("forwardRate"),
    });
  }
  if (strikeRate !== undefined && strikeRate <= 0) {
    addCheck({
      id: "FXD-STRIKE-NONPOS",
      kind: "FXD_GK_VALUATION",
      sheetName: getRef("strikeRate")?.sheet ?? primarySheet,
      category: "Garman-Kohlhagen Valuation",
      title: "FX Option Strike Rate Must Be Strictly Positive",
      expectedValue: spotRate && spotRate > 0 ? spotRate : 1,
      actualValue: strikeRate,
      variance: strikeRate,
      unit: "RATE",
      currency,
      status: "FAIL",
      detail: `Option Strike Rate (${strikeRate}) is <= 0.`,
      refs: collectRefs("strikeRate"),
    });
  }
  if (tenorYrs !== undefined && tenorYrs <= 0) {
    addCheck({
      id: "FXD-TENOR-NONPOS",
      kind: "FXD_FORWARD_CIP",
      sheetName: getRef("tenorYrs")?.sheet ?? primarySheet,
      category: "FX Forward & CIP Parity",
      title: "Derivative Tenor Must Be Strictly Positive",
      expectedValue: 0.25,
      actualValue: tenorYrs,
      variance: tenorYrs,
      unit: "RATE",
      currency,
      status: "FAIL",
      detail: `Tenor (${tenorYrs} yrs) is <= 0.`,
      refs: collectRefs("tenorYrs"),
    });
  }

  let cipImpliedForward: number | undefined;
  if (
    spotRate !== undefined &&
    spotRate > 0 &&
    tenorYrs !== undefined &&
    tenorYrs > 0 &&
    domesticRatePct !== undefined &&
    foreignRatePct !== undefined
  ) {
    const rd = domesticRatePct / 100;
    const rf = foreignRatePct / 100;
    const basis = (xccyBasisBps ?? 0) / 10000;
    const fwdCont = spotRate * Math.exp((rd - rf - basis) * tenorYrs);
    const fwdDisc = spotRate * ((1 + rd * tenorYrs) / (1 + (rf + basis) * tenorYrs));
    cipImpliedForward = fwdCont;

    if (forwardRate !== undefined && forwardRate > 0) {
      // Accept either continuous or discrete money-market CIP convention cleanly!
      const diffCont = Math.abs(forwardRate - fwdCont);
      const diffDisc = Math.abs(forwardRate - fwdDisc);
      const bestExp = diffDisc < diffCont ? fwdDisc : fwdCont;
      cipImpliedForward = bestExp;
      const variance = forwardRate - bestExp;
      const rateTol = Math.max(spotRate * 0.0005, 5 / pipMult); // 5 bps / 5 pips
      const pass = Math.abs(variance) <= rateTol;
      addCheck({
        id: "FXD-CIP-FORWARD",
        kind: "FXD_FORWARD_CIP",
        sheetName: getRef("forwardRate")?.sheet ?? primarySheet,
        category: "FX Forward & CIP Parity",
        title: "Covered Interest Parity (CIP) Implied Forward Rate Proof",
        expectedValue: bestExp,
        actualValue: forwardRate,
        variance,
        unit: "RATE",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `CIP Implied Forward = ${bestExp.toFixed(5)} (Spot ${spotRate.toFixed(4)}, r_d ${domesticRatePct.toFixed(2)}%, r_f ${foreignRatePct.toFixed(2)}%${xccyBasisBps ? `, Basis ${xccyBasisBps.toFixed(1)} bps` : ""}, T=${tenorYrs}y) vs Reported ${forwardRate.toFixed(5)}.`,
        refs: collectRefs("spotRate", "domesticRatePct", "foreignRatePct", "tenorYrs", "xccyBasisBps", "forwardRate"),
      });
    }
  }

  if (spotRate !== undefined && spotRate > 0 && forwardRate !== undefined && forwardRate > 0 && forwardPointsPips !== undefined) {
    const expPips = (forwardRate - spotRate) * pipMult;
    const variance = forwardPointsPips - expPips;
    const pass = Math.abs(variance) <= 1.5; // 1.5 pip rounding tolerance
    addCheck({
      id: "FXD-FWD-POINTS",
      kind: "FXD_FORWARD_CIP",
      sheetName: getRef("forwardPointsPips")?.sheet ?? primarySheet,
      category: "FX Forward & CIP Parity",
      title: `FX Forward Points Proof ((Forward − Spot) × ${pipMult})`,
      expectedValue: expPips,
      actualValue: forwardPointsPips,
      variance,
      unit: "PIPS",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed Forward Points = ${expPips.toFixed(2)} pips vs Reported ${forwardPointsPips.toFixed(2)} pips.`,
      refs: collectRefs("spotRate", "forwardRate", "forwardPointsPips"),
    });
  }

  if (xccyBasisBps !== undefined) {
    const absB = Math.abs(xccyBasisBps);
    const isFail = absB > Math.max(200, maxXccyBasisBps * 2.5);
    const isWarn = !isFail && absB > maxXccyBasisBps;
    addCheck({
      id: "FXD-XCCY-BASIS-GATE",
      kind: "FXD_FORWARD_CIP",
      sheetName: getRef("xccyBasisBps")?.sheet ?? primarySheet,
      category: "FX Forward & CIP Parity",
      title: `Cross-Currency (CIP) Basis Dislocation Gate (|Basis| <= ${maxXccyBasisBps.toFixed(0)} bps)`,
      expectedValue: maxXccyBasisBps,
      actualValue: absB,
      variance: absB - maxXccyBasisBps,
      unit: "BPS",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `CRITICAL DISLOCATION: |XCCY Basis| (${absB.toFixed(1)} bps) indicates severe USD/FX funding stress (> ${Math.max(200, maxXccyBasisBps * 2.5).toFixed(0)} bps).`
        : isWarn
          ? `WATCH: |XCCY Basis| (${absB.toFixed(1)} bps) exceeds ${maxXccyBasisBps.toFixed(0)} bps normal band.`
          : `PASS: |XCCY Basis| (${absB.toFixed(1)} bps) is within ${maxXccyBasisBps.toFixed(0)} bps normal band.`,
      refs: collectRefs("xccyBasisBps"),
    });
  }

  // ── 2. GARMAN-KOHLHAGEN FX OPTION VALUATION, PUT-CALL PARITY & GREEKS ──
  if (impliedVolPct !== undefined && (impliedVolPct <= 0 || impliedVolPct > maxVolPct)) {
    addCheck({
      id: "FXD-VOL-BOUNDS",
      kind: "FXD_GK_VALUATION",
      sheetName: getRef("impliedVolPct")?.sheet ?? getRef("atmVolPct")?.sheet ?? primarySheet,
      category: "Garman-Kohlhagen Valuation",
      title: `FX Implied Volatility Domain Gate (0% < σ <= ${maxVolPct.toFixed(0)}%)`,
      expectedValue: 10,
      actualValue: impliedVolPct,
      variance: impliedVolPct,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Implied Volatility (${impliedVolPct.toFixed(2)}%) violates (0%, ${maxVolPct.toFixed(0)}%] valid domain.`,
      refs: collectRefs("impliedVolPct", "atmVolPct"),
    });
  }

  if (
    spotRate !== undefined &&
    spotRate > 0 &&
    strikeRate !== undefined &&
    strikeRate > 0 &&
    tenorYrs !== undefined &&
    tenorYrs > 0 &&
    domesticRatePct !== undefined &&
    foreignRatePct !== undefined &&
    impliedVolPct !== undefined &&
    impliedVolPct > 0 &&
    impliedVolPct <= maxVolPct
  ) {
    const rd = domesticRatePct / 100;
    const rf = foreignRatePct / 100;
    const sig = impliedVolPct / 100;
    const sqrtT = Math.sqrt(tenorYrs);
    const sigT = sig * sqrtT;
    const d1 = (Math.log(spotRate / strikeRate) + (rd - rf + 0.5 * sig * sig) * tenorYrs) / sigT;
    const d2 = d1 - sigT;
    const dfD = Math.exp(-rd * tenorYrs);
    const dfF = Math.exp(-rf * tenorYrs);
    const gkCall = spotRate * dfF * stdNormCdf(d1) - strikeRate * dfD * stdNormCdf(d2);
    const gkPut = strikeRate * dfD * stdNormCdf(-d2) - spotRate * dfF * stdNormCdf(-d1);
    const gkCallDelta = dfF * stdNormCdf(d1);
    const gkPutDelta = -dfF * stdNormCdf(-d1);
    const gkGamma = (dfF * stdNormPdf(d1)) / (spotRate * sigT);
    const gkVega1Pct = (spotRate * dfF * stdNormPdf(d1) * sqrtT) / 100;
    const priceTol = Math.max(spotRate * 0.0005, 0.0002);

    if (callPrice !== undefined) {
      const variance = callPrice - gkCall;
      const pass = Math.abs(variance) <= priceTol;
      addCheck({
        id: "FXD-GK-CALL",
        kind: "FXD_GK_VALUATION",
        sheetName: getRef("callPrice")?.sheet ?? primarySheet,
        category: "Garman-Kohlhagen Valuation",
        title: "Garman-Kohlhagen FX Call Valuation Proof",
        expectedValue: gkCall,
        actualValue: callPrice,
        variance,
        unit: "RATE",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Exact GK Call = ${gkCall.toFixed(5)} vs Reported ${callPrice.toFixed(5)} (diff ${variance >= 0 ? "+" : ""}${variance.toFixed(5)}).`,
        refs: collectRefs("spotRate", "strikeRate", "tenorYrs", "domesticRatePct", "foreignRatePct", "impliedVolPct", "callPrice"),
      });
    }

    if (putPrice !== undefined) {
      const variance = putPrice - gkPut;
      const pass = Math.abs(variance) <= priceTol;
      addCheck({
        id: "FXD-GK-PUT",
        kind: "FXD_GK_VALUATION",
        sheetName: getRef("putPrice")?.sheet ?? primarySheet,
        category: "Garman-Kohlhagen Valuation",
        title: "Garman-Kohlhagen FX Put Valuation Proof",
        expectedValue: gkPut,
        actualValue: putPrice,
        variance,
        unit: "RATE",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Exact GK Put = ${gkPut.toFixed(5)} vs Reported ${putPrice.toFixed(5)} (diff ${variance >= 0 ? "+" : ""}${variance.toFixed(5)}).`,
        refs: collectRefs("spotRate", "strikeRate", "tenorYrs", "domesticRatePct", "foreignRatePct", "impliedVolPct", "putPrice"),
      });
    }

    if (callPrice !== undefined && putPrice !== undefined) {
      const parityRhs = spotRate * dfF - strikeRate * dfD;
      const actualLhs = callPrice - putPrice;
      const variance = actualLhs - parityRhs;
      const pass = Math.abs(variance) <= priceTol;
      addCheck({
        id: "FXD-PUT-CALL-PARITY",
        kind: "FXD_GK_VALUATION",
        sheetName: getRef("callPrice")?.sheet ?? primarySheet,
        category: "Garman-Kohlhagen Valuation",
        title: "FX Put-Call Parity No-Arbitrage Proof (C − P = S·e^(−r_f·T) − K·e^(−r_d·T))",
        expectedValue: parityRhs,
        actualValue: actualLhs,
        variance,
        unit: "RATE",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `No-Arbitrage Parity RHS = ${parityRhs.toFixed(5)} vs Reported (C − P) = ${actualLhs.toFixed(5)}${pass ? "" : " — PUT-CALL PARITY ARBITRAGE VIOLATION!"}.`,
        refs: collectRefs("callPrice", "putPrice", "spotRate", "strikeRate"),
      });
    }

    if (callDelta !== undefined) {
      // RT143-14: Percent normalization already applied strictly from explicit format/% at extraction time!
      const variance = callDelta - gkCallDelta;
      const pass = Math.abs(variance) <= 0.005;
      addCheck({
        id: "FXD-GK-CALL-DELTA",
        kind: "FXD_GK_VALUATION",
        sheetName: getRef("callDelta")?.sheet ?? primarySheet,
        category: "Garman-Kohlhagen Greeks",
        title: "FX Call Spot Delta Proof (e^(−r_f·T)·Φ(d1))",
        expectedValue: gkCallDelta,
        actualValue: callDelta,
        variance,
        unit: "GREEK",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `GK Call Spot Delta = ${gkCallDelta.toFixed(4)} vs Reported ${callDelta.toFixed(4)}.`,
        refs: collectRefs("callDelta", "spotRate", "strikeRate", "impliedVolPct"),
      });
    }

    if (putDelta !== undefined) {
      const variance = putDelta - gkPutDelta;
      const pass = Math.abs(variance) <= 0.005;
      addCheck({
        id: "FXD-GK-PUT-DELTA",
        kind: "FXD_GK_VALUATION",
        sheetName: getRef("putDelta")?.sheet ?? primarySheet,
        category: "Garman-Kohlhagen Greeks",
        title: "FX Put Spot Delta Proof (−e^(−r_f·T)·Φ(−d1))",
        expectedValue: gkPutDelta,
        actualValue: putDelta,
        variance,
        unit: "GREEK",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `GK Put Spot Delta = ${gkPutDelta.toFixed(4)} vs Reported ${putDelta.toFixed(4)}.`,
        refs: collectRefs("putDelta", "spotRate", "strikeRate", "impliedVolPct"),
      });
    }

    if (optionGamma !== undefined) {
      const variance = optionGamma - gkGamma;
      const tol = Math.max(0.02, Math.abs(gkGamma) * 0.01);
      const pass = Math.abs(variance) <= tol;
      addCheck({
        id: "FXD-GK-GAMMA",
        kind: "FXD_GK_VALUATION",
        sheetName: getRef("optionGamma")?.sheet ?? primarySheet,
        category: "Garman-Kohlhagen Greeks",
        title: "Garman-Kohlhagen FX Gamma Proof",
        expectedValue: gkGamma,
        actualValue: optionGamma,
        variance,
        unit: "GREEK",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `GK Gamma = ${gkGamma.toFixed(4)} vs Reported ${optionGamma.toFixed(4)}.`,
        refs: collectRefs("optionGamma", "spotRate", "impliedVolPct"),
      });
    }

    if (optionVega !== undefined) {
      // Accept either 1%-vol Vega (gkVega1Pct) or 100%-vol raw Vega (gkVega1Pct * 100) cleanly!
      const rawVega = gkVega1Pct * 100;
      const diff1Pct = Math.abs(optionVega - gkVega1Pct);
      const diffRaw = Math.abs(optionVega - rawVega);
      const bestExp = diffRaw < diff1Pct ? rawVega : gkVega1Pct;
      const variance = optionVega - bestExp;
      const tol = Math.max(0.0005, Math.abs(bestExp) * 0.01);
      const pass = Math.abs(variance) <= tol;
      addCheck({
        id: "FXD-GK-VEGA",
        kind: "FXD_GK_VALUATION",
        sheetName: getRef("optionVega")?.sheet ?? primarySheet,
        category: "Garman-Kohlhagen Greeks",
        title: "Garman-Kohlhagen FX Vega Proof",
        expectedValue: bestExp,
        actualValue: optionVega,
        variance,
        unit: "GREEK",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `GK Vega = ${bestExp.toFixed(5)} vs Reported ${optionVega.toFixed(5)}.`,
        refs: collectRefs("optionVega", "spotRate", "tenorYrs"),
      });
    }
  }

  // ── 3. FX VOLATILITY SMILE (25Δ RISK REVERSAL & BUTTERFLY CONVEXITY) ──
  const computedRr25Pct = vol25CallPct !== undefined && vol25PutPct !== undefined ? vol25CallPct - vol25PutPct : undefined;
  if (computedRr25Pct !== undefined && rr25Pct !== undefined) {
    const variance = rr25Pct - computedRr25Pct;
    const pass = Math.abs(variance) <= 0.05;
    addCheck({
      id: "FXD-SMILE-RR25",
      kind: "FXD_VOL_SMILE",
      sheetName: getRef("rr25Pct")?.sheet ?? primarySheet,
      category: "FX Volatility Smile",
      title: "25Δ Risk Reversal Proof (σ_25C − σ_25P)",
      expectedValue: computedRr25Pct,
      actualValue: rr25Pct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `25Δ Call Vol (${vol25CallPct!.toFixed(2)}%) − 25Δ Put Vol (${vol25PutPct!.toFixed(2)}%) = ${computedRr25Pct.toFixed(2)}% vs Reported RR25 ${rr25Pct.toFixed(2)}%.`,
      refs: collectRefs("vol25CallPct", "vol25PutPct", "rr25Pct"),
    });
  }

  const computedBf25Pct =
    vol25CallPct !== undefined && vol25PutPct !== undefined && atmVolPct !== undefined
      ? 0.5 * (vol25CallPct + vol25PutPct) - atmVolPct
      : undefined;
  if (computedBf25Pct !== undefined && bf25Pct !== undefined) {
    const variance = bf25Pct - computedBf25Pct;
    const pass = Math.abs(variance) <= 0.05;
    addCheck({
      id: "FXD-SMILE-BF25",
      kind: "FXD_VOL_SMILE",
      sheetName: getRef("bf25Pct")?.sheet ?? primarySheet,
      category: "FX Volatility Smile",
      title: "25Δ Butterfly Proof (0.5·(σ_25C + σ_25P) − σ_ATM)",
      expectedValue: computedBf25Pct,
      actualValue: bf25Pct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `0.5 × (${vol25CallPct!.toFixed(2)}% + ${vol25PutPct!.toFixed(2)}%) − ATM (${atmVolPct!.toFixed(2)}%) = ${computedBf25Pct.toFixed(2)}% vs Reported BF25 ${bf25Pct.toFixed(2)}%.`,
      refs: collectRefs("vol25CallPct", "vol25PutPct", "atmVolPct", "bf25Pct"),
    });
  }

  const effectiveBf25Pct = computedBf25Pct ?? bf25Pct;
  if (effectiveBf25Pct !== undefined) {
    const failFloor = Math.min(-0.5, minBf25Pct - 0.5);
    const isFail = effectiveBf25Pct < failFloor;
    const isWarn = !isFail && effectiveBf25Pct < minBf25Pct;
    addCheck({
      id: "FXD-SMILE-CONVEXITY",
      kind: "FXD_VOL_SMILE",
      sheetName: getRef("bf25Pct")?.sheet ?? getRef("atmVolPct")?.sheet ?? primarySheet,
      category: "FX Volatility Smile",
      title: `FX Smile Convexity / Butterfly Arbitrage Gate (BF25 >= ${minBf25Pct.toFixed(2)}%)`,
      expectedValue: minBf25Pct,
      actualValue: effectiveBf25Pct,
      variance: effectiveBf25Pct - minBf25Pct,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `CRITICAL SMILE ARBITRAGE: 25Δ Butterfly (${effectiveBf25Pct.toFixed(2)}%) is severely negative (< ${failFloor.toFixed(2)}%) — concave wing density violates no-arbitrage!`
        : isWarn
          ? `WATCH: 25Δ Butterfly (${effectiveBf25Pct.toFixed(2)}%) is slightly negative (< ${minBf25Pct.toFixed(2)}%).`
          : `PASS: 25Δ Butterfly (${effectiveBf25Pct >= 0 ? "+" : ""}${effectiveBf25Pct.toFixed(2)}%) confirms convex smile kurtosis.`,
      refs: collectRefs("bf25Pct", "atmVolPct", "vol25CallPct", "vol25PutPct"),
    });
  }

  // ── 4. CROSS-CURRENCY SWAP (XCCY) NOTIONAL & PV MTM BRIDGE ──
  if (domesticNotional !== undefined && foreignNotional !== undefined && spotRate !== undefined && spotRate > 0) {
    // RT143-18: Use fxPair quote direction & foreign leg ISO currency when known!
    const pairParts = fxPair ? fxPair.split("/").map((p) => p.toUpperCase()) : [];
    const baseCcy = pairParts[0];
    const qCcy = pairParts[1];
    let foreignCcy = currency;
    let bestExp: number;
    if (baseCcy && qCcy && currency === qCcy) {
      // e.g. EUR/USD with domestic = USD -> Foreign (EUR) = Domestic / Spot!
      foreignCcy = baseCcy;
      bestExp = domesticNotional / spotRate;
    } else if (baseCcy && qCcy && currency === baseCcy) {
      // e.g. USD/JPY with domestic = USD -> Foreign (JPY) = Domestic * Spot!
      foreignCcy = qCcy;
      bestExp = domesticNotional * spotRate;
    } else {
      const expDiv = domesticNotional / spotRate;
      const expMul = domesticNotional * spotRate;
      bestExp = Math.abs(foreignNotional - expMul) < Math.abs(foreignNotional - expDiv) ? expMul : expDiv;
    }
    const variance = foreignNotional - bestExp;
    const pass = Math.abs(variance) <= Math.max(moneyTol, Math.abs(bestExp) * 0.002);
    addCheck({
      id: "FXD-XCCY-NOTIONAL",
      kind: "FXD_XCCY_SWAP",
      sheetName: getRef("foreignNotional")?.sheet ?? primarySheet,
      category: "Cross-Currency Swap (XCCY)",
      title: "XCCY Initial Principal Exchange Proof (Domestic / Foreign Notional at Spot)",
      expectedValue: bestExp,
      actualValue: foreignNotional,
      variance,
      unit: "MONEY",
      currency: foreignCcy,
      status: pass ? "PASS" : "FAIL",
      detail: `Expected Foreign Notional = ${formatFxdMoney(bestExp, foreignCcy)} (from Domestic ${formatFxdMoney(domesticNotional, currency)} @ Spot ${spotRate.toFixed(4)}) vs Reported ${formatFxdMoney(foreignNotional, foreignCcy)}.`,
      refs: collectRefs("domesticNotional", "spotRate", "foreignNotional"),
    });
  }

  if (receiveLegPv !== undefined && payLegPv !== undefined && xccySwapMtm !== undefined) {
    const expMtm = receiveLegPv - Math.abs(payLegPv);
    const variance = xccySwapMtm - expMtm;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "FXD-XCCY-MTM-BRIDGE",
      kind: "FXD_XCCY_SWAP",
      sheetName: getRef("xccySwapMtm")?.sheet ?? primarySheet,
      category: "Cross-Currency Swap (XCCY)",
      title: "XCCY Swap MTM PV Bridge (Receive Leg PV − Pay Leg PV)",
      expectedValue: expMtm,
      actualValue: xccySwapMtm,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Receive Leg PV (${formatFxdMoney(receiveLegPv, currency)}) − Pay Leg PV (${formatFxdMoney(Math.abs(payLegPv), currency)}) = ${formatFxdMoney(expMtm, currency)} vs Reported MTM ${formatFxdMoney(xccySwapMtm, currency)}.`,
      refs: collectRefs("receiveLegPv", "payLegPv", "xccySwapMtm"),
    });
  }

  // ── 5. MULTI-TRADE FX DERIVATIVES BOOK SCHEDULE ──
  let bookTotalNotional: number | undefined;
  let bookTotalMtm: number | undefined;
  let maxSinglePairSharePct: number | undefined;

  if (trades.length > 0) {
    const seenIds = new Set<string>();
    const dupes: string[] = [];
    let sumNot = 0;
    let hasNot = false;
    let sumMtm = 0;
    let hasMtm = false;
    const pairNotional = new Map<string, { display: string; notional: number }>();

    for (let i = 0; i < trades.length; i++) {
      const tr = trades[i]!;
      const norm = tr.tradeId.toLowerCase().trim();
      if (seenIds.has(norm)) dupes.push(tr.tradeId);
      seenIds.add(norm);
      const tSheet = tr.refs?.notional?.sheet ?? tr.refs?.mtmPv?.sheet ?? primarySheet;

      if (tr.notional !== undefined && tr.notional < 0) {
        addCheck({
          id: `FXD-TRADE-NEG-NOT-${i + 1}`,
          kind: "FXD_TRADE_BOOK",
          sheetName: tSheet,
          category: "FX Derivatives Trade Book",
          title: `Trade "${tr.tradeId}" Has Negative Notional`,
          expectedValue: 0,
          actualValue: tr.notional,
          variance: tr.notional,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Trade "${tr.tradeId}" Notional (${formatFxdMoney(tr.notional, currency)}) cannot be negative.`,
          refs: tr.refs?.notional ? [tr.refs.notional] : [],
        });
      }
      if (tr.impliedVolPct !== undefined && (tr.impliedVolPct <= 0 || tr.impliedVolPct > maxVolPct)) {
        addCheck({
          id: `FXD-TRADE-VOL-${i + 1}`,
          kind: "FXD_TRADE_BOOK",
          sheetName: tSheet,
          category: "FX Derivatives Trade Book",
          title: `Trade "${tr.tradeId}" Implied Vol Out of Bounds (0%..${maxVolPct.toFixed(0)}%]`,
          expectedValue: 10,
          actualValue: tr.impliedVolPct,
          variance: tr.impliedVolPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Trade "${tr.tradeId}" Implied Vol = ${tr.impliedVolPct.toFixed(2)}%.`,
          refs: tr.refs?.impliedVolPct ? [tr.refs.impliedVolPct] : [],
        });
      }
      if (tr.delta !== undefined && Math.abs(tr.delta) > 1.05) {
        addCheck({
          id: `FXD-TRADE-DELTA-${i + 1}`,
          kind: "FXD_TRADE_BOOK",
          sheetName: tSheet,
          category: "FX Derivatives Trade Book",
          title: `Trade "${tr.tradeId}" Option Delta Out of Bounds [-1..+1]`,
          expectedValue: 0.5,
          actualValue: tr.delta,
          variance: tr.delta,
          unit: "GREEK",
          currency,
          status: "FAIL",
          detail: `Trade "${tr.tradeId}" Delta (${tr.delta}) exceeds theoretical [-1, +1] range.`,
          refs: tr.refs?.delta ? [tr.refs.delta] : [],
        });
      }

      if (tr.notional !== undefined) {
        sumNot += tr.notional;
        hasNot = true;
        const pDisp = (tr.pair ?? tr.tradeId).trim();
        const pKey = pDisp.toLowerCase().replace(/\s+/g, "");
        const prev = pairNotional.get(pKey);
        pairNotional.set(pKey, { display: prev?.display ?? pDisp, notional: (prev?.notional ?? 0) + Math.abs(tr.notional) });
      }
      if (tr.mtmPv !== undefined) {
        sumMtm += tr.mtmPv;
        hasMtm = true;
      }
    }

    if (dupes.length > 0) {
      addCheck({
        id: "FXD-TRADE-DUPES",
        kind: "FXD_TRADE_BOOK",
        sheetName: trades[0]?.refs?.notional?.sheet ?? primarySheet,
        category: "FX Derivatives Trade Book",
        title: "Duplicate FX Derivative Trade IDs Detected",
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Duplicate trade IDs (${dupes.join(", ")}) risk notional & MTM double-counting.`,
        refs: [],
      });
    }

    if (hasNot) bookTotalNotional = sumNot;
    if (hasMtm) bookTotalMtm = sumMtm;

    const totalAbsNot = [...pairNotional.values()].reduce((a, b) => a + b.notional, 0);
    const hasExplicitPairs = trades.some((t) => Boolean(t.pair));
    // RT143-16: Only evaluate currency-pair concentration when trades actually have an explicit pair column!
    if (totalAbsNot > 0 && hasExplicitPairs && (pairNotional.size >= 2 || trades.length >= 2)) {
      let topPair = "";
      let topShare = 0;
      for (const entry of pairNotional.values()) {
        const sh = (entry.notional / totalAbsNot) * 100;
        if (sh > topShare) {
          topShare = sh;
          topPair = entry.display;
        }
      }
      maxSinglePairSharePct = topShare;
      const isFail = topShare > 85;
      const isWarn = !isFail && topShare > maxSinglePairPct;
      addCheck({
        id: "FXD-PAIR-CONC",
        kind: "FXD_TRADE_BOOK",
        sheetName: trades[0]?.refs?.notional?.sheet ?? primarySheet,
        category: "FX Derivatives Trade Book",
        title: `Single Currency-Pair Concentration Gate (<= ${maxSinglePairPct.toFixed(0)}%, FAIL > 85%)`,
        expectedValue: maxSinglePairPct,
        actualValue: topShare,
        variance: topShare - maxSinglePairPct,
        unit: "PCT",
        currency,
        status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
        detail: isFail
          ? `BREACH: Currency pair "${topPair}" accounts for ${topShare.toFixed(1)}% of FX book notional (> 85% cap).`
          : isWarn
            ? `WATCH: Currency pair "${topPair}" accounts for ${topShare.toFixed(1)}% of FX book notional (> ${maxSinglePairPct.toFixed(0)}% guideline).`
            : `PASS: Largest pair "${topPair}" is ${topShare.toFixed(1)}% of FX book notional across ${pairNotional.size} pairs.`,
        refs: [],
      });
    }

    // RT143-07: Foot EACH trade table independently against its own reported Total row!
    let emittedMtmFooting = false;
    for (let ti = 0; ti < tableFootings.length; ti++) {
      const tf = tableFootings[ti]!;
      const slice = trades.slice(tf.tradeStart, tf.tradeEnd);
      const idSuffix = tableFootings.length > 1 ? `-${ti + 1}` : "";
      if (tf.notional) {
        const sliceNot = slice.reduce((a, t) => a + (t.notional ?? 0), 0);
        const variance = sliceNot - tf.notional.value;
        const pass = Math.abs(variance) <= moneyTol;
        addCheck({
          id: `FXD-BOOK-FOOT-NOTIONAL${idSuffix}`,
          kind: "FXD_TRADE_BOOK",
          sheetName: tf.notional.ref.sheet,
          category: "FX Derivatives Trade Book",
          title: `FX Derivatives Book Total Notional Footing${tableFootings.length > 1 ? ` (${tf.sheet})` : ""}`,
          expectedValue: sliceNot,
          actualValue: tf.notional.value,
          variance,
          unit: "MONEY",
          currency,
          status: pass ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} trades' Notional (${formatFxdMoney(sliceNot, currency)}) vs Reported Book Total (${formatFxdMoney(tf.notional.value, currency)}).`,
          refs: [tf.notional.ref],
        });
      }
      if (tf.mtm) {
        emittedMtmFooting = true;
        const sliceMtm = slice.reduce((a, t) => a + (t.mtmPv ?? 0), 0);
        const variance = sliceMtm - tf.mtm.value;
        const pass = Math.abs(variance) <= moneyTol;
        addCheck({
          id: `FXD-BOOK-FOOT-MTM${idSuffix}`,
          kind: "FXD_TRADE_BOOK",
          sheetName: tf.mtm.ref.sheet,
          category: "FX Derivatives Trade Book",
          title: `FX Derivatives Book Total MTM Footing${tableFootings.length > 1 ? ` (${tf.sheet})` : ""}`,
          expectedValue: sliceMtm,
          actualValue: tf.mtm.value,
          variance,
          unit: "MONEY",
          currency,
          status: pass ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} trades' MTM (${formatFxdMoney(sliceMtm, currency)}) vs Reported Total MTM (${formatFxdMoney(tf.mtm.value, currency)}).`,
          refs: [tf.mtm.ref],
        });
      }
    }

    const allXccyTrades = trades.length > 0 && trades.every((t) => /\bxccy|cross[\s-]*currency|swap\b/i.test(t.instrumentType ?? ""));
    if (!emittedMtmFooting && hasMtm && xccySwapMtm !== undefined && allXccyTrades) {
      const variance = sumMtm - xccySwapMtm;
      const pass = Math.abs(variance) <= moneyTol;
      addCheck({
        id: "FXD-BOOK-FOOT-MTM",
        kind: "FXD_TRADE_BOOK",
        sheetName: getRef("xccySwapMtm")?.sheet ?? primarySheet,
        category: "FX Derivatives Trade Book",
        title: "FX Derivatives Book Total MTM Footing to XCCY Summary MTM",
        expectedValue: sumMtm,
        actualValue: xccySwapMtm,
        variance,
        unit: "MONEY",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Sum of ${trades.length} trades' MTM (${formatFxdMoney(sumMtm, currency)}) vs Reported Total MTM (${formatFxdMoney(xccySwapMtm, currency)}).`,
        refs: collectRefs("xccySwapMtm"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  let fxdScore = 100;
  if (totalChecks === 0) {
    fxdScore = 0;
  } else {
    const failPenalty = failCount * Math.max(12, Math.round(65 / Math.max(totalChecks, 1)));
    const warnPenalty = warningCount * 4;
    fxdScore = Math.max(0, Math.min(100, 100 - failPenalty - warnPenalty));
    const hasCritical = checks.some(
      (c) =>
        c.status === "FAIL" &&
        (c.id === "FXD-PUT-CALL-PARITY" || c.id === "FXD-SMILE-CONVEXITY" || c.kind === "FXD_EVAL_ERROR"),
    );
    if (hasCritical) fxdScore = Math.min(fxdScore, 55);
  }
  const fxdGrade = scoreToGrade(fxdScore);
  const overallStatus: FxDerivativesAuditReport["overallStatus"] =
    totalChecks === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  return {
    version: CROSSFOOT_VERSION,
    sourceName,
    sourceKind,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      fxPair,
      spotRate,
      forwardRate,
      forwardPointsPips,
      tenorYrs,
      domesticRatePct,
      foreignRatePct,
      xccyBasisBps,
      cipImpliedForward,
      strikeRate,
      impliedVolPct,
      callPrice,
      putPrice,
      callDelta,
      putDelta,
      optionGamma,
      optionVega,
      atmVolPct,
      vol25CallPct,
      vol25PutPct,
      rr25Pct: rr25Pct ?? computedRr25Pct,
      bf25Pct: effectiveBf25Pct,
      domesticNotional,
      foreignNotional,
      receiveLegPv,
      payLegPv,
      xccySwapMtm,
      tradeCount: trades.length,
      bookTotalNotional,
      bookTotalMtm,
      maxSinglePairSharePct,
      fxdScore,
      fxdGrade,
    },
    checks,
    trades,
    warnings,
  };
}

function escMdInline(s: string | undefined): string {
  return String(s ?? "")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
    .replace(/`/g, "'")
    .replace(/\s+/g, " ")
    .trim();
}

function escMdCell(s: string | undefined): string {
  return escMdInline(s).replace(/\|/g, "\\|");
}

export function renderFxDerivativesMarkdown(
  report: FxDerivativesAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fr = (v?: number) => (v !== undefined && Number.isFinite(v) ? v.toFixed(5) : "—");
  const fbps = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} bps` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional FX Derivatives, Cross-Currency Swap & Volatility Smile Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${escMdInline(report.version)} (Enterprise Super-Engine #31 · 1,660 Canonical Functions)`,
    `- **Source:** \`${escMdInline(report.sourceName)}\` (${report.sourceKind.toUpperCase()})${m.fxPair ? ` · Pair **${escMdInline(m.fxPair)}**` : ""}`,
    ...(engagement?.clientName ? [`- **Desk / Client:** ${escMdInline(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Valuation Date / Period:** ${escMdInline(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMdInline(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.fxdScore}/100 (${m.fxdGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive FX Forward, Garman-Kohlhagen & Smile Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| FX Spot / Forward Rate | ${fr(m.spotRate)} / ${fr(m.forwardRate)} |`,
    `| Forward Points & XCCY Basis | ${m.forwardPointsPips !== undefined ? `${m.forwardPointsPips.toFixed(1)} pips` : "—"} / ${fbps(m.xccyBasisBps)} |`,
    `| Domestic / Foreign Rates & Tenor | ${fp(m.domesticRatePct)} / ${fp(m.foreignRatePct)} / ${m.tenorYrs !== undefined ? `${m.tenorYrs.toFixed(2)}y` : "—"} |`,
    `| GK Call / Put Option Price | ${fr(m.callPrice)} / ${fr(m.putPrice)} |`,
    `| Call / Put Spot Delta | ${m.callDelta !== undefined ? m.callDelta.toFixed(4) : "—"} / ${m.putDelta !== undefined ? m.putDelta.toFixed(4) : "—"} |`,
    `| ATM Vol / 25Δ RR / 25Δ BF | ${fp(m.atmVolPct ?? m.impliedVolPct)} / ${fp(m.rr25Pct)} / ${fp(m.bf25Pct)} |`,
    `| XCCY Domestic / Foreign Notional | ${formatFxdMoney(m.domesticNotional, m.currency)} / ${formatFxdMoney(m.foreignNotional, m.currency)} |`,
    `| XCCY Swap Net MTM | ${formatFxdMoney(m.xccySwapMtm, m.currency)} |`,
    "",
  ];

  if (report.trades.length > 0) {
    lines.push("## Multi-Trade FX Derivatives Book Schedule", "");
    lines.push("| Trade ID | Pair | Type | Notional | Strike / Rate | Implied Vol | Delta | MTM / PV |");
    lines.push("|---|---|---|---:|---:|---:|---:|---:|");
    for (const tr of report.trades) {
      lines.push(
        `| ${escMdCell(tr.tradeId)} | ${escMdCell(tr.pair ?? "—")} | ${escMdCell(tr.instrumentType ?? "—")} | ${formatFxdMoney(tr.notional, m.currency)} | ${fr(tr.strikeOrRate)} | ${fp(tr.impliedVolPct)} | ${tr.delta !== undefined ? tr.delta.toFixed(4) : "—"} | ${formatFxdMoney(tr.mtmPv, m.currency)} |`,
      );
    }
    lines.push(
      `| **Total** | — | — | **${formatFxdMoney(m.bookTotalNotional, m.currency)}** | — | — | — | **${formatFxdMoney(m.bookTotalMtm, m.currency)}** |`,
      "",
    );
  }

  lines.push("## Deterministic Pricing, Parity & Arbitrage Proofs", "");
  lines.push("| ID | Status | Category | Check | Detail |");
  lines.push("|---|---|---|---|---|");
  for (const c of report.checks) {
    lines.push(`| ${escMdCell(c.id)} | **${c.status}** | ${escMdCell(c.category)} | ${escMdCell(c.title)} | ${escMdCell(c.detail)} |`);
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escMdInline(w)}`);
  }

  lines.push(
    "",
    "---",
    "*Automated deterministic tie-out by Crossfoot (100% local, zero-upload). Not an independent mark-to-market valuation opinion.*",
  );
  return lines.join("\n");
}

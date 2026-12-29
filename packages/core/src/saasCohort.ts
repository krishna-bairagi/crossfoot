/**
 * Crossfoot v3.1.0 — Institutional SaaS ARR Waterfall, Cohort Retention (NDR/GRR)
 * & Unit Economics (CAC Payback, Magic Number, LTV:CAC, Logo Retention) Audit Engine!
 *
 * Deterministically audits B2B SaaS board decks, Series B/C data rooms, and PE QoE models:
 *  1. ARR Waterfall Identity: Beginning ARR + New ARR + Expansion ARR - |Contraction| - |Churn| === Ending ARR
 *  2. Multi-Period ARR Roll-Forward: Ending ARR(t-1) === Beginning ARR(t) (same granularity only: Q→Q or FY→FY!)
 *  3. Net New ARR Identity: Ending ARR - Beginning ARR === Reported Net New ARR
 *  4. GRR Mathematical Ceiling & Tie-Out: Hard-fails Reported GRR > 100% or < 0% and ties to (Beg - Cont - Churn) / Beg
 *  5. NDR / NRR Tie-Out & New-Logo Contamination Guard: catches the #1 VC/PE SaaS red flag where reported NRR
 *     accidentally includes New Logo ARR (`Ending ARR / Beginning ARR` instead of true cohort NDR!)
 *  6. GRR <= NDR Ordering Proof
 *  7. Customer Logo Waterfall, Logo Retention Ceiling (<=100%) & Tie-Out
 *  8. Gross-Margin-Adjusted CAC Payback (catching Gross Margin omission!), SaaS Magic Number & Annualized LTV:CAC
 *  9. Fail-closed `SAAS_EVAL_ERROR` detection blocking bogus dependent waterfall tie-outs
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export type SaasCheckKind =
  | "ARR_WATERFALL_BRIDGE"
  | "NET_NEW_ARR_TIEOUT"
  | "ARR_ROLLFORWARD"
  | "GRR_CEILING"
  | "GRR_TIEOUT"
  | "NDR_NEW_LOGO_CONTAMINATION"
  | "NDR_TIEOUT"
  | "GRR_LEQ_NDR"
  | "LOGO_WATERFALL"
  | "LOGO_RETENTION_CEILING"
  | "LOGO_RETENTION_TIEOUT"
  | "CAC_PAYBACK_GM_OMISSION"
  | "CAC_PAYBACK_TIEOUT"
  | "MAGIC_NUMBER_TIEOUT"
  | "LTV_CAC_TIEOUT"
  | "SAAS_EVAL_ERROR";

export type SaasCheckStatus = "PASS" | "WARNING" | "FAIL";
export type SaasMetricHealth = "STRONG" | "HEALTHY" | "WATCH" | "ALERT";

export interface SaasCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface SaasAuditCheck {
  id: string;
  kind: SaasCheckKind;
  title: string;
  status: SaasCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: SaasCellRef[];
}

export interface SaasWaterfallStep {
  sign: "+" | "-" | "=";
  label: string;
  value: number;
  formattedValue: string;
  ref?: SaasCellRef;
}

export interface SaasKpiMetric {
  id: string;
  name: string;
  value: number;
  formattedValue: string;
  reportedValue?: number;
  formattedReported?: string;
  status: SaasMetricHealth;
  formulaText: string;
  benchmarkNote: string;
}

export interface SaasCohortAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  periodEvaluated: string;
  availablePeriods: string[];
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  waterfall: SaasWaterfallStep[];
  metrics: SaasKpiMetric[];
  checks: SaasAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface SaasAuditOptions {
  period?: string;
  materiality?: number;
}

type SaasKey =
  | "BEGINNING_ARR"
  | "NEW_ARR"
  | "EXPANSION_ARR"
  | "CONTRACTION_ARR"
  | "CHURNED_ARR"
  | "NET_NEW_ARR"
  | "ENDING_ARR"
  | "REPORTED_GRR"
  | "REPORTED_NDR"
  | "REPORTED_LOGO_RETENTION"
  | "BEGINNING_CUSTOMERS"
  | "NEW_CUSTOMERS"
  | "CHURNED_CUSTOMERS"
  | "ENDING_CUSTOMERS"
  | "SALES_AND_MARKETING"
  | "GROSS_MARGIN_PCT"
  | "REVENUE"
  | "COGS"
  | "REPORTED_CAC_PAYBACK"
  | "REPORTED_MAGIC_NUMBER"
  | "REPORTED_LTV_CAC";

interface SaasObs {
  key: SaasKey;
  label: string;
  period: string;
  value: number;
  rawValue: number;
  rawIsPercent: boolean;
  /** RT21-01: true when value is already in percentage points (e.g. PDF parseFinancialNumber "2.5%" -> 2.5), false for Excel decimal 0.025 */
  isAlreadyPctPoints: boolean;
  currency: string;
  unitScale: number;
  sheetName?: string;
  ref?: SaasCellRef;
  isFormula?: boolean;
}

interface SaasEvalErrorItem {
  ref: SaasCellRef;
  key: SaasKey;
  period: string;
}

const RATE_KEYS = new Set<SaasKey>([
  "REPORTED_GRR",
  "REPORTED_NDR",
  "REPORTED_LOGO_RETENTION",
  "GROSS_MARGIN_PCT",
]);

const COUNT_OR_RATIO_KEYS = new Set<SaasKey>([
  "BEGINNING_CUSTOMERS",
  "NEW_CUSTOMERS",
  "CHURNED_CUSTOMERS",
  "ENDING_CUSTOMERS",
  "REPORTED_CAC_PAYBACK",
  "REPORTED_MAGIC_NUMBER",
  "REPORTED_LTV_CAC",
]);

const DOLLAR_KEYS = new Set<SaasKey>([
  "BEGINNING_ARR",
  "NEW_ARR",
  "EXPANSION_ARR",
  "CONTRACTION_ARR",
  "CHURNED_ARR",
  "NET_NEW_ARR",
  "ENDING_ARR",
  "SALES_AND_MARKETING",
  "REVENUE",
  "COGS",
]);

const WATERFALL_CORE_KEYS = new Set<SaasKey>([
  "BEGINNING_ARR",
  "NEW_ARR",
  "EXPANSION_ARR",
  "CONTRACTION_ARR",
  "CHURNED_ARR",
  "NET_NEW_ARR",
  "ENDING_ARR",
]);

const SUPPORTING_FALLBACK_KEYS = new Set<SaasKey>([
  "GROSS_MARGIN_PCT",
  "SALES_AND_MARKETING",
  "REVENUE",
  "COGS",
]);

/** RT21-03: Preserve LTM/TTM, scenario qualifiers (Actual/Budget/Forecast/Plan), and FY25E/FY25P cleanly! */
function normalizePeriod(raw: string): string {
  const s = raw.trim().replace(/\s+/g, " ");
  if (!s) return "Current";
  const isLtm = /\b(LTM|TTM)\b/i.test(s);
  const scenMatch = /\b(Actual|Act|Budget|Bud|Plan|Forecast|Fcst|Estimate|Est|Guidance|Pro\s*Forma)\b/i.exec(s);
  const scenRaw = scenMatch?.[1]?.toLowerCase();
  const scenSuffix =
    scenRaw === "actual" || scenRaw === "act"
      ? " Actual"
      : scenRaw === "budget" || scenRaw === "bud"
        ? " Budget"
        : scenRaw === "plan"
          ? " Plan"
          : scenRaw === "forecast" || scenRaw === "fcst"
            ? " Forecast"
            : scenRaw === "estimate" || scenRaw === "est"
              ? " Est"
              : scenRaw === "guidance"
                ? " Guidance"
                : scenRaw
                  ? " Pro Forma"
                  : "";

  const qm =
    /\bQ([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})([EPAB])?\b/i.exec(s) ??
    /\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*Q([1-4])([EPAB])?\b/i.exec(s);
  if (qm) {
    const isFirstQ = /^Q/i.test(qm[0]);
    const q = isFirstQ ? qm[1]! : qm[2]!;
    const yrRaw = isFirstQ ? qm[2]! : qm[1]!;
    const yr = yrRaw.length === 2 ? `20${yrRaw}` : yrRaw;
    const tag = qm[3] ? qm[3].toUpperCase() : "";
    const ltmPrefix = isLtm ? "LTM " : "";
    return `${ltmPrefix}Q${q} ${yr}${tag}${scenSuffix}`;
  }
  const fy = /\b(?:FY|CY)\s*['’]?(\d{2,4})([EPAB])?\b/i.exec(s);
  if (fy) {
    const yr = fy[1]!.length === 2 ? `20${fy[1]!}` : fy[1]!;
    const tag = fy[2] ? fy[2].toUpperCase() : "";
    const ltmPrefix = isLtm ? "LTM " : "";
    return `${ltmPrefix}FY ${yr}${tag}${scenSuffix}`;
  }
  const yrOnly = /\b(20\d{2}|19\d{2})([EPAB])?\b/.exec(s);
  if (yrOnly) {
    const tag = yrOnly[2] ? yrOnly[2].toUpperCase() : "";
    const ltmPrefix = isLtm ? "LTM " : "";
    return `${ltmPrefix}FY ${yrOnly[1]!}${tag}${scenSuffix}`;
  }
  return s;
}

function periodSortKey(p: string): number {
  const isLtm = /^LTM\s+/i.test(p);
  const body = p.replace(/^LTM\s+/i, "");
  const scenBonus = /\bBudget\b|\bPlan\b|\bForecast\b|\bEst\b/i.test(body) ? 0.1 : 0;
  const qm = /^Q([1-4])\s+(\d{4})([EPAB])?/i.exec(body);
  if (qm) return Number(qm[2]) * 100 + Number(qm[1]) * 10 + (isLtm ? 5 : 0) + (qm[3] ? 1 : 0) + scenBonus;
  const fy = /^FY\s+(\d{4})([EPAB])?/i.exec(body);
  if (fy) return Number(fy[1]) * 100 + 80 + (isLtm ? 5 : 0) + (fy[2] ? 1 : 0) + scenBonus;
  const y = /(\d{4})/.exec(body);
  if (y) return Number(y[1]) * 100 + 50 + scenBonus;
  return 0;
}

/** RT21-03: Only genuine standalone quarterly periods (NEVER LTM/TTM!) */
function isQuarterlyPeriod(p: string): boolean {
  return /^Q[1-4]\s+\d{4}(?:[EPAB])?(?:\s|$)/i.test(p.trim());
}

/** RT21-02: Parse exact granularity for same-granularity consecutive roll-forward proofs (Q→Q or FY→FY only!). */
function parseRollForwardSlot(p: string): { kind: "Q" | "FY"; index: number; scenario: string } | null {
  const s = p.trim();
  if (/^LTM\s+/i.test(s)) return null;
  const qm = /^Q([1-4])\s+(\d{4})([EPAB])?(?:\s+(.*))?$/i.exec(s);
  if (qm) {
    const scen = (qm[4] ?? "").trim().toLowerCase();
    return { kind: "Q", index: Number(qm[2]) * 4 + (Number(qm[1]) - 1), scenario: scen };
  }
  const fy = /^FY\s+(\d{4})([EPAB])?(?:\s+(.*))?$/i.exec(s);
  if (fy) {
    const scen = (fy[3] ?? "").trim().toLowerCase();
    return { kind: "FY", index: Number(fy[1]), scenario: scen };
  }
  return null;
}

/** RT21-04: Track explicit currency AND explicit scale independently, including `$K` / `€K` / `£K`! */
function detectSheetBannerScale(sheet: XlsxWorkbookModel["sheets"][number]): {
  scale: number;
  currency: string;
  hasExplicitScale: boolean;
  hasExplicitCurrency: boolean;
} {
  let scale = 1;
  let hasExplicitScale = false;
  let currency = "USD";
  let hasExplicitCurrency = false;
  for (const c of sheet.cells.values()) {
    if (c.row > 4) continue;
    const raw =
      typeof c.cachedValue === "string"
        ? c.cachedValue
        : typeof c.evaluatedValue === "string"
          ? c.evaluatedValue
          : "";
    if (!raw) continue;
    const low = raw.toLowerCase();
    if (/\b(?:in\s+)?billions\b|\(\s*[$€£¥]?\s*b(?:n)?\s*\)|[$€£]\s*b(?:n)?\b/i.test(low)) {
      scale = 1e9;
      hasExplicitScale = true;
    } else if (/\b(?:in\s+)?millions\b|\(\s*[$€£¥]?\s*m(?:m)?\s*\)|[$€£]\s*m(?:m)?\b/i.test(low)) {
      scale = 1e6;
      hasExplicitScale = true;
    } else if (/\b(?:in\s+)?thousands\b|\(\s*[$€£¥]?\s*(?:000s?|k)\s*\)|[$€£]\s*(?:000s?|k)\b/i.test(low)) {
      scale = 1e3;
      hasExplicitScale = true;
    }
    if (/€|\bEUR\b/i.test(raw)) {
      currency = "EUR";
      hasExplicitCurrency = true;
    } else if (/£|\bGBP\b/i.test(raw)) {
      currency = "GBP";
      hasExplicitCurrency = true;
    } else if (/\$|\bUSD\b/i.test(raw)) {
      currency = "USD";
      hasExplicitCurrency = true;
    }
  }
  return { scale, currency, hasExplicitScale, hasExplicitCurrency };
}

/** RT21-05: Hardened classifier preventing headcount, acquisition cost, dollar-GP, net-logo, and % churn collisions! */
function classifySaasLabel(rawLabel: string): SaasKey | null {
  const s = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!s) return null;

  // Exclude non-SaaS-waterfall operational/headcount/per-unit metrics immediately
  if (
    /\b(headcount|fte|employees?|staff|acquisition\s+cost|executives?|sales\s+reps?|quota|salar(?:y|ies)|per\s+customer|arpa|arpu|acv|asp|share\s+price|wacc|ebitda|enterprise\s+value|market\s+cap)\b/.test(
      s,
    )
  ) {
    return null;
  }

  // Reported Retention Ratios (check BEFORE generic `% of` / `growth` exclusions so "NDR (% of Beg ARR)" matches!)
  if (/\b(gross\s+(?:revenue|dollar)\s+retention|grr|gdr)\b/.test(s) && !/\b(logo|customer)\b/.test(s)) {
    return "REPORTED_GRR";
  }
  if (/\b(net\s+(?:dollar|revenue)\s+retention|ndr|nrr|dollar[- ]based\s+net\s+(?:expansion|retention)|dbner)\b/.test(s)) {
    return "REPORTED_NDR";
  }
  // RT21-05: Strictly Gross Logo Retention — NEVER confuse "Net Logo Retention" with Gross Logo Retention!
  if (/\b((?:gross\s+)?(?:logo|customer)\s+retention(?:\s+rate)?)\b/.test(s) && !/\bnet\b/.test(s)) {
    return "REPORTED_LOGO_RETENTION";
  }

  // Unit Economics Claims
  if (/\b(cac\s+payback|months\s+to\s+recover\s+cac|payback\s+period)\b/.test(s)) {
    return "REPORTED_CAC_PAYBACK";
  }
  if (/\b(saas\s+)?magic\s+number\b/.test(s)) {
    return "REPORTED_MAGIC_NUMBER";
  }
  if (/\bltv\s*[:/]\s*cac\b|\bltv\s+to\s+cac\b/.test(s)) {
    return "REPORTED_LTV_CAC";
  }

  // Explicit Gross Margin % (RT21-05: reject explicit currency/unit labels like "Gross Margin (USD Millions)"!)
  if (
    /\b(?:saas\s+|subscription\s+)?gross\s+margin(?:\s*%|\s+pct|\s+rate)?\b/.test(s) &&
    !/\b(dollar|usd|eur|gbp|millions?|thousands?|billions?)\b|[$€£]/.test(s)
  ) {
    return "GROSS_MARGIN_PCT";
  }

  // Exclude unrelated ratio/growth/percentage lines from dollar & count buckets
  if (/\b(yoy|qoq|growth|change\s*%|%\s*of|rate|ratio)\b|%/.test(s)) {
    return null;
  }

  // Customer / Logo Counts (check BEFORE ARR lines; exclude "Account Executives" already above)
  if (/\b(customer|logo|account)s?\b/.test(s) && !/\barr\b|\bmrr\b|\brevenue\b|\bcost\b/.test(s)) {
    if (/\b(beginning|opening|start(?:ing)?|bop)\b/.test(s)) return "BEGINNING_CUSTOMERS";
    if (/\b(new|added|gross\s+new)\b/.test(s)) return "NEW_CUSTOMERS";
    if (/\b(churn(?:ed)?|lost|cancelled|canceled|attrition)\b/.test(s)) return "CHURNED_CUSTOMERS";
    if (/\b(ending|closing|end|eop|total)\b/.test(s)) return "ENDING_CUSTOMERS";
  }

  // ARR Waterfall Lines
  if (/\b(beginning|opening|start(?:ing)?|bop)\s+(?:total\s+)?(?:arr|annual\s+recurring\s+revenue)\b/.test(s)) {
    return "BEGINNING_ARR";
  }
  if (/\b(net\s+new\s+arr|net\s+arr\s+add(?:ed|itions)?|change\s+in\s+arr)\b/.test(s)) {
    return "NET_NEW_ARR";
  }
  if (/\b(new\s+(?:business\s+|logo\s+|customer\s+|bookings\s+)?arr|arr\s+from\s+new\s+(?:logos|customers))\b/.test(s)) {
    return "NEW_ARR";
  }
  if (
    /\b(expansion|upsell|cross[- ]sell|seat\s+expansion)(?:\s*[/&]\s*(?:expansion|upsell|cross[- ]sell))?\s+arr\b|\barr\s+expansion\b/.test(
      s,
    )
  ) {
    return "EXPANSION_ARR";
  }
  if (
    /\b(contraction|downgrade|downsell)(?:\s*[/&]\s*(?:contraction|downgrade|downsell))?\s+arr\b|\barr\s+contraction\b/.test(
      s,
    )
  ) {
    return "CONTRACTION_ARR";
  }
  if (/\b(churn(?:ed)?|lost|gross\s+churn|logo\s+churn|attrition)\s+arr\b|\barr\s+churn\b/.test(s)) {
    return "CHURNED_ARR";
  }
  if (/\b(ending|closing|end|eop|total)\s+(?:arr|annual\s+recurring\s+revenue)\b|^arr$/.test(s)) {
    return "ENDING_ARR";
  }

  // Supporting P&L lines for CAC Payback, Magic Number & Gross Margin
  if (/\b(sales\s*(?:&|and)\s*marketing|s\s*&\s*m)(?:\s+(?:expense|expenses|spend|cost|costs))?\b/.test(s)) {
    return "SALES_AND_MARKETING";
  }
  if (/^(?:total\s+|subscription\s+|saas\s+)?revenue$|^net\s+revenue$/.test(s)) {
    return "REVENUE";
  }
  if (/^(?:cost\s+of\s+(?:revenue|goods\s+sold|sales|subscription)|cogs)$/.test(s)) {
    return "COGS";
  }

  return null;
}

/** RT21-01: Respect provenance (`isAlreadyPctPoints`) so PDF "2.5%" stays 2.5% (NEVER 250%!), while Excel decimal -0.10 -> -10%! */
function normalizeRatePct(val: number, rawIsPercent: boolean, isAlreadyPctPoints: boolean): number {
  if (isAlreadyPctPoints) return val;
  if (rawIsPercent) return val * 100;
  // Unformatted Excel numeric cell: decimals in [-3, 3] (excluding 0) scale to %; e.g. 0.94 -> 94%, 1.18 -> 118%, -0.10 -> -10%
  if (val !== 0 && Math.abs(val) <= 3.0) return val * 100;
  return val;
}

function fmtMoney(v: number, currency: string): string {
  const sym = currency === "EUR" ? "€" : currency === "GBP" ? "£" : "$";
  const abs = Math.abs(v);
  if (abs < 0.005) return `${sym}0`;
  const sgn = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sgn}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sgn}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sgn}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sgn}${sym}${abs.toFixed(2)}`;
}

function fmtPct(v: number): string {
  return `${v.toFixed(1)}%`;
}

function looksLikePeriodHeader(txt: string): boolean {
  return /(?:FY|CY|Q[1-4]|20\d{2}|19\d{2}|LTM|TTM|Actual|Budget|Forecast|Plan)/i.test(txt);
}

function extractSaasObs(input: {
  pdfModel?: PdfExtractionResult;
  xlsxModel?: XlsxWorkbookModel;
}): { obs: SaasObs[]; evalErrors: SaasEvalErrorItem[]; sourceName: string; warnings: string[] } {
  const obs: SaasObs[] = [];
  const evalErrors: SaasEvalErrorItem[] = [];
  const warnings: string[] = [];

  if (input.xlsxModel) {
    // Detect dominant scale from non-SaaS tabs ONLY as fallback for genuinely scaled unbannered SaaS sheets
    let inheritedScale = 1;
    let inheritedCurrency = "USD";
    for (const sh of input.xlsxModel.sheets) {
      const b = detectSheetBannerScale(sh);
      if (b.hasExplicitScale && b.scale > inheritedScale) {
        inheritedScale = b.scale;
        if (b.hasExplicitCurrency) inheritedCurrency = b.currency;
      }
    }

    const perSheetObs = new Map<string, SaasObs[]>();
    const perSheetCoreCount = new Map<string, number>();

    for (const sh of input.xlsxModel.sheets) {
      if (sh.name.startsWith("_Crossfoot_")) continue;
      const banner = detectSheetBannerScale(sh);
      const isSaasSheet = /saas|arr|cohort|retention|unit\s*econ|kpi|metric|waterfall/i.test(sh.name);

      // Identify explicit period headers across top 4 rows (RT21-03: prefer period-matched row over generic colHeader!)
      const colPeriods = new Map<number, string>();
      for (const c of sh.cells.values()) {
        if (c.row > 4 || c.col <= 1) continue;
        const txt =
          typeof c.cachedValue === "string"
            ? c.cachedValue
            : typeof c.evaluatedValue === "string"
              ? c.evaluatedValue
              : typeof c.cachedValue === "number" && c.cachedValue >= 1990 && c.cachedValue <= 2099
                ? String(c.cachedValue)
                : "";
        if (!txt) continue;
        if (looksLikePeriodHeader(txt)) {
          colPeriods.set(c.col, normalizePeriod(txt));
        }
      }

      const rowLabels = new Map<number, string>();
      for (const c of sh.cells.values()) {
        if (c.col > 2) continue;
        const txt =
          typeof c.cachedValue === "string"
            ? c.cachedValue.trim()
            : typeof c.evaluatedValue === "string"
              ? c.evaluatedValue.trim()
              : "";
        if (!txt) continue;
        if (!rowLabels.has(c.row) || c.col === 1) rowLabels.set(c.row, txt);
      }

      // RT21-04: Pre-scan raw ARR magnitudes on this sheet so we NEVER multiply raw $10,000,000 by 1e6!
      let maxRawArrMag = 0;
      for (const c of sh.cells.values()) {
        const label = (c.rowLabel?.trim() || rowLabels.get(c.row) || "").trim();
        const k = classifySaasLabel(label);
        if (!k || !WATERFALL_CORE_KEYS.has(k)) continue;
        const nv =
          typeof c.evaluatedValue === "number"
            ? c.evaluatedValue
            : typeof c.cachedValue === "number"
              ? c.cachedValue
              : undefined;
        if (nv !== undefined && Number.isFinite(nv)) maxRawArrMag = Math.max(maxRawArrMag, Math.abs(nv));
      }

      const shouldInheritScale =
        !banner.hasExplicitScale &&
        isSaasSheet &&
        inheritedScale > 1 &&
        !banner.hasExplicitCurrency &&
        maxRawArrMag > 0 &&
        maxRawArrMag < 1e5;
      const effScale = banner.hasExplicitScale ? banner.scale : shouldInheritScale ? inheritedScale : 1;
      // RT21-04: Never overwrite explicit sheet currency (e.g. EUR) with inherited USD!
      const effCurrency = banner.hasExplicitCurrency ? banner.currency : inheritedCurrency;
      if (shouldInheritScale) {
        warnings.push(
          `Sheet "${sh.name}" had no scale banner — inherited ${effScale === 1e6 ? "$M" : effScale === 1e3 ? "$K" : "$B"} scale from companion financial statement.`,
        );
      }

      const shObs: SaasObs[] = [];
      let coreHits = 0;

      for (const c of sh.cells.values()) {
        const label = (c.rowLabel?.trim() || rowLabels.get(c.row) || "").trim();
        if (!label) continue;
        const key = classifySaasLabel(label);
        if (!key) continue;

        // RT21-03: Prefer explicit period-matched header over reader's generic colHeader
        const period =
          colPeriods.get(c.col) ??
          (c.colHeader?.trim() && looksLikePeriodHeader(c.colHeader) ? normalizePeriod(c.colHeader) : "Current");

        if (c.staleCheckStatus === "EVAL_ERROR" || c.rawType === "error") {
          evalErrors.push({ ref: { sheet: sh.name, address: c.address, label }, key, period });
          continue;
        }
        const numVal =
          typeof c.evaluatedValue === "number"
            ? c.evaluatedValue
            : typeof c.cachedValue === "number"
              ? c.cachedValue
              : undefined;
        if (numVal === undefined || !Number.isFinite(numVal)) continue;

        const isPctFmt = Boolean(c.isPercentFmt) || Boolean(c.numFmt && c.numFmt.includes("%"));
        // RT21-05: Reject percent-formatted cells on dollar keys (e.g. "Churned ARR" formatted as 8%!)
        if (DOLLAR_KEYS.has(key) && isPctFmt) continue;
        // RT21-05: Reject unformatted dollar Gross Margin ($38M on a $M sheet) masquerading as Gross Margin %!
        if (key === "GROSS_MARGIN_PCT" && !isPctFmt && !/%/.test(label)) {
          if (effScale > 1 && Math.abs(numVal) > 1.0) continue;
          if (Math.abs(numVal) > 100) continue;
        }

        const unitScale = RATE_KEYS.has(key) || COUNT_OR_RATIO_KEYS.has(key) ? 1 : effScale;
        const scaledVal = unitScale > 1 ? numVal * unitScale : numVal;

        // RT21-01: Excel percentage cells (`isPctFmt`) store decimals (0.025 = 2.5%); unformatted cells labeled "%" with |v|>3 store pct points
        const isAlreadyPctPoints = !isPctFmt && /%/.test(label) && Math.abs(numVal) > 1.0;

        if (WATERFALL_CORE_KEYS.has(key) || key === "REPORTED_GRR" || key === "REPORTED_NDR") coreHits++;

        shObs.push({
          key,
          label,
          period,
          value: scaledVal,
          rawValue: numVal,
          rawIsPercent: isPctFmt,
          isAlreadyPctPoints,
          currency: effCurrency,
          unitScale,
          sheetName: sh.name,
          ref: { sheet: sh.name, address: c.address, label },
          isFormula: Boolean(c.formula),
        });
      }

      if (shObs.length > 0) {
        perSheetObs.set(sh.name, shObs);
        perSheetCoreCount.set(sh.name, coreHits);
      }
    }

    // RT21-05: Partition by sheet — select the single primary SaaS sheet with the most core SaaS keys,
    // and ONLY borrow missing supporting P&L lines (S&M, GM%, Rev, COGS) from companion sheets!
    let primarySheet: string | null = null;
    let bestCore = -1;
    for (const [shName, cnt] of perSheetCoreCount.entries()) {
      const isConsol = /consol|total|summary|saas|arr|cohort/i.test(shName);
      const score = cnt * 10 + (isConsol ? 1 : 0);
      if (cnt > 0 && score > bestCore) {
        bestCore = score;
        primarySheet = shName;
      }
    }

    if (primarySheet) {
      const primaryList = perSheetObs.get(primarySheet) ?? [];
      obs.push(...primaryList);
      const primaryKeyPeriods = new Set(primaryList.map((o) => `${o.period}|${o.key}`));
      // Borrow only missing supporting P&L lines (S&M, GM%, Rev, COGS) from other tabs
      for (const [shName, list] of perSheetObs.entries()) {
        if (shName === primarySheet) continue;
        if ((perSheetCoreCount.get(shName) ?? 0) >= 3) {
          warnings.push(
            `Multiple SaaS/ARR tabs detected ("${primarySheet}" and "${shName}") — auditing primary tab "${primarySheet}" to prevent cross-segment blending.`,
          );
        }
        for (const o of list) {
          if (SUPPORTING_FALLBACK_KEYS.has(o.key) && !primaryKeyPeriods.has(`${o.period}|${o.key}`)) {
            obs.push(o);
          }
        }
      }
    } else {
      for (const list of perSheetObs.values()) obs.push(...list);
    }
  }

  if (obs.length === 0 && input.pdfModel) {
    if (input.pdfModel.isScannedOrLowText) {
      warnings.push("PDF appears scanned/low-text — SaaS ARR waterfall extraction may be incomplete.");
    }
    for (const cell of input.pdfModel.allNumericCells) {
      const key = classifySaasLabel(cell.rowLabel);
      if (!key) continue;
      const numVal = Number(cell.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(numVal)) continue;
      const period = normalizePeriod(cell.colHeader || "Current");
      const isPct = cell.parsed.isPercent || /%/.test(cell.rawText);
      if (DOLLAR_KEYS.has(key) && isPct) continue;
      if (key === "GROSS_MARGIN_PCT" && !isPct && Math.abs(numVal) > 100) continue;
      obs.push({
        key,
        label: cell.rowLabel,
        period,
        value: numVal,
        rawValue: numVal,
        rawIsPercent: isPct,
        // RT21-01: parseFinancialNumber("2.5%") already stores 2.5 percentage points!
        isAlreadyPctPoints: isPct,
        currency: cell.parsed.currency ?? "USD",
        unitScale: 1,
      });
    }
  }

  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "saas_model";
  return { obs, evalErrors, sourceName, warnings };
}

/**
 * Execute the Institutional SaaS ARR Waterfall, NDR/GRR Retention & Unit Economics Audit!
 */
export function runSaasCohortAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: SaasAuditOptions,
): SaasCohortAuditReport {
  const { obs, evalErrors, sourceName, warnings } = extractSaasObs(input);
  const checks: SaasAuditCheck[] = [];
  const metrics: SaasKpiMetric[] = [];
  const waterfall: SaasWaterfallStep[] = [];
  let chkSeq = 1;

  const pushCheck = (c: Omit<SaasAuditCheck, "id">) => {
    checks.push({ id: `SAAS-${chkSeq++}`, ...c });
  };

  // Fail-closed on any Excel formula error in SaaS/ARR cells!
  if (evalErrors.length > 0) {
    pushCheck({
      kind: "SAAS_EVAL_ERROR",
      title: `Formula Evaluation Error in SaaS Cohort Model (${evalErrors.length} cell${evalErrors.length > 1 ? "s" : ""})`,
      status: "FAIL",
      severity: "RED",
      detail: `Model contains broken formula error cell(s): ${evalErrors.map((e) => `${e.ref.sheet}!${e.ref.address} (${e.ref.label ?? "cell"})`).join(", ")}. Dependent waterfall checks halted (fail-closed).`,
      refs: evalErrors.map((e) => e.ref),
    });
  }

  const saasCoreKeys = new Set<SaasKey>([
    "BEGINNING_ARR",
    "NEW_ARR",
    "EXPANSION_ARR",
    "CONTRACTION_ARR",
    "CHURNED_ARR",
    "NET_NEW_ARR",
    "ENDING_ARR",
    "REPORTED_GRR",
    "REPORTED_NDR",
    "REPORTED_LOGO_RETENTION",
    "REPORTED_CAC_PAYBACK",
    "REPORTED_MAGIC_NUMBER",
    "REPORTED_LTV_CAC",
  ]);
  const hasAnySaasCore = obs.some((o) => saasCoreKeys.has(o.key));

  const periodsSet = new Set<string>();
  for (const o of obs) {
    if (saasCoreKeys.has(o.key)) periodsSet.add(o.period);
  }
  const availablePeriods = [...periodsSet].sort((a, b) => periodSortKey(a) - periodSortKey(b));

  if (!hasAnySaasCore && evalErrors.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      periodEvaluated: "N/A",
      availablePeriods: [],
      currency: "USD",
      overallStatus: "INCOMPLETE",
      waterfall: [],
      metrics: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: [...warnings, "No SaaS ARR Waterfall, NDR/GRR, or Unit Economics lines detected."],
    };
  }

  let periodEvaluated = availablePeriods[availablePeriods.length - 1] ?? "Current";
  if (opts?.period) {
    const req = normalizePeriod(opts.period);
    const match = availablePeriods.find(
      (p) => p.toLowerCase() === req.toLowerCase() || p.toLowerCase() === opts.period!.trim().toLowerCase(),
    );
    if (match) {
      periodEvaluated = match;
    } else if (availablePeriods.length > 0) {
      warnings.push(
        `Requested period "${opts.period}" not found (available: ${availablePeriods.join(", ")}). Evaluating ${periodEvaluated}.`,
      );
    }
  }

  const byPeriod = new Map<string, Map<SaasKey, SaasObs>>();
  for (const o of obs) {
    let m = byPeriod.get(o.period);
    if (!m) {
      m = new Map<SaasKey, SaasObs>();
      byPeriod.set(o.period, m);
    }
    if (!m.has(o.key) || (o.isFormula && !m.get(o.key)!.isFormula)) {
      m.set(o.key, o);
    }
  }

  // RT21-05: Track which keys errored in periodEvaluated so dependent checks fail-closed instead of reporting bogus breaks!
  const erroredKeysInCur = new Set<SaasKey>(
    evalErrors.filter((e) => e.period === periodEvaluated).map((e) => e.key),
  );
  const hasCoreWaterfallError = [...erroredKeysInCur].some((k) => WATERFALL_CORE_KEYS.has(k));

  const curMap = byPeriod.get(periodEvaluated) ?? new Map<SaasKey, SaasObs>();
  const fallbackMap = byPeriod.get("Current");
  const warnedFallback = new Set<SaasKey>();
  // RT21-16: Restrict fallbackMap strictly to supporting P&L/rate keys (NEVER waterfall deltas) and emit warning!
  const getObs = (k: SaasKey): SaasObs | undefined => {
    const direct = curMap.get(k);
    if (direct) return direct;
    if (periodEvaluated !== "Current" && SUPPORTING_FALLBACK_KEYS.has(k)) {
      const fb = fallbackMap?.get(k);
      if (fb) {
        if (!warnedFallback.has(k)) {
          warnedFallback.add(k);
          warnings.push(`Using static unperiodized "${fb.label}" from companion cell for ${periodEvaluated}.`);
        }
        return fb;
      }
    }
    return undefined;
  };

  const currency = getObs("ENDING_ARR")?.currency ?? getObs("BEGINNING_ARR")?.currency ?? obs[0]?.currency ?? "USD";

  // RT21-16: Tolerance helper with FP ULP floor AND capped relative tolerance (`<= $50K` default so $10B ARR never hides a $1M plug!)
  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const arrTol = (magnitude: number, unitScale: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(magnitude) * 1e-9);
    if (userMat !== undefined) return Math.max(userMat, fpFloor);
    const relTol = Math.min(Math.abs(magnitude) * 1e-4, 50_000);
    return Math.max(1, unitScale >= 1e6 ? 5_000 : unitScale >= 1e3 ? 50 : 1, relTol, fpFloor);
  };

  const begArr = getObs("BEGINNING_ARR");
  const newArr = getObs("NEW_ARR");
  const expArr = getObs("EXPANSION_ARR");
  const contArr = getObs("CONTRACTION_ARR");
  const churnArr = getObs("CHURNED_ARR");
  const netNewArrObs = getObs("NET_NEW_ARR");
  const endArr = getObs("ENDING_ARR");

  const contMag = contArr ? Math.abs(contArr.value) : 0;
  const churnMag = churnArr ? Math.abs(churnArr.value) : 0;
  const newVal = newArr?.value ?? 0;
  const expVal = expArr?.value ?? 0;

  if (begArr) {
    waterfall.push({ sign: "=", label: "Beginning ARR", value: begArr.value, formattedValue: fmtMoney(begArr.value, currency), ref: begArr.ref });
  }
  if (newArr) {
    waterfall.push({ sign: "+", label: "New Logo ARR", value: newVal, formattedValue: fmtMoney(newVal, currency), ref: newArr.ref });
  }
  if (expArr) {
    waterfall.push({ sign: "+", label: "Expansion ARR", value: expVal, formattedValue: fmtMoney(expVal, currency), ref: expArr.ref });
  }
  if (contArr) {
    waterfall.push({ sign: "-", label: "Contraction ARR", value: -contMag, formattedValue: fmtMoney(-contMag, currency), ref: contArr.ref });
  }
  if (churnArr) {
    waterfall.push({ sign: "-", label: "Churned ARR", value: -churnMag, formattedValue: fmtMoney(-churnMag, currency), ref: churnArr.ref });
  }
  if (endArr) {
    waterfall.push({ sign: "=", label: "Ending ARR", value: endArr.value, formattedValue: fmtMoney(endArr.value, currency), ref: endArr.ref });
  }

  // ── Check 1: ARR Waterfall Bridge Identity (fail-closed when a waterfall component has EVAL_ERROR!) ──
  const hasAnyDelta = Boolean(newArr || expArr || contArr || churnArr);
  if (!hasCoreWaterfallError && begArr && endArr && hasAnyDelta) {
    const computedEnd = begArr.value + newVal + expVal - contMag - churnMag;
    const diff = endArr.value - computedEnd;
    const tol = arrTol(Math.max(Math.abs(endArr.value), Math.abs(computedEnd)), endArr.unitScale);
    const refs = [begArr.ref, newArr?.ref, expArr?.ref, contArr?.ref, churnArr?.ref, endArr.ref].filter(
      (r): r is SaasCellRef => Boolean(r),
    );
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "ARR_WATERFALL_BRIDGE",
      title: `ARR Waterfall Bridge (${periodEvaluated})`,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      expectedValue: computedEnd,
      actualValue: endArr.value,
      formattedExpected: fmtMoney(computedEnd, currency),
      formattedActual: fmtMoney(endArr.value, currency),
      detail: ok
        ? `Beginning (${fmtMoney(begArr.value, currency)}) + New (${fmtMoney(newVal, currency)}) + Expansion (${fmtMoney(expVal, currency)}) - Contraction (${fmtMoney(contMag, currency)}) - Churn (${fmtMoney(churnMag, currency)}) = Ending ARR (${fmtMoney(endArr.value, currency)}).`
        : `ARR Waterfall breaks by ${fmtMoney(diff, currency)} — computed Ending ARR ${fmtMoney(computedEnd, currency)} vs reported ${fmtMoney(endArr.value, currency)}. Check missing contraction, sign-flipped churn, or hardcoded Ending ARR plug!`,
      refs,
    });
  }

  // ── Check 2: Net New ARR Tie-Out ──
  const computedNetNew =
    !hasCoreWaterfallError && begArr && endArr
      ? endArr.value - begArr.value
      : !hasCoreWaterfallError && hasAnyDelta
        ? newVal + expVal - contMag - churnMag
        : undefined;
  if (netNewArrObs && computedNetNew !== undefined && !erroredKeysInCur.has("NET_NEW_ARR")) {
    const diff = netNewArrObs.value - computedNetNew;
    const tol = arrTol(Math.max(Math.abs(netNewArrObs.value), Math.abs(computedNetNew)), netNewArrObs.unitScale);
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "NET_NEW_ARR_TIEOUT",
      title: `Net New ARR Identity (${periodEvaluated})`,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      expectedValue: computedNetNew,
      actualValue: netNewArrObs.value,
      formattedExpected: fmtMoney(computedNetNew, currency),
      formattedActual: fmtMoney(netNewArrObs.value, currency),
      detail: ok
        ? `Reported Net New ARR (${fmtMoney(netNewArrObs.value, currency)}) ties exactly to Ending - Beginning ARR.`
        : `Reported Net New ARR (${fmtMoney(netNewArrObs.value, currency)}) diverges from Ending - Beginning ARR (${fmtMoney(computedNetNew, currency)}) by ${fmtMoney(diff, currency)}.`,
      refs: [netNewArrObs.ref, begArr?.ref, endArr?.ref].filter((r): r is SaasCellRef => Boolean(r)),
    });
  }

  // ── Check 3: Multi-Period ARR Roll-Forward (RT21-02: strictly same-granularity consecutive pairs: Q→Q or FY→FY only!) ──
  const slotted = availablePeriods
    .map((p) => ({ period: p, slot: parseRollForwardSlot(p) }))
    .filter((x): x is { period: string; slot: { kind: "Q" | "FY"; index: number; scenario: string } } => x.slot !== null);
  for (const kind of ["Q", "FY"] as const) {
    const byKind = slotted.filter((x) => x.slot.kind === kind).sort((a, b) => a.slot.index - b.slot.index);
    for (let i = 1; i < byKind.length; i++) {
      const prev = byKind[i - 1]!;
      const cur = byKind[i]!;
      if (cur.slot.index !== prev.slot.index + 1) continue;
      if (cur.slot.scenario !== prev.slot.scenario) continue;
      const prevEnd = byPeriod.get(prev.period)?.get("ENDING_ARR");
      const curBeg = byPeriod.get(cur.period)?.get("BEGINNING_ARR");
      if (prevEnd && curBeg) {
        const diff = curBeg.value - prevEnd.value;
        const tol = arrTol(Math.max(Math.abs(prevEnd.value), Math.abs(curBeg.value)), curBeg.unitScale);
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "ARR_ROLLFORWARD",
          title: `ARR Roll-Forward (${prev.period} Ending → ${cur.period} Beginning)`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevEnd.value,
          actualValue: curBeg.value,
          formattedExpected: fmtMoney(prevEnd.value, currency),
          formattedActual: fmtMoney(curBeg.value, currency),
          detail: ok
            ? `${prev.period} Ending ARR (${fmtMoney(prevEnd.value, currency)}) rolls cleanly into ${cur.period} Beginning ARR.`
            : `ARR Roll-Forward break of ${fmtMoney(diff, currency)}: ${prev.period} Ending ARR (${fmtMoney(prevEnd.value, currency)}) != ${cur.period} Beginning ARR (${fmtMoney(curBeg.value, currency)}).`,
          refs: [prevEnd.ref, curBeg.ref].filter((r): r is SaasCellRef => Boolean(r)),
        });
      }
    }
  }

  // ── Check 4 & 5: GRR (Gross Revenue Retention) & NDR (Net Dollar Retention) ──
  const isQuarterly = isQuarterlyPeriod(periodEvaluated);
  const repGrrObs = getObs("REPORTED_GRR");
  const repNdrObs = getObs("REPORTED_NDR");
  const repGrrPct = repGrrObs
    ? normalizeRatePct(repGrrObs.value, repGrrObs.rawIsPercent, repGrrObs.isAlreadyPctPoints)
    : undefined;
  const repNdrPct = repNdrObs
    ? normalizeRatePct(repNdrObs.value, repNdrObs.rawIsPercent, repNdrObs.isAlreadyPctPoints)
    : undefined;

  let computedGrrPct: number | undefined;
  let computedNdrPct: number | undefined;

  if (!hasCoreWaterfallError && begArr && begArr.value > 0 && (contArr || churnArr)) {
    computedGrrPct = ((begArr.value - contMag - churnMag) / begArr.value) * 100;
    const annGrr = isQuarterly ? Math.pow(Math.max(0, computedGrrPct / 100), 4) * 100 : computedGrrPct;
    const grrHealth: SaasMetricHealth =
      annGrr >= 92 ? "STRONG" : annGrr >= 85 ? "HEALTHY" : annGrr >= 78 ? "WATCH" : "ALERT";
    metrics.push({
      id: "KPI-GRR",
      name: isQuarterly ? "Quarterly Gross Revenue Retention (GRR)" : "Gross Revenue Retention (GRR)",
      value: computedGrrPct,
      formattedValue: fmtPct(computedGrrPct),
      reportedValue: repGrrPct,
      formattedReported: repGrrPct !== undefined ? fmtPct(repGrrPct) : undefined,
      status: grrHealth,
      formulaText: "(Beginning ARR - Contraction - Churn) / Beginning ARR",
      benchmarkNote: isQuarterly
        ? `Annualized GRR ~${annGrr.toFixed(1)}% (target >=90% annualized).`
        : grrHealth === "STRONG"
          ? "Best-in-class enterprise durability (>=92% GRR)."
          : grrHealth === "ALERT"
            ? "Elevated annual gross churn (>22%) — inspect cohort logo & seat attrition."
            : "Target >=90% GRR for enterprise B2B SaaS.",
    });
  }

  if (!hasCoreWaterfallError && begArr && begArr.value > 0 && (expArr || contArr || churnArr)) {
    computedNdrPct = ((begArr.value + expVal - contMag - churnMag) / begArr.value) * 100;
    const annNdr = isQuarterly ? Math.pow(Math.max(0, computedNdrPct / 100), 4) * 100 : computedNdrPct;
    const ndrHealth: SaasMetricHealth =
      annNdr >= 120 ? "STRONG" : annNdr >= 105 ? "HEALTHY" : annNdr >= 95 ? "WATCH" : "ALERT";
    metrics.push({
      id: "KPI-NDR",
      name: isQuarterly ? "Quarterly Net Dollar Retention (NDR)" : "Net Dollar Retention (NDR / NRR)",
      value: computedNdrPct,
      formattedValue: fmtPct(computedNdrPct),
      reportedValue: repNdrPct,
      formattedReported: repNdrPct !== undefined ? fmtPct(repNdrPct) : undefined,
      status: ndrHealth,
      formulaText: "(Beginning ARR + Expansion - Contraction - Churn) / Beginning ARR",
      benchmarkNote: isQuarterly
        ? `Annualized NDR ~${annNdr.toFixed(1)}% (healthy benchmark: 105%–120%+ annualized).`
        : ndrHealth === "STRONG"
          ? "Top-decile net expansion (>=120% NDR)."
          : ndrHealth === "ALERT"
            ? "Net shrinking existing cohort (<95% NDR) — expansion fails to offset churn."
            : "Healthy B2B SaaS benchmark: 105%–120%+ NDR.",
    });
  }

  if (repGrrObs && repGrrPct !== undefined) {
    if (repGrrPct > 100.0001 || repGrrPct < -0.0001) {
      pushCheck({
        kind: "GRR_CEILING",
        title: `GRR Mathematical Ceiling Violation (${periodEvaluated})`,
        status: "FAIL",
        severity: "RED",
        expectedValue: 100,
        actualValue: repGrrPct,
        formattedExpected: "<= 100.0%",
        formattedActual: fmtPct(repGrrPct),
        detail: `Reported GRR of ${fmtPct(repGrrPct)} is mathematically impossible (GRR excludes Expansion and MUST be in [0%, 100%]). Likely confused with NDR or includes upsell/expansion.`,
        refs: repGrrObs.ref ? [repGrrObs.ref] : [],
      });
    } else if (computedGrrPct !== undefined) {
      const diffPp = repGrrPct - computedGrrPct;
      const ok = Math.abs(diffPp) <= 0.25;
      pushCheck({
        kind: "GRR_TIEOUT",
        title: `Gross Revenue Retention (GRR) Tie-Out (${periodEvaluated})`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: computedGrrPct,
        actualValue: repGrrPct,
        formattedExpected: fmtPct(computedGrrPct),
        formattedActual: fmtPct(repGrrPct),
        detail: ok
          ? `Reported GRR (${fmtPct(repGrrPct)}) ties to ARR waterfall GRR (${fmtPct(computedGrrPct)}).`
          : `Reported GRR (${fmtPct(repGrrPct)}) differs from computed waterfall GRR (${fmtPct(computedGrrPct)}) by ${diffPp >= 0 ? "+" : ""}${diffPp.toFixed(2)} pp.`,
        refs: [repGrrObs.ref, begArr?.ref, contArr?.ref, churnArr?.ref].filter((r): r is SaasCellRef => Boolean(r)),
      });
    }
  }

  // RT21-07: Detect NDR_NEW_LOGO_CONTAMINATION via BOTH waterfall `(Beg+New+Exp-Cont-Churn)/Beg` AND `End/Beg` (even when Exp/Churn absent or End plugged)!
  if (repNdrObs && repNdrPct !== undefined && begArr && begArr.value > 0 && !hasCoreWaterfallError) {
    const contamWaterfall =
      newVal > 0 && (expArr || contArr || churnArr)
        ? ((begArr.value + newVal + expVal - contMag - churnMag) / begArr.value) * 100
        : undefined;
    const contamEnd = endArr && newVal > 0 ? (endArr.value / begArr.value) * 100 : undefined;
    const trueNdrEst = computedNdrPct ?? (endArr && newVal > 0 ? ((endArr.value - newVal) / begArr.value) * 100 : undefined);
    const ok = computedNdrPct !== undefined && Math.abs(repNdrPct - computedNdrPct) <= 0.25;
    const matchedContam =
      contamWaterfall !== undefined && Math.abs(repNdrPct - contamWaterfall) <= 0.5
        ? contamWaterfall
        : contamEnd !== undefined && Math.abs(repNdrPct - contamEnd) <= 0.5
          ? contamEnd
          : undefined;
    const isNewLogoContam =
      !ok &&
      matchedContam !== undefined &&
      trueNdrEst !== undefined &&
      newVal > 0 &&
      Math.abs(matchedContam - trueNdrEst) > 0.5;

    if (isNewLogoContam) {
      pushCheck({
        kind: "NDR_NEW_LOGO_CONTAMINATION",
        title: `NDR / NRR Contaminated by New Logo ARR (${periodEvaluated})`,
        status: "FAIL",
        severity: "RED",
        expectedValue: trueNdrEst,
        actualValue: repNdrPct,
        formattedExpected: fmtPct(trueNdrEst),
        formattedActual: fmtPct(repNdrPct),
        detail: `CRITICAL VC/PE RED FLAG: Reported NDR (${fmtPct(repNdrPct)}) equals New-Logo-inclusive Ending ARR / Beginning ARR (${fmtPct(matchedContam)}), illegally including ${fmtMoney(newVal, currency)} of New Logo ARR! True existing-cohort NDR is ${fmtPct(trueNdrEst)}.`,
        refs: [repNdrObs.ref, begArr.ref, newArr?.ref, expArr?.ref, endArr?.ref].filter(
          (r): r is SaasCellRef => Boolean(r),
        ),
      });
    } else if (computedNdrPct !== undefined) {
      const diffPp = repNdrPct - computedNdrPct;
      pushCheck({
        kind: "NDR_TIEOUT",
        title: `Net Dollar Retention (NDR) Tie-Out (${periodEvaluated})`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: computedNdrPct,
        actualValue: repNdrPct,
        formattedExpected: fmtPct(computedNdrPct),
        formattedActual: fmtPct(repNdrPct),
        detail: ok
          ? `Reported NDR (${fmtPct(repNdrPct)}) ties to existing-cohort waterfall NDR (${fmtPct(computedNdrPct)}).`
          : `Reported NDR (${fmtPct(repNdrPct)}) diverges from computed waterfall NDR (${fmtPct(computedNdrPct)}) by ${diffPp >= 0 ? "+" : ""}${diffPp.toFixed(2)} pp.`,
        refs: [repNdrObs.ref, begArr.ref, expArr?.ref, contArr?.ref, churnArr?.ref].filter(
          (r): r is SaasCellRef => Boolean(r),
        ),
      });
    }
  }

  // ── Check 6: GRR <= NDR Ordering Proof ──
  if (repGrrPct !== undefined && repNdrPct !== undefined && repGrrPct > repNdrPct + 0.05) {
    pushCheck({
      kind: "GRR_LEQ_NDR",
      title: `GRR Exceeds NDR Violation (${periodEvaluated})`,
      status: "FAIL",
      severity: "RED",
      expectedValue: repNdrPct,
      actualValue: repGrrPct,
      formattedExpected: `GRR <= ${fmtPct(repNdrPct)}`,
      formattedActual: `GRR ${fmtPct(repGrrPct)}`,
      detail: `Reported GRR (${fmtPct(repGrrPct)}) exceeds Reported NDR (${fmtPct(repNdrPct)}) — impossible unless Expansion ARR is negative.`,
      refs: [repGrrObs?.ref, repNdrObs?.ref].filter((r): r is SaasCellRef => Boolean(r)),
    });
  }

  // ── Check 7: Customer Logo Waterfall, Ceiling & Logo Retention ──
  const begCust = getObs("BEGINNING_CUSTOMERS");
  const newCust = getObs("NEW_CUSTOMERS");
  const churnCust = getObs("CHURNED_CUSTOMERS");
  const endCust = getObs("ENDING_CUSTOMERS");
  const repLogoRetObs = getObs("REPORTED_LOGO_RETENTION");
  const repLogoRet = repLogoRetObs
    ? normalizeRatePct(repLogoRetObs.value, repLogoRetObs.rawIsPercent, repLogoRetObs.isAlreadyPctPoints)
    : undefined;

  if (begCust && endCust && (newCust || churnCust)) {
    const cCh = churnCust ? Math.abs(churnCust.value) : 0;
    const cNew = newCust?.value ?? 0;
    const compEndC = begCust.value + cNew - cCh;
    const ok = Math.abs(endCust.value - compEndC) <= 0.5;
    pushCheck({
      kind: "LOGO_WATERFALL",
      title: `Customer Logo Waterfall (${periodEvaluated})`,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      expectedValue: compEndC,
      actualValue: endCust.value,
      formattedExpected: `${Math.round(compEndC)} logos`,
      formattedActual: `${Math.round(endCust.value)} logos`,
      detail: ok
        ? `Beginning (${begCust.value}) + New (${cNew}) - Churned (${cCh}) = Ending (${endCust.value}) customers.`
        : `Logo bridge breaks: computed ${compEndC} vs reported ${endCust.value} ending customers.`,
      refs: [begCust.ref, newCust?.ref, churnCust?.ref, endCust.ref].filter((r): r is SaasCellRef => Boolean(r)),
    });
  }

  // RT21-07: Hard mathematical ceiling for Gross Logo Retention (MUST be in [0%, 100%]!)
  if (repLogoRetObs && repLogoRet !== undefined && (repLogoRet > 100.0001 || repLogoRet < -0.0001)) {
    pushCheck({
      kind: "LOGO_RETENTION_CEILING",
      title: `Gross Logo Retention Ceiling Violation (${periodEvaluated})`,
      status: "FAIL",
      severity: "RED",
      expectedValue: 100,
      actualValue: repLogoRet,
      formattedExpected: "<= 100.0%",
      formattedActual: fmtPct(repLogoRet),
      detail: `Reported Gross Logo Retention (${fmtPct(repLogoRet)}) is mathematically impossible — gross logo retention cannot exceed 100% or drop below 0%.`,
      refs: repLogoRetObs.ref ? [repLogoRetObs.ref] : [],
    });
  } else if (begCust && begCust.value > 0 && churnCust) {
    const compLogoRet = ((begCust.value - Math.abs(churnCust.value)) / begCust.value) * 100;
    metrics.push({
      id: "KPI-LOGO-RET",
      name: "Gross Logo Retention",
      value: compLogoRet,
      formattedValue: fmtPct(compLogoRet),
      reportedValue: repLogoRet,
      formattedReported: repLogoRet !== undefined ? fmtPct(repLogoRet) : undefined,
      status: compLogoRet >= 92 ? "STRONG" : compLogoRet >= 85 ? "HEALTHY" : compLogoRet >= 78 ? "WATCH" : "ALERT",
      formulaText: "(Beginning Logos - Churned Logos) / Beginning Logos",
      benchmarkNote: "Enterprise logo retention benchmark: >=90%.",
    });
    if (repLogoRetObs && repLogoRet !== undefined) {
      const ok = Math.abs(repLogoRet - compLogoRet) <= 0.3;
      pushCheck({
        kind: "LOGO_RETENTION_TIEOUT",
        title: `Gross Logo Retention Tie-Out (${periodEvaluated})`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: compLogoRet,
        actualValue: repLogoRet,
        formattedExpected: fmtPct(compLogoRet),
        formattedActual: fmtPct(repLogoRet),
        detail: ok
          ? `Reported Logo Retention (${fmtPct(repLogoRet)}) matches computed logo waterfall (${fmtPct(compLogoRet)}).`
          : `Reported Logo Retention (${fmtPct(repLogoRet)}) differs from computed (${fmtPct(compLogoRet)}).`,
        refs: [repLogoRetObs.ref, begCust.ref, churnCust.ref].filter((r): r is SaasCellRef => Boolean(r)),
      });
    }
  }

  // ── Check 8: SaaS Unit Economics (GM-Adjusted CAC Payback, Magic Number, Annualized LTV:CAC) ──
  const smObs = getObs("SALES_AND_MARKETING");
  const gmObs = getObs("GROSS_MARGIN_PCT");
  const revObs = getObs("REVENUE");
  const cogsObs = getObs("COGS");

  let gmDecimal: number | undefined;
  if (gmObs) {
    const gmPct = normalizeRatePct(gmObs.value, gmObs.rawIsPercent, gmObs.isAlreadyPctPoints);
    if (gmPct > 0 && gmPct <= 100) gmDecimal = gmPct / 100;
  } else if (revObs && cogsObs && revObs.value > 0) {
    const gm = (revObs.value - Math.abs(cogsObs.value)) / revObs.value;
    if (gm > 0 && gm <= 1) gmDecimal = gm;
  }

  // ARR Growth % (RT21-02: label QoQ vs YoY honestly!)
  if (!hasCoreWaterfallError && begArr && endArr && begArr.value > 0) {
    const arrGrowthPct = ((endArr.value - begArr.value) / begArr.value) * 100;
    const annGrowth = isQuarterly ? (Math.pow(Math.max(0, 1 + arrGrowthPct / 100), 4) - 1) * 100 : arrGrowthPct;
    metrics.push({
      id: "KPI-ARR-GROWTH",
      name: isQuarterly ? "QoQ ARR Growth Rate" : "ARR Growth Rate",
      value: arrGrowthPct,
      formattedValue: fmtPct(arrGrowthPct),
      status: annGrowth >= 40 ? "STRONG" : annGrowth >= 20 ? "HEALTHY" : annGrowth >= 5 ? "WATCH" : "ALERT",
      formulaText: "(Ending ARR - Beginning ARR) / Beginning ARR",
      benchmarkNote: isQuarterly
        ? `Annualized ARR growth ~${annGrowth.toFixed(1)}% (growth SaaS target >=25–40% YoY).`
        : "Growth SaaS benchmark: >=25–40% YoY ARR growth.",
    });
  }

  const smMag = smObs ? Math.abs(smObs.value) : 0;
  const grossNewArr = newVal + expVal;
  const repPaybackObs = getObs("REPORTED_CAC_PAYBACK");
  const repMagicObs = getObs("REPORTED_MAGIC_NUMBER");
  const repLtvCacObs = getObs("REPORTED_LTV_CAC");

  // CAC Payback (Months) = S&M / ((Gross New ARR / 12) * Gross Margin)
  if (!hasCoreWaterfallError && smObs && smMag > 0 && grossNewArr > 0 && gmDecimal !== undefined && gmDecimal > 0) {
    const gmAdjPayback = smMag / ((grossNewArr / 12) * gmDecimal);
    const unadjPayback = smMag / (grossNewArr / 12);
    const pbHealth: SaasMetricHealth =
      gmAdjPayback <= 12 ? "STRONG" : gmAdjPayback <= 18 ? "HEALTHY" : gmAdjPayback <= 24 ? "WATCH" : "ALERT";
    metrics.push({
      id: "KPI-CAC-PAYBACK",
      name: "CAC Payback (GM-Adjusted)",
      value: gmAdjPayback,
      formattedValue: `${gmAdjPayback.toFixed(1)} mo`,
      reportedValue: repPaybackObs?.value,
      formattedReported: repPaybackObs ? `${repPaybackObs.value.toFixed(1)} mo` : undefined,
      status: pbHealth,
      formulaText: `S&M / ((New+Exp ARR / 12) × ${(gmDecimal * 100).toFixed(1)}% GM)`,
      benchmarkNote:
        pbHealth === "ALERT"
          ? "Payback >24 months — unit economics strained."
          : "Institutional SaaS target: <=18 months GM-adjusted.",
    });

    if (repPaybackObs) {
      const ok = Math.abs(repPaybackObs.value - gmAdjPayback) <= Math.max(0.5, gmAdjPayback * 0.03);
      const omittedGm =
        !ok && gmDecimal < 0.95 && Math.abs(repPaybackObs.value - unadjPayback) <= Math.max(0.5, unadjPayback * 0.04);
      if (omittedGm) {
        pushCheck({
          kind: "CAC_PAYBACK_GM_OMISSION",
          title: `CAC Payback Omits Gross Margin (${periodEvaluated})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: gmAdjPayback,
          actualValue: repPaybackObs.value,
          formattedExpected: `${gmAdjPayback.toFixed(1)} mo`,
          formattedActual: `${repPaybackObs.value.toFixed(1)} mo`,
          detail: `Reported CAC Payback (${repPaybackObs.value.toFixed(1)} mo) matches unadjusted S&M/(New+Exp ARR/12) = ${unadjPayback.toFixed(1)} mo, omitting ${(gmDecimal * 100).toFixed(1)}% Gross Margin! True GM-adjusted CAC Payback is ${gmAdjPayback.toFixed(1)} months.`,
          refs: [repPaybackObs.ref, smObs.ref, gmObs?.ref].filter((r): r is SaasCellRef => Boolean(r)),
        });
      } else {
        pushCheck({
          kind: "CAC_PAYBACK_TIEOUT",
          title: `CAC Payback Period Tie-Out (${periodEvaluated})`,
          status: ok ? "PASS" : "WARNING",
          severity: ok ? "GREEN" : "AMBER",
          expectedValue: gmAdjPayback,
          actualValue: repPaybackObs.value,
          formattedExpected: `${gmAdjPayback.toFixed(1)} mo`,
          formattedActual: `${repPaybackObs.value.toFixed(1)} mo`,
          detail: ok
            ? `Reported CAC Payback (${repPaybackObs.value.toFixed(1)} mo) ties to GM-adjusted payback (${gmAdjPayback.toFixed(1)} mo).`
            : `Reported CAC Payback (${repPaybackObs.value.toFixed(1)} mo) differs from GM-adjusted payback (${gmAdjPayback.toFixed(1)} mo) — confirm whether New-Only vs New+Expansion ARR or lagged S&M was used.`,
          refs: [repPaybackObs.ref, smObs.ref].filter((r): r is SaasCellRef => Boolean(r)),
        });
      }
    }
  }

  // RT21-02: SaaS Magic Number = Net New ARR / S&M (Net New ARR is ALREADY annualized — NEVER multiply ΔARR by 4!)
  if (smObs && smMag > 0 && computedNetNew !== undefined) {
    const magic = computedNetNew / smMag;
    const magHealth: SaasMetricHealth = magic >= 1.0 ? "STRONG" : magic >= 0.75 ? "HEALTHY" : magic >= 0.5 ? "WATCH" : "ALERT";
    metrics.push({
      id: "KPI-MAGIC",
      name: "SaaS Magic Number",
      value: magic,
      formattedValue: `${magic.toFixed(2)}x`,
      reportedValue: repMagicObs?.value,
      formattedReported: repMagicObs ? `${repMagicObs.value.toFixed(2)}x` : undefined,
      status: magHealth,
      formulaText: "Net New ARR / S&M",
      benchmarkNote: "Efficient GTM engine target: >=0.75x (scale aggressively >=1.0x).",
    });
    if (repMagicObs) {
      const ok = Math.abs(repMagicObs.value - magic) <= 0.05;
      pushCheck({
        kind: "MAGIC_NUMBER_TIEOUT",
        title: `SaaS Magic Number Tie-Out (${periodEvaluated})`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: magic,
        actualValue: repMagicObs.value,
        formattedExpected: `${magic.toFixed(2)}x`,
        formattedActual: `${repMagicObs.value.toFixed(2)}x`,
        detail: ok
          ? `Reported Magic Number (${repMagicObs.value.toFixed(2)}x) ties to Net New ARR / S&M (${magic.toFixed(2)}x).`
          : `Reported Magic Number (${repMagicObs.value.toFixed(2)}x) diverges from computed ${magic.toFixed(2)}x.`,
        refs: [repMagicObs.ref, smObs.ref].filter((r): r is SaasCellRef => Boolean(r)),
      });
    }
  }

  // RT21-02: Implied LTV:CAC annualizes quarterly gross churn (`1 - (1 - qChurn)^4`) so Q4 never inflates 5x!
  if (
    !hasCoreWaterfallError &&
    smObs &&
    smMag > 0 &&
    grossNewArr > 0 &&
    gmDecimal !== undefined &&
    computedGrrPct !== undefined &&
    computedGrrPct < 99.9
  ) {
    const periodChurnDec = Math.max(0.001, 1 - computedGrrPct / 100);
    const annualGrossChurnDec = isQuarterly ? Math.max(0.001, 1 - Math.pow(1 - Math.min(0.999, periodChurnDec), 4)) : periodChurnDec;
    const ltvCac = (grossNewArr * gmDecimal) / (annualGrossChurnDec * smMag);
    const lcHealth: SaasMetricHealth = ltvCac >= 5.0 ? "STRONG" : ltvCac >= 3.0 ? "HEALTHY" : ltvCac >= 2.0 ? "WATCH" : "ALERT";
    metrics.push({
      id: "KPI-LTV-CAC",
      name: "Implied LTV : CAC",
      value: ltvCac,
      formattedValue: `${ltvCac.toFixed(1)}x`,
      reportedValue: repLtvCacObs?.value,
      formattedReported: repLtvCacObs ? `${repLtvCacObs.value.toFixed(1)}x` : undefined,
      status: lcHealth,
      formulaText: isQuarterly
        ? "(New+Exp ARR × GM% / Annualized Gross Churn) / S&M"
        : "(New+Exp ARR × GM% / Annual Gross Churn) / S&M",
      benchmarkNote: "Institutional SaaS unit economics floor: >=3.0x LTV:CAC.",
    });
    if (repLtvCacObs) {
      const ok = Math.abs(repLtvCacObs.value - ltvCac) <= Math.max(0.3, ltvCac * 0.08);
      pushCheck({
        kind: "LTV_CAC_TIEOUT",
        title: `LTV:CAC Ratio Tie-Out (${periodEvaluated})`,
        status: ok ? "PASS" : "WARNING",
        severity: ok ? "GREEN" : "AMBER",
        expectedValue: ltvCac,
        actualValue: repLtvCacObs.value,
        formattedExpected: `${ltvCac.toFixed(1)}x`,
        formattedActual: `${repLtvCacObs.value.toFixed(1)}x`,
        detail: ok
          ? `Reported LTV:CAC (${repLtvCacObs.value.toFixed(1)}x) aligns with implied waterfall LTV:CAC (${ltvCac.toFixed(1)}x).`
          : `Reported LTV:CAC (${repLtvCacObs.value.toFixed(1)}x) differs from waterfall implied LTV:CAC (${ltvCac.toFixed(1)}x) — verify churn rate & gross margin assumptions.`,
        refs: [repLtvCacObs.ref, smObs.ref].filter((r): r is SaasCellRef => Boolean(r)),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const hasMetricIssue = metrics.some((m) => m.status === "ALERT" || m.status === "WATCH");
  // RT21-08: Never return PASS when 0 deterministic tie-out checks ran!
  const overallStatus: SaasCohortAuditReport["overallStatus"] =
    checks.length === 0
      ? hasMetricIssue
        ? "WARNING"
        : "INCOMPLETE"
      : failCount > 0
        ? "FAIL"
        : warningCount > 0
          ? "WARNING"
          : "PASS";

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    periodEvaluated,
    availablePeriods,
    currency,
    overallStatus,
    waterfall,
    metrics,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

/** RT21-17: Escape pipes, newlines, angle brackets & backticks cleanly in Markdown cells. */
function mdEsc(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`")
    .trim();
}

export function buildSaasAuditMemoMarkdown(
  report: SaasCohortAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [
    `# Crossfoot SaaS ARR Waterfall, Retention & Unit Economics Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Source:** ${mdEsc(report.sourceName)}`,
    `- **Period Evaluated:** ${mdEsc(report.periodEvaluated)} (${report.currency})`,
    `- **Audit Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
  ];
  if (engagement?.clientName) lines.push(`- **Client / Target:** ${mdEsc(engagement.clientName)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdEsc(engagement.preparedBy)}`);
  lines.push(``);

  if (report.waterfall.length > 0) {
    lines.push(`## ARR Waterfall Bridge`, ``, `| Sign | Component | Amount | Cell |`, `| :---: | --- | ---: | --- |`);
    for (const w of report.waterfall) {
      lines.push(
        `| ${w.sign} | ${mdEsc(w.label)} | ${mdEsc(w.formattedValue)} | ${w.ref ? `${mdEsc(w.ref.sheet)}!${w.ref.address}` : "—"} |`,
      );
    }
    lines.push(``);
  }

  if (report.metrics.length > 0) {
    lines.push(
      `## SaaS Retention & Unit Economics Benchmarks`,
      ``,
      `| Metric | Computed | Reported | Health | Formula |`,
      `| --- | ---: | ---: | :---: | --- |`,
    );
    for (const m of report.metrics) {
      lines.push(
        `| ${mdEsc(m.name)} | **${mdEsc(m.formattedValue)}** | ${mdEsc(m.formattedReported ?? "—")} | **${m.status}** | ${mdEsc(m.formulaText)} |`,
      );
    }
    lines.push(``);
  }

  if (report.checks.length > 0) {
    lines.push(
      `## Deterministic Audit Tie-Outs`,
      ``,
      `| ID | Check | Expected | Actual | Status | Cells | Detail |`,
      `| --- | --- | ---: | ---: | :---: | --- | --- |`,
    );
    for (const c of report.checks) {
      const cells = c.refs.length > 0 ? c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") : "—";
      lines.push(
        `| ${c.id} | ${mdEsc(c.title)} | ${mdEsc(c.formattedExpected ?? "—")} | ${mdEsc(c.formattedActual ?? "—")} | **${c.status}** | ${mdEsc(cells)} | ${mdEsc(c.detail)} |`,
      );
    }
    lines.push(``);
  }

  if (report.warnings.length > 0) {
    lines.push(`## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${mdEsc(w)}`);
    lines.push(``);
  }
  return lines.join("\n");
}

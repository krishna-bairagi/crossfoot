/**
 * Crossfoot v2.7.0 — Working Capital Efficiency (DSO/DIO/DPO/CCC), Free Cash Flow Quality & SaaS/LBO KPI Benchmark Engine!
 *
 * Hardened through Round 17 Red-Team (`RT17-05`..`RT17-12`, `RT17-20`):
 *  - RT17-05: SaaS Burn Multiple uses sequential same-granularity Net New ARR (`Q{k} -> prior Q`, `H{k} -> prior H`, `FY -> prior FY`) with unannualized period burn!
 *  - RT17-06: Detects credit-negative Balance Sheet convention (`AP < 0`, `CurLiab < 0`, `Equity < 0`) so DPO/CCC/ROE compute cleanly; warns when Equity is genuinely negative!
 *  - RT17-07: Tracks `EVAL_ERROR` cells (emits explicit warnings and blocks NWC when Cash/ST Debt errored instead of defaulting to $0!).
 *  - RT17-08: Exact period day-count for `3M`/`6M`/`9M`/`12M`/`Q`/`H`/`FY`, and warns on ambiguous `YTD` periods!
 *  - RT17-09: Preserves observed currency symbol (`€`/`£`/`¥`/`$`) and blocks/warns on mixed-currency ratios!
 *  - RT17-10: Scores PDF vs XLSX by matched core KPI concepts (not raw row count) so non-financial XLSX tabs never shadow complete PDF financials!
 *  - RT17-11: Drops bare `notes payable` from ST Debt and guards `STDebt <= |CurLiab|`!
 *  - RT17-12: Expanded unit-scale regex (`$000s`/`$mm`), prioritizes Actuals over Budget & `Total ...` over partial lines, supports `Property, Plant and Equipment`!
 *  - RT17-20: Notes `(ending)` Assets/Equity on ROA/ROE and warns when EBITDA <= 0 omits FCF/EBITDA Conversion!
 */

import { hasExplicitPeriod, normalizeFinancialLabel, normalizePeriodKey } from "./accounting.ts";
import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export type KpiHealthStatus = "STRONG" | "HEALTHY" | "WATCH" | "ALERT";

export interface KpiBenchmarkMetric {
  id: string;
  category: "WORKING_CAPITAL" | "CASH_QUALITY" | "RETURNS_SAAS";
  name: string;
  period: string;
  value: number;
  unit: "days" | "%" | "$" | "x" | "pts";
  formattedValue: string;
  formulaText: string;
  status: KpiHealthStatus;
  severity: AuditSeverity;
  benchmarkNote: string;
}

export interface KpiBenchmarkReport {
  sourceName: string;
  evaluatedAtIso: string;
  periodEvaluated: string;
  availablePeriods: string[];
  metrics: KpiBenchmarkMetric[];
  alertCount: number;
  watchCount: number;
  healthyCount: number;
  warnings: string[];
}

function periodRecencyRank(pKey: string): number {
  const mFy = /^(?:FY|YTD)_(\d{4})$/i.exec(pKey);
  if (mFy) return Number(mFy[1]) * 100 + (pKey.startsWith("YTD_") ? 85 : 99);
  const mM = /^M(\d+)_(\d{4})$/i.exec(pKey);
  if (mM) return Number(mM[2]) * 100 + Number(mM[1]) * 7;
  const mQ = /^Q([1-4])_(\d{4})$/i.exec(pKey);
  if (mQ) return Number(mQ[2]) * 100 + Number(mQ[1]) * 10;
  const mH = /^H([1-2])_(\d{4})$/i.exec(pKey);
  if (mH) return Number(mH[2]) * 100 + Number(mH[1]) * 25;
  const mY = /(?:^|[^0-9])(19\d{2}|20\d{2})(?:$|[^0-9])/.exec(pKey);
  if (mY) return Number(mY[1]) * 100 + 50;
  return 0;
}

/** RT17-08: Exact period day-count (`Q`=91.25, `H`=182.5, `3M`/`6M`/`9M`/`12M`, `FY`=365; flags ambiguous `YTD`). */
function daysInPeriodKey(pKey: string): { days: number; ambiguousYtd: boolean } {
  if (/^Q[1-4]_/i.test(pKey)) return { days: 91.25, ambiguousYtd: false };
  if (/^H[1-2]_/i.test(pKey)) return { days: 182.5, ambiguousYtd: false };
  const mM = /^M(\d+)_/i.exec(pKey);
  if (mM) return { days: (365 * Number(mM[1])) / 12, ambiguousYtd: false };
  if (/^YTD_/i.test(pKey)) return { days: 365, ambiguousYtd: true };
  return { days: 365, ambiguousYtd: false };
}

/** Prior YoY comparable period key (`FY_2025 -> FY_2024`, `Q4_2025 -> Q4_2024`, `M9_2025 -> M9_2024`). */
function priorYearPeriodKey(pKey: string): string | null {
  const mFy = /^FY_(\d{4})$/i.exec(pKey);
  if (mFy) return `FY_${Number(mFy[1]) - 1}`;
  const mQ = /^Q([1-4])_(\d{4})$/i.exec(pKey);
  if (mQ) return `Q${mQ[1]}_${Number(mQ[2]) - 1}`;
  const mH = /^H([1-2])_(\d{4})$/i.exec(pKey);
  if (mH) return `H${mH[1]}_${Number(mH[2]) - 1}`;
  const mM = /^M(\d+)_(\d{4})$/i.exec(pKey);
  if (mM) return `M${mM[1]}_${Number(mM[2]) - 1}`;
  return null;
}

/** RT17-05: Sequential prior same-granularity period for Burn Multiple (`Q4_2025 -> Q3_2025`, `Q1_2025 -> Q4_2024`, `H2_2025 -> H1_2025`, `FY_2025 -> FY_2024`). */
function sequentialPriorPeriodKey(pKey: string): string | null {
  const mQ = /^Q([1-4])_(\d{4})$/i.exec(pKey);
  if (mQ) {
    const q = Number(mQ[1]);
    const y = Number(mQ[2]);
    return q === 1 ? `Q4_${y - 1}` : `Q${q - 1}_${y}`;
  }
  const mH = /^H([1-2])_(\d{4})$/i.exec(pKey);
  if (mH) {
    const h = Number(mH[1]);
    const y = Number(mH[2]);
    return h === 1 ? `H2_${y - 1}` : `H1_${y}`;
  }
  const mFy = /^FY_(\d{4})$/i.exec(pKey);
  if (mFy) return `FY_${Number(mFy[1]) - 1}`;
  return null;
}

/** RT17-12: Expanded sheet unit-scale detector (`$000s`, `000's`, `$mm`, `in millions`, `in thousands`, `$B`). */
function detectSheetUnitScale(sheetName: string, bannerTexts: string[]): bigint {
  const combined = `${sheetName} ${bannerTexts.join(" ")}`.toLowerCase();
  if (/\(\s*(?:in\s*)?(?:\$|€|£|usd\s*)?b(?:illions?|n)?\s*\)|\bin\s+billions\b/.test(combined)) return 1_000_000_000n;
  if (/\(\s*(?:in\s*)?(?:\$|€|£|usd\s*)?(?:m(?:illions?|m)?|in\s+millions)\s*\)|\bin\s+millions\b/.test(combined)) {
    return 1_000_000n;
  }
  if (
    /\(\s*(?:in\s*)?(?:\$|€|£|usd\s*)?(?:k|000'?s)\s*\)|\(\s*(?:in\s*)?thousands?\s*\)|\bin\s+(?:\$?000'?s|thousands)\b/.test(
      combined,
    )
  ) {
    return 1_000n;
  }
  return 1n;
}

function numberToExactMicro(val: number): bigint | null {
  if (!Number.isFinite(val) || Math.abs(val) >= 1e24) return null;
  if (Math.abs(val) < 1e15) {
    const whole = Math.trunc(val);
    const fracMicro = Math.round((val - whole) * 1_000_000);
    return BigInt(whole) * DECIMAL_SCALE + BigInt(fracMicro);
  }
  const str = val.toFixed(0);
  return /^-?\d+$/.test(str) ? BigInt(str) * DECIMAL_SCALE : null;
}

/** RT17-09: Currency-aware money formatter (`€`, `£`, `¥`, `$`). */
function currencySymbol(code?: string): string {
  if (!code || code === "USD") return "$";
  if (code === "EUR") return "€";
  if (code === "GBP") return "£";
  if (code === "JPY") return "¥";
  return `${code} `;
}

function fmtMoneyVal(n: number, currency?: string): string {
  if (!Number.isFinite(n)) return "N/A";
  const sym = currencySymbol(currency);
  const abs = Math.abs(n);
  if (abs < 0.005) return `${sym}0`;
  const sign = n < 0 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

interface KpiLineObs {
  label: string;
  normLabel: string;
  periodRaw: string;
  periodKey: string;
  valueNum: number;
  currency?: string;
  isBudgetSheet?: boolean;
  hasEvalError?: boolean;
}

function countMatchedCoreConcepts(obs: KpiLineObs[]): number {
  const concepts = new Set<string>();
  for (const o of obs) {
    if (o.hasEvalError) continue;
    const n = o.normLabel;
    if (/\brevenue\b|\bsales\b/.test(n) && !/\bcost of\b/.test(n)) concepts.add("rev");
    if (/\bcost of (?:revenue|goods|sales)\b|\bcogs\b/.test(n)) concepts.add("cogs");
    if (/\baccounts receivable\b|\btrade receivable\b/.test(n)) concepts.add("ar");
    if (/\binventor/.test(n)) concepts.add("inv");
    if (/\baccounts payable\b|\btrade payable\b/.test(n)) concepts.add("ap");
    if (/\boperating cash flow\b|\bcash (?:flow )?from operating\b|\bnet cash (?:provided by|used in) operating\b/.test(n)) {
      concepts.add("cfo");
    }
    if (/\bcapital expenditure|\bcapex\b|\bproperty(?:,)? plant and equipment\b|\bproperty and equipment\b/.test(n)) {
      concepts.add("capex");
    }
    if (/\btotal assets\b/.test(n)) concepts.add("assets");
    if (/\btotal (?:stockholders |shareholders )?equity\b/.test(n)) concepts.add("equity");
    if (/\bnet income\b|\bnet loss\b/.test(n)) concepts.add("ni");
  }
  return concepts.size;
}

function extractObs(input: {
  pdfModel?: PdfExtractionResult;
  xlsxModel?: XlsxWorkbookModel;
}): { obs: KpiLineObs[]; sourceName: string; warnings: string[] } {
  const warnings: string[] = [];
  const pdfObs: KpiLineObs[] = [];
  if (input.pdfModel) {
    if (input.pdfModel.isScannedOrLowText) {
      warnings.push("PDF appears scanned or low-text — KPI benchmarks may be incomplete.");
    }
    for (const c of input.pdfModel.allNumericCells) {
      if (c.parsed.isPercent || c.parsed.isBps) continue;
      const periodRaw = c.colHeader.trim();
      if (!hasExplicitPeriod(periodRaw)) continue;
      const periodKey = normalizePeriodKey(periodRaw);
      const normLabel = normalizeFinancialLabel(c.rowLabel);
      if (!periodKey || !normLabel) continue;
      const num = Number(c.parsed.valueMicro) / Number(DECIMAL_SCALE);
      if (!Number.isFinite(num)) continue;
      pdfObs.push({
        label: c.rowLabel.trim(),
        normLabel,
        periodRaw,
        periodKey,
        valueNum: num,
        currency: c.parsed.currency,
      });
    }
  }

  const xlsxObs: KpiLineObs[] = [];
  const xlsxWarnings: string[] = [];
  if (input.xlsxModel) {
    const sheetScales = new Map<string, bigint>();
    for (const sh of input.xlsxModel.sheets) {
      if (sh.hidden || sh.name.startsWith("_Crossfoot_")) continue;
      const banners: string[] = [];
      for (const c of sh.cells.values()) {
        if (c.row <= 4 && typeof c.cachedValue === "string") banners.push(c.cachedValue);
      }
      sheetScales.set(sh.name, detectSheetUnitScale(sh.name, banners));
    }
    const applyNorm = new Set(sheetScales.values()).size > 1;
    if (applyNorm) {
      xlsxWarnings.push("Detected mixed sheet unit scales (e.g. $M vs $000s) — normalized cross-sheet KPI inputs to base dollars.");
    }
    for (const sh of input.xlsxModel.sheets) {
      if (sh.hidden || sh.name.startsWith("_Crossfoot_")) continue;
      const scale = applyNorm ? Number(sheetScales.get(sh.name) ?? 1n) : 1;
      // RT17-12: Flag Budget/Forecast/Plan sheets so Actuals tabs ALWAYS take priority!
      const isBudgetSheet = /\b(budget|forecast|plan|target|projection)\b/i.test(sh.name);
      for (const c of sh.cells.values()) {
        if (c.isDateFmt || c.isPercentFmt) continue;
        if (!c.rowLabel || !c.colHeader) continue;
        const periodRaw = c.colHeader.trim();
        if (!hasExplicitPeriod(periodRaw)) continue;
        const periodKey = normalizePeriodKey(periodRaw);
        const normLabel = normalizeFinancialLabel(c.rowLabel);
        if (!periodKey || !normLabel) continue;
        // RT17-07: Track EVAL_ERROR cells instead of silently dropping them!
        if (c.staleCheckStatus === "EVAL_ERROR") {
          xlsxObs.push({
            label: c.rowLabel.trim(),
            normLabel,
            periodRaw,
            periodKey,
            valueNum: NaN,
            isBudgetSheet,
            hasEvalError: true,
          });
          continue;
        }
        const val =
          typeof c.evaluatedValue === "number" && Number.isFinite(c.evaluatedValue)
            ? c.evaluatedValue
            : typeof c.cachedValue === "number" && Number.isFinite(c.cachedValue)
              ? c.cachedValue
              : undefined;
        if (val === undefined) continue;
        const micro = numberToExactMicro(val);
        if (micro === null) continue;
        xlsxObs.push({
          label: c.rowLabel.trim(),
          normLabel,
          periodRaw,
          periodKey,
          valueNum: (Number(micro) / Number(DECIMAL_SCALE)) * scale,
          isBudgetSheet,
        });
      }
    }
  }

  // RT17-10: Score by distinct matched financial KPI concepts (never pick sparse non-financial XLSX over full financial PDF!)
  const pdfScore = countMatchedCoreConcepts(pdfObs);
  const xlsxScore = countMatchedCoreConcepts(xlsxObs);
  if (xlsxScore >= pdfScore && (xlsxScore > 0 || (pdfScore === 0 && xlsxObs.length > 0)) && input.xlsxModel) {
    return { obs: xlsxObs, sourceName: input.xlsxModel.fileName, warnings: [...warnings, ...xlsxWarnings] };
  }
  if (pdfObs.length > 0 && input.pdfModel) {
    return { obs: pdfObs, sourceName: input.pdfModel.fileName, warnings };
  }
  return {
    obs: [],
    sourceName: input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "document",
    warnings: [...warnings, ...xlsxWarnings],
  };
}

/** RT17-12: Prefer Actuals sheets over Budget sheets, exact labels before broad, and `Total ...` over partial sub-lines! */
function findMetric(
  lines: KpiLineObs[],
  exactRe: RegExp,
  broadRe: RegExp,
  excludeRe?: RegExp,
): KpiLineObs | undefined {
  const valid = lines.filter((l) => (!excludeRe || !excludeRe.test(l.normLabel)));
  const passes: Array<(l: KpiLineObs) => boolean> = [
    (l) => !l.isBudgetSheet && exactRe.test(l.normLabel),
    (l) => !l.isBudgetSheet && /\btotal\b/.test(l.normLabel) && broadRe.test(l.normLabel),
    (l) => !l.isBudgetSheet && broadRe.test(l.normLabel),
    (l) => exactRe.test(l.normLabel),
    (l) => /\btotal\b/.test(l.normLabel) && broadRe.test(l.normLabel),
    (l) => broadRe.test(l.normLabel),
  ];
  for (const pred of passes) {
    const hit = valid.find(pred);
    if (hit) return hit;
  }
  return undefined;
}

function sameCurrencyOrWarn(
  a: KpiLineObs,
  b: KpiLineObs,
  kpiName: string,
  warnings: string[],
): { ok: boolean; currency?: string } {
  if (a.currency && b.currency && a.currency !== b.currency) {
    warnings.push(`Skipped ${kpiName} due to mixed currencies (${a.currency} vs ${b.currency}).`);
    return { ok: false };
  }
  return { ok: true, currency: a.currency ?? b.currency };
}

/**
 * Compute institutional CFO Working Capital (DSO, DIO, DPO, CCC, NWC), Free Cash Flow quality,
 * Capital Returns (ROA, ROE), and SaaS/Growth benchmarks (Rule of 40, Burn Multiple).
 */
export function computeWorkingCapitalAndKpis(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: { period?: string },
): KpiBenchmarkReport {
  const { obs, sourceName, warnings } = extractObs(input);

  const periodLabelByKey = new Map<string, string>();
  const byPeriod = new Map<string, KpiLineObs[]>();
  for (const o of obs) {
    if (!periodLabelByKey.has(o.periodKey)) periodLabelByKey.set(o.periodKey, o.periodRaw);
    const arr = byPeriod.get(o.periodKey) ?? [];
    arr.push(o);
    byPeriod.set(o.periodKey, arr);
  }
  const sortedKeys = [...periodLabelByKey.keys()].sort(
    (a, b) => periodRecencyRank(a) - periodRecencyRank(b) || a.localeCompare(b),
  );
  const availablePeriods = sortedKeys.map((k) => periodLabelByKey.get(k)!);

  if (sortedKeys.length === 0) {
    warnings.push("No fiscal-period monetary financial lines found to compute CFO Working Capital & KPI benchmarks.");
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      periodEvaluated: "N/A",
      availablePeriods: [],
      metrics: [],
      alertCount: 0,
      watchCount: 0,
      healthyCount: 0,
      warnings,
    };
  }

  const reqKey = opts?.period ? normalizePeriodKey(opts.period) : "";
  if (opts?.period !== undefined && (!opts.period.trim() || !reqKey || !periodLabelByKey.has(reqKey))) {
    warnings.push(`Requested period "${opts.period}" not found (available: ${availablePeriods.join(", ")}) — using latest period.`);
  }
  const targetKey = reqKey && periodLabelByKey.has(reqKey) ? reqKey : sortedKeys[sortedKeys.length - 1]!;
  const pLabel = periodLabelByKey.get(targetKey)!;
  const lines = byPeriod.get(targetKey) ?? [];
  const { days, ambiguousYtd } = daysInPeriodKey(targetKey);
  if (ambiguousYtd) {
    warnings.push(`Period "${pLabel}" is an ambiguous YTD label without month count — defaulted annualization to 365 days (use 3M/6M/9M for exact day counts).`);
  }

  // RT17-07: Surface formula EVAL_ERROR cells explicitly!
  const erroredLines = lines.filter((l) => l.hasEvalError);
  if (erroredLines.length > 0) {
    warnings.push(
      `Skipped ${erroredLines.length} formula-error statement cell(s) in ${pLabel}: ${erroredLines.map((e) => e.label).slice(0, 5).join(", ")}.`,
    );
  }
  const cleanLines = lines.filter((l) => !l.hasEvalError);

  const revenue = findMetric(
    cleanLines,
    /^(?:total revenue|revenue|net revenue|total sales|net sales)$/,
    /\b(?:total revenue|net revenue|total sales|net sales|revenue)\b/,
    /\b(cost of|deferred|unearned|growth|per|churn|recurring|arr)\b/,
  );
  const cogs = findMetric(
    cleanLines,
    /^(?:cost of revenue|cost of goods sold|cost of sales|cogs)$/,
    /\b(?:cost of (?:revenue|goods sold|sales)|cogs)\b/,
  );
  const ar = findMetric(
    cleanLines,
    /^(?:accounts receivable|accounts receivable net|trade receivables?)$/,
    /\b(?:accounts receivable|trade receivables?)\b/,
    /\b(change in|days|turnover|bad debt|allowance)\b/,
  );
  const inventory = findMetric(
    cleanLines,
    /^(?:inventory|inventories|inventories net)$/,
    /\b(?:inventory|inventories)\b/,
    /\b(change in|days|turnover|write down)\b/,
  );
  const ap = findMetric(
    cleanLines,
    /^(?:accounts payable|trade payables?)$/,
    /\b(?:accounts payable|trade payables?)\b/,
    /\b(change in|days|turnover)\b/,
  );
  const curAssets = findMetric(cleanLines, /^total current assets$/, /\bcurrent assets\b/, /\bother\b/);
  const curLiab = findMetric(cleanLines, /^total current liabilities$/, /\bcurrent liabilities\b/, /\bother\b/);
  // Check raw `lines` for Cash & ST Debt so errored Cash/ST Debt is detected and NEVER silently treated as $0 (RT17-07)!
  const cashRaw = findMetric(
    lines,
    /^(?:cash|cash and cash equivalents|cash and equivalents)$/,
    /\bcash and (?:cash )?equivalents\b/,
    /\b(beginning|ending|end of|beginning of|change|flow|burn|restricted)\b/,
  );
  const stDebtRaw = findMetric(
    lines,
    /^(?:short term debt|current portion of long term debt|short term notes payable|current notes payable)$/,
    /\b(?:short term debt|current portion of (?:long term )?debt|short term notes payable)\b/,
  );
  const cfo = findMetric(
    cleanLines,
    /^(?:operating cash flow|net cash (?:provided by|used in) operating activities|cash (?:flow )?from operating activities)$/,
    /\b(?:operating cash flow|cash (?:flow )?from operating|net cash (?:provided by|used in) operating)\b/,
  );
  // RT17-12: Support `Total Capital Expenditures` and `Additions to Property, Plant and Equipment`!
  const capex = findMetric(
    cleanLines,
    /^(?:total capital expenditures?|capital expenditures?|capex|purchases? of property(?: plant)? and equipment|additions to property(?: plant)? and equipment)$/,
    /\b(?:capital expenditures?|capex|(?:purchases?|additions to) (?:of )?property(?: plant)? and equipment)\b/,
    /\b(proceeds|sale of|disposal)\b/,
  );
  const ebitda = findMetric(
    cleanLines,
    /^(?:ebitda|adjusted ebitda)$/,
    /\b(?:adjusted )?ebitda\b/,
    /\b(margin|multiple|ratio|leverage)\b/,
  );
  const netIncome = findMetric(
    cleanLines,
    /^(?:net income|net loss|net profit|net earnings|net income loss)$/,
    /\b(?:net income|net loss)\b/,
    /\b(margin|per share|diluted|basic|before tax|pre tax|continuing|discontinued|comprehensive)\b/,
  );
  const totalAssets = findMetric(
    cleanLines,
    /^total assets$/,
    /\btotal assets\b/,
    /\b(current|non current|intangible|fixed|other|held for sale|pre audit|adjusted)\b/,
  );
  const totalLiab = findMetric(
    cleanLines,
    /^total liabilities$/,
    /\btotal liabilities\b/,
    /\b(current|non current|equity|stockholders|shareholders)\b/,
  );
  const totalEquity = findMetric(
    cleanLines,
    /^total (?:stockholders |shareholders )?equity$/,
    /\btotal (?:stockholders |shareholders )?equity\b/,
    /\b(liabilities|return on)\b/,
  );
  const arr = findMetric(
    cleanLines,
    /^(?:arr|annual recurring revenue|ending arr)$/,
    /\b(?:annual recurring revenue|ending arr|arr)\b/,
    /\b(net new|churn|growth|expansion)\b/,
  );

  // RT17-06: Detect credit-negative Balance Sheet convention (`Total Liabilities < 0` or `CurLiab < 0` with `Assets > 0`)
  const creditNegativeBs =
    (curLiab !== undefined && curLiab.valueNum < 0) ||
    (totalAssets !== undefined &&
      totalAssets.valueNum > 0 &&
      totalLiab !== undefined &&
      totalLiab.valueNum < 0 &&
      totalEquity !== undefined &&
      totalEquity.valueNum < 0);

  const metrics: KpiBenchmarkMetric[] = [];
  let seq = 1;

  // 1. Working Capital Efficiency: DSO, DIO, DPO, Cash Conversion Cycle, NWC
  let dsoVal: number | undefined;
  let dioVal: number | undefined;
  let dpoVal: number | undefined;

  if (ar && revenue && revenue.valueNum > 0 && ar.valueNum >= 0) {
    const curCheck = sameCurrencyOrWarn(ar, revenue, "DSO", warnings);
    if (curCheck.ok) {
      dsoVal = (ar.valueNum / revenue.valueNum) * days;
      const status: KpiHealthStatus = dsoVal <= 45 ? "STRONG" : dsoVal <= 75 ? "HEALTHY" : dsoVal <= 105 ? "WATCH" : "ALERT";
      metrics.push({
        id: `KPI-${seq++}`,
        category: "WORKING_CAPITAL",
        name: "Days Sales Outstanding (DSO)",
        period: pLabel,
        value: dsoVal,
        unit: "days",
        formattedValue: `${dsoVal.toFixed(1)} days`,
        formulaText: `(${fmtMoneyVal(ar.valueNum, curCheck.currency)} AR / ${fmtMoneyVal(revenue.valueNum, curCheck.currency)} Rev) × ${days}d`,
        status,
        severity: status === "ALERT" ? "RED" : status === "WATCH" ? "AMBER" : "GREEN",
        benchmarkNote: status === "ALERT" ? "Collection cycle >105 days — inspect aging & revenue pull-forward risk." : "Target <60 days for B2B/SaaS collections.",
      });
    }
  }

  const absCogs = cogs ? Math.abs(cogs.valueNum) : 0;
  if (inventory && cogs && absCogs > 0 && inventory.valueNum >= 0) {
    const curCheck = sameCurrencyOrWarn(inventory, cogs, "DIO", warnings);
    if (curCheck.ok) {
      dioVal = (inventory.valueNum / absCogs) * days;
      const status: KpiHealthStatus = dioVal <= 45 ? "STRONG" : dioVal <= 90 ? "HEALTHY" : dioVal <= 135 ? "WATCH" : "ALERT";
      metrics.push({
        id: `KPI-${seq++}`,
        category: "WORKING_CAPITAL",
        name: "Days Inventory Outstanding (DIO)",
        period: pLabel,
        value: dioVal,
        unit: "days",
        formattedValue: `${dioVal.toFixed(1)} days`,
        formulaText: `(${fmtMoneyVal(inventory.valueNum, curCheck.currency)} Inv / ${fmtMoneyVal(absCogs, curCheck.currency)} COGS) × ${days}d`,
        status,
        severity: status === "ALERT" ? "RED" : status === "WATCH" ? "AMBER" : "GREEN",
        benchmarkNote: status === "ALERT" ? "Slow inventory turn (>135d) — check obsolescence reserve." : "Healthy inventory velocity.",
      });
    }
  }

  // RT17-06: Support credit-negative AP when BS uses credit-negative convention!
  const apEff = ap ? (creditNegativeBs && ap.valueNum < 0 ? -ap.valueNum : ap.valueNum) : undefined;
  if (ap && cogs && absCogs > 0 && apEff !== undefined && apEff >= 0) {
    const curCheck = sameCurrencyOrWarn(ap, cogs, "DPO", warnings);
    if (curCheck.ok) {
      dpoVal = (apEff / absCogs) * days;
      const status: KpiHealthStatus = dpoVal >= 30 && dpoVal <= 90 ? "HEALTHY" : dpoVal > 120 ? "ALERT" : "WATCH";
      metrics.push({
        id: `KPI-${seq++}`,
        category: "WORKING_CAPITAL",
        name: "Days Payable Outstanding (DPO)",
        period: pLabel,
        value: dpoVal,
        unit: "days",
        formattedValue: `${dpoVal.toFixed(1)} days`,
        formulaText: `(${fmtMoneyVal(apEff, curCheck.currency)} AP / ${fmtMoneyVal(absCogs, curCheck.currency)} COGS) × ${days}d`,
        status,
        severity: status === "ALERT" ? "RED" : status === "WATCH" ? "AMBER" : "GREEN",
        benchmarkNote: dpoVal > 120 ? "Stretched vendor payables (>120d) — potential liquidity stress." : "Balanced supplier payment cycle.",
      });
    }
  }

  if (dsoVal !== undefined && dpoVal !== undefined) {
    const ccc = dsoVal + (dioVal ?? 0) - dpoVal;
    const status: KpiHealthStatus = ccc <= 15 ? "STRONG" : ccc <= 60 ? "HEALTHY" : ccc <= 105 ? "WATCH" : "ALERT";
    metrics.push({
      id: `KPI-${seq++}`,
      category: "WORKING_CAPITAL",
      name: "Cash Conversion Cycle (CCC)",
      period: pLabel,
      value: ccc,
      unit: "days",
      formattedValue: `${ccc.toFixed(1)} days`,
      formulaText: `DSO (${dsoVal.toFixed(1)})${dioVal !== undefined ? ` + DIO (${dioVal.toFixed(1)})` : ""} - DPO (${dpoVal.toFixed(1)})`,
      status,
      severity: status === "ALERT" ? "RED" : status === "WATCH" ? "AMBER" : "GREEN",
      benchmarkNote: ccc < 0 ? "Negative CCC — company collects before paying suppliers (elite cash dynamics)." : "Lower days = faster cash conversion.",
    });
  }

  if (curAssets && curLiab) {
    // RT17-07: Never default formula-errored Cash or ST Debt to $0 in NWC!
    if (cashRaw?.hasEvalError || stDebtRaw?.hasEvalError) {
      warnings.push("Skipped Net Working Capital because Cash or Short-Term Debt contains a formula error.");
    } else {
      const curCheck = sameCurrencyOrWarn(curAssets, curLiab, "Net Working Capital", warnings);
      if (curCheck.ok) {
        const cashVal = cashRaw ? cashRaw.valueNum : 0;
        const absCurLiab = Math.abs(curLiab.valueNum);
        let stDebtVal = stDebtRaw ? Math.abs(stDebtRaw.valueNum) : 0;
        // RT17-11: Guard against misclassified long-term debt exceeding Total Current Liabilities!
        if (stDebtVal > absCurLiab) {
          warnings.push(
            `Excluded "${stDebtRaw!.label}" (${fmtMoneyVal(stDebtVal, curCheck.currency)}) from NWC because it exceeds Total Current Liabilities (${fmtMoneyVal(absCurLiab, curCheck.currency)}).`,
          );
          stDebtVal = 0;
        }
        const nwc = (curAssets.valueNum - cashVal) - (absCurLiab - stDebtVal);
        metrics.push({
          id: `KPI-${seq++}`,
          category: "WORKING_CAPITAL",
          name: "Net Working Capital (Cash-Free, Debt-Free)",
          period: pLabel,
          value: nwc,
          unit: "$",
          formattedValue: fmtMoneyVal(nwc, curCheck.currency),
          formulaText: `(CurAssets ${fmtMoneyVal(curAssets.valueNum, curCheck.currency)} - Cash ${fmtMoneyVal(cashVal, curCheck.currency)}) - (CurLiab ${fmtMoneyVal(absCurLiab, curCheck.currency)}${stDebtVal > 0 ? ` - STDebt ${fmtMoneyVal(stDebtVal, curCheck.currency)}` : ""})`,
          status: "HEALTHY",
          severity: "GREEN",
          benchmarkNote: `Standard M&A cash-free, debt-free NWC peg metric${!cashRaw ? " (Cash line not present)" : ""}.`,
        });
      }
    }
  }

  // 2. Free Cash Flow & Earnings Quality
  let fcfVal: number | undefined;
  let fcfCurrency: string | undefined;
  let fcfMarginPct: number | undefined;
  if (cfo && capex) {
    const curCheck = sameCurrencyOrWarn(cfo, capex, "Free Cash Flow", warnings);
    if (curCheck.ok) {
      fcfCurrency = curCheck.currency;
      const capexOut = Math.abs(capex.valueNum);
      fcfVal = cfo.valueNum - capexOut;
      const status: KpiHealthStatus = fcfVal > 0 ? "STRONG" : fcfVal === 0 ? "WATCH" : "ALERT";
      metrics.push({
        id: `KPI-${seq++}`,
        category: "CASH_QUALITY",
        name: "Free Cash Flow (FCF)",
        period: pLabel,
        value: fcfVal,
        unit: "$",
        formattedValue: fmtMoneyVal(fcfVal, fcfCurrency),
        formulaText: `CFO (${fmtMoneyVal(cfo.valueNum, fcfCurrency)}) - |CapEx| (${fmtMoneyVal(capexOut, fcfCurrency)})`,
        status,
        severity: status === "ALERT" ? "RED" : status === "WATCH" ? "AMBER" : "GREEN",
        benchmarkNote: fcfVal < 0 ? "Negative Free Cash Flow — monitor runway and liquidity covenants." : "Positive self-funding cash generation.",
      });

      if (revenue && revenue.valueNum > 0) {
        const revCur = sameCurrencyOrWarn(cfo, revenue, "FCF Margin %", warnings);
        if (revCur.ok) {
          fcfMarginPct = (fcfVal / revenue.valueNum) * 100;
          const mStatus: KpiHealthStatus = fcfMarginPct >= 20 ? "STRONG" : fcfMarginPct >= 5 ? "HEALTHY" : fcfMarginPct >= 0 ? "WATCH" : "ALERT";
          metrics.push({
            id: `KPI-${seq++}`,
            category: "CASH_QUALITY",
            name: "FCF Margin %",
            period: pLabel,
            value: fcfMarginPct,
            unit: "%",
            formattedValue: `${fcfMarginPct.toFixed(1)}%`,
            formulaText: `FCF (${fmtMoneyVal(fcfVal, revCur.currency)}) / Revenue (${fmtMoneyVal(revenue.valueNum, revCur.currency)})`,
            status: mStatus,
            severity: mStatus === "ALERT" ? "RED" : mStatus === "WATCH" ? "AMBER" : "GREEN",
            benchmarkNote: "Best-in-class software/asset-light FCF margin >= 20%.",
          });
        }
      }

      if (ebitda) {
        if (ebitda.valueNum <= 0) {
          warnings.push(`FCF / EBITDA Conversion % is non-meaningful in ${pLabel} because EBITDA (${fmtMoneyVal(ebitda.valueNum, fcfCurrency)}) <= 0.`);
        } else {
          const ebCur = sameCurrencyOrWarn(cfo, ebitda, "FCF / EBITDA Conversion %", warnings);
          if (ebCur.ok) {
            const convPct = (fcfVal / ebitda.valueNum) * 100;
            const cStatus: KpiHealthStatus = convPct >= 70 ? "STRONG" : convPct >= 40 ? "HEALTHY" : convPct >= 0 ? "WATCH" : "ALERT";
            metrics.push({
              id: `KPI-${seq++}`,
              category: "CASH_QUALITY",
              name: "FCF / EBITDA Conversion %",
              period: pLabel,
              value: convPct,
              unit: "%",
              formattedValue: `${convPct.toFixed(1)}%`,
              formulaText: `FCF (${fmtMoneyVal(fcfVal, ebCur.currency)}) / EBITDA (${fmtMoneyVal(ebitda.valueNum, ebCur.currency)})`,
              status: cStatus,
              severity: cStatus === "ALERT" ? "RED" : cStatus === "WATCH" ? "AMBER" : "GREEN",
              benchmarkNote: convPct < 40 ? "Low EBITDA-to-cash conversion — check working capital drag or heavy CapEx." : "Strong quality of earnings.",
            });
          }
        }
      }
    }
  }

  // 3. Capital Returns (ROA, ROE on ending balances) & SaaS/Growth Benchmarks (Rule of 40, Burn Multiple)
  const annFactor = 365 / days;
  if (netIncome && totalAssets && totalAssets.valueNum > 0) {
    const curCheck = sameCurrencyOrWarn(netIncome, totalAssets, "ROA", warnings);
    if (curCheck.ok) {
      const roaPct = ((netIncome.valueNum * annFactor) / totalAssets.valueNum) * 100;
      const status: KpiHealthStatus = roaPct >= 10 ? "STRONG" : roaPct >= 3 ? "HEALTHY" : roaPct >= 0 ? "WATCH" : "ALERT";
      metrics.push({
        id: `KPI-${seq++}`,
        category: "RETURNS_SAAS",
        name: "Return on Assets (ROA)",
        period: pLabel,
        value: roaPct,
        unit: "%",
        formattedValue: `${roaPct.toFixed(1)}%`,
        formulaText: `(Net Income ${fmtMoneyVal(netIncome.valueNum, curCheck.currency)}${annFactor > 1 ? ` × ${annFactor.toFixed(2)} ann.` : ""}) / Ending Assets (${fmtMoneyVal(totalAssets.valueNum, curCheck.currency)})`,
        status,
        severity: status === "ALERT" ? "RED" : status === "WATCH" ? "AMBER" : "GREEN",
        benchmarkNote: "Computed on ending Total Assets (annualized for interim periods).",
      });
    }
  }

  if (netIncome && totalEquity) {
    const eqEff = creditNegativeBs && totalEquity.valueNum < 0 ? -totalEquity.valueNum : totalEquity.valueNum;
    if (eqEff <= 0) {
      warnings.push(`ROE is non-meaningful in ${pLabel} due to non-positive Total Equity (${fmtMoneyVal(totalEquity.valueNum, totalEquity.currency)}).`);
    } else {
      const curCheck = sameCurrencyOrWarn(netIncome, totalEquity, "ROE", warnings);
      if (curCheck.ok) {
        const roePct = ((netIncome.valueNum * annFactor) / eqEff) * 100;
        const status: KpiHealthStatus = roePct >= 15 ? "STRONG" : roePct >= 8 ? "HEALTHY" : roePct >= 0 ? "WATCH" : "ALERT";
        metrics.push({
          id: `KPI-${seq++}`,
          category: "RETURNS_SAAS",
          name: "Return on Equity (ROE)",
          period: pLabel,
          value: roePct,
          unit: "%",
          formattedValue: `${roePct.toFixed(1)}%`,
          formulaText: `(Net Income ${fmtMoneyVal(netIncome.valueNum, curCheck.currency)}${annFactor > 1 ? ` × ${annFactor.toFixed(2)} ann.` : ""}) / Ending Equity (${fmtMoneyVal(eqEff, curCheck.currency)})`,
          status,
          severity: status === "ALERT" ? "RED" : status === "WATCH" ? "AMBER" : "GREEN",
          benchmarkNote: "Computed on ending Total Equity; institutional equity hurdle typically >= 15%.",
        });
      }
    }
  }

  // Rule of 40 (YoY comparable period growth + profit margin)
  const pyKey = priorYearPeriodKey(targetKey);
  const pyLines = pyKey ? (byPeriod.get(pyKey) ?? []).filter((l) => !l.hasEvalError) : undefined;
  if (revenue && revenue.valueNum > 0 && pyLines && pyLines.length > 0) {
    const pyRev = findMetric(
      pyLines,
      /^(?:total revenue|revenue|net revenue|total sales|net sales)$/,
      /\b(?:total revenue|net revenue|total sales|net sales|revenue)\b/,
      /\b(cost of|deferred|unearned|growth|per|churn|recurring|arr)\b/,
    );
    if (pyRev && pyRev.valueNum > 0) {
      const curCheck = sameCurrencyOrWarn(revenue, pyRev, "Rule of 40", warnings);
      if (curCheck.ok) {
        const revGrowthPct = ((revenue.valueNum - pyRev.valueNum) / pyRev.valueNum) * 100;
        const profitMarginPct =
          fcfMarginPct !== undefined
            ? fcfMarginPct
            : ebitda
              ? (ebitda.valueNum / revenue.valueNum) * 100
              : netIncome
                ? (netIncome.valueNum / revenue.valueNum) * 100
                : undefined;
        if (profitMarginPct !== undefined) {
          const r40 = revGrowthPct + profitMarginPct;
          const marginKind = fcfMarginPct !== undefined ? "FCF Margin" : ebitda ? "EBITDA Margin" : "Net Margin";
          const status: KpiHealthStatus = r40 >= 40 ? "STRONG" : r40 >= 25 ? "HEALTHY" : r40 >= 10 ? "WATCH" : "ALERT";
          metrics.push({
            id: `KPI-${seq++}`,
            category: "RETURNS_SAAS",
            name: "Rule of 40 Score",
            period: pLabel,
            value: r40,
            unit: "pts",
            formattedValue: `${r40.toFixed(1)}%`,
            formulaText: `YoY Rev Growth (${revGrowthPct.toFixed(1)}%) + ${marginKind} (${profitMarginPct.toFixed(1)}%)`,
            status,
            severity: status === "ALERT" ? "RED" : status === "WATCH" ? "AMBER" : "GREEN",
            benchmarkNote: r40 >= 40 ? "Exceeds institutional Rule of 40 benchmark!" : "Below Rule of 40 threshold (40%).",
          });
        }
      }
    }
  }

  // RT17-05: SaaS Burn Multiple matches period granularity (sequential prior Q/H/FY with unannualized period burn!)
  const seqPriorKey = sequentialPriorPeriodKey(targetKey);
  const seqPriorLines = seqPriorKey ? (byPeriod.get(seqPriorKey) ?? []).filter((l) => !l.hasEvalError) : undefined;
  if (arr && fcfVal !== undefined && fcfVal < 0 && seqPriorLines && seqPriorLines.length > 0) {
    const prevArr = findMetric(
      seqPriorLines,
      /^(?:arr|annual recurring revenue|ending arr)$/,
      /\b(?:annual recurring revenue|ending arr|arr)\b/,
      /\b(net new|churn|growth|expansion)\b/,
    );
    if (prevArr) {
      const curCheck = sameCurrencyOrWarn(arr, prevArr, "SaaS Burn Multiple", warnings);
      if (curCheck.ok) {
        const netNewArr = arr.valueNum - prevArr.valueNum;
        if (netNewArr <= 0) {
          warnings.push(
            `SaaS Burn Multiple is infinite/alert in ${pLabel}: Net New ARR (${fmtMoneyVal(netNewArr, curCheck.currency)}) <= 0 while burning ${fmtMoneyVal(Math.abs(fcfVal), curCheck.currency)}.`,
          );
        } else {
          const periodBurn = Math.abs(fcfVal);
          const burnMult = periodBurn / netNewArr;
          const status: KpiHealthStatus = burnMult <= 1.0 ? "STRONG" : burnMult <= 1.5 ? "HEALTHY" : burnMult <= 2.5 ? "WATCH" : "ALERT";
          metrics.push({
            id: `KPI-${seq++}`,
            category: "RETURNS_SAAS",
            name: "SaaS Burn Multiple",
            period: pLabel,
            value: burnMult,
            unit: "x",
            formattedValue: `${burnMult.toFixed(2)}x`,
            formulaText: `Period Burn (${fmtMoneyVal(periodBurn, curCheck.currency)}) / Period Net New ARR (${fmtMoneyVal(netNewArr, curCheck.currency)})`,
            status,
            severity: status === "ALERT" ? "RED" : status === "WATCH" ? "AMBER" : "GREEN",
            benchmarkNote: "Target <= 1.5x (same-period burn per $1 of sequential Net New ARR).",
          });
        }
      }
    }
  }

  if (metrics.length === 0) {
    warnings.push(`Insufficient Balance Sheet / Cash Flow / Revenue line items in "${pLabel}" to compute Working Capital or FCF KPIs.`);
  }

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    periodEvaluated: pLabel,
    availablePeriods,
    metrics,
    alertCount: metrics.filter((m) => m.status === "ALERT").length,
    watchCount: metrics.filter((m) => m.status === "WATCH").length,
    healthyCount: metrics.filter((m) => m.status === "STRONG" || m.status === "HEALTHY").length,
    warnings,
  };
}

function escMd(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x1f\x7f]/g, "?")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`");
}

function codeSpan(raw: string): string {
  const clean = raw.replace(/[\r\n]+/g, " ").replace(/[\x00-\x1f\x7f]/g, "?");
  const runs = clean.match(/`+/g);
  const maxRun = runs ? Math.max(...runs.map((r) => r.length)) : 0;
  const fence = "`".repeat(maxRun + 1);
  const pad = clean.startsWith("`") || clean.endsWith("`");
  return pad ? `${fence} ${clean} ${fence}` : `${fence}${clean}${fence}`;
}

export function buildKpiBenchmarkMarkdown(
  report: KpiBenchmarkReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Working Capital & CFO KPI Benchmark Report");
  lines.push("");
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${escMd(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Engagement:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  lines.push(`- **Source:** ${codeSpan(report.sourceName)}`);
  lines.push(
    `- **Period:** **${escMd(report.periodEvaluated)}** (${report.metrics.length} KPIs · ${report.healthyCount} Healthy/Strong · ${report.watchCount} Watch · ${report.alertCount} Alert)`,
  );
  for (const w of report.warnings) lines.push(`- **NOTE:** ${escMd(w)}`);
  lines.push("");
  if (report.metrics.length > 0) {
    lines.push("| KPI | Value | Formula | Health | Benchmark Note |");
    lines.push("| --- | --- | --- | --- | --- |");
    for (const m of report.metrics) {
      lines.push(
        `| ${escMd(m.name)} | **${escMd(m.formattedValue)}** | ${escMd(m.formulaText)} | **${m.status}** | ${escMd(m.benchmarkNote)} |`,
      );
    }
    lines.push("");
  }
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload CFO Working Capital & KPI engine)._`);
  return lines.join("\n");
}

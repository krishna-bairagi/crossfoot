/**
 * Crossfoot v2.6.0 — 3-Statement Integrated Financial Model Audit Engine!
 *
 * Hardened through Round 16 Red-Team (`RT16-01`, `RT16-04`..`RT16-11`, `RT16-14`..`RT16-18`):
 *  - RT16-01: Never silently drop `EVAL_ERROR` cells (`#DIV/0!`, `#REF!`, `#VALUE!`, `#NAME?`, `#NUM!`) -> emits `MODEL_EVAL_ERROR` RED FAIL!
 *  - RT16-04 & RT16-14: Flags hardcoded BS Cash, CF Net Income, and Current Retained Earnings even when the paired sheet cell is a formula!
 *  - RT16-05 & RT16-06: Normalizes sheet separators (`Model_IS`/`Model_BS`/`Model_CF`) and prefers distinct `CF` sheet before same-sheet fallback!
 *  - RT16-07: Strict consecutive same-granularity period validation for Retained Earnings roll-forward (`FY_y -> FY_{y+1}`, `Q{k}_y -> Q{k+1}_y`, `Q4_y -> Q1_{y+1}`, `H1_y -> H2_y`, `H2_y -> H1_{y+1}`)!
 *  - RT16-08 & RT16-09: Exact-label-first matching, expanded GAAP exclusions (`pre-audit`, `held for sale`, `before tax`, `continuing`, `end of period`), `"Net Loss"` support & US GAAP 10-K `"Cash and cash equivalents, beginning/end of period"`!
 *  - RT16-10: Excludes `"Dividends Received"` inflows & annotates/downgrades Retained Earnings gaps when Share Repurchases / Treasury Stock / OCI exist!
 *  - RT16-11: Sheet-level unit scale detection (`$M`, `in millions`, `$K`, `in thousands`, `$B`) normalizing cross-sheet comparisons!
 *  - RT16-15: Handles unsigned-positive `"used in"` CF outflows & credit-negative BS Liabilities/Equity convention!
 *  - RT16-16 & RT16-17 & RT16-18: Full arbitrary-magnitude BigInt conversion (JPY/KRW `>=1e15`), exact `$0` tolerance honored, distinct sub-unit formatting!
 */

import { hasExplicitPeriod, normalizeFinancialLabel, normalizePeriodKey } from "./accounting.ts";
import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  type AuditSeverity,
  type EngagementMetadata,
  type XlsxWorkbookModel,
} from "./types.ts";

export type ModelAuditCheckKind =
  | "MODEL_EVAL_ERROR"
  | "BS_BALANCE_IDENTITY"
  | "CF_STATEMENT_IDENTITY"
  | "CF_CASH_ROLLFORWARD"
  | "CROSS_STMT_CASH_TIE"
  | "CROSS_STMT_NET_INCOME_TIE"
  | "RETAINED_EARNINGS_ROLLFORWARD"
  | "HARDCODED_LINK_WARNING";

export type ModelAuditStatus = "PASS" | "FAIL" | "WARNING";

export interface ModelAuditCellRef {
  sheet: string;
  address: string;
  label: string;
  valueMicro: bigint;
  hasFormula: boolean;
}

export interface ModelAuditCheck {
  id: string;
  kind: ModelAuditCheckKind;
  period: string;
  title: string;
  status: ModelAuditStatus;
  severity: AuditSeverity;
  expectedMicro: bigint;
  actualMicro: bigint;
  varianceMicro: bigint;
  detail: string;
  refs: ModelAuditCellRef[];
}

export interface ThreeStatementAuditReport {
  fileName: string;
  evaluatedAtIso: string;
  periodsAudited: string[];
  overallStatus: "INTEGRATED_PASS" | "BROKEN_LINKS" | "REVIEW_REQUIRED";
  passCount: number;
  failCount: number;
  warningCount: number;
  checks: ModelAuditCheck[];
  warnings: string[];
}

type StatementBucket = "IS" | "BS" | "CF" | "GENERAL";

/** RT16-06: Normalize underscores/hyphens before classifying statement sheet buckets (`Model_IS`, `Model_BS`, `Model_CF`). */
function classifySheetBucket(sheetName: string): StatementBucket {
  const s = sheetName.toLowerCase().replace(/[_-]+/g, " ");
  if (/\b(balance\s*sheet|bs|financial\s*position)\b/.test(s)) return "BS";
  if (/\b(cash\s*flow|cf|scf)\b/.test(s)) return "CF";
  if (/\b(income|p\s*&\s*l|pnl|profit|operations|earnings|is)\b/.test(s)) return "IS";
  return "GENERAL";
}

/** RT16-11: Detect sheet-level unit multiplier (`$B`, `$M`, `$K`, or `$1`) from sheet name or banner text. */
function detectSheetUnitScale(sheetName: string, bannerTexts: string[]): bigint {
  const combined = `${sheetName} ${bannerTexts.join(" ")}`.toLowerCase();
  if (/\(\s*(?:in\s*)?(?:\$|€|£|usd\s*)?b(?:illions?)?\s*\)|\bin\s+billions\b/.test(combined)) return 1_000_000_000n;
  if (/\(\s*(?:in\s*)?(?:\$|€|£|usd\s*)?m(?:illions?)?\s*\)|\bin\s+millions\b/.test(combined)) return 1_000_000n;
  if (/\(\s*(?:in\s*)?(?:\$|€|£|usd\s*)?k\s*\)|\(\s*(?:in\s*)?thousands?\s*\)|\bin\s+thousands\b/.test(combined)) return 1_000n;
  return 1n;
}

function periodRecencyRank(pKey: string): number {
  const mFy = /^(?:FY|YTD)_(\d{4})$/i.exec(pKey);
  if (mFy) return Number(mFy[1]) * 100 + (pKey.startsWith("YTD_") ? 85 : 99);
  const mQ = /^Q([1-4])_(\d{4})$/i.exec(pKey);
  if (mQ) return Number(mQ[2]) * 100 + Number(mQ[1]) * 10;
  const mH = /^H([1-2])_(\d{4})$/i.exec(pKey);
  if (mH) return Number(mH[2]) * 100 + Number(mH[1]) * 25;
  const mYearlessQ = /^Q([1-4])_$/i.exec(pKey);
  if (mYearlessQ) return Number(mYearlessQ[1]) * 10;
  const mYearlessH = /^H([1-2])_$/i.exec(pKey);
  if (mYearlessH) return Number(mYearlessH[1]) * 25;
  const mY = /(?:^|[^0-9])(19\d{2}|20\d{2})(?:$|[^0-9])/.exec(pKey);
  if (mY) return Number(mY[1]) * 100 + 50;
  return 0;
}

/** RT16-07: Only roll Retained Earnings across strictly consecutive same-granularity fiscal periods! */
function isConsecutivePeriodPair(priKey: string, curKey: string): boolean {
  const mFy1 = /^FY_(\d{4})$/i.exec(priKey);
  const mFy2 = /^FY_(\d{4})$/i.exec(curKey);
  if (mFy1 && mFy2) return Number(mFy2[1]) === Number(mFy1[1]) + 1;

  const mQ1 = /^Q([1-4])_(\d{4})$/i.exec(priKey);
  const mQ2 = /^Q([1-4])_(\d{4})$/i.exec(curKey);
  if (mQ1 && mQ2) {
    const q1 = Number(mQ1[1]);
    const y1 = Number(mQ1[2]);
    const q2 = Number(mQ2[1]);
    const y2 = Number(mQ2[2]);
    return (y2 === y1 && q2 === q1 + 1) || (q1 === 4 && q2 === 1 && y2 === y1 + 1);
  }

  const mH1 = /^H([1-2])_(\d{4})$/i.exec(priKey);
  const mH2 = /^H([1-2])_(\d{4})$/i.exec(curKey);
  if (mH1 && mH2) {
    const h1 = Number(mH1[1]);
    const y1 = Number(mH1[2]);
    const h2 = Number(mH2[1]);
    const y2 = Number(mH2[2]);
    return (y2 === y1 && h2 === h1 + 1) || (h1 === 2 && h2 === 1 && y2 === y1 + 1);
  }

  const mYQ1 = /^Q([1-4])_$/i.exec(priKey);
  const mYQ2 = /^Q([1-4])_$/i.exec(curKey);
  if (mYQ1 && mYQ2) return Number(mYQ2[1]) === Number(mYQ1[1]) + 1;

  return false;
}

/** RT16-16: Arbitrary-magnitude finite number -> BigInt micro-units (supports JPY/KRW >= 1e15 up to 1e24)! */
function numberToExactMicro(val: number): bigint | null {
  if (!Number.isFinite(val) || Math.abs(val) >= 1e24) return null;
  if (Math.abs(val) < 1e15) {
    const whole = Math.trunc(val);
    const fracMicro = Math.round((val - whole) * 1_000_000);
    return BigInt(whole) * DECIMAL_SCALE + BigInt(fracMicro);
  }
  // Exact decimal expansion for large IEEE-754 integers (|val| >= 1e15 has no fractional part)
  const str = val.toFixed(0);
  if (!/^-?\d+$/.test(str)) return null;
  return BigInt(str) * DECIMAL_SCALE;
}

function fmtMicro(m: bigint, exact = false): string {
  const n = Number(m) / Number(DECIMAL_SCALE);
  if (!Number.isFinite(n)) return `${m.toString()}u`;
  const abs = Math.abs(n);
  if (abs < 0.000001) return "$0";
  const sign = n < 0 ? "-" : "";
  if (exact) {
    return `${sign}$${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
  }
  if (abs >= 1_000_000_000_000) return `${sign}$${(abs / 1_000_000_000_000).toFixed(2)}T`;
  if (abs >= 1_000_000_000) return `${sign}$${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}$${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}$${(abs / 1_000).toFixed(1)}K`;
  return `${sign}$${abs.toFixed(2)}`;
}

/** RT16-18: Use full precision whenever compact formatting would make unequal expected & actual look identical! */
function fmtPair(expected: bigint, actual: bigint): [string, string] {
  const eCompact = fmtMicro(expected, false);
  const aCompact = fmtMicro(actual, false);
  if (expected !== actual && eCompact === aCompact) {
    return [fmtMicro(expected, true), fmtMicro(actual, true)];
  }
  return [eCompact, aCompact];
}

interface ModelLineObs {
  sheet: string;
  bucket: StatementBucket;
  unitScale: bigint;
  address: string;
  row: number;
  label: string;
  normLabel: string;
  periodRaw: string;
  periodKey: string;
  /** Raw cell value in sheet units (micro-units) */
  rawValueMicro: bigint;
  /** Normalized value in common base dollars when sheets differ in unit scale */
  valueMicro: bigint;
  hasFormula: boolean;
}

function toRef(o: ModelLineObs): ModelAuditCellRef {
  return {
    sheet: o.sheet,
    address: o.address,
    label: o.label,
    valueMicro: o.valueMicro,
    hasFormula: o.hasFormula,
  };
}

function absBig(v: bigint): bigint {
  return v < 0n ? -v : v;
}

/** RT16-08: Exact-match pass FIRST within each preferred bucket, then substring fallback! */
function findLine(
  lines: ModelLineObs[],
  preferredBuckets: StatementBucket[],
  exactMatcher: (norm: string) => boolean,
  broadMatcher: (norm: string) => boolean,
  exclude?: (norm: string) => boolean,
): ModelLineObs | undefined {
  for (const b of preferredBuckets) {
    const exactHit = lines.find((l) => l.bucket === b && exactMatcher(l.normLabel) && (!exclude || !exclude(l.normLabel)));
    if (exactHit) return exactHit;
  }
  for (const b of preferredBuckets) {
    const broadHit = lines.find((l) => l.bucket === b && broadMatcher(l.normLabel) && (!exclude || !exclude(l.normLabel)));
    if (broadHit) return broadHit;
  }
  return undefined;
}

/**
 * Run a full 3-Statement Integrated Financial Model Audit on an Excel workbook.
 * Default tolerance: `$1.00` (`1_000_000n` micro-units) when `opts.toleranceMicro` is omitted;
 * explicit `0n` is strictly honored!
 */
export function runThreeStatementModelAudit(
  xlsxModel: XlsxWorkbookModel,
  opts?: {
    toleranceMicro?: bigint;
  },
): ThreeStatementAuditReport {
  const toleranceMicro = opts?.toleranceMicro !== undefined && opts.toleranceMicro >= 0n ? opts.toleranceMicro : DECIMAL_SCALE;
  const warnings: string[] = [];
  const obs: ModelLineObs[] = [];
  const evalErrorChecks: ModelAuditCheck[] = [];
  let seq = 1;
  let overflowCount = 0;

  // Detect per-sheet unit scales first (RT16-11)
  const sheetScales = new Map<string, bigint>();
  for (const sh of xlsxModel.sheets) {
    if (sh.hidden || sh.name.startsWith("_Crossfoot_")) continue;
    const bannerTexts: string[] = [];
    for (const c of sh.cells.values()) {
      if (c.row <= 4 && typeof c.cachedValue === "string") bannerTexts.push(c.cachedValue);
    }
    sheetScales.set(sh.name, detectSheetUnitScale(sh.name, bannerTexts));
  }
  const distinctScales = new Set(sheetScales.values());
  const applyUnitNorm = distinctScales.size > 1;
  if (applyUnitNorm) {
    warnings.push(
      "Detected mixed sheet unit scales (e.g. $M vs $K) — cross-statement comparisons normalized to base dollar units.",
    );
  }

  for (const sh of xlsxModel.sheets) {
    if (sh.hidden) continue;
    if (sh.name.startsWith("_Crossfoot_")) continue;
    const bucket = classifySheetBucket(sh.name);
    const unitScale = applyUnitNorm ? (sheetScales.get(sh.name) ?? 1n) : 1n;

    for (const [addr, cell] of sh.cells.entries()) {
      if (cell.isDateFmt || cell.isPercentFmt) continue;
      if (!cell.rowLabel || !cell.colHeader) continue;
      const periodRaw = cell.colHeader.trim();
      if (!hasExplicitPeriod(periodRaw)) continue;
      const periodKey = normalizePeriodKey(periodRaw);
      const normLabel = normalizeFinancialLabel(cell.rowLabel);
      if (!periodKey || !normLabel) continue;

      // RT16-01: Never silently drop EVAL_ERROR cells — record a RED MODEL_EVAL_ERROR check!
      if (cell.staleCheckStatus === "EVAL_ERROR") {
        const errCode =
          typeof cell.evaluatedValue === "string"
            ? cell.evaluatedValue
            : typeof cell.cachedValue === "string"
              ? cell.cachedValue
              : "#ERROR!";
        evalErrorChecks.push({
          id: `MA-${seq++}`,
          kind: "MODEL_EVAL_ERROR",
          period: periodRaw,
          title: `Formula Error on Statement Line (${periodRaw}): ${cell.rowLabel.trim()}`,
          status: "FAIL",
          severity: "RED",
          expectedMicro: 0n,
          actualMicro: 0n,
          varianceMicro: 0n,
          detail: `${sh.name}!${addr} (${cell.rowLabel.trim()}) evaluated to ${errCode} — broken statement formula invalidates model integration.`,
          refs: [{ sheet: sh.name, address: addr, label: cell.rowLabel.trim(), valueMicro: 0n, hasFormula: true }],
        });
        continue;
      }

      const val =
        typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue)
          ? cell.evaluatedValue
          : typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue)
            ? cell.cachedValue
            : undefined;
      if (val === undefined) continue;
      const rawMicro = numberToExactMicro(val);
      if (rawMicro === null) {
        overflowCount++;
        continue;
      }
      obs.push({
        sheet: sh.name,
        bucket,
        unitScale,
        address: addr,
        row: cell.row,
        label: cell.rowLabel.trim(),
        normLabel,
        periodRaw,
        periodKey,
        rawValueMicro: rawMicro,
        valueMicro: rawMicro * unitScale,
        hasFormula: Boolean(cell.formula && cell.formula.trim().length > 0),
      });
    }
  }

  if (overflowCount > 0) {
    warnings.push(`Skipped ${overflowCount} cell(s) exceeding 1e24 magnitude cap.`);
  }

  const periodLabelByKey = new Map<string, string>();
  const byPeriod = new Map<string, ModelLineObs[]>();
  for (const o of obs) {
    if (!periodLabelByKey.has(o.periodKey)) periodLabelByKey.set(o.periodKey, o.periodRaw);
    const list = byPeriod.get(o.periodKey) ?? [];
    list.push(o);
    byPeriod.set(o.periodKey, list);
  }

  const sortedKeys = [...periodLabelByKey.keys()].sort(
    (a, b) => periodRecencyRank(a) - periodRecencyRank(b) || a.localeCompare(b),
  );
  const periodsAudited = sortedKeys.map((k) => periodLabelByKey.get(k)!);
  const checks: ModelAuditCheck[] = [...evalErrorChecks];

  if (sortedKeys.length === 0 && checks.length === 0) {
    warnings.push("No fiscal-period financial table columns (e.g. FY2024, Q4 2025) detected in workbook.");
  }

  const reByPeriod = new Map<string, ModelLineObs>();
  const niByPeriod = new Map<string, ModelLineObs>();
  const divByPeriod = new Map<string, ModelLineObs>();
  const equityAdjByPeriod = new Map<string, ModelLineObs[]>();

  const BS_EXCLUDE = (n: string) =>
    /\b(current|non current|intangible|fixed|other|adjusted|pre audit|pro forma|held for sale|subject to compromise|excluding)\b/.test(n);
  const NI_EXCLUDE = (n: string) =>
    /\b(margin|per share|diluted|basic|adjusted|before tax(?:es)?|pre tax|continuing|discontinued|comprehensive|attributable|noncontrolling|minority)\b/.test(n);

  for (const pKey of sortedKeys) {
    const pLabel = periodLabelByKey.get(pKey)!;
    const lines = byPeriod.get(pKey) ?? [];

    // 1. Balance Sheet Accounting Identity: Total Assets = Total Liabilities + Total Equity
    const totalAssets = findLine(
      lines,
      ["BS", "GENERAL"],
      (n) => /^total assets$/.test(n),
      (n) => /\btotal assets\b/.test(n),
      BS_EXCLUDE,
    );
    const totalLiab = findLine(
      lines,
      ["BS", "GENERAL"],
      (n) => /^total liabilities$/.test(n),
      (n) => /\btotal liabilities\b/.test(n),
      (n) => BS_EXCLUDE(n) || /\b(equity|stockholders|shareholders)\b/.test(n),
    );
    const totalEquity = findLine(
      lines,
      ["BS", "GENERAL"],
      (n) => /^total (?:stockholders |shareholders )?equity$/.test(n),
      (n) => /\btotal (?:stockholders |shareholders )?equity\b/.test(n),
      (n) => BS_EXCLUDE(n) || /\bliabilities\b/.test(n),
    );
    const totalLiabEq = findLine(
      lines,
      ["BS", "GENERAL"],
      (n) => /^total liabilities and (?:stockholders |shareholders )?equity$/.test(n),
      (n) => /\btotal liabilities and (?:stockholders |shareholders )?equity\b/.test(n),
      BS_EXCLUDE,
    );

    if (totalAssets && ((totalLiab && totalEquity) || totalLiabEq)) {
      let rhsMicro = totalLiab && totalEquity ? totalLiab.valueMicro + totalEquity.valueMicro : totalLiabEq!.valueMicro;
      // RT16-15: Handle credit-negative Balance Sheet convention (Assets > 0, Liabilities <= 0, Equity <= 0 -> Assets + L + E = 0)!
      const creditNegative =
        totalAssets.valueMicro > 0n &&
        (totalLiab && totalEquity
          ? totalLiab.valueMicro <= 0n && totalEquity.valueMicro <= 0n && rhsMicro < 0n
          : totalLiabEq !== undefined && totalLiabEq.valueMicro < 0n);
      if (creditNegative) rhsMicro = -rhsMicro;

      const diff = totalAssets.valueMicro - rhsMicro;
      const effTol = toleranceMicro * totalAssets.unitScale;
      const ok = absBig(diff) <= effTol;
      const refs = totalLiab && totalEquity ? [toRef(totalAssets), toRef(totalLiab), toRef(totalEquity)] : [toRef(totalAssets), toRef(totalLiabEq!)];
      const [expStr, actStr] = fmtPair(totalAssets.valueMicro, rhsMicro);
      checks.push({
        id: `MA-${seq++}`,
        kind: "BS_BALANCE_IDENTITY",
        period: pLabel,
        title: `Balance Sheet Identity (${pLabel}): Assets = Liabilities + Equity`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedMicro: totalAssets.valueMicro,
        actualMicro: rhsMicro,
        varianceMicro: diff,
        detail: ok
          ? `Total Assets (${expStr}) equals Liabilities + Equity (${actStr})${creditNegative ? " (credit-negative sign convention)" : ""}.`
          : `UNBALANCED BALANCE SHEET: Assets (${expStr}) != Liabilities + Equity (${actStr}), out of balance by ${fmtMicro(diff, true)}!`,
        refs,
      });
    }

    // 2. Cash Flow Statement Identity: Operating + Investing + Financing (+ FX) = Net Change in Cash
    const cfo = findLine(
      lines,
      ["CF", "GENERAL"],
      (n) => /^(?:operating cash flow|net cash (?:provided by|used in) operating activities|cash (?:flow )?from operating activities)$/.test(n),
      (n) => /\b(cash (?:flow )?from operating|operating cash flow|net cash (?:provided by|used in) operating)\b/.test(n),
    );
    const cfi = findLine(
      lines,
      ["CF", "GENERAL"],
      (n) => /^(?:investing cash flow|net cash (?:provided by|used in) investing activities|cash (?:flow )?from investing activities)$/.test(n),
      (n) => /\b(cash (?:flow )?from investing|investing cash flow|net cash (?:provided by|used in) investing)\b/.test(n),
    );
    const cff = findLine(
      lines,
      ["CF", "GENERAL"],
      (n) => /^(?:financing cash flow|net cash (?:provided by|used in) financing activities|cash (?:flow )?from financing activities)$/.test(n),
      (n) => /\b(cash (?:flow )?from financing|financing cash flow|net cash (?:provided by|used in) financing)\b/.test(n),
    );
    const fxEffect = findLine(
      lines,
      ["CF", "GENERAL"],
      (n) => /\b(effect of exchange|fx impact|foreign currency translation on cash)\b/.test(n),
      (n) => /\b(effect of exchange|fx impact|foreign currency translation on cash)\b/.test(n),
    );
    const netChgCash = findLine(
      lines,
      ["CF", "GENERAL"],
      (n) => /^(?:net (?:change|increase|decrease) in cash(?: and cash equivalents)?|change in cash)$/.test(n),
      (n) => /\b(net (?:change|increase|decrease) in cash|change in cash)\b/.test(n),
    );

    if (cfo && cfi && cff && netChgCash) {
      // RT16-15: Handle unsigned positive "used in" / "decrease in" GAAP outflows!
      const signedCfLeg = (o: ModelLineObs): bigint =>
        o.valueMicro > 0n && /\bused in\b/.test(o.normLabel) && !/\bprovided by\b/.test(o.normLabel) ? -o.valueMicro : o.valueMicro;
      const sumCf = signedCfLeg(cfo) + signedCfLeg(cfi) + signedCfLeg(cff) + (fxEffect ? fxEffect.valueMicro : 0n);
      const netSigned =
        netChgCash.valueMicro > 0n && /\bdecrease in\b/.test(netChgCash.normLabel) && !/\bincrease\b/.test(netChgCash.normLabel)
          ? -netChgCash.valueMicro
          : netChgCash.valueMicro;
      const diff = netSigned - sumCf;
      const effTol = toleranceMicro * netChgCash.unitScale;
      const ok = absBig(diff) <= effTol;
      const refs = [toRef(cfo), toRef(cfi), toRef(cff), ...(fxEffect ? [toRef(fxEffect)] : []), toRef(netChgCash)];
      const [expStr, actStr] = fmtPair(sumCf, netSigned);
      checks.push({
        id: `MA-${seq++}`,
        kind: "CF_STATEMENT_IDENTITY",
        period: pLabel,
        title: `Cash Flow Identity (${pLabel}): CFO + CFI + CFF = Net Change in Cash`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedMicro: sumCf,
        actualMicro: netSigned,
        varianceMicro: diff,
        detail: ok
          ? `Sum of CF legs (${expStr}) matches Net Change in Cash (${actStr}).`
          : `CASH FLOW FOOTING BREAK: CFO + CFI + CFF = ${expStr} vs reported Net Change in Cash ${actStr} (Δ=${fmtMicro(diff, true)}).`,
        refs,
      });
    }

    // 3. Cash Roll-Forward: Beginning Cash + Net Change in Cash = Ending Cash (RT16-09: US GAAP 10-K labels!)
    const begCash = findLine(
      lines,
      ["CF", "GENERAL"],
      (n) =>
        /^(?:beginning cash|cash at beginning|opening cash|cash(?: and cash equivalents)?(?: at)?(?: the)? beginning of(?: the)? (?:period|year))$/.test(
          n,
        ),
      (n) => /\b(beginning cash|cash at beginning|opening cash|beginning of (?:the )?(?:period|year))\b/.test(n) && /\bcash\b/.test(n),
    );
    const endCashCf = findLine(
      lines,
      ["CF", "GENERAL"],
      (n) =>
        /^(?:ending cash|cash at end|closing cash|cash(?: and cash equivalents)?(?: at)?(?: the)? end of(?: the)? (?:period|year))$/.test(
          n,
        ),
      (n) => /\b(ending cash|cash at end|closing cash|end of (?:the )?(?:period|year))\b/.test(n) && /\bcash\b/.test(n),
    );

    if (begCash && netChgCash && endCashCf) {
      const netSigned =
        netChgCash.valueMicro > 0n && /\bdecrease in\b/.test(netChgCash.normLabel) && !/\bincrease\b/.test(netChgCash.normLabel)
          ? -netChgCash.valueMicro
          : netChgCash.valueMicro;
      const calcEnd = begCash.valueMicro + netSigned;
      const diff = endCashCf.valueMicro - calcEnd;
      const effTol = toleranceMicro * endCashCf.unitScale;
      const ok = absBig(diff) <= effTol;
      const [expStr, actStr] = fmtPair(calcEnd, endCashCf.valueMicro);
      checks.push({
        id: `MA-${seq++}`,
        kind: "CF_CASH_ROLLFORWARD",
        period: pLabel,
        title: `Cash Roll-Forward (${pLabel}): Beginning + Net Change = Ending Cash`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedMicro: calcEnd,
        actualMicro: endCashCf.valueMicro,
        varianceMicro: diff,
        detail: ok
          ? `Beginning (${fmtMicro(begCash.valueMicro)}) + Change (${fmtMicro(netSigned)}) = Ending Cash (${actStr}).`
          : `CASH ROLL-FORWARD BREAK: Beginning + Change = ${expStr} vs Ending Cash ${actStr} (Δ=${fmtMicro(diff, true)}).`,
        refs: [toRef(begCash), toRef(netChgCash), toRef(endCashCf)],
      });
    }

    // 4. Cross-Statement Cash Tie-Out: CF Ending Cash = BS Cash & Equivalents (RT16-08: exclude `end of period` / `beginning of period`)
    const bsCash = findLine(
      lines,
      ["BS", "GENERAL"],
      (n) => /^(?:cash|cash and cash equivalents|cash and equivalents)$/.test(n),
      (n) => /\bcash and (?:cash )?equivalents\b/.test(n),
      (n) => /\b(beginning|ending|end of|beginning of|opening|closing|change|operating|investing|financing|flow|burn|restricted)\b/.test(n),
    );

    if (endCashCf && bsCash && !(endCashCf.sheet === bsCash.sheet && endCashCf.address === bsCash.address)) {
      const diff = bsCash.valueMicro - endCashCf.valueMicro;
      const effTol = toleranceMicro * (bsCash.unitScale > endCashCf.unitScale ? bsCash.unitScale : endCashCf.unitScale);
      const ok = absBig(diff) <= effTol;
      const [expStr, actStr] = fmtPair(endCashCf.valueMicro, bsCash.valueMicro);
      checks.push({
        id: `MA-${seq++}`,
        kind: "CROSS_STMT_CASH_TIE",
        period: pLabel,
        title: `Cross-Statement Cash Link (${pLabel}): BS Cash ↔ CF Ending Cash`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedMicro: endCashCf.valueMicro,
        actualMicro: bsCash.valueMicro,
        varianceMicro: diff,
        detail: ok
          ? `${bsCash.sheet}!${bsCash.address} (${actStr}) ties exactly to ${endCashCf.sheet}!${endCashCf.address}.`
          : `BROKEN CASH LINK: Balance Sheet Cash ${bsCash.sheet}!${bsCash.address} (${actStr}) != Cash Flow Ending Cash ${endCashCf.sheet}!${endCashCf.address} (${expStr}, Δ=${fmtMicro(diff, true)}).`,
        refs: [toRef(bsCash), toRef(endCashCf)],
      });

      // RT16-04: Flag hardcoded BS Cash EVEN IF CF Ending Cash is a formula!
      if (ok && !bsCash.hasFormula) {
        checks.push({
          id: `MA-${seq++}`,
          kind: "HARDCODED_LINK_WARNING",
          period: pLabel,
          title: `Hardcoded BS Cash Bridge (${pLabel}): ${bsCash.sheet}!${bsCash.address}`,
          status: "WARNING",
          severity: "AMBER",
          expectedMicro: endCashCf.valueMicro,
          actualMicro: bsCash.valueMicro,
          varianceMicro: 0n,
          detail: `Balance Sheet Cash ${bsCash.sheet}!${bsCash.address} is a hardcoded constant — link it directly to ${endCashCf.sheet}!${endCashCf.address} via formula.`,
          refs: [toRef(bsCash), toRef(endCashCf)],
        });
      }
    }

    // 5. Cross-Statement Net Income Tie-Out: IS Net Income = CF Net Income (RT16-05, RT16-06, RT16-08!)
    const isExactNi = (n: string) => /^(?:net income|net loss|net profit|net earnings|net income loss|net loss income)$/.test(n);
    const isBroadNi = (n: string) => /\b(?:net income|net loss)\b/.test(n);

    const isNi = findLine(lines, ["IS", "GENERAL"], isExactNi, isBroadNi, NI_EXCLUDE);
    // RT16-05: Pass 1 strictly prefers CF bucket; Pass 2 prefers distinct sheet; Pass 3 falls back to lower row on same sheet!
    const cfNiCandidates = lines.filter(
      (l) =>
        (!isNi || l.sheet !== isNi.sheet || l.address !== isNi.address) &&
        isBroadNi(l.normLabel) &&
        !NI_EXCLUDE(l.normLabel),
    );
    const cfNi =
      cfNiCandidates.find((l) => l.bucket === "CF" && isExactNi(l.normLabel)) ??
      cfNiCandidates.find((l) => l.bucket === "CF") ??
      (isNi
        ? cfNiCandidates.find((l) => l.sheet !== isNi.sheet && l.bucket !== "BS" && isExactNi(l.normLabel)) ??
          cfNiCandidates.find((l) => l.sheet !== isNi.sheet && l.bucket !== "BS") ??
          cfNiCandidates.find((l) => l.sheet === isNi.sheet && l.row > isNi.row && isExactNi(l.normLabel)) ??
          cfNiCandidates.find((l) => l.sheet === isNi.sheet && l.row > isNi.row)
        : undefined);

    if (isNi) niByPeriod.set(pKey, isNi);

    if (isNi && cfNi) {
      const diff = cfNi.valueMicro - isNi.valueMicro;
      const effTol = toleranceMicro * (isNi.unitScale > cfNi.unitScale ? isNi.unitScale : cfNi.unitScale);
      const ok = absBig(diff) <= effTol;
      const [expStr, actStr] = fmtPair(isNi.valueMicro, cfNi.valueMicro);
      checks.push({
        id: `MA-${seq++}`,
        kind: "CROSS_STMT_NET_INCOME_TIE",
        period: pLabel,
        title: `Cross-Statement Net Income Link (${pLabel}): P&L ↔ Cash Flow`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedMicro: isNi.valueMicro,
        actualMicro: cfNi.valueMicro,
        varianceMicro: diff,
        detail: ok
          ? `Cash Flow Net Income (${cfNi.sheet}!${cfNi.address}) ties to Income Statement (${isNi.sheet}!${isNi.address}) at ${expStr}.`
          : `BROKEN NET INCOME LINK: P&L Net Income ${isNi.sheet}!${isNi.address} (${expStr}) != CF Net Income ${cfNi.sheet}!${cfNi.address} (${actStr}, Δ=${fmtMicro(diff, true)}).`,
        refs: [toRef(isNi), toRef(cfNi)],
      });

      if (ok && !cfNi.hasFormula) {
        checks.push({
          id: `MA-${seq++}`,
          kind: "HARDCODED_LINK_WARNING",
          period: pLabel,
          title: `Hardcoded CF Net Income (${pLabel}): ${cfNi.sheet}!${cfNi.address}`,
          status: "WARNING",
          severity: "AMBER",
          expectedMicro: isNi.valueMicro,
          actualMicro: cfNi.valueMicro,
          varianceMicro: 0n,
          detail: `${cfNi.sheet}!${cfNi.address} is hardcoded instead of linking to ${isNi.sheet}!${isNi.address} via formula.`,
          refs: [toRef(isNi), toRef(cfNi)],
        });
      }
    }

    // Track Retained Earnings, Dividends Paid (RT16-10: exclude Dividends Received!), and Equity Adjustments (Buybacks/OCI)
    const reLine = findLine(
      lines,
      ["BS", "GENERAL"],
      (n) => /^(?:retained earnings|accumulated deficit|retained earnings accumulated deficit)$/.test(n),
      (n) => /\bretained earnings\b/.test(n) || /\baccumulated deficit\b/.test(n),
    );
    if (reLine) reByPeriod.set(pKey, reLine);

    const divLine = findLine(
      lines,
      ["CF", "BS", "GENERAL"],
      (n) => /^(?:dividends? paid|cash dividends? paid|common dividends? paid|dividends? declared)$/.test(n),
      (n) => /\b(dividends? paid|cash dividends?|common dividends?|dividends? declared)\b/.test(n),
      (n) => /\b(per share|yield|payable|received|income|from equity|investment)\b/.test(n),
    );
    if (divLine) divByPeriod.set(pKey, divLine);

    const eqAdj = lines.filter((l) =>
      /\b(share repurchas(?:e|es|ed|ing)?|stock repurchas(?:e|es|ed|ing)?|buybacks?|treasury stock|other comprehensive|stock based compensation)\b/.test(
        l.normLabel,
      ),
    );
    if (eqAdj.length > 0) equityAdjByPeriod.set(pKey, eqAdj);
  }

  // 6. Cross-Period Retained Earnings Roll-Forward (RT16-07: strictly consecutive same-granularity periods!)
  for (let i = 1; i < sortedKeys.length; i++) {
    const priKey = sortedKeys[i - 1]!;
    const curKey = sortedKeys[i]!;
    const priRe = reByPeriod.get(priKey);
    const curRe = reByPeriod.get(curKey);
    const curNi = niByPeriod.get(curKey);
    if (!priRe || !curRe || !curNi) continue;

    if (!isConsecutivePeriodPair(priKey, curKey)) {
      warnings.push(
        `Skipped Retained Earnings roll-forward for non-consecutive or mixed-granularity periods (${periodLabelByKey.get(priKey)!} → ${periodLabelByKey.get(curKey)!}).`,
      );
      continue;
    }

    const divObs = divByPeriod.get(curKey);
    const divOutflow = divObs ? absBig(divObs.valueMicro) : 0n;
    const expectedRe = priRe.valueMicro + curNi.valueMicro - divOutflow;
    const diff = curRe.valueMicro - expectedRe;
    const effTol = toleranceMicro * (curRe.unitScale > curNi.unitScale ? curRe.unitScale : curNi.unitScale);
    const ok = absBig(diff) <= effTol;
    const periodSpan = `${periodLabelByKey.get(priKey)!} → ${periodLabelByKey.get(curKey)!}`;
    const refs = [toRef(priRe), toRef(curNi), ...(divObs ? [toRef(divObs)] : []), toRef(curRe)];
    const [expStr, actStr] = fmtPair(expectedRe, curRe.valueMicro);

    const eqAdjs = equityAdjByPeriod.get(curKey) ?? [];
    const hasEquityAdjustments = !ok && eqAdjs.length > 0;

    checks.push({
      id: `MA-${seq++}`,
      kind: "RETAINED_EARNINGS_ROLLFORWARD",
      period: periodSpan,
      title: `Retained Earnings Roll-Forward (${periodSpan})`,
      status: ok ? "PASS" : hasEquityAdjustments ? "WARNING" : "FAIL",
      severity: ok ? "GREEN" : hasEquityAdjustments ? "AMBER" : "RED",
      expectedMicro: expectedRe,
      actualMicro: curRe.valueMicro,
      varianceMicro: diff,
      detail: ok
        ? `Prior RE (${fmtMicro(priRe.valueMicro)}) + NI (${fmtMicro(curNi.valueMicro)})${divObs ? ` - Div (${fmtMicro(divOutflow)})` : ""} = Current RE (${actStr}).`
        : hasEquityAdjustments
          ? `RETAINED EARNINGS VARIANCE (${fmtMicro(diff, true)}): Expected ${expStr} vs ${curRe.sheet}!${curRe.address} (${actStr}) — may reflect modeled equity adjustments (${eqAdjs.map((a) => a.label).join(", ")}).`
          : `RETAINED EARNINGS BREAK: Expected ${expStr} vs modeled ${curRe.sheet}!${curRe.address} (${actStr}, Δ=${fmtMicro(diff, true)}).`,
      refs,
    });

    // RT16-14: Flag hardcoded current Retained Earnings cell!
    if (ok && !curRe.hasFormula) {
      checks.push({
        id: `MA-${seq++}`,
        kind: "HARDCODED_LINK_WARNING",
        period: periodSpan,
        title: `Hardcoded Retained Earnings (${periodSpan}): ${curRe.sheet}!${curRe.address}`,
        status: "WARNING",
        severity: "AMBER",
        expectedMicro: expectedRe,
        actualMicro: curRe.valueMicro,
        varianceMicro: 0n,
        detail: `Current Retained Earnings ${curRe.sheet}!${curRe.address} is hardcoded — link it to Prior RE + Net Income - Dividends via formula.`,
        refs: [toRef(priRe), toRef(curRe)],
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;

  if (checks.length === 0) {
    warnings.push(
      "No 3-statement identities (Assets=Liabilities+Equity, Cash Flow footing, BS↔CF Cash, P&L↔CF Net Income, or Retained Earnings roll-forward) were detected in this workbook.",
    );
  }

  const overallStatus: ThreeStatementAuditReport["overallStatus"] =
    failCount > 0 ? "BROKEN_LINKS" : passCount > 0 && warningCount === 0 ? "INTEGRATED_PASS" : "REVIEW_REQUIRED";

  return {
    fileName: xlsxModel.fileName,
    evaluatedAtIso: new Date().toISOString(),
    periodsAudited,
    overallStatus,
    passCount,
    failCount,
    warningCount,
    checks,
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

export function buildModelAuditMarkdown(
  report: ThreeStatementAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot 3-Statement Integrated Model Audit");
  lines.push("");
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${escMd(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Engagement:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  lines.push(`- **Workbook:** ${codeSpan(report.fileName)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** (${report.passCount} Pass · ${report.failCount} Fail · ${report.warningCount} Warning · Periods: ${report.periodsAudited.length > 0 ? escMd(report.periodsAudited.join(", ")) : "None"})`,
  );
  for (const w of report.warnings) lines.push(`- **NOTE:** ${escMd(w)}`);
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("| ID | Period | Check | Expected | Actual | Variance | Status |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- |");
    for (const c of report.checks) {
      const [expStr, actStr] = fmtPair(c.expectedMicro, c.actualMicro);
      lines.push(
        `| ${escMd(c.id)} | ${escMd(c.period)} | ${escMd(c.title)} | ${expStr} | ${actStr} | ${fmtMicro(c.varianceMicro, c.varianceMicro !== 0n && absBig(c.varianceMicro) < 1000n * DECIMAL_SCALE)} | **${c.status}** |`,
      );
    }
    lines.push("");
  }
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (exact BigInt 3-statement model audit)._`);
  return lines.join("\n");
}

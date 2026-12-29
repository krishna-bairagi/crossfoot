/**
 * Crossfoot v1.9.0 — Financial Ratio & DuPont Margin Cross-Check Engine.
 *
 * Hardened against RT9-02, RT9-03, RT9-04, RT9-05, RT9-06, RT9-14:
 *  - RT9-02: Separates `DEBT_TO_EQUITY` (`Total Debt / Equity`) from `LIABILITIES_TO_EQUITY`
 *            (`Total Liabilities / Equity`) and strips table banner scaling on non-monetary reported ratios!
 *  - RT9-03: Separates Non-GAAP `ADJUSTED_EBITDA_MARGIN` from GAAP `EBITDA_MARGIN`!
 *  - RT9-04: Normalizes periods via `normalizePeriodKey()` / `extractInlinePeriod()` (zero 40-char
 *            truncation collisions & zero cross-year `"Narrative"` mixing)!
 *  - RT9-05: Uses EXACT sound BigInt `RoundingInterval` division (`num.interval / den.interval`
 *            intersecting `rep.interval`) — zero arbitrary `+0.15pp` cushion (eliminates BOTH coarse-table
 *            FPs and exact-precision FNs)!
 *  - RT9-06: Scopes lookup within each table first (avoiding segment/footnote shadowing), routes `isBps`
 *            cells into a dedicated `BPS:` bucket, and handles positive `"Net Loss"` / `"Operating Loss"` signs!
 *  - RT9-14: Deterministic hashed IDs (zero `"Q1 2025"` vs `"Q1-2025"` collisions), `AMBER` warning when
 *            reported ratio has `den <= 0` or currency mismatch (`EUR` vs `USD`), and overflow-safe BigInt division!
 */

import { extractInlinePeriod, normalizeFinancialLabel, normalizePeriodKey } from "./accounting.ts";
import { DECIMAL_SCALE, type AuditSeverity, type CrossfootReport, type ParsedFinancialNumber, type PdfExtractionResult, type RoundingInterval } from "./types.ts";

export interface FinancialRatioCheck {
  id: string;
  name: string;
  period: string;
  numeratorLabel: string;
  denominatorLabel: string;
  numeratorMicro: bigint;
  denominatorMicro: bigint;
  /** Implied ratio (e.g. 0.725 for 72.5%, or 2.15 for 2.15x) */
  impliedRatio: number;
  isPercent: boolean;
  reportedRaw?: string;
  reportedRatio?: number;
  deltaPctPoints?: number;
  severity: AuditSeverity;
  summary: string;
}

interface RatioSpec {
  id: string;
  name: string;
  numAliases: string[];
  denAliases: string[];
  reportedAliases: string[];
  isPercent: boolean;
}

const RATIO_SPECS: RatioSpec[] = [
  {
    id: "GROSS_MARGIN",
    name: "Gross Margin %",
    numAliases: ["gross profit", "gross margin dollars"],
    denAliases: ["total revenue", "revenue", "net revenue", "total net revenue", "net sales"],
    reportedAliases: ["gross margin", "gross margin %", "gross profit margin"],
    isPercent: true,
  },
  {
    id: "OPERATING_MARGIN",
    name: "Operating Margin %",
    numAliases: ["operating income", "income from operations", "operating profit", "operating loss", "ebit"],
    denAliases: ["total revenue", "revenue", "net revenue", "total net revenue", "net sales"],
    reportedAliases: ["operating margin", "operating margin %", "ebit margin"],
    isPercent: true,
  },
  {
    id: "ADJUSTED_EBITDA_MARGIN",
    name: "Adjusted EBITDA Margin %",
    numAliases: ["adjusted ebitda", "adj ebitda"],
    denAliases: ["total revenue", "revenue", "net revenue", "total net revenue", "net sales"],
    reportedAliases: ["adjusted ebitda margin", "adjusted ebitda margin %", "adj ebitda margin"],
    isPercent: true,
  },
  {
    id: "EBITDA_MARGIN",
    name: "EBITDA Margin %",
    numAliases: ["ebitda"],
    denAliases: ["total revenue", "revenue", "net revenue", "total net revenue", "net sales"],
    reportedAliases: ["ebitda margin", "ebitda margin %"],
    isPercent: true,
  },
  {
    id: "NET_MARGIN",
    name: "Net Profit Margin %",
    numAliases: ["net income", "net profit", "net earnings", "net loss"],
    denAliases: ["total revenue", "revenue", "net revenue", "total net revenue", "net sales"],
    reportedAliases: ["net margin", "net profit margin", "net income margin"],
    isPercent: true,
  },
  {
    id: "CURRENT_RATIO",
    name: "Current Ratio (x)",
    numAliases: ["total current assets", "current assets"],
    denAliases: ["total current liabilities", "current liabilities"],
    reportedAliases: ["current ratio"],
    isPercent: false,
  },
  {
    id: "DEBT_TO_EQUITY",
    name: "Debt-to-Equity (x)",
    numAliases: ["total debt", "long term debt and short term debt", "total borrowings"],
    denAliases: ["total stockholders equity", "total shareholders equity", "total equity"],
    reportedAliases: ["debt to equity", "debt to equity ratio"],
    isPercent: false,
  },
  {
    id: "LIABILITIES_TO_EQUITY",
    name: "Liabilities-to-Equity (x)",
    numAliases: ["total liabilities"],
    denAliases: ["total stockholders equity", "total shareholders equity", "total equity"],
    reportedAliases: ["liabilities to equity", "liabilities to equity ratio"],
    isPercent: false,
  },
];

function fnv1a32(s: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(16).padStart(8, "0");
}

/** RT9-14: Overflow-safe BigInt ratio division (works even for values > 10^308!). */
function bigIntRatioToNumber(num: bigint, den: bigint): number {
  if (den === 0n) return Number.NaN;
  const SCALE = 10_000_000_000n; // 10 decimal digits of ratio precision
  const scaled = (num * SCALE) / den;
  return Number(scaled) / Number(SCALE);
}

function unscaleBannerIfRatio(
  parsed: ParsedFinancialNumber,
  scaleSource: "suffix" | "banner" | "row_override" | "none",
  appliedScale: bigint,
): { valueMicro: bigint; interval: RoundingInterval } {
  // RT9-02: If a non-monetary ratio cell accidentally inherited table bannerScale, divide it back out!
  if (scaleSource === "banner" && appliedScale > 1n && !parsed.currency) {
    return {
      valueMicro: parsed.valueMicro / appliedScale,
      interval: {
        lo: parsed.interval.lo / appliedScale,
        hi: parsed.interval.hi / appliedScale,
        loInclusive: parsed.interval.loInclusive,
        hiInclusive: parsed.interval.hiInclusive,
      },
    };
  }
  return { valueMicro: parsed.valueMicro, interval: parsed.interval };
}

function negateInterval(iv: RoundingInterval): RoundingInterval {
  return {
    lo: -iv.hi,
    hi: -iv.lo,
    loInclusive: iv.hiInclusive,
    hiInclusive: iv.loInclusive,
  };
}

/**
 * RT9-05: Sound interval quotient `numIv / denIv` (in percentage points if `scaleFactor = 100n`,
 * or raw ratio if `scaleFactor = 1n`), checking exact non-empty intersection with `repIv`!
 */
function intervalsOverlapRatio(
  numIv: RoundingInterval,
  denIv: RoundingInterval,
  repIv: RoundingInterval,
  scaleFactor: bigint,
): boolean {
  // Requires strictly positive denominator interval (denIv.lo > 0n)
  if (denIv.lo <= 0n || denIv.hi <= 0n) return false;
  // RT10-18: Track exact inclusivity of denominator endpoints alongside repIv endpoints!
  const S = scaleFactor * DECIMAL_SCALE;
  const nLo = numIv.lo * S;
  const nHi = numIv.hi * S;
  const prod = [
    { v: repIv.lo * denIv.lo, inc: repIv.loInclusive && denIv.loInclusive },
    { v: repIv.lo * denIv.hi, inc: repIv.loInclusive && denIv.hiInclusive },
    { v: repIv.hi * denIv.lo, inc: repIv.hiInclusive && denIv.loInclusive },
    { v: repIv.hi * denIv.hi, inc: repIv.hiInclusive && denIv.hiInclusive },
  ];
  let rhsLo = prod[0]!.v;
  let rhsLoInc = prod[0]!.inc;
  let rhsHi = prod[0]!.v;
  let rhsHiInc = prod[0]!.inc;
  for (let i = 1; i < prod.length; i++) {
    const p = prod[i]!;
    if (p.v < rhsLo) {
      rhsLo = p.v;
      rhsLoInc = p.inc;
    } else if (p.v === rhsLo) {
      rhsLoInc = rhsLoInc || p.inc;
    }
    if (p.v > rhsHi) {
      rhsHi = p.v;
      rhsHiInc = p.inc;
    } else if (p.v === rhsHi) {
      rhsHiInc = rhsHiInc || p.inc;
    }
  }
  if (nHi < rhsLo || rhsHi < nLo) return false;
  if (nHi === rhsLo && (!numIv.hiInclusive || !rhsLoInc)) return false;
  if (rhsHi === nLo && (!rhsHiInc || !numIv.loInclusive)) return false;
  return true;
}

interface CellRec {
  label: string;
  raw: string;
  valueMicro: bigint;
  interval: RoundingInterval;
  isPercent: boolean;
  isBps: boolean;
  currency?: string;
  scaleSource: "suffix" | "banner" | "row_override" | "none";
  appliedScale: bigint;
  tableId: string;
  displayPeriod: string;
}

function isLossLabel(label: string): boolean {
  const low = label.toLowerCase();
  return /\b(?:net\s+loss|operating\s+loss|loss\s+from\s+operations)\b/.test(low) && !/\bincome\s*\(\s*loss\s*\)/.test(low);
}

/**
 * Compute and cross-check institutional financial ratios from extracted PDF tables & narrative claims.
 * Returns checks sorted by severity (RED -> AMBER -> GREEN).
 */
export function computeFinancialRatioCrossChecks(
  pdfModel: PdfExtractionResult,
): FinancialRatioCheck[] {
  // RT9-06: Index BOTH per-table (`tableId::periodKey`) AND global (`periodKey`) so same-table
  // components always match first and never get shadowed by unrelated segment/footnote tables!
  const scopes = new Map<string, { displayPeriod: string; tableId: string; cells: Map<string, CellRec> }>();

  const addToScope = (scopeKey: string, displayPeriod: string, tableId: string, rec: CellRec) => {
    const normLabel = normalizeFinancialLabel(rec.label);
    if (!normLabel) return;
    let sc = scopes.get(scopeKey);
    if (!sc) {
      sc = { displayPeriod, tableId, cells: new Map() };
      scopes.set(scopeKey, sc);
    }
    const bucket = rec.isBps ? "BPS" : rec.isPercent ? "PCT" : "AMT";
    const key = `${bucket}:${normLabel}`;
    if (!sc.cells.has(key)) sc.cells.set(key, rec);
  };

  for (const t of pdfModel.tables) {
    for (const row of t.rows) {
      for (const c of row.cells) {
        const rawPeriod = (c.colHeader?.trim() || "Current");
        const pKey = normalizePeriodKey(rawPeriod) || `raw:${rawPeriod.toLowerCase()}`;
        const rec: CellRec = {
          label: c.rowLabel || row.label,
          raw: c.parsed.raw,
          valueMicro: c.parsed.valueMicro,
          interval: c.parsed.interval,
          isPercent: c.parsed.isPercent,
          isBps: c.parsed.isBps,
          currency: c.parsed.currency,
          scaleSource: c.scaleSource,
          appliedScale: c.appliedScale,
          tableId: t.id,
          displayPeriod: rawPeriod,
        };
        addToScope(`table:${t.id}::${pKey}`, rawPeriod, t.id, rec);
        addToScope(`global::${pKey}`, rawPeriod, "__global__", rec);
      }
    }
  }

  // RT9-04: Extract inline period on narrative claims; NEVER mix undated narrative claims across periods!
  for (const nc of pdfModel.narrativeClaims) {
    const inlineP = extractInlinePeriod(`${nc.label} ${nc.contextSnippet}`);
    if (!inlineP) continue;
    const pKey = normalizePeriodKey(inlineP);
    if (!pKey) continue;
    const rec: CellRec = {
      label: nc.label,
      raw: nc.parsed.raw,
      valueMicro: nc.parsed.valueMicro,
      interval: nc.parsed.interval,
      isPercent: nc.parsed.isPercent,
      isBps: nc.parsed.isBps,
      currency: nc.parsed.currency,
      scaleSource: "none",
      appliedScale: 1n,
      tableId: "__narrative__",
      displayPeriod: inlineP,
    };
    addToScope(`global::${pKey}`, inlineP, "__global__", rec);
  }

  const findAlias = (
    cellMap: Map<string, CellRec>,
    aliases: string[],
    buckets: Array<"AMT" | "PCT" | "BPS">,
  ): CellRec | undefined => {
    for (const alias of aliases) {
      const norm = normalizeFinancialLabel(alias);
      for (const b of buckets) {
        const hit = cellMap.get(`${b}:${norm}`);
        if (hit) return hit;
      }
    }
    return undefined;
  };

  const out: FinancialRatioCheck[] = [];
  const emittedKeys = new Set<string>();

  // Process per-table scopes FIRST, then global scopes for cross-table / narrative ratios!
  const orderedScopes = [...scopes.entries()].sort((a, b) => {
    const aGlobal = a[0].startsWith("global::") ? 1 : 0;
    const bGlobal = b[0].startsWith("global::") ? 1 : 0;
    return aGlobal - bGlobal;
  });

  for (const [scopeKey, scope] of orderedScopes) {
    const periodKeyPart = scopeKey.split("::")[1] ?? scope.displayPeriod;
    for (const spec of RATIO_SPECS) {
      const dedupKey = `${spec.id}::${periodKeyPart}`;
      if (emittedKeys.has(dedupKey)) continue;

      const numRec = findAlias(scope.cells, spec.numAliases, ["AMT"]);
      const denRec = findAlias(scope.cells, spec.denAliases, ["AMT"]);
      if (!numRec || !denRec) continue;

      const repBuckets: Array<"AMT" | "PCT" | "BPS"> = spec.isPercent ? ["PCT", "BPS"] : ["AMT"];
      let repRec = findAlias(scope.cells, spec.reportedAliases, repBuckets);
      // RT9-04: If same-table has components without reported margin, cross-check against normalized-period global reported margin!
      if (!repRec && !scopeKey.startsWith("global::")) {
        const globalScope = scopes.get(`global::${periodKeyPart}`);
        if (globalScope) repRec = findAlias(globalScope.cells, spec.reportedAliases, repBuckets);
      }

      // RT9-14: Check currency mismatch when both carry explicit currencies (e.g. EUR vs USD)
      if (numRec.currency && denRec.currency && numRec.currency !== denRec.currency) {
        emittedKeys.add(dedupKey);
        out.push({
          id: `RATIO-${spec.id}-${fnv1a32(`${scope.displayPeriod}|${scopeKey}`)}`,
          name: spec.name,
          period: scope.displayPeriod,
          numeratorLabel: numRec.label,
          denominatorLabel: denRec.label,
          numeratorMicro: numRec.valueMicro,
          denominatorMicro: denRec.valueMicro,
          impliedRatio: Number.NaN,
          isPercent: spec.isPercent,
          reportedRaw: repRec?.raw,
          severity: "AMBER",
          summary: `CURRENCY MISMATCH: Cannot compute ${spec.name} across ${numRec.currency} (${numRec.label}) and ${denRec.currency} (${denRec.label}).`,
        });
        continue;
      }

      // RT9-06: Handle positive "Net Loss" / "Operating Loss" rows (e.g. "Net Loss $20M" -> -$20M)
      let effNumMicro = numRec.valueMicro;
      let effNumInterval = numRec.interval;
      if (effNumMicro > 0n && isLossLabel(numRec.label)) {
        effNumMicro = -effNumMicro;
        effNumInterval = negateInterval(effNumInterval);
      }

      // RT9-14: If denominator <= 0, emit AMBER warning when an explicit reported ratio exists!
      if (denRec.valueMicro <= 0n || denRec.interval.lo <= 0n) {
        if (repRec) {
          emittedKeys.add(dedupKey);
          out.push({
            id: `RATIO-${spec.id}-${fnv1a32(`${scope.displayPeriod}|${scopeKey}`)}`,
            name: spec.name,
            period: scope.displayPeriod,
            numeratorLabel: numRec.label,
            denominatorLabel: denRec.label,
            numeratorMicro: effNumMicro,
            denominatorMicro: denRec.valueMicro,
            impliedRatio: denRec.valueMicro === 0n ? Number.NaN : bigIntRatioToNumber(effNumMicro, denRec.valueMicro),
            isPercent: spec.isPercent,
            reportedRaw: repRec.raw,
            severity: "AMBER",
            summary: `REVIEW RATIO: Reported ${repRec.raw}, but denominator '${denRec.label}' is non-positive (${denRec.raw}).`,
          });
        }
        continue;
      }

      const impliedRatio = bigIntRatioToNumber(effNumMicro, denRec.valueMicro);
      if (!Number.isFinite(impliedRatio)) continue;

      let severity: AuditSeverity = "GREEN";
      let reportedRatio: number | undefined;
      let deltaPctPoints: number | undefined;
      let summary: string;

      if (spec.isPercent) {
        const impliedPct = impliedRatio * 100;
        if (repRec) {
          // Convert bps to percentage points (100 bps = 1.00%)
          const repValMicro = repRec.isBps ? repRec.valueMicro / 100n : repRec.valueMicro;
          const repIv: RoundingInterval = repRec.isBps
            ? {
                lo: repRec.interval.lo / 100n,
                hi: repRec.interval.hi / 100n,
                loInclusive: repRec.interval.loInclusive,
                hiInclusive: repRec.interval.hiInclusive,
              }
            : repRec.interval;
          const repPct = bigIntRatioToNumber(repValMicro, DECIMAL_SCALE);
          reportedRatio = repPct / 100;
          deltaPctPoints = Math.abs(repPct - impliedPct);
          // RT9-05: Exact BigInt RoundingInterval intersection check!
          const plausible = intervalsOverlapRatio(effNumInterval, denRec.interval, repIv, 100n);
          if (!plausible) {
            severity = "RED";
            summary = `RATIO BREAK: Reported ${repRec.raw} vs implied ${impliedPct.toFixed(1)}% (${numRec.label} / ${denRec.label}, Δ ${deltaPctPoints.toFixed(2)}pp)`;
          } else {
            summary = `Verified ${repRec.raw} ≈ implied ${impliedPct.toFixed(1)}% (${numRec.label} / ${denRec.label})`;
          }
        } else {
          summary = `Derived ${impliedPct.toFixed(1)}% (${numRec.label} / ${denRec.label})`;
        }
      } else {
        if (repRec) {
          const unscaled = unscaleBannerIfRatio(
            {
              raw: repRec.raw,
              valueMicro: repRec.valueMicro,
              displayedValueMicro: repRec.valueMicro,
              unitStepMicro: 1n,
              scaleMultiplier: repRec.appliedScale,
              displayedDecimals: 2,
              isPercent: false,
              isBps: false,
              isZeroDash: false,
              isNegativeParen: false,
              currency: repRec.currency,
              localeUsed: "US",
              interval: repRec.interval,
            },
            repRec.scaleSource,
            repRec.appliedScale,
          );
          reportedRatio = bigIntRatioToNumber(unscaled.valueMicro, DECIMAL_SCALE);
          const plausible = intervalsOverlapRatio(effNumInterval, denRec.interval, unscaled.interval, 1n);
          if (!plausible) {
            severity = "RED";
            summary = `RATIO BREAK: Reported ${repRec.raw} vs implied ${impliedRatio.toFixed(2)}x (${numRec.label} / ${denRec.label})`;
          } else {
            summary = `Verified ${repRec.raw} ≈ implied ${impliedRatio.toFixed(2)}x (${numRec.label} / ${denRec.label})`;
          }
        } else {
          summary = `Derived ${impliedRatio.toFixed(2)}x (${numRec.label} / ${denRec.label})`;
        }
      }

      emittedKeys.add(dedupKey);
      out.push({
        id: `RATIO-${spec.id}-${fnv1a32(`${scope.displayPeriod}|${periodKeyPart}`)}`,
        name: spec.name,
        period: scope.displayPeriod,
        numeratorLabel: numRec.label,
        denominatorLabel: denRec.label,
        numeratorMicro: effNumMicro,
        denominatorMicro: denRec.valueMicro,
        impliedRatio,
        isPercent: spec.isPercent,
        reportedRaw: repRec?.raw,
        reportedRatio,
        deltaPctPoints,
        severity,
        summary,
      });
    }
  }

  const order: Record<AuditSeverity, number> = { RED: 0, AMBER: 1, GREEN: 2 };
  out.sort((a, b) => order[a.severity] - order[b.severity] || a.name.localeCompare(b.name));
  return out;
}

export interface AuditReadinessScore {
  /** Deterministic 0..100 composite audit readiness score */
  score: number;
  grade: "A+" | "A" | "B" | "C" | "D" | "F";
  verdict: "READY_TO_FILE" | "REVIEW_REQUIRED" | "DO_NOT_FILE";
  breakdown: {
    tieOutScore: number; // 0..45
    footingScore: number; // 0..20
    excelHygieneScore: number; // 0..20
    ratioScore: number; // 0..10
    signOffBonus: number; // 0..5
  };
  openRedBlockers: number;
}

/**
 * Crossfoot v2.0.0 — Deterministic Audit Readiness Score (`0..100`, `A+..F` grade).
 * Transparent weighted rubric:
 *  - Tie-Out Integrity (45 pts): penalizes open RED breaks (-12 each) & AMBER reviews (-3 each)
 *  - Footing & Accounting Identity (20 pts): penalizes RED footing/BS/CF breaks (-10 each)
 *  - Excel AST Model Hygiene (20 pts): penalizes RED AST risks (-8 each) & AMBER risks (-2 each)
 *  - Financial Ratio Cross-Checks (10 pts): penalizes RED ratio breaks (-5 each) & AMBER (-2 each)
 *  - Reviewer Sign-Off Coverage (5 pts): proportional to signed-off findings (or full 5 if 0 open breaks)
 */
export function computeAuditReadinessScore(
  report: CrossfootReport,
  ratios: FinancialRatioCheck[] = [],
): AuditReadinessScore {
  // RT10-11: Latest sign-off decision per findingId wins (so newer FLAGGED_FOR_CLIENT overrides stale APPROVED!)
  const latestDecisionById = new Map<string, { decision: string; ts: number; idx: number }>();
  for (let i = 0; i < report.signOffs.length; i++) {
    const s = report.signOffs[i]!;
    const ts = Date.parse(s.timestampIso);
    const prev = latestDecisionById.get(s.findingId);
    if (!prev || (Number.isFinite(ts) && (!Number.isFinite(prev.ts) || ts >= prev.ts)) || !Number.isFinite(ts)) {
      latestDecisionById.set(s.findingId, { decision: s.decision, ts, idx: i });
    }
  }
  const isResolvedBySignOff = (id: string, allowDismiss: boolean): boolean => {
    const rec = latestDecisionById.get(id);
    if (!rec) return false;
    if (rec.decision === "APPROVED") return true;
    return allowDismiss && rec.decision === "DISMISSED";
  };

  // RT10-01: Scanned PDF, 0 tie-outs, or 0 matched checks CANNOT score 100/100 A+ READY_TO_FILE!
  const matchedTieCount = report.tieOuts.filter((t) => t.matchMethod !== "UNMATCHED").length;
  const insufficientCoverage = report.isScannedPdf || report.tieOuts.length === 0 || matchedTieCount === 0;

  const openRedTie = report.tieOuts.filter((t) => t.severity === "RED" && !isResolvedBySignOff(t.id, true)).length;
  const openAmberTie = report.tieOuts.filter((t) => t.severity === "AMBER" && !isResolvedBySignOff(t.id, true)).length;
  // RT10-11: Critical accounting identity breaks (BS/CF) & CIRCULAR_REFERENCE require APPROVED (not DISMISSED)!
  const openRedFoot = report.footingChecks.filter((f) => {
    const allowDismiss = f.kind !== "BALANCE_SHEET_IDENTITY" && f.kind !== "CASH_FLOW_TIE";
    return f.severity === "RED" && !isResolvedBySignOff(f.id, allowDismiss);
  }).length;
  const openAmberFoot = report.footingChecks.filter((f) => f.severity === "AMBER" && !isResolvedBySignOff(f.id, true)).length;
  const openRedXlsx = report.xlsxFindings.filter((x) => {
    const allowDismiss = x.kind !== "CIRCULAR_REFERENCE";
    return x.severity === "RED" && !isResolvedBySignOff(x.id, allowDismiss);
  }).length;
  const openAmberXlsx = report.xlsxFindings.filter((x) => x.severity === "AMBER" && !isResolvedBySignOff(x.id, true)).length;
  const redRatios = ratios.filter((r) => r.severity === "RED").length;
  const amberRatios = ratios.filter((r) => r.severity === "AMBER").length;
  const redWarnings = report.warnings.filter((w) => w.startsWith("[RED]")).length;

  const tieOutScore = insufficientCoverage ? 0 : Math.max(0, 45 - openRedTie * 12 - openAmberTie * 3);
  const footingScore = Math.max(0, 20 - openRedFoot * 10 - openAmberFoot * 3);
  const excelHygieneScore = Math.max(0, 20 - openRedXlsx * 8 - openAmberXlsx * 2);
  const ratioScore = Math.max(0, 10 - redRatios * 5 - amberRatios * 2);

  // RT10-11: Strictly intersect resolved sign-offs with actual actionable finding IDs (NEVER GREEN or orphaned IDs!)
  const actionableIds = new Set<string>();
  for (const t of report.tieOuts) if (t.severity !== "GREEN") actionableIds.add(t.id);
  for (const f of report.footingChecks) if (f.severity !== "GREEN") actionableIds.add(f.id);
  for (const x of report.xlsxFindings) actionableIds.add(x.id);

  let resolvedActionable = 0;
  for (const id of actionableIds) {
    if (isResolvedBySignOff(id, true)) resolvedActionable++;
  }
  const totalActionable = actionableIds.size;
  const signOffBonus = insufficientCoverage
    ? 0
    : totalActionable === 0
      ? redRatios === 0 && amberRatios === 0 && redWarnings === 0
        ? 5
        : 0
      : Math.round((resolvedActionable / totalActionable) * 5);

  const openRedBlockers = openRedTie + openRedFoot + openRedXlsx + redRatios + redWarnings + (insufficientCoverage ? 1 : 0);
  const openAmberCount = openAmberTie + openAmberFoot + openAmberXlsx + amberRatios;

  let rawScore = Math.max(0, Math.min(100, tieOutScore + footingScore + excelHygieneScore + ratioScore + signOffBonus));
  // RT10-01 & RT10-11: Keep numeric score coherent with blockers (never 95/100 B alongside DO_NOT_FILE!)
  if (insufficientCoverage) rawScore = Math.min(rawScore, 45);
  if (openRedBlockers > 0) rawScore = Math.min(rawScore, 79);
  const score = rawScore;

  let grade: AuditReadinessScore["grade"];
  if (score >= 97 && openRedBlockers === 0 && openAmberCount === 0) grade = "A+";
  else if (score >= 90 && openRedBlockers === 0) grade = "A";
  else if (score >= 80 && openRedBlockers === 0) grade = "B";
  else if (score >= 65) grade = "C";
  else if (score >= 50) grade = "D";
  else grade = "F";

  const verdict: AuditReadinessScore["verdict"] =
    openRedBlockers === 0 && !insufficientCoverage && score >= 90
      ? "READY_TO_FILE"
      : openRedBlockers > 0 || insufficientCoverage || score < 70
        ? "DO_NOT_FILE"
        : "REVIEW_REQUIRED";

  return {
    score,
    grade,
    verdict,
    breakdown: {
      tieOutScore,
      footingScore,
      excelHygieneScore,
      ratioScore,
      signOffBonus,
    },
    openRedBlockers,
  };
}

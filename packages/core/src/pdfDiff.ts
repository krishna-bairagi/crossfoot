/**
 * Crossfoot v1.6.0 — PDF-to-PDF Financial Redline Diff Engine.
 *
 * Hardened against RT6-03, RT6-04, RT6-05, RT6-08, RT6-09, RT6-10 & RT6-15:
 *  - RT6-03: Surfaces scanned / low-text / broken-CMap PDF warnings (never silent false-green 0 diffs!)
 *  - RT6-04: Diffs BOTH table `allNumericCells` AND prose `narrativeClaims`!
 *  - RT6-05: Detects currency flips (`$48,250` -> `€48,250` = RED) & formats JPY/CHF/CAD/AUD/unitless accurately!
 *  - RT6-08: Skips dollar `materialityMicro` on `%` and `bps` rows!
 *  - RT6-09: Detects combined sign+scale shifts, small `<$10K` banner scale regressions & `(%)` headerless labels!
 *  - RT6-10: Multiset `FOOTING_REGRESSION` tracking (stripping `(N line items)`) + unique content-addressed `PDIFF-` IDs!
 *  - RT6-15: Closest-magnitude tie-breaker for reordered duplicate row labels!
 */

import {
  absBigInt,
  formatMicroMoney,
  intervalGap,
  intervalsIntersect,
  negateInterval,
  safeDeltaBps,
  scaleInterval,
} from "./decimal.ts";
import {
  canonicalConceptForLabel,
  hasExplicitPeriod,
  normalizeFinancialLabel,
  periodsCompatible,
  runPdfFootingAndIdentityChecks,
} from "./accounting.ts";
import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type ParsedFinancialNumber,
  type PdfDiffItem,
  type PdfDiffReport,
  type PdfExtractionResult,
} from "./types.ts";

export const MAX_PDF_DIFF_ITEMS = 5000;

function stableHash8(input: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < input.length; i++) {
    h ^= input.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(16).padStart(8, "0");
}

function escMdCell(raw: string): string {
  return raw
    .replace(/[\r\n]+/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "'")
    .trim();
}

function escMdInline(raw: string): string {
  return raw
    .replace(/[\r\n]+/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "'")
    .trim();
}

type PdfUnitClass = "pct" | "bps" | "num";

interface DiffablePdfPoint {
  kind: "TABLE" | "NARRATIVE";
  page: number;
  label: string;
  period?: string;
  rawText: string;
  parsed: ParsedFinancialNumber;
  appliedScale: bigint;
}

const PCT_LABEL_RE = /\(\s*%\s*\)|\b(?:percent|percentage|margin\s*\(%\))\b/i;
const DOLLAR_LABEL_RE = /\(\s*[$€£¥]/;

function classifyPointUnit(pt: DiffablePdfPoint): PdfUnitClass {
  if (pt.parsed.isPercent || pt.rawText.includes("%")) return "pct";
  if (pt.parsed.isBps || /\bbps\b/i.test(pt.rawText)) return "bps";
  // RT6-09: Headerless percent rows like "Gross Margin (%)" with "72.5"
  if (!pt.parsed.currency && !DOLLAR_LABEL_RE.test(pt.label) && PCT_LABEL_RE.test(pt.label)) return "pct";
  return "num";
}

function normPeriodStr(p?: string): string {
  return (p ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");
}

function currencySymbolForCode(code?: string): string {
  switch (code) {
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
    default:
      return "";
  }
}

/** RT6-05: Accurate currency / unitless formatting for JPY, CHF, CAD, AUD & counts (never slaps `$` on headcount!) */
function formatPdfDelta(deltaMicro: bigint, pt: DiffablePdfPoint): string {
  const unit = classifyPointUnit(pt);
  if (unit === "pct") {
    return formatMicroMoney(deltaMicro, { isPercent: true, decimals: 2 });
  }
  if (unit === "bps") {
    const bpsVal = Number(deltaMicro) / 1_000_000;
    return `${bpsVal >= 0 ? "+" : ""}${bpsVal.toFixed(1)} bps`;
  }
  return formatMicroMoney(deltaMicro, { currencySymbol: currencySymbolForCode(pt.parsed.currency) });
}

function normalizeFootingTitle(title: string): string {
  // RT6-10: Strip dynamic `(N line items)` count so adding 1 row to an already-broken table doesn't emit false regression!
  return normalizeFinancialLabel(title.replace(/\(\s*\d+\s+line\s+items?\s*\)/gi, ""));
}

export interface PdfDiffOptions {
  materialityMicro?: bigint;
  materialityBps?: number;
}

/**
 * Compare two extracted PDF financial documents (`priorPdf` -> `currentPdf`) line-by-line (tables + narrative claims!).
 */
export function diffPdfFinancials(
  priorPdf: PdfExtractionResult,
  currentPdf: PdfExtractionResult,
  opts: PdfDiffOptions = {},
): PdfDiffReport {
  const startMs = performance.now();
  const materialityMicro = opts.materialityMicro && opts.materialityMicro > 0n ? opts.materialityMicro : 0n;
  const materialityBps =
    typeof opts.materialityBps === "number" && Number.isFinite(opts.materialityBps) && opts.materialityBps > 0
      ? Math.min(10_000, Math.round(opts.materialityBps))
      : 0;

  // RT6-08: Never compare `%` or `bps` cells against dollar `materialityMicro`!
  const isMaterial = (deltaMicro: bigint, baseMicro: bigint, unit: PdfUnitClass): boolean => {
    const absD = absBigInt(deltaMicro);
    if (absD === 0n) return false;
    if (unit === "num" && materialityMicro > 0n && absD < materialityMicro) return false;
    if (materialityBps > 0) {
      const denom = absBigInt(baseMicro);
      if (denom > 0n) {
        const bps = Math.abs(safeDeltaBps(deltaMicro, denom));
        if (bps < materialityBps) return false;
      }
    }
    return true;
  };

  // RT6-03: Collect scanned / low-text / broken-CMap warnings instead of silently passing!
  const warnings: string[] = [];
  const priorScannedPages = [...(priorPdf.scannedPages ?? [])];
  const currentScannedPages = [...(currentPdf.scannedPages ?? [])];
  if (priorPdf.isScannedOrLowText || priorScannedPages.length > 0) {
    warnings.push(
      `SCANNED / LOW-TEXT PDF (v1: ${priorPdf.fileName}): page(s) ${priorScannedPages.join(", ") || "all"} lack a digital text layer — redline coverage is incomplete.`,
    );
  }
  if (currentPdf.isScannedOrLowText || currentScannedPages.length > 0) {
    warnings.push(
      `SCANNED / LOW-TEXT PDF (v2: ${currentPdf.fileName}): page(s) ${currentScannedPages.join(", ") || "all"} lack a digital text layer — redline coverage is incomplete.`,
    );
  }
  if ((priorPdf.brokenCmapPages?.length ?? 0) > 0) {
    warnings.push(`Broken PDF font CMap detected in v1 (${priorPdf.fileName}) on page(s) ${priorPdf.brokenCmapPages.join(", ")}.`);
  }
  if ((currentPdf.brokenCmapPages?.length ?? 0) > 0) {
    warnings.push(`Broken PDF font CMap detected in v2 (${currentPdf.fileName}) on page(s) ${currentPdf.brokenCmapPages.join(", ")}.`);
  }

  // RT6-10: Unique content-addressed ID allocator
  const usedIds = new Map<string, number>();
  const allocId = (seed: string): string => {
    const base = `PDIFF-${stableHash8(seed)}`;
    const prev = usedIds.get(base) ?? 0;
    usedIds.set(base, prev + 1);
    return prev === 0 ? base : `${base}-${prev + 1}`;
  };

  const allItems: PdfDiffItem[] = [];
  let signFlippedCount = 0;
  let scaleChangedCount = 0;
  let valueChangedCount = 0;
  let footingRegressionCount = 0;
  let linesAddedCount = 0;
  let linesRemovedCount = 0;

  // RT6-04: Combine BOTH table cells AND narrative claims for complete financial redline coverage!
  const toPoints = (pdf: PdfExtractionResult): DiffablePdfPoint[] => [
    ...pdf.allNumericCells.map((c) => ({
      kind: "TABLE" as const,
      page: c.page,
      label: c.rowLabel,
      period: c.colHeader,
      rawText: c.rawText,
      parsed: c.parsed,
      appliedScale: c.appliedScale,
    })),
    ...pdf.narrativeClaims.map((n) => ({
      kind: "NARRATIVE" as const,
      page: n.page,
      label: n.label,
      period: undefined,
      rawText: n.rawText,
      parsed: n.parsed,
      appliedScale: n.parsed.scaleMultiplier,
    })),
  ];

  const priorPts = toPoints(priorPdf);
  const curPts = toPoints(currentPdf);
  const matchedCurIndices = new Set<number>();

  const curByNormLabel = new Map<string, number[]>();
  const curByConcept = new Map<string, number[]>();
  curPts.forEach((c, idx) => {
    const unit = classifyPointUnit(c);
    const nl = `${c.kind}||${normalizeFinancialLabel(c.label)}||${unit}`;
    const list = curByNormLabel.get(nl) ?? [];
    list.push(idx);
    curByNormLabel.set(nl, list);

    const concept = canonicalConceptForLabel(c.label);
    if (concept) {
      const ck = `${c.kind}||${concept}||${unit}`;
      const cList = curByConcept.get(ck) ?? [];
      cList.push(idx);
      curByConcept.set(ck, cList);
    }
  });

  const findBestPartner = (pPt: DiffablePdfPoint): number | null => {
    const unit = classifyPointUnit(pPt);
    const nlKey = `${pPt.kind}||${normalizeFinancialLabel(pPt.label)}||${unit}`;
    const pPeriodNorm = normPeriodStr(pPt.period);
    const pHasExplicit = hasExplicitPeriod(pPt.period);

    const pickFrom = (indices: number[] | undefined, requireExplicitPeriod: boolean): number | null => {
      if (!indices || indices.length === 0) return null;
      let bestIdx: number | null = null;
      let bestScore = -1;
      let bestDist: bigint | null = null;
      for (const idx of indices) {
        if (matchedCurIndices.has(idx)) continue;
        const cand = curPts[idx]!;
        if (requireExplicitPeriod && pPt.kind === "TABLE") {
          if (!pHasExplicit || !hasExplicitPeriod(cand.period)) continue;
          if (!periodsCompatible(pPt.period, cand.period)) continue;
        } else if (pPt.kind === "TABLE") {
          const cPeriodNorm = normPeriodStr(cand.period);
          if (pHasExplicit && hasExplicitPeriod(cand.period)) {
            if (!periodsCompatible(pPt.period, cand.period)) continue;
          } else if (pPeriodNorm && cPeriodNorm && pPeriodNorm !== cPeriodNorm) {
            continue;
          }
        }
        let score = 10;
        if (pPeriodNorm && pPeriodNorm === normPeriodStr(cand.period)) score += 50;
        if (pPt.page === cand.page) score += 15;
        if (pPt.parsed.valueMicro === cand.parsed.valueMicro) score += 25;
        // RT6-15: Break tied scores by closest numerical magnitude so reordered duplicate rows match accurately!
        const dist = absBigInt(pPt.parsed.valueMicro - cand.parsed.valueMicro);
        if (score > bestScore || (score === bestScore && (bestDist === null || dist < bestDist))) {
          bestScore = score;
          bestDist = dist;
          bestIdx = idx;
        }
      }
      return bestIdx;
    };

    const exact = pickFrom(curByNormLabel.get(nlKey), false);
    if (exact !== null) return exact;

    const concept = canonicalConceptForLabel(pPt.label);
    if (concept) {
      return pickFrom(curByConcept.get(`${pPt.kind}||${concept}||${unit}`), true);
    }
    return null;
  };

  for (let pIdx = 0; pIdx < priorPts.length; pIdx++) {
    const pPt = priorPts[pIdx]!;
    const unit = classifyPointUnit(pPt);
    const matchIdx = findBestPartner(pPt);
    if (matchIdx === null) {
      linesRemovedCount++;
      const isHeadline = canonicalConceptForLabel(pPt.label) !== null;
      const isNonZero = absBigInt(pPt.parsed.valueMicro) > 0n;
      const sev: AuditSeverity =
        isHeadline && isNonZero && isMaterial(pPt.parsed.valueMicro, pPt.parsed.valueMicro, unit) ? "RED" : "AMBER";
      allItems.push({
        id: allocId(`REM|${pPt.kind}|${pPt.page}|${pPt.label}|${pPt.period ?? ""}|${pPt.rawText}`),
        severity: sev,
        kind: "LINE_REMOVED",
        label: pPt.kind === "NARRATIVE" ? `[Narrative] ${pPt.label}` : pPt.label,
        period: pPt.period,
        priorPage: pPt.page,
        priorRaw: pPt.rawText,
        priorValueMicro: pPt.parsed.valueMicro,
        deltaMicro: unit === "num" ? -pPt.parsed.valueMicro : undefined,
        summary: `${pPt.kind === "NARRATIVE" ? "Narrative claim" : "Line"} removed from v2: "${pPt.label}"${pPt.period ? ` (${pPt.period})` : ""} was ${pPt.rawText} on v1 p.${pPt.page}.`,
      });
      continue;
    }

    matchedCurIndices.add(matchIdx);
    const cPt = curPts[matchIdx]!;
    const deltaMicro = cPt.parsed.valueMicro - pPt.parsed.valueMicro;
    const displayLabel = cPt.kind === "NARRATIVE" ? `[Narrative] ${cPt.label}` : cPt.label;

    // RT6-05: Detect currency flip (`$48,250` -> `€48,250` or currency -> unitless) BEFORE skipping deltaMicro === 0n!
    const pCurr = pPt.parsed.currency;
    const cCurr = cPt.parsed.currency;
    if (pCurr && cCurr && pCurr !== cCurr) {
      valueChangedCount++;
      allItems.push({
        id: allocId(`CURR|${cPt.kind}|${cPt.label}|${cPt.period ?? ""}|${pCurr}|${cCurr}`),
        severity: "RED",
        kind: "VALUE_CHANGED",
        label: displayLabel,
        period: cPt.period ?? pPt.period,
        priorPage: pPt.page,
        currentPage: cPt.page,
        priorRaw: pPt.rawText,
        currentRaw: cPt.rawText,
        priorValueMicro: pPt.parsed.valueMicro,
        currentValueMicro: cPt.parsed.valueMicro,
        summary: `CURRENCY CHANGED (${pCurr} → ${cCurr}): "${cPt.label}" changed from ${pPt.rawText} (v1 p.${pPt.page}) to ${cPt.rawText} (v2 p.${cPt.page}).`,
      });
      continue;
    }

    if (deltaMicro === 0n && pPt.rawText.trim() === cPt.rawText.trim()) continue;

    const denom = absBigInt(pPt.parsed.valueMicro !== 0n ? pPt.parsed.valueMicro : cPt.parsed.valueMicro);
    const deltaBps = denom > 0n ? safeDeltaBps(deltaMicro, denom) : undefined;
    const storedDeltaMicro = unit === "num" ? deltaMicro : undefined;

    // 1. Check Sign Flip (`$12,500` <-> `($12,500)`) AND combined Sign + Scale shift (RT6-09!)
    const signOpposite =
      pPt.parsed.valueMicro !== 0n &&
      cPt.parsed.valueMicro !== 0n &&
      (pPt.parsed.valueMicro > 0n) !== (cPt.parsed.valueMicro > 0n);

    if (signOpposite && intervalsIntersect(negateInterval(pPt.parsed.interval), cPt.parsed.interval)) {
      signFlippedCount++;
      allItems.push({
        id: allocId(`SIGN|${cPt.kind}|${cPt.label}|${cPt.period ?? ""}|${pPt.rawText}|${cPt.rawText}`),
        severity: "RED",
        kind: "SIGN_FLIPPED",
        label: displayLabel,
        period: cPt.period ?? pPt.period,
        priorPage: pPt.page,
        currentPage: cPt.page,
        priorRaw: pPt.rawText,
        currentRaw: cPt.rawText,
        priorValueMicro: pPt.parsed.valueMicro,
        currentValueMicro: cPt.parsed.valueMicro,
        deltaMicro: storedDeltaMicro,
        deltaBps,
        summary: `SIGN FLIPPED in v2: "${cPt.label}" changed from ${pPt.rawText} (v1 p.${pPt.page}) to ${cPt.rawText} (v2 p.${cPt.page}) — check dropped parentheses/minus!`,
      });
      continue;
    }

    // 2. Check Unit Scale Flip (1,000x / 1,000,000x, including combined sign+scale & explicit appliedScale shifts <$10K — RT6-09!)
    const maxMag =
      absBigInt(pPt.parsed.valueMicro) > absBigInt(cPt.parsed.valueMicro)
        ? absBigInt(pPt.parsed.valueMicro)
        : absBigInt(cPt.parsed.valueMicro);
    const scaleBannerChanged =
      pPt.appliedScale !== cPt.appliedScale &&
      (pPt.appliedScale * 1_000n === cPt.appliedScale ||
        cPt.appliedScale * 1_000n === pPt.appliedScale ||
        pPt.appliedScale * 1_000_000n === cPt.appliedScale ||
        cPt.appliedScale * 1_000_000n === pPt.appliedScale);

    if (
      unit === "num" &&
      pPt.parsed.valueMicro !== 0n &&
      cPt.parsed.valueMicro !== 0n &&
      (scaleBannerChanged || maxMag >= 10_000n * 1_000_000n)
    ) {
      let scaleHit: string | null = null;
      let combinedSign = false;
      for (const factor of [1_000n, 1_000_000n]) {
        const sameSignHit =
          intervalsIntersect(scaleInterval(pPt.parsed.interval, factor), cPt.parsed.interval) ||
          intervalsIntersect(pPt.parsed.interval, scaleInterval(cPt.parsed.interval, factor));
        const oppSignHit =
          !sameSignHit &&
          signOpposite &&
          (intervalsIntersect(negateInterval(scaleInterval(pPt.parsed.interval, factor)), cPt.parsed.interval) ||
            intervalsIntersect(pPt.parsed.interval, negateInterval(scaleInterval(cPt.parsed.interval, factor))));
        if (sameSignHit || oppSignHit) {
          scaleHit = factor === 1_000n ? "1,000× ($K vs $M)" : "1,000,000× ($1 vs $M)";
          combinedSign = oppSignHit;
          break;
        }
      }
      if (scaleHit) {
        scaleChangedCount++;
        if (combinedSign) signFlippedCount++;
        allItems.push({
          id: allocId(`SCALE|${cPt.kind}|${cPt.label}|${cPt.period ?? ""}|${scaleHit}`),
          severity: "RED",
          kind: "SCALE_CHANGED",
          label: displayLabel,
          period: cPt.period ?? pPt.period,
          priorPage: pPt.page,
          currentPage: cPt.page,
          priorRaw: pPt.rawText,
          currentRaw: cPt.rawText,
          priorValueMicro: pPt.parsed.valueMicro,
          currentValueMicro: cPt.parsed.valueMicro,
          deltaMicro: storedDeltaMicro,
          deltaBps,
          summary: `${combinedSign ? "SIGN FLIP + " : ""}UNIT SCALE SHIFT (${scaleHit}): "${cPt.label}" shifted from ${pPt.rawText} (v1 p.${pPt.page}) to ${cPt.rawText} (v2 p.${cPt.page}).`,
        });
        continue;
      }
    }

    // 3. Value changed
    if (deltaMicro !== 0n) {
      const roundingOverlap = intervalsIntersect(pPt.parsed.interval, cPt.parsed.interval);
      const gap = roundingOverlap ? 0n : intervalGap(pPt.parsed.interval, cPt.parsed.interval);
      const mat = !roundingOverlap && isMaterial(gap > 0n ? gap : deltaMicro, pPt.parsed.valueMicro, unit);
      valueChangedCount++;
      allItems.push({
        id: allocId(`VAL|${cPt.kind}|${cPt.label}|${cPt.period ?? ""}|${pPt.rawText}|${cPt.rawText}`),
        severity: mat ? "RED" : "AMBER",
        kind: "VALUE_CHANGED",
        label: displayLabel,
        period: cPt.period ?? pPt.period,
        priorPage: pPt.page,
        currentPage: cPt.page,
        priorRaw: pPt.rawText,
        currentRaw: cPt.rawText,
        priorValueMicro: pPt.parsed.valueMicro,
        currentValueMicro: cPt.parsed.valueMicro,
        deltaMicro: storedDeltaMicro,
        deltaBps,
        summary: roundingOverlap
          ? `Rounding/precision change: "${cPt.label}" ${pPt.rawText} → ${cPt.rawText} (intervals overlap).`
          : `${mat ? "Material" : "Immaterial"} PDF change: "${cPt.label}" ${pPt.rawText} (v1 p.${pPt.page}) → ${cPt.rawText} (v2 p.${cPt.page}, Δ ${formatPdfDelta(deltaMicro, cPt)}${deltaBps !== undefined ? `, ${(deltaBps / 100).toFixed(2)}%` : ""}).`,
      });
    }
  }

  // Added lines / narrative claims in v2
  for (let cIdx = 0; cIdx < curPts.length; cIdx++) {
    if (matchedCurIndices.has(cIdx)) continue;
    const cPt = curPts[cIdx]!;
    const unit = classifyPointUnit(cPt);
    linesAddedCount++;
    allItems.push({
      id: allocId(`ADD|${cPt.kind}|${cPt.page}|${cPt.label}|${cPt.period ?? ""}|${cPt.rawText}`),
      severity: "GREEN",
      kind: "LINE_ADDED",
      label: cPt.kind === "NARRATIVE" ? `[Narrative] ${cPt.label}` : cPt.label,
      period: cPt.period,
      currentPage: cPt.page,
      currentRaw: cPt.rawText,
      currentValueMicro: cPt.parsed.valueMicro,
      deltaMicro: unit === "num" ? cPt.parsed.valueMicro : undefined,
      summary: `New ${cPt.kind === "NARRATIVE" ? "narrative claim" : "line"} added in v2: "${cPt.label}"${cPt.period ? ` (${cPt.period})` : ""} = ${cPt.rawText} on v2 p.${cPt.page}.`,
    });
  }

  // RT6-10: Multiset Footing / Crossfoot / Accounting Identity Regression check (strips `(N line items)`!)
  const priorFootings = runPdfFootingAndIdentityChecks(priorPdf);
  const curFootings = runPdfFootingAndIdentityChecks(currentPdf);
  const priorRedCounts = new Map<string, number>();
  for (const pf of priorFootings) {
    if (pf.severity !== "RED") continue;
    const key = `${pf.kind}|${normalizeFootingTitle(pf.title)}`;
    priorRedCounts.set(key, (priorRedCounts.get(key) ?? 0) + 1);
  }
  for (const cf of curFootings) {
    if (cf.severity !== "RED") continue;
    const key = `${cf.kind}|${normalizeFootingTitle(cf.title)}`;
    const prevCount = priorRedCounts.get(key) ?? 0;
    if (prevCount > 0) {
      priorRedCounts.set(key, prevCount - 1);
    } else {
      footingRegressionCount++;
      allItems.push({
        id: allocId(`FOOT|${cf.id}|${cf.page}`),
        severity: "RED",
        kind: "FOOTING_REGRESSION",
        label: cf.title,
        currentPage: cf.page,
        currentRaw: formatMicroMoney(cf.reportedTotalMicro),
        deltaMicro: cf.outsideRoundingMicro,
        summary: `NEW FOOTING REGRESSION in v2 (p.${cf.page}): ${cf.proofSummary}`,
      });
    }
  }

  // Sort RED -> AMBER -> GREEN, then largest |deltaMicro|
  const sevRank: Record<AuditSeverity, number> = { RED: 0, AMBER: 1, GREEN: 2 };
  allItems.sort((a, b) => {
    const sr = sevRank[a.severity] - sevRank[b.severity];
    if (sr !== 0) return sr;
    const da = absBigInt(a.deltaMicro ?? 0n);
    const db = absBigInt(b.deltaMicro ?? 0n);
    if (da !== db) return db > da ? 1 : -1;
    return a.label.localeCompare(b.label);
  });

  const truncated = allItems.length > MAX_PDF_DIFF_ITEMS;
  const items = truncated ? allItems.slice(0, MAX_PDF_DIFF_ITEMS) : allItems;

  let redCount = 0;
  let amberCount = 0;
  let greenCount = 0;
  let totalAbsDeltaMicro = 0n;
  for (const it of allItems) {
    if (it.severity === "RED") redCount++;
    else if (it.severity === "AMBER") amberCount++;
    else greenCount++;
    if (it.deltaMicro !== undefined) totalAbsDeltaMicro += absBigInt(it.deltaMicro);
  }

  const elapsedMs = Math.max(0.1, Number((performance.now() - startMs).toFixed(2)));

  return {
    toolVersion: CROSSFOOT_VERSION,
    generatedAtIso: new Date().toISOString(),
    priorFileName: priorPdf.fileName,
    priorSha256Hex: priorPdf.sha256Hex,
    currentFileName: currentPdf.fileName,
    currentSha256Hex: currentPdf.sha256Hex,
    materialityMicro,
    materialityBps,
    truncated,
    priorScannedPages,
    currentScannedPages,
    warnings,
    summary: {
      totalChanges: allItems.length,
      redCount,
      amberCount,
      greenCount,
      signFlippedCount,
      scaleChangedCount,
      valueChangedCount,
      footingRegressionCount,
      linesAddedCount,
      linesRemovedCount,
      totalAbsDeltaMicro,
    },
    items,
    elapsedMs,
  };
}

/** Generate an executive GFM Markdown PDF-to-PDF Redline Diff Memo. */
export function buildPdfDiffMarkdown(diff: PdfDiffReport): string {
  const lines: string[] = [];
  lines.push("# Crossfoot PDF-to-PDF Financial Redline Diff");
  lines.push("");
  lines.push(`- **Prior Draft (v1):** \`${escMdInline(diff.priorFileName)}\` (SHA-256: \`${diff.priorSha256Hex.slice(0, 16)}...\`)`);
  lines.push(`- **Current Proof (v2):** \`${escMdInline(diff.currentFileName)}\` (SHA-256: \`${diff.currentSha256Hex.slice(0, 16)}...\`)`);
  lines.push(
    `- **Policy:** Dollar Materiality = ${formatMicroMoney(diff.materialityMicro)} | Relative Materiality = ${diff.materialityBps} bps (${(diff.materialityBps / 100).toFixed(2)}%)`,
  );
  lines.push(
    `- **Summary:** **${diff.summary.totalChanges} change(s)** — **${diff.summary.redCount} High-Risk (RED)** · **${diff.summary.signFlippedCount} Sign Flips** · **${diff.summary.scaleChangedCount} Scale Shifts** · **${diff.summary.footingRegressionCount} Footing Regressions** · **${diff.summary.valueChangedCount} Values Changed**`,
  );
  lines.push("");

  // RT6-03: Prominently display scanned / broken-CMap warnings!
  if (diff.warnings.length > 0) {
    lines.push("> **WARNING — INCOMPLETE DIGITAL COVERAGE:**");
    for (const w of diff.warnings) lines.push(`> - ${escMdInline(w)}`);
    lines.push("");
  }

  if (diff.items.length === 0) {
    lines.push(
      diff.warnings.length > 0
        ? "No digital numerical differences detected, but coverage is INCOMPLETE due to scanned / low-text PDF warning(s) above."
        : "No numerical or footing differences detected between v1 and v2 PDFs.",
    );
  } else {
    lines.push("| ID | Severity | Kind | Line Item | Period | v1 | v2 | Summary |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- | --- |");
    for (const it of diff.items.slice(0, 200)) {
      const v1Col = it.priorRaw ? `p.${it.priorPage ?? "?"}: ${it.priorRaw}` : "—";
      const v2Col = it.currentRaw ? `p.${it.currentPage ?? "?"}: ${it.currentRaw}` : "—";
      lines.push(
        `| \`${escMdCell(it.id)}\` | ${it.severity} | ${escMdCell(it.kind)} | ${escMdCell(it.label)} | ${escMdCell(it.period ?? "—")} | ${escMdCell(v1Col)} | ${escMdCell(v2Col)} | ${escMdCell(it.summary)} |`,
      );
    }
    if (diff.items.length > 200 || diff.truncated) {
      lines.push("");
      lines.push(
        diff.truncated
          ? `_Showing top 200 of ${diff.summary.totalChanges} total changes (exports capped at top ${MAX_PDF_DIFF_ITEMS} highest-severity items)._`
          : `_Showing top 200 of ${diff.summary.totalChanges} total changes (export .xlsx or --json for all ${diff.items.length} items)._`,
      );
    }
  }
  lines.push("");
  lines.push(`_Generated locally by Crossfoot v${diff.toolVersion} PDF Redline Diff (${diff.elapsedMs}ms, zero-upload)._`);
  return lines.join("\n");
}

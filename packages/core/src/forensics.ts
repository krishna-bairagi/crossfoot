/**
 * Crossfoot v2.4.0 — Forensic Financial Statement & Benford's Law Anomaly Engine!
 *
 * Hardened against RT14-01, RT14-02, RT14-04, RT14-06, RT14-10, RT14-11, RT14-12:
 *  - RT14-01: Skips Excel date-formatted cells (`cell.isDateFmt`) and percent cells (`cell.isPercentFmt`)
 *             and runs Benford strictly on literal entries (avoiding derived formula total bias!).
 *  - RT14-02: Evaluates Round-Number Plug Clustering on UNSCALED displayed values (eliminating 100% FPs
 *             on clean `$K`/`$M` financial statements!) + safe-integer precision guard `< 2^53`.
 *  - RT14-04: Iglewicz-Hoaglin `1.253314 * meanADLog` fallback + `|log10(x)-med| >= 3.0` when `madLog === 0`!
 *  - RT14-06: Sorts ALL duplicate groups by count descending BEFORE capping, so `RED` groups are NEVER dropped!
 *  - RT14-10: Exact 6-decimal unscaled duplicate bucketing (zero `123.451` vs `123.454` collision!).
 *  - RT14-11: Nigrini `1/(2N)` continuity correction in Z-score, `N >= 110` gate for Pearson `χ²` RED,
 *             non-rounding `leadingDigit()` (`999.9999999999999 -> 9`), scale-invariant `0 < |x| < 1` inclusion!
 *  - RT14-12: `sourceName` strictly reflects ONLY the source actually audited!
 */

import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export type BenfordConformity =
  | "CLOSE_CONFORMITY"
  | "ACCEPTABLE_CONFORMITY"
  | "MARGINALLY_ACCEPTABLE"
  | "NONCONFORMING"
  | "INSUFFICIENT_SAMPLE";

export interface BenfordDigitBucket {
  digit: number; // 1..9
  observedCount: number;
  observedPct: number; // 0..100
  expectedPct: number; // log10(1 + 1/d) * 100
  deviationPct: number; // observedPct - expectedPct
  zScore: number;
}

export interface ForensicFinding {
  id: string;
  kind:
    | "BENFORD_NONCONFORMING"
    | "BENFORD_DIGIT_SPIKE"
    | "ROUND_NUMBER_PLUG_CLUSTER"
    | "DUPLICATE_EXACT_AMOUNT"
    | "EXTREME_MAGNITUDE_OUTLIER";
  severity: AuditSeverity;
  title: string;
  detail: string;
  sampleRefs: string[];
}

export interface ForensicAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  sampleSize: number;
  benford: {
    conformity: BenfordConformity;
    mad: number; // Mean Absolute Deviation in proportion units (0..1)
    chiSquare: number;
    buckets: BenfordDigitBucket[];
  };
  /** % of eligible unscaled literal entries >= 1,000 that are exact multiples of 1,000 */
  roundNumberPct: number;
  roundNumberCount: number;
  eligibleRoundCount: number;
  duplicateGroupCount: number;
  outlierCount: number;
  findings: ForensicFinding[];
  warnings: string[];
}

const BENFORD_EXPECTED_PROP = [
  0,
  Math.log10(2), // 1: 0.30103
  Math.log10(3 / 2), // 2: 0.17609
  Math.log10(4 / 3), // 3: 0.12494
  Math.log10(5 / 4), // 4: 0.09691
  Math.log10(6 / 5), // 5: 0.07918
  Math.log10(7 / 6), // 6: 0.06695
  Math.log10(8 / 7), // 7: 0.05799
  Math.log10(9 / 8), // 8: 0.05115
  Math.log10(10 / 9), // 9: 0.04576
];

const MIN_BENFORD_SAMPLE = 30;
const MIN_CHISQ_SAMPLE = 110; // min expected count (digit 9: 0.04576 * 110 = 5.03 >= 5)

interface ForensicSample {
  ref: string;
  label: string;
  /** Full-scale absolute magnitude (for Benford & Log-MAD) */
  absValue: number;
  /** Unscaled displayed absolute value (for Round-Number Plug & Exact Duplicate checks, RT14-02!) */
  absDisplayed: number;
  rawDisplay: string;
  isFormula: boolean;
}

/** RT14-11: Extract exact leading digit 1..9 WITHOUT `toExponential(12)` rounding-up bug (`999.9999999999999 -> 9`)! */
function leadingDigit(absVal: number): number | null {
  if (!Number.isFinite(absVal) || absVal <= 0) return null;
  const s = absVal.toString();
  for (let i = 0; i < s.length; i++) {
    const ch = s.charCodeAt(i);
    if (ch >= 49 && ch <= 57) return ch - 48;
  }
  return null;
}

function collectSamples(input: {
  pdfModel?: PdfExtractionResult;
  xlsxModel?: XlsxWorkbookModel;
}): { samples: ForensicSample[]; sourceName: string; warnings: string[] } {
  const samples: ForensicSample[] = [];
  const warnings: string[] = [];

  if (input.xlsxModel) {
    for (const sh of input.xlsxModel.sheets) {
      if (sh.hidden) continue;
      for (const cell of sh.cells.values()) {
        // RT14-01: Skip Excel date-formatted & percent-formatted cells so date serials (45xxx -> digit 4) never pollute Benford!
        if (cell.isDateFmt || cell.isPercentFmt) continue;
        // Skip derived formula cells so Benford/plugs test raw reported inputs, not sums/ratios!
        if (cell.formula) continue;
        const rawNum =
          typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue) ? cell.cachedValue : undefined;
        if (rawNum === undefined || rawNum === 0) continue;
        // Symmetric calendar-year exclusion (positive integers 1990..2035)
        if (Number.isInteger(rawNum) && rawNum >= 1990 && rawNum <= 2035) continue;
        const abs = Math.abs(rawNum);
        const scaleNum = Number(cell.numFmtScale > 1n ? cell.numFmtScale : 1n);
        samples.push({
          ref: `${sh.name}!${cell.address}`,
          label: cell.rowLabel ?? cell.address,
          absValue: abs * scaleNum,
          absDisplayed: abs,
          rawDisplay: rawNum.toLocaleString("en-US", { maximumFractionDigits: 2 }),
          isFormula: false,
        });
      }
    }
    if (samples.length > 0) {
      return {
        samples,
        // RT14-12: Report ONLY the actually audited source filename!
        sourceName: input.xlsxModel.fileName,
        warnings,
      };
    }
  }

  if (input.pdfModel) {
    if (input.pdfModel.isScannedOrLowText) {
      warnings.push("PDF appears scanned or low-text — forensic statistics may be incomplete.");
    }
    for (const cell of input.pdfModel.allNumericCells) {
      if (cell.parsed.isPercent || cell.parsed.isBps) continue;
      const signedVal = Number(cell.parsed.valueMicro) / Number(DECIMAL_SCALE);
      if (!Number.isFinite(signedVal) || signedVal === 0) continue;
      if (Number.isInteger(signedVal) && signedVal >= 1990 && signedVal <= 2035) continue;
      const abs = Math.abs(signedVal);
      // RT14-02: Recover unscaled displayed value so `$K`/`$M` decks aren't falsely flagged as 100% exact $1,000 plugs!
      const appliedScaleNum = cell.appliedScale > 1n ? Number(cell.appliedScale) : 1;
      const absDisplayed = appliedScaleNum > 1 ? abs / appliedScaleNum : abs;
      samples.push({
        ref: `p.${cell.page} ${cell.rowLabel}`,
        label: cell.rowLabel,
        absValue: abs,
        absDisplayed,
        rawDisplay: cell.rawText,
        isFormula: false,
      });
    }
    return {
      samples,
      sourceName: input.pdfModel.fileName,
      warnings,
    };
  }

  return {
    samples,
    sourceName: input.xlsxModel?.fileName ?? "workbook",
    warnings,
  };
}

/**
 * Run Benford's Law, Round-Number Plug Clustering, Duplicate Exact-Amount & Robust MAD Outlier Forensics.
 */
export function runForensicAudit(input: {
  pdfModel?: PdfExtractionResult;
  xlsxModel?: XlsxWorkbookModel;
}): ForensicAuditReport {
  const { samples, sourceName, warnings } = collectSamples(input);
  const counts = new Array<number>(10).fill(0);
  let validN = 0;

  for (const s of samples) {
    const d = leadingDigit(s.absValue);
    if (d !== null) {
      counts[d]!++;
      validN++;
    }
  }

  const buckets: BenfordDigitBucket[] = [];
  let sumAbsDev = 0;
  let chiSquare = 0;

  for (let d = 1; d <= 9; d++) {
    const obsCount = counts[d]!;
    const expProp = BENFORD_EXPECTED_PROP[d]!;
    const obsProp = validN > 0 ? obsCount / validN : 0;
    const devProp = obsProp - expProp;
    sumAbsDev += Math.abs(devProp);
    const expCount = validN * expProp;
    if (expCount > 0) {
      chiSquare += ((obsCount - expCount) * (obsCount - expCount)) / expCount;
    }
    // RT14-11: Mark Nigrini continuity correction `max(0, |dev| - 1/(2N)) / stdErr`!
    const stdErr = validN > 0 ? Math.sqrt((expProp * (1 - expProp)) / validN) : 0;
    const cc = validN > 0 ? 1 / (2 * validN) : 0;
    const adjMag = Math.max(0, Math.abs(devProp) - cc);
    const zScore = stdErr > 0 ? (devProp < 0 ? -adjMag : adjMag) / stdErr : 0;
    buckets.push({
      digit: d,
      observedCount: obsCount,
      observedPct: obsProp * 100,
      expectedPct: expProp * 100,
      deviationPct: devProp * 100,
      zScore,
    });
  }

  const mad = validN > 0 ? sumAbsDev / 9 : 0;
  let conformity: BenfordConformity;
  if (validN < MIN_BENFORD_SAMPLE) {
    conformity = "INSUFFICIENT_SAMPLE";
    warnings.push(
      `Only ${validN} eligible numeric observations (minimum ${MIN_BENFORD_SAMPLE} required for statistically valid Benford's Law testing).`,
    );
  } else if (mad <= 0.006) {
    conformity = "CLOSE_CONFORMITY";
  } else if (mad <= 0.012) {
    conformity = "ACCEPTABLE_CONFORMITY";
  } else if (mad <= 0.015) {
    conformity = "MARGINALLY_ACCEPTABLE";
  } else {
    conformity = "NONCONFORMING";
  }

  const findings: ForensicFinding[] = [];
  let fid = 1;

  if (conformity === "NONCONFORMING") {
    const worst = [...buckets].sort((a, b) => Math.abs(b.zScore) - Math.abs(a.zScore)).slice(0, 2);
    // RT14-11: Gate Pearson chi-square RED escalation on N >= 110 (min expected count >= 5)!
    const isRed = mad > 0.022 || (validN >= MIN_CHISQ_SAMPLE && chiSquare > 26.12);
    findings.push({
      id: `FOR-${fid++}`,
      kind: "BENFORD_NONCONFORMING",
      severity: isRed ? "RED" : "AMBER",
      title: `Benford's Law Nonconformity (MAD ${mad.toFixed(4)} > 0.015, χ²=${chiSquare.toFixed(2)}, N=${validN})`,
      detail: `Leading-digit distribution diverges significantly from Benford's Law (largest spikes: ${worst.map((w) => `digit ${w.digit}: ${w.observedPct.toFixed(1)}% vs ${w.expectedPct.toFixed(1)}% expected, z=${w.zScore.toFixed(2)}`).join("; ")}).`,
      sampleRefs: worst.map((w) => `Digit ${w.digit} (${w.observedCount}x)`),
    });
  } else if (validN >= MIN_BENFORD_SAMPLE) {
    for (const b of buckets) {
      if (Math.abs(b.zScore) >= 3.0) {
        findings.push({
          id: `FOR-${fid++}`,
          kind: "BENFORD_DIGIT_SPIKE",
          severity: "AMBER",
          title: `Benford Digit-${b.digit} Anomaly (z=${b.zScore.toFixed(2)})`,
          detail: `Digit ${b.digit} appears ${b.observedCount}/${validN} times (${b.observedPct.toFixed(1)}% vs ${b.expectedPct.toFixed(1)}% expected).`,
          sampleRefs: [`Digit ${b.digit}`],
        });
      }
    }
  }

  // 2. Round-Number & Manual-Plug Clustering Detector (RT14-02: evaluated on UNSCALED displayed entries >= 1,000 & < 2^53!)
  const eligibleRound = samples.filter((s) => s.absDisplayed >= 1000 && s.absDisplayed < Number.MAX_SAFE_INTEGER);
  const roundMatches = eligibleRound.filter((s) => {
    const mod1000 = Math.abs(s.absDisplayed % 1000);
    return mod1000 < 1e-6 || Math.abs(mod1000 - 1000) < 1e-6;
  });
  const roundNumberPct = eligibleRound.length > 0 ? (roundMatches.length / eligibleRound.length) * 100 : 0;
  if (eligibleRound.length >= 10 && roundNumberPct >= 50) {
    findings.push({
      id: `FOR-${fid++}`,
      kind: "ROUND_NUMBER_PLUG_CLUSTER",
      severity: roundNumberPct >= 75 ? "RED" : "AMBER",
      title: `High Round-Number Plug Clustering (${roundNumberPct.toFixed(1)}% exact 1,000 multiples)`,
      detail: `${roundMatches.length} of ${eligibleRound.length} displayed literal entries ≥1,000 are exact multiples of 1,000 — common indicator of manual estimates or unsubstantiated plugs.`,
      sampleRefs: roundMatches.slice(0, 6).map((s) => `${s.ref} (${s.rawDisplay})`),
    });
  }

  // 3. Duplicate Exact Non-Round Amount Detector (RT14-06 & RT14-10: unscaled exact 6-decimal key, sorted by count desc!)
  const dupBuckets = new Map<string, ForensicSample[]>();
  for (const s of samples) {
    if (s.absDisplayed < 100 || s.absDisplayed >= 1e15) continue;
    const mod100 = Math.abs(s.absDisplayed % 100);
    if (mod100 < 1e-6 || Math.abs(mod100 - 100) < 1e-6) continue;
    const key = s.absDisplayed.toFixed(6).replace(/\.?0+$/, "");
    const arr = dupBuckets.get(key) ?? [];
    arr.push(s);
    dupBuckets.set(key, arr);
  }
  const dupGroups = [...dupBuckets.entries()]
    .filter(([, group]) => group.length >= 3)
    .sort((a, b) => b[1].length - a[1].length || Number(b[0]) - Number(a[0]));
  const duplicateGroupCount = dupGroups.length;
  for (let i = 0; i < Math.min(dupGroups.length, 5); i++) {
    const [amtKey, group] = dupGroups[i]!;
    findings.push({
      id: `FOR-${fid++}`,
      kind: "DUPLICATE_EXACT_AMOUNT",
      severity: group.length >= 5 ? "RED" : "AMBER",
      title: `Repeated Exact Non-Round Amount: ${Number(amtKey).toLocaleString("en-US", { maximumFractionDigits: 6 })} (${group.length}×)`,
      detail: `Exact non-round displayed amount ${amtKey} repeats ${group.length} times across literal entries — inspect for duplicate invoices or copy-paste journal entries.`,
      sampleRefs: group.slice(0, 6).map((g) => g.ref),
    });
  }

  // 4. Robust Log-Scale MAD Modified Z-Score Outlier Scanner (RT14-04: Iglewicz-Hoaglin MeanAD fallback when madLog === 0!)
  let outlierCount = 0;
  if (samples.length >= 12) {
    const logs = samples.map((s) => Math.log10(s.absValue));
    const sortedLogs = [...logs].sort((a, b) => a - b);
    const mid = Math.floor(sortedLogs.length / 2);
    const med = sortedLogs.length % 2 === 1 ? sortedLogs[mid]! : 0.5 * (sortedLogs[mid - 1]! + sortedLogs[mid]!);
    const absDevs = sortedLogs.map((v) => Math.abs(v - med)).sort((a, b) => a - b);
    const madLog =
      absDevs.length % 2 === 1 ? absDevs[mid]! : 0.5 * (absDevs[mid - 1]! + absDevs[mid]!);

    const meanADLog = absDevs.reduce((acc, v) => acc + v, 0) / absDevs.length;
    const outliers: Array<{ sample: ForensicSample; modZ: number }> = [];

    if (madLog > 1e-6) {
      for (let i = 0; i < samples.length; i++) {
        const modZ = (0.6745 * (logs[i]! - med)) / madLog;
        if (Math.abs(modZ) >= 4.0) outliers.push({ sample: samples[i]!, modZ });
      }
    } else if (meanADLog > 1e-6) {
      // RT14-04: Iglewicz-Hoaglin standard fallback when >50% of values are identical (`madLog === 0`)!
      const denom = 1.253314 * meanADLog;
      for (let i = 0; i < samples.length; i++) {
        const diff = logs[i]! - med;
        const modZ = diff / denom;
        if (Math.abs(modZ) >= 4.0 || Math.abs(diff) >= 3.0) {
          outliers.push({ sample: samples[i]!, modZ });
        }
      }
    }

    outlierCount = outliers.length;
    if (outliers.length > 0) {
      outliers.sort((a, b) => Math.abs(b.modZ) - Math.abs(a.modZ));
      const top = outliers.slice(0, 5);
      findings.push({
        id: `FOR-${fid++}`,
        kind: "EXTREME_MAGNITUDE_OUTLIER",
        severity: Math.abs(top[0]!.modZ) >= 6.0 ? "RED" : "AMBER",
        title: `${outliers.length} Extreme Magnitude Outlier(s) (max |modified Z| = ${Math.abs(top[0]!.modZ).toFixed(2)})`,
        detail: `Detected ${outliers.length} observation(s) ≥4.0 robust log-MAD deviations from the median (possible 100×/1,000× decimal or unit typo): ${top.map((o) => `${o.sample.ref}=${o.sample.rawDisplay} (z=${o.modZ.toFixed(1)})`).join(", ")}.`,
        sampleRefs: top.map((o) => `${o.sample.ref} (${o.sample.rawDisplay})`),
      });
    }
  }

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    sampleSize: validN,
    benford: {
      conformity,
      mad,
      chiSquare,
      buckets,
    },
    roundNumberPct,
    roundNumberCount: roundMatches.length,
    eligibleRoundCount: eligibleRound.length,
    duplicateGroupCount,
    outlierCount,
    findings,
    warnings,
  };
}

function escMd(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`");
}

function codeSpan(raw: string): string {
  const clean = raw.replace(/[\r\n]+/g, " ");
  const runs = clean.match(/`+/g);
  const maxRun = runs ? Math.max(...runs.map((r) => r.length)) : 0;
  const fence = "`".repeat(maxRun + 1);
  const pad = clean.startsWith("`") || clean.endsWith("`");
  return pad ? `${fence} ${clean} ${fence}` : `${fence}${clean}${fence}`;
}

/**
 * Build a partner/QoE-ready Markdown Forensic & Benford's Law Audit Memo.
 */
export function buildForensicMemoMarkdown(
  report: ForensicAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Forensic & Benford's Law Audit Report");
  lines.push("");
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${escMd(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  lines.push(`- **Source:** ${codeSpan(report.sourceName)}`);
  lines.push(
    `- **Benford Conformity:** **${report.benford.conformity}** (N=${report.sampleSize} · MAD=${report.benford.mad.toFixed(4)} · χ²=${report.benford.chiSquare.toFixed(2)})`,
  );
  lines.push(
    `- **Plug / Duplicate / Outlier Telemetry:** Round 1K Multiples = ${report.roundNumberPct.toFixed(1)}% (${report.roundNumberCount}/${report.eligibleRoundCount}) · Exact Non-Round Duplicate Groups = ${report.duplicateGroupCount} · Log-MAD Outliers = ${report.outlierCount}`,
  );
  for (const w of report.warnings) lines.push(`- **NOTE:** ${escMd(w)}`);
  lines.push("");
  lines.push("## First-Digit Benford Distribution");
  lines.push("| Digit | Observed Count | Observed % | Benford Expected % | Deviation (pp) | Z-Score |");
  lines.push("| --- | --- | --- | --- | --- | --- |");
  for (const b of report.benford.buckets) {
    lines.push(
      `| ${b.digit} | ${b.observedCount} | ${b.observedPct.toFixed(2)}% | ${b.expectedPct.toFixed(2)}% | ${b.deviationPct >= 0 ? "+" : ""}${b.deviationPct.toFixed(2)} | ${b.zScore.toFixed(2)} |`,
    );
  }
  if (report.findings.length > 0) {
    lines.push("");
    lines.push("## Forensic Anomaly Findings");
    for (const f of report.findings) {
      lines.push(`- **[${f.severity}] ${escMd(f.id)} — ${escMd(f.title)}:** ${escMd(f.detail)}`);
    }
  }
  lines.push("");
  lines.push(
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload statistical forensics; automated screening, not a fraud opinion)._`,
  );
  return lines.join("\n");
}

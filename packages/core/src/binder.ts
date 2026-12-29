/**
 * Crossfoot v1.4.0 — Multi-Document PBC Binder Engine & Cross-PDF Contradiction Detector.
 *
 * Ties 1 master Excel model (`.xlsx` / `.csv`) against N financial PDFs simultaneously
 * (e.g. Board Deck + Investor Memo + 10-Q Draft + Bank Statement) and detects mathematically
 * contradictory numbers reported across different PDFs for the same Excel cell or financial concept!
 *
 * Hardened against RT4-07..RT4-12 & RT4-22:
 *  - RT4-07: Pass 2 requires explicit structured periods (`hasExplicitPeriod`) — never matches fallback `Col 2` vs `Col 3`!
 *  - RT4-08: Never compares GAAP vs Non-GAAP (`adjusted` / `non-gaap` / `pro forma`) across PDFs!
 *  - RT4-09: Classifies unit (`pct` | `bps` | `num`) so `250 bps` never conflicts with `$250,000`!
 *  - RT4-10: Respects positive `materialityMicro` for boundary-only gaps (no materiality inversion!).
 *  - RT4-11: Detects Cross-PDF Sign Flips via `negateInterval` -> `AMBER` instead of `RED`!
 *  - RT4-12: Anchor-cluster deduplication + `MAX_CROSS_PDF_CONFLICTS = 1000` cap stops O(N^2) explosion & variance double-counting!
 *  - RT4-22: Markdown escapes `\\`, `|`, `<`, `>`, `` ` `` and reconciles Master Excel AST counts cleanly!
 */

import { absBigInt, formatMicroMoney, intervalGap, intervalsIntersect, negateInterval, safeDeltaBps } from "./decimal.ts";
import { canonicalConceptForLabel, hasExplicitPeriod, periodsCompatible, runCrossfootAudit } from "./accounting.ts";
import {
  CROSSFOOT_VERSION,
  type BinderAuditReport,
  type CrossPdfConflict,
  type CrossfootAuditOptions,
  type CrossfootReport,
  type PdfExtractionResult,
  type TieOutResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export const MAX_CROSS_PDF_CONFLICTS = 1000;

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

type ValueUnitClass = "pct" | "bps" | "num";

function classifyUnitClass(raw: string): ValueUnitClass {
  if (/%/.test(raw)) return "pct";
  if (/\bbps\b/i.test(raw)) return "bps";
  return "num";
}

const NON_GAAP_MODIFIER_RE = /\b(?:adjusted|adj\.?|non[\s-]?gaap|pro[\s-]?forma|normalized)\b/i;

interface DocTieRef {
  docIdx: number;
  docName: string;
  tie: TieOutResult;
}

/**
 * Pick the majority consensus anchor doc for a group of cross-document ties (RT4-12).
 * In a 3-PDF binder reporting [$48M, $48M, $47M], the $48M cluster is the anchor, so the single
 * $47M outlier produces 1 RED conflict ($1M variance) instead of 2 duplicate conflicts ($2M variance)!
 */
function pickConsensusAnchor(group: DocTieRef[]): DocTieRef {
  let best = group[0]!;
  let bestAgree = -1;
  for (let i = 0; i < group.length; i++) {
    const cand = group[i]!;
    const candUnit = classifyUnitClass(cand.tie.pdfRaw);
    const agreeingDocs = new Set<number>([cand.docIdx]);
    for (let j = 0; j < group.length; j++) {
      if (i === j) continue;
      const other = group[j]!;
      if (other.docIdx === cand.docIdx) continue;
      if (classifyUnitClass(other.tie.pdfRaw) !== candUnit) continue;
      if (intervalsIntersect(cand.tie.pdfInterval, other.tie.pdfInterval)) {
        agreeingDocs.add(other.docIdx);
      }
    }
    if (agreeingDocs.size > bestAgree) {
      bestAgree = agreeingDocs.size;
      best = cand;
    }
  }
  return best;
}

/**
 * Run a unified Multi-Document PBC Binder Audit across N PDFs sharing 1 master Excel model.
 */
export function runBinderAudit(
  pdfs: PdfExtractionResult[],
  xlsx: XlsxWorkbookModel,
  opts: CrossfootAuditOptions = {},
): BinderAuditReport {
  const startMs = performance.now();
  const roundingMode = opts.roundingMode ?? "half-away-from-zero";
  const materialityMicro = opts.materialityMicro ?? 0n;
  const materialityBps =
    typeof opts.materialityBps === "number" && Number.isFinite(opts.materialityBps) && opts.materialityBps > 0
      ? Math.min(10_000, Math.round(opts.materialityBps))
      : 0;

  const documents: CrossfootReport[] = pdfs.map((pdf) =>
    runCrossfootAudit(pdf, xlsx, {
      ...opts,
      roundingMode,
      materialityMicro,
      materialityBps,
    }),
  );

  // Detect Cross-PDF Contradictions across distinct PDFs in the binder!
  const crossPdfConflicts: CrossPdfConflict[] = [];
  const seenKeyDoc = new Set<string>();
  const seenTiePair = new Set<string>();

  const allRefs: DocTieRef[] = [];
  documents.forEach((doc, docIdx) => {
    for (const tie of doc.tieOuts) {
      allRefs.push({ docIdx, docName: doc.pdfFileName, tie });
    }
  });

  const emitConflictIfDisagrees = (
    anchor: DocTieRef,
    other: DocTieRef,
    basis: CrossPdfConflict["matchBasis"],
    groupKey: string,
    excelRef?: string,
  ): void => {
    if (crossPdfConflicts.length >= MAX_CROSS_PDF_CONFLICTS) return;
    if (anchor.docIdx === other.docIdx) return;

    // RT4-09: Never compare `%` vs `bps` vs `$`!
    if (classifyUnitClass(anchor.tie.pdfRaw) !== classifyUnitClass(other.tie.pdfRaw)) return;

    // Canonical tie-pair deduplication across Pass 1 and Pass 2
    const [first, second] = anchor.docIdx < other.docIdx ? [anchor, other] : [other, anchor];
    const tiePairKey = `${first.docIdx}:${first.tie.id}||${second.docIdx}:${second.tie.id}`;
    if (seenTiePair.has(tiePairKey)) return;

    // RT4-12: At most one conflict per disagreeing doc within the same canonical group
    const docGroupKey = `${groupKey}::doc:${other.docIdx}`;
    if (seenKeyDoc.has(docGroupKey)) return;

    if (intervalsIntersect(anchor.tie.pdfInterval, other.tie.pdfInterval)) return;

    // RT4-11: Detect Cross-PDF Sign Flip (`$12.5M` vs `($12.5M)`) -> AMBER instead of RED!
    const isSignFlip = intervalsIntersect(negateInterval(anchor.tie.pdfInterval), other.tie.pdfInterval);
    const gap = intervalGap(anchor.tie.pdfInterval, other.tie.pdfInterval);
    const isBoundaryOnly = !isSignFlip && gap === 0n;

    // RT4-10 & v1.5.0: Suppress boundary-only & immaterial conflicts whenever below dollar OR bps materiality threshold!
    if (!isSignFlip && materialityMicro > 0n && absBigInt(gap) < materialityMicro) return;
    if (!isSignFlip && materialityBps > 0) {
      const denom =
        absBigInt(anchor.tie.pdfValueMicro) > absBigInt(other.tie.pdfValueMicro)
          ? absBigInt(anchor.tie.pdfValueMicro)
          : absBigInt(other.tie.pdfValueMicro);
      if (denom > 0n) {
        // RT5-16: Use shared half-away-from-zero safeDeltaBps helper!
        const gapBps = Math.abs(safeDeltaBps(gap, denom));
        if (gapBps < materialityBps) return;
      }
    }

    seenTiePair.add(tiePairKey);
    seenKeyDoc.add(docGroupKey);
    const id = `XPDF-${stableHash8(`${first.docName}|${first.tie.id}|${second.docName}|${second.tie.id}`)}`;
    const sev: "RED" | "AMBER" = isSignFlip || isBoundaryOnly ? "AMBER" : "RED";

    const proofSummary = isSignFlip
      ? `CROSS-PDF SIGN FLIP: ${first.docName} p.${first.tie.pdfPage} reports ${first.tie.pdfRaw} while ${second.docName} p.${second.tie.pdfPage} reports ${second.tie.pdfRaw} (opposite sign convention)`
      : isBoundaryOnly
        ? `CROSS-PDF TIE-BREAK: ${first.docName} (${first.tie.pdfRaw}) vs ${second.docName} (${second.tie.pdfRaw}) touch open rounding boundary (> $0)`
        : `CROSS-PDF CONFLICT: ${first.docName} p.${first.tie.pdfPage} reports ${first.tie.pdfRaw} while ${second.docName} p.${second.tie.pdfPage} reports ${second.tie.pdfRaw} (off by ≥${formatMicroMoney(gap)})`;

    crossPdfConflicts.push({
      id,
      severity: sev,
      matchBasis: basis,
      label: first.tie.label,
      period: first.tie.period ?? second.tie.period,
      excelRef,
      docAFileName: first.docName,
      docAPage: first.tie.pdfPage,
      docARaw: first.tie.pdfRaw,
      docAValueMicro: first.tie.pdfValueMicro,
      docBFileName: second.docName,
      docBPage: second.tie.pdfPage,
      docBRaw: second.tie.pdfRaw,
      docBValueMicro: second.tie.pdfValueMicro,
      outsideRoundingMicro: isSignFlip ? 0n : gap,
      proofSummary,
    });
  };

  // Pass 1: Same Excel target cell across distinct PDFs (highest confidence!)
  const byExcelCell = new Map<string, DocTieRef[]>();
  for (const ref of allRefs) {
    if (!ref.tie.excelSheet || !ref.tie.excelAddress) continue;
    const key = `${ref.tie.excelSheet}!${ref.tie.excelAddress.toUpperCase()}`;
    const list = byExcelCell.get(key) ?? [];
    list.push(ref);
    byExcelCell.set(key, list);
  }
  for (const [excelRef, group] of byExcelCell) {
    if (group.length < 2) continue;
    const anchor = pickConsensusAnchor(group);
    for (const ref of group) {
      if (ref.docIdx === anchor.docIdx) continue;
      emitConflictIfDisagrees(anchor, ref, "SAME_EXCEL_CELL", `xl:${excelRef}`, excelRef);
    }
  }

  // Pass 2: Same canonical financial concept + explicit compatible period across distinct PDFs
  const byConcept = new Map<string, DocTieRef[]>();
  for (const ref of allRefs) {
    const concept = canonicalConceptForLabel(ref.tie.label);
    if (!concept) continue;
    // RT4-07: Require an EXPLICIT fiscal period (Q/H/FY/YTD/Year) — never match fallback `Col 2` vs `Col 3`!
    if (!hasExplicitPeriod(ref.tie.period)) continue;
    const list = byConcept.get(concept) ?? [];
    list.push(ref);
    byConcept.set(concept, list);
  }
  for (const [concept, group] of byConcept) {
    if (group.length < 2) continue;
    // Bucket by compatible period + GAAP/Non-GAAP modifier class (RT4-08!)
    const buckets: DocTieRef[][] = [];
    for (const ref of group) {
      const refNonGaap = NON_GAAP_MODIFIER_RE.test(ref.tie.label);
      const refUnit = classifyUnitClass(ref.tie.pdfRaw);
      let placed = false;
      for (const bucket of buckets) {
        const rep = bucket[0]!;
        if (
          NON_GAAP_MODIFIER_RE.test(rep.tie.label) === refNonGaap &&
          classifyUnitClass(rep.tie.pdfRaw) === refUnit &&
          periodsCompatible(rep.tie.period, ref.tie.period)
        ) {
          bucket.push(ref);
          placed = true;
          break;
        }
      }
      if (!placed) buckets.push([ref]);
    }

    for (let bIdx = 0; bIdx < buckets.length; bIdx++) {
      const bucket = buckets[bIdx]!;
      if (bucket.length < 2) continue;
      const anchor = pickConsensusAnchor(bucket);
      for (const ref of bucket) {
        if (ref.docIdx === anchor.docIdx) continue;
        // Skip if both already share an Excel cell (handled in Pass 1)
        const excelRef =
          anchor.tie.excelSheet && anchor.tie.excelAddress
            ? `${anchor.tie.excelSheet}!${anchor.tie.excelAddress}`
            : undefined;
        emitConflictIfDisagrees(anchor, ref, "SAME_CONCEPT_PERIOD", `cp:${concept}:${bIdx}`, excelRef);
      }
    }
  }

  // Aggregate Binder Summary (Excel structural findings are counted ONCE for the shared workbook!)
  const xlsxStructuralIssues = xlsx.structuralFindings.length;
  const xlsxRed = xlsx.structuralFindings.filter((f) => f.severity === "RED").length;
  const xlsxAmber = xlsx.structuralFindings.length - xlsxRed;

  let totalChecks = xlsxStructuralIssues + crossPdfConflicts.length;
  let totalRedBreaks = xlsxRed;
  let totalAmberReviews = xlsxAmber;
  let totalGreenVerified = 0;
  let totalMaterialVarianceMicro = 0n;

  for (const doc of documents) {
    totalChecks += doc.tieOuts.length + doc.footingChecks.length;
    for (const t of doc.tieOuts) {
      if (t.severity === "RED") {
        totalRedBreaks++;
        if (t.outsideRoundingMicro) totalMaterialVarianceMicro += absBigInt(t.outsideRoundingMicro);
      } else if (t.severity === "AMBER") {
        totalAmberReviews++;
      } else {
        totalGreenVerified++;
      }
    }
    for (const f of doc.footingChecks) {
      if (f.severity === "RED") {
        totalRedBreaks++;
        totalMaterialVarianceMicro += absBigInt(f.outsideRoundingMicro);
      } else if (f.severity === "AMBER") {
        totalAmberReviews++;
      } else {
        totalGreenVerified++;
      }
    }
  }

  for (const c of crossPdfConflicts) {
    if (c.severity === "RED") {
      totalRedBreaks++;
      totalMaterialVarianceMicro += absBigInt(c.outsideRoundingMicro);
    } else {
      totalAmberReviews++;
    }
  }

  const elapsedMs = Math.max(0.1, Number((performance.now() - startMs).toFixed(2)));

  return {
    toolVersion: CROSSFOOT_VERSION,
    generatedAtIso: new Date().toISOString(),
    roundingMode,
    materialityMicro,
    materialityBps,
    xlsxFileName: xlsx.fileName,
    xlsxSha256Hex: xlsx.sha256Hex,
    engagement: opts.engagement,
    summary: {
      pdfCount: documents.length,
      totalChecks,
      totalRedBreaks,
      totalAmberReviews,
      totalGreenVerified,
      crossPdfConflicts: crossPdfConflicts.length,
      xlsxStructuralIssues,
      totalMaterialVarianceMicro,
    },
    documents,
    crossPdfConflicts,
    elapsedMs,
  };
}

/** Generate a unified Multi-Document Binder Exception Memo in Markdown. */
export function buildBinderMemoMarkdown(binder: BinderAuditReport): string {
  const lines: string[] = [];
  const client = binder.engagement?.clientName ? escMdInline(binder.engagement.clientName) : "";
  lines.push(`# Crossfoot Multi-Document PBC Binder Exception Memo${client ? ` — ${client}` : ""}`);
  lines.push("");
  if (binder.engagement?.engagementPeriod || binder.engagement?.preparedBy || binder.engagement?.reviewer) {
    const meta: string[] = [];
    if (binder.engagement.engagementPeriod) meta.push(`Period: ${escMdInline(binder.engagement.engagementPeriod)}`);
    if (binder.engagement.preparedBy) meta.push(`Prepared by: ${escMdInline(binder.engagement.preparedBy)}`);
    if (binder.engagement.reviewer) meta.push(`Reviewer: ${escMdInline(binder.engagement.reviewer)}`);
    lines.push(`- **Engagement:** ${meta.join(" · ")}`);
  }
  lines.push(`- **Master Excel Model:** \`${escMdInline(binder.xlsxFileName)}\` (SHA-256: \`${binder.xlsxSha256Hex.slice(0, 16)}...\`)`);
  lines.push(`- **PDF Documents Audited:** ${binder.summary.pdfCount} (${binder.documents.map((d) => `\`${escMdInline(d.pdfFileName)}\``).join(", ")})`);
  const bpsStr = binder.materialityBps && binder.materialityBps > 0 ? ` | Relative: ${binder.materialityBps} bps` : "";
  lines.push(`- **Policy:** Rounding = \`${binder.roundingMode}\` | Materiality = ${formatMicroMoney(binder.materialityMicro)}${bpsStr}`);
  lines.push(
    `- **Binder Summary:** **${binder.summary.totalRedBreaks} Red Breaks** · **${binder.summary.crossPdfConflicts} Cross-PDF Conflicts** · **${binder.summary.totalAmberReviews} Amber Reviews** · **${binder.summary.totalGreenVerified} Verified** · Variance: ${formatMicroMoney(binder.summary.totalMaterialVarianceMicro, { compact: true })}`,
  );
  lines.push("");

  if (binder.crossPdfConflicts.length > 0) {
    lines.push("## Cross-PDF Contradictions (Documents Disagree With Each Other)");
    lines.push("| ID | Severity | Line Item | Doc A | Doc B | Excel Ref | Proof |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- |");
    for (const c of binder.crossPdfConflicts) {
      lines.push(
        `| \`${escMdCell(c.id)}\` | ${c.severity} | ${escMdCell(c.label)} | ${escMdCell(c.docAFileName)} p.${c.docAPage}: ${escMdCell(c.docARaw)} | ${escMdCell(c.docBFileName)} p.${c.docBPage}: ${escMdCell(c.docBRaw)} | \`${escMdCell(c.excelRef ?? "—")}\` | ${escMdCell(c.proofSummary)} |`,
      );
    }
    lines.push("");
  }

  // RT4-22: Show tie+foot counts per PDF distinctly from Master Excel AST findings so totals reconcile 100%!
  lines.push("## Per-Document Tie-Out & Footing Breakdown");
  lines.push("| Scope / Document | Red Breaks | Amber Reviews | Verified | Material Variance |");
  lines.push("| --- | --- | --- | --- | --- |");
  for (const d of binder.documents) {
    const docRed =
      d.tieOuts.filter((t) => t.severity === "RED").length +
      d.footingChecks.filter((f) => f.severity === "RED").length;
    const docAmber =
      d.tieOuts.filter((t) => t.severity === "AMBER").length +
      d.footingChecks.filter((f) => f.severity === "AMBER").length;
    const docGreen =
      d.tieOuts.filter((t) => t.severity === "GREEN").length +
      d.footingChecks.filter((f) => f.severity === "GREEN").length;
    lines.push(
      `| \`${escMdCell(d.pdfFileName)}\` | ${docRed} | ${docAmber} | ${docGreen} | ${formatMicroMoney(d.summary.totalMaterialVarianceMicro, { compact: true })} |`,
    );
  }
  const masterXlsxFindings = binder.documents[0]?.xlsxFindings ?? [];
  const xlsxRed = masterXlsxFindings.filter((f) => f.severity === "RED").length;
  const xlsxAmber = masterXlsxFindings.length - xlsxRed;
  lines.push(`| _Master Excel AST (\`${escMdCell(binder.xlsxFileName)}\`)_ | ${xlsxRed} | ${xlsxAmber} | — | — |`);
  lines.push("");

  if (masterXlsxFindings.length > 0) {
    lines.push("## Master Excel Formula AST Risks (Shared Across Binder)");
    lines.push("| ID | Severity | Cell | Kind | Finding |");
    lines.push("| --- | --- | --- | --- | --- |");
    for (const x of masterXlsxFindings) {
      lines.push(
        `| \`${escMdCell(x.id)}\` | ${x.severity} | \`${escMdCell(`${x.sheet}!${x.address}`)}\` | ${escMdCell(x.kind)} | ${escMdCell(x.title)} |`,
      );
    }
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${binder.toolVersion} Multi-Document PBC Binder (zero-upload verification)._`);
  return lines.join("\n");
}

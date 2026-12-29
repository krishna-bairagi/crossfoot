/**
 * Crossfoot v1.9.0 — Enterprise CI/CD Exporters: SARIF 2.1.0 & JUnit XML.
 *
 * Enables financial engineering, FP&A, and audit CI pipelines (GitHub Actions Code Scanning,
 * GitLab CI, Jenkins, CircleCI, Buildkite) to surface every PDF <-> Excel tie-out break,
 * PDF footing/accounting identity break, and Excel AST structural risk natively in PR checks!
 */

import { formatMicroMoney } from "./decimal.ts";
import { CROSSFOOT_VERSION, type CrossfootReport } from "./types.ts";

// RT9-07 & RT9-12: Strip unpaired UTF-16 surrogates (illegal in XML 1.0 & throw URIError in encodeURIComponent!)
const LONE_SURROGATE_RE = /(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])/g;

function escXmlAttr(s: string): string {
  return s
    .replace(LONE_SURROGATE_RE, "")
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function safeSarifUri(fileName: string): string {
  // RT9-07: RFC 3986 per-segment encodeURIComponent (encodes #, ?, :, spaces) & safe on lone surrogates!
  const cleaned = fileName
    .replace(LONE_SURROGATE_RE, "_")
    .replace(/[\x00-\x1f\x7f\\]/g, "_")
    .replace(/^\/+/, "");
  const segments = cleaned
    .split("/")
    .filter((seg) => seg.length > 0 && seg !== "." && seg !== "..")
    .map((seg) => encodeURIComponent(seg));
  return segments.join("/") || "document";
}

function fnv1aHex(s: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(16).padStart(8, "0");
}

function formatTieVarianceUnitAware(raw: string, outsideMicro: bigint | undefined): string {
  if (outsideMicro === undefined) return "0";
  if (raw.includes("%")) {
    const pp = Number(outsideMicro) / 1_000_000;
    return `${pp.toFixed(2)}%`;
  }
  if (/\bbps\b/i.test(raw)) {
    const bps = Number(outsideMicro) / 1_000_000;
    return `${bps.toFixed(1)} bps`;
  }
  return formatMicroMoney(outsideMicro);
}

interface SarifRule {
  id: string;
  name: string;
  shortDescription: { text: string };
  defaultConfiguration: { level: "error" | "warning" | "note" };
}

interface SarifResult {
  ruleId: string;
  level: "error" | "warning" | "note";
  message: { text: string };
  locations: Array<{
    physicalLocation: {
      artifactLocation: { uri: string };
      region?: { startLine: number };
    };
    logicalLocations?: Array<{
      fullyQualifiedName: string;
      kind: string;
    }>;
  }>;
  partialFingerprints: {
    crossfootFindingId: string;
  };
  properties?: Record<string, string | number | boolean>;
}

const SARIF_RULES: SarifRule[] = [
  {
    id: "CF-TIE-MATERIAL-BREAK",
    name: "TieOutMaterialBreak",
    shortDescription: { text: "Material PDF-to-Excel numeric tie-out break outside rounding interval" },
    defaultConfiguration: { level: "error" },
  },
  {
    id: "CF-TIE-AMBER-REVIEW",
    name: "TieOutAmberReview",
    shortDescription: { text: "Tie-out requires reviewer attention (sign flip, tie-break boundary, or unmatched item)" },
    defaultConfiguration: { level: "warning" },
  },
  {
    id: "CF-PDF-FOOTING-BREAK",
    name: "PdfFootingOrIdentityBreak",
    shortDescription: { text: "Internal PDF vertical footing, horizontal cross-foot, or accounting identity break" },
    defaultConfiguration: { level: "error" },
  },
  {
    id: "CF-XLSX-CIRCULAR",
    name: "XlsxCircularReference",
    shortDescription: { text: "Circular formula reference detected via static Tarjan SCC analysis" },
    defaultConfiguration: { level: "error" },
  },
  {
    id: "CF-XLSX-STALE-CACHE",
    name: "XlsxStaleCachedValue",
    shortDescription: { text: "Excel cell cached value disagrees with MIT-safe AST formula evaluation" },
    defaultConfiguration: { level: "error" },
  },
  {
    id: "CF-XLSX-STRUCTURAL-RED",
    name: "XlsxStructuralError",
    shortDescription: { text: "Critical Excel structural risk (skipped SUM row, hardcoded override, double-counted subtotal, or formula error)" },
    defaultConfiguration: { level: "error" },
  },
  {
    id: "CF-XLSX-STRUCTURAL-AMBER",
    name: "XlsxStructuralWarning",
    shortDescription: { text: "Advisory Excel model risk (volatile function, embedded magic plug constant, or formula pattern break)" },
    defaultConfiguration: { level: "warning" },
  },
  {
    id: "CF-DOC-WARNING-RED",
    name: "DocumentIntegrityError",
    shortDescription: { text: "Critical document or iXBRL tag integrity error (duplicate conflicting fact, invalid contextRef, or out-of-range scale)" },
    defaultConfiguration: { level: "error" },
  },
  {
    id: "CF-DOC-WARNING-AMBER",
    name: "DocumentIntegrityWarning",
    shortDescription: { text: "Document extraction or iXBRL tagging warning (sign mismatch, scanned pages, or dimensional-only filing)" },
    defaultConfiguration: { level: "warning" },
  },
];

function mapXlsxKindToRuleId(kind: string, severity: "RED" | "AMBER"): string {
  if (kind === "CIRCULAR_REFERENCE") return "CF-XLSX-CIRCULAR";
  if (kind === "STALE_CACHED_VALUE") return "CF-XLSX-STALE-CACHE";
  return severity === "RED" ? "CF-XLSX-STRUCTURAL-RED" : "CF-XLSX-STRUCTURAL-AMBER";
}

/**
 * Build a standards-compliant SARIF 2.1.0 JSON report for GitHub Code Scanning & CI pipelines.
 */
export function buildAuditSarif210Json(report: CrossfootReport): string {
  const results: SarifResult[] = [];
  const pdfUri = safeSarifUri(report.pdfFileName);
  const xlsxUri = safeSarifUri(report.xlsxFileName);

  // 1. Tie-out RED & AMBER findings
  for (const t of report.tieOuts) {
    if (t.severity === "GREEN") continue;
    const ruleId = t.severity === "RED" ? "CF-TIE-MATERIAL-BREAK" : "CF-TIE-AMBER-REVIEW";
    const locName = t.excelSheet && t.excelAddress ? `${t.excelSheet}!${t.excelAddress}` : `Page ${t.pdfPage}`;
    results.push({
      ruleId,
      level: t.severity === "RED" ? "error" : "warning",
      message: {
        text: `[${t.classification}] ${t.label} (PDF p.${t.pdfPage} ${t.pdfRaw} vs Excel ${locName}): ${t.proofSummary}`,
      },
      locations: [
        {
          physicalLocation: {
            artifactLocation: { uri: pdfUri },
            region: { startLine: Math.max(1, t.pdfPage) },
          },
          logicalLocations: [
            {
              fullyQualifiedName: `${report.pdfFileName}#p${t.pdfPage}:${t.label}`,
              kind: "financial-tie-out",
            },
          ],
        },
      ],
      partialFingerprints: {
        crossfootFindingId: t.id,
      },
      properties: {
        severity: t.severity,
        classification: t.classification,
        pdfPage: t.pdfPage,
        excelRef: locName,
        variance: formatTieVarianceUnitAware(t.pdfRaw, t.outsideRoundingMicro),
        outsideRoundingMicro: (t.outsideRoundingMicro ?? 0n).toString(),
      },
    });
  }

  // 2. PDF Footing & Accounting Identity breaks
  for (const f of report.footingChecks) {
    if (f.severity === "GREEN") continue;
    results.push({
      ruleId: "CF-PDF-FOOTING-BREAK",
      level: f.severity === "RED" ? "error" : "warning",
      message: {
        text: `[${f.kind}] ${f.title} (p.${f.page}) — ${f.proofSummary}`,
      },
      locations: [
        {
          physicalLocation: {
            artifactLocation: { uri: pdfUri },
            region: { startLine: Math.max(1, f.page) },
          },
          logicalLocations: [
            {
              fullyQualifiedName: `${report.pdfFileName}#p${f.page}:${f.title}`,
              kind: "pdf-footing-check",
            },
          ],
        },
      ],
      partialFingerprints: {
        crossfootFindingId: f.id,
      },
      properties: {
        severity: f.severity,
        checkKind: f.kind,
        page: f.page,
      },
    });
  }

  // 3. Excel AST structural risks
  for (const x of report.xlsxFindings) {
    const ruleId = mapXlsxKindToRuleId(x.kind, x.severity);
    const rowMatch = /(\d+)$/.exec(x.address);
    const rowNum = rowMatch ? Math.max(1, Number(rowMatch[1])) : 1;
    results.push({
      ruleId,
      level: x.severity === "RED" ? "error" : "warning",
      message: {
        text: `[${x.kind}] ${x.sheet}!${x.address} (${x.rowLabel || "Cell"}): ${x.title} — ${x.detail}`,
      },
      locations: [
        {
          physicalLocation: {
            artifactLocation: { uri: xlsxUri },
            region: { startLine: rowNum },
          },
          logicalLocations: [
            {
              fullyQualifiedName: `${x.sheet}!${x.address}`,
              kind: "xlsx-cell",
            },
          ],
        },
      ],
      partialFingerprints: {
        // RT9-13: Content-addressed stable fingerprint (never sequential `XLSX-1` that shifts on edits!)
        crossfootFindingId: `XLSX-${fnv1aHex(`${x.kind}|${x.sheet}|${x.address}|${x.formula ?? ""}`)}`,
      },
      properties: {
        severity: x.severity,
        kind: x.kind,
        sheet: x.sheet,
        address: x.address,
      },
    });
  }

  // 4. RT10-12: Emit document & iXBRL tag integrity warnings in SARIF 2.1.0!
  for (let wi = 0; wi < report.warnings.length; wi++) {
    const w = report.warnings[wi]!;
    const isRed = w.startsWith("[RED]");
    const lineMatch = /\(line (\d+)\)/.exec(w);
    const startLine = lineMatch ? Math.max(1, Number(lineMatch[1])) : 1;
    results.push({
      ruleId: isRed ? "CF-DOC-WARNING-RED" : "CF-DOC-WARNING-AMBER",
      level: isRed ? "error" : "warning",
      message: { text: w },
      locations: [
        {
          physicalLocation: {
            artifactLocation: { uri: pdfUri },
            region: { startLine },
          },
          logicalLocations: [
            {
              fullyQualifiedName: `${report.pdfFileName}#warning-${wi + 1}`,
              kind: "document-warning",
            },
          ],
        },
      ],
      partialFingerprints: {
        crossfootFindingId: `WARN-${fnv1aHex(w)}`,
      },
      properties: {
        severity: isRed ? "RED" : "AMBER",
      },
    });
  }

  const sarif = {
    $schema: "https://json.schemastore.org/sarif-2.1.0.json",
    version: "2.1.0",
    runs: [
      {
        tool: {
          driver: {
            name: "Crossfoot",
            version: CROSSFOOT_VERSION,
            informationUri: "https://github.com/krishna-bairagi/crossfoot",
            rules: SARIF_RULES,
          },
        },
        invocations: [
          {
            executionSuccessful: true,
            endTimeUtc: report.generatedAtIso,
          },
        ],
        results,
        properties: {
          pdfFileName: report.pdfFileName,
          pdfSha256Hex: report.pdfSha256Hex,
          xlsxFileName: report.xlsxFileName,
          xlsxSha256Hex: report.xlsxSha256Hex,
          redBreaks: report.summary.redBreaks,
          amberReviews: report.summary.amberReviews,
          greenVerified: report.summary.greenVerified,
        },
      },
    ],
  };

  return JSON.stringify(sarif, null, 2);
}

/**
 * Build a JUnit XML 1.0 report for Jenkins, GitLab CI, CircleCI, and Buildkite test dashboards.
 * Every tie-out, footing/accounting identity check, and Excel AST risk emits a deterministic `<testcase>`.
 */
export function buildAuditJunitXml(report: CrossfootReport): string {
  const cases: string[] = [];
  let totalTests = 0;
  let totalFailures = 0;

  for (const t of report.tieOuts) {
    totalTests++;
    const name = `${t.id} ${t.label} (p.${t.pdfPage})`;
    const classname = `crossfoot.tieout.${t.excelSheet ?? "unmatched"}`;
    if (t.severity === "RED") {
      totalFailures++;
      cases.push(
        `    <testcase classname="${escXmlAttr(classname)}" name="${escXmlAttr(name)}">\n` +
          `      <failure type="${escXmlAttr(t.classification)}" message="${escXmlAttr(t.proofSummary)}">${escXmlAttr(`PDF ${t.pdfRaw} (p.${t.pdfPage}) vs Excel ${t.excelSheet ?? "N/A"}!${t.excelAddress ?? "N/A"} — ${t.proofSummary}`)}</failure>\n` +
          `    </testcase>`,
      );
    } else if (t.severity === "AMBER") {
      // RT9-08: Surface AMBER warnings in JUnit <system-out> instead of silent green passes!
      cases.push(
        `    <testcase classname="${escXmlAttr(classname)}" name="${escXmlAttr(name)}">\n` +
          `      <system-out>${escXmlAttr(`[AMBER] [${t.classification}] PDF ${t.pdfRaw} (p.${t.pdfPage}) — ${t.proofSummary}`)}</system-out>\n` +
          `    </testcase>`,
      );
    } else {
      cases.push(`    <testcase classname="${escXmlAttr(classname)}" name="${escXmlAttr(name)}" />`);
    }
  }

  for (const f of report.footingChecks) {
    totalTests++;
    const name = `${f.id} ${f.title}`;
    const classname = `crossfoot.footing.${f.kind}`;
    if (f.severity === "RED") {
      totalFailures++;
      cases.push(
        `    <testcase classname="${escXmlAttr(classname)}" name="${escXmlAttr(name)}">\n` +
          `      <failure type="${escXmlAttr(f.kind)}" message="${escXmlAttr(f.proofSummary)}">${escXmlAttr(`Page ${f.page} ${f.title}: ${f.proofSummary}`)}</failure>\n` +
          `    </testcase>`,
      );
    } else if (f.severity === "AMBER") {
      cases.push(
        `    <testcase classname="${escXmlAttr(classname)}" name="${escXmlAttr(name)}">\n` +
          `      <system-out>${escXmlAttr(`[AMBER] [${f.kind}] Page ${f.page} ${f.title}: ${f.proofSummary}`)}</system-out>\n` +
          `    </testcase>`,
      );
    } else {
      cases.push(`    <testcase classname="${escXmlAttr(classname)}" name="${escXmlAttr(name)}" />`);
    }
  }

  for (const x of report.xlsxFindings) {
    totalTests++;
    const name = `${x.id} ${x.sheet}!${x.address} ${x.kind}`;
    const classname = `crossfoot.xlsx.${x.sheet}`;
    if (x.severity === "RED") {
      totalFailures++;
      cases.push(
        `    <testcase classname="${escXmlAttr(classname)}" name="${escXmlAttr(name)}">\n` +
          `      <failure type="${escXmlAttr(x.kind)}" message="${escXmlAttr(x.title)}">${escXmlAttr(x.detail)}</failure>\n` +
          `    </testcase>`,
      );
    } else {
      // RT9-08: Surface AMBER Excel AST risks (VOLATILE_FUNCTION, MAGIC_CONSTANT_IN_FORMULA, etc.) in <system-out>!
      cases.push(
        `    <testcase classname="${escXmlAttr(classname)}" name="${escXmlAttr(name)}">\n` +
          `      <system-out>${escXmlAttr(`[AMBER] [${x.kind}] ${x.sheet}!${x.address}: ${x.title} — ${x.detail}`)}</system-out>\n` +
          `    </testcase>`,
      );
    }
  }

  // RT10-12: Emit document & iXBRL tag integrity warnings in JUnit XML (RED -> <failure>, AMBER -> <system-out>)!
  for (let wi = 0; wi < report.warnings.length; wi++) {
    const w = report.warnings[wi]!;
    totalTests++;
    const isRed = w.startsWith("[RED]");
    const name = `WARN-${wi + 1} ${w.slice(0, 80)}`;
    if (isRed) {
      totalFailures++;
      cases.push(
        `    <testcase classname="crossfoot.document.warning" name="${escXmlAttr(name)}">\n` +
          `      <failure type="DOCUMENT_OR_IXBRL_ERROR" message="${escXmlAttr(w)}">${escXmlAttr(w)}</failure>\n` +
          `    </testcase>`,
      );
    } else {
      cases.push(
        `    <testcase classname="crossfoot.document.warning" name="${escXmlAttr(name)}">\n` +
          `      <system-out>${escXmlAttr(w)}</system-out>\n` +
          `    </testcase>`,
      );
    }
  }

  // RT9-12: Guard NaN/Infinity elapsedMs so JUnit never emits invalid `time="NaN"`!
  const safeElapsedMs = Number.isFinite(report.elapsedMs) ? Math.max(0, report.elapsedMs) : 0;
  const timeSec = (safeElapsedMs / 1000).toFixed(3);
  const suiteName = `Crossfoot Audit: ${report.pdfFileName} vs ${report.xlsxFileName}`;
  return [
    `<?xml version="1.0" encoding="UTF-8"?>`,
    `<testsuites name="Crossfoot" tests="${totalTests}" failures="${totalFailures}" errors="0" time="${timeSec}">`,
    `  <testsuite name="${escXmlAttr(suiteName)}" tests="${totalTests}" failures="${totalFailures}" errors="0" time="${timeSec}" timestamp="${escXmlAttr(report.generatedAtIso)}">`,
    ...cases,
    `  </testsuite>`,
    `</testsuites>`,
    "",
  ].join("\n");
}

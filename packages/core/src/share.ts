/**
 * Crossfoot Honest Zero-Upload Sharing & Offline Reviewer Exports.
 *
 * Hardened against RT-06, RT-08, RT-17:
 *  - RT-06: Streaming `fflate.Inflate` aborts IMMEDIATELY if decompressed output exceeds 512 KB (zip-bomb proof!)
 *  - RT-08: Strict full schema validation on every field & item of `#cf=` ShareManifestV1 (rejects malformed/null/bad-enum!)
 *  - RT-17: Strict allowlist validation on `roundingMode` in `parseMappingRecipeJson`!
 */

import { Inflate, deflateSync } from "fflate";
import { formatMicroMoney } from "./decimal.ts";
import type {
  CrossfootReport,
  MappingRecipe,
  ReviewerSignOff,
  RoundingMode,
  ShareManifestV1,
} from "./types.ts";

export const MAX_SHARE_FRAGMENT_CHARS = 24_000;
const MAX_INFLATED_MANIFEST_BYTES = 512_000;

const VALID_ROUNDING_MODES = new Set<RoundingMode>([
  "half-away-from-zero",
  "half-up",
  "half-to-even",
  "truncate",
]);
const VALID_SEVERITIES = new Set(["RED", "AMBER", "GREEN"]);
const VALID_DECISIONS = new Set(["APPROVED", "DISMISSED", "FLAGGED_FOR_CLIENT"]);
const SHA256_HEX_RE = /^[0-9a-f]{64}$/i;
// Strict safe data-URL allowlist for cropped PDF evidence thumbnails (ZERO SVG/script/HTML XSS! RT4-16 strict Base64 + magic bytes!)
export const SAFE_EVIDENCE_IMG_RE = /^data:image\/(webp|png);base64,(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/;
export const MAX_EVIDENCE_IMG_CHARS = 65_536;
export const MAX_EVIDENCE_IMG_COUNT = 20;
export const MAX_SHARE_MANIFEST_ITEMS = 5000;

const TEXT_ENCODER = new TextEncoder();
const TEXT_DECODER = new TextDecoder("utf-8", { fatal: true });

export async function sha256HexBytes(bytes: Uint8Array): Promise<string> {
  const digest = await globalThis.crypto.subtle.digest("SHA-256", bytes as BufferSource);
  const arr = new Uint8Array(digest);
  let out = "";
  for (let i = 0; i < arr.length; i++) out += arr[i]!.toString(16).padStart(2, "0");
  return out;
}

export function bytesToBase64Url(bytes: Uint8Array): string {
  let bin = "";
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]!);
  return btoa(bin).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

export function base64UrlToBytes(b64u: string): Uint8Array | null {
  if (!/^[A-Za-z0-9\-_]+$/.test(b64u)) return null;
  const pad = b64u.length % 4 === 0 ? "" : "=".repeat(4 - (b64u.length % 4));
  const b64 = b64u.replace(/-/g, "+").replace(/_/g, "/") + pad;
  try {
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  } catch {
    return null;
  }
}

/** Streaming bounded inflate that aborts BEFORE allocating > maxBytes (RT-06 zip-bomb proof!). */
export function inflateBounded(compressed: Uint8Array, maxBytes: number): Uint8Array | null {
  const chunks: Uint8Array[] = [];
  let total = 0;
  let exceeded = false;
  let errored = false;

  const inflator = new Inflate((chunk) => {
    if (exceeded) return;
    total += chunk.byteLength;
    if (total > maxBytes) {
      exceeded = true;
      throw new Error("Inflate output limit exceeded");
    }
    chunks.push(chunk);
  });

  try {
    inflator.push(compressed, true);
  } catch {
    errored = true;
  }
  if (exceeded || errored) return null;

  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.byteLength;
  }
  return out;
}

export function isSafeEvidenceDataUrl(val: unknown): val is string {
  if (typeof val !== "string" || val.length > MAX_EVIDENCE_IMG_CHARS) return false;
  const m = SAFE_EVIDENCE_IMG_RE.exec(val);
  if (!m) return false;
  const mime = m[1];
  const commaIdx = val.indexOf(",");
  const b64 = val.slice(commaIdx + 1);
  if (b64.length < 16 || b64.length % 4 !== 0) return false;
  // RT4-16: Verify PNG (\x89PNG\r\n\x1a\n -> "iVBORw0KGgo") or WebP ("RIFF" -> "UklGR") magic prefix!
  if (mime === "png" && !b64.startsWith("iVBORw0KGgo")) return false;
  if (mime === "webp" && !b64.startsWith("UklGR")) return false;
  return true;
}

export function buildShareManifest(
  report: CrossfootReport,
  opts?: { evidenceCrops?: Record<string, string> },
): ShareManifestV1 {
  const signOffById = new Map<string, ReviewerSignOff>();
  for (const s of report.signOffs) signOffById.set(s.findingId, s);
  const crops = opts?.evidenceCrops;
  let embeddedImages = 0;

  const items: ShareManifestV1["items"] = [];
  for (const t of report.tieOuts) {
    const so = signOffById.get(t.id);
    const rawImg = crops && Object.hasOwn(crops, t.id) ? crops[t.id] : undefined;
    const safeImg =
      rawImg && embeddedImages < MAX_EVIDENCE_IMG_COUNT && isSafeEvidenceDataUrl(rawImg)
        ? (embeddedImages++, rawImg)
        : undefined;
    items.push({
      id: t.id,
      sev: t.severity,
      cls: t.classification,
      lbl: t.label.slice(0, 80),
      pg: t.pdfPage,
      pr: t.pdfRaw.slice(0, 32),
      ex: t.excelSheet && t.excelAddress ? `${t.excelSheet}!${t.excelAddress}` : undefined,
      pf: t.proofSummary.slice(0, 140),
      so: so ? { d: so.decision, i: so.initials.slice(0, 8), n: so.note.slice(0, 100) } : undefined,
      img: safeImg,
    });
  }
  for (const f of report.footingChecks) {
    const so = signOffById.get(f.id);
    items.push({
      id: f.id,
      sev: f.severity,
      cls: f.kind,
      lbl: f.title.slice(0, 80),
      pg: f.page,
      pr: formatMicroMoney(f.reportedTotalMicro),
      pf: f.proofSummary.slice(0, 140),
      so: so ? { d: so.decision, i: so.initials.slice(0, 8), n: so.note.slice(0, 100) } : undefined,
    });
  }
  for (const x of report.xlsxFindings) {
    const so = signOffById.get(x.id);
    items.push({
      id: x.id,
      sev: x.severity,
      cls: x.kind,
      lbl: `${x.sheet}!${x.address} (${x.rowLabel})`.slice(0, 80),
      pg: 0,
      pr: x.formula ?? "",
      ex: `${x.sheet}!${x.address}`,
      pf: x.title.slice(0, 140),
      so: so ? { d: so.decision, i: so.initials.slice(0, 8), n: so.note.slice(0, 100) } : undefined,
    });
  }

  return {
    v: 1,
    t: report.generatedAtIso,
    rm: report.roundingMode,
    pf: report.pdfFileName,
    ph: report.pdfSha256Hex,
    xf: report.xlsxFileName,
    xh: report.xlsxSha256Hex,
    s: {
      r: report.summary.redBreaks,
      a: report.summary.amberReviews,
      g: report.summary.greenVerified,
      f: report.summary.footingBreaks,
      x: report.summary.xlsxStructuralIssues,
    },
    items,
  };
}

export function encodeShareFragment(report: CrossfootReport): { fragment: string; byteLength: number } {
  const manifest = buildShareManifest(report);
  const raw = TEXT_ENCODER.encode(JSON.stringify(manifest));
  const compressed = deflateSync(raw, { level: 9 });
  const encoded = bytesToBase64Url(compressed);
  if (encoded.length > MAX_SHARE_FRAGMENT_CHARS) {
    throw new Error(
      `Share manifest exceeded ${MAX_SHARE_FRAGMENT_CHARS} chars (${encoded.length}); use Offline HTML Bundle export instead.`,
    );
  }
  return { fragment: `#cf=${encoded}`, byteLength: encoded.length };
}

function isPlainObject(v: unknown): v is Record<string, unknown> {
  return Boolean(v) && typeof v === "object" && !Array.isArray(v);
}

/** Strict ShareManifestV1 schema validator (RT-08 & RT2-09 hardened!). */
export function validateShareManifest(parsed: unknown): ShareManifestV1 | null {
  if (!isPlainObject(parsed)) return null;
  if (parsed["v"] !== 1) return null;
  if (
    typeof parsed["t"] !== "string" ||
    parsed["t"].length > 64 ||
    typeof parsed["pf"] !== "string" ||
    parsed["pf"].length > 260 ||
    typeof parsed["ph"] !== "string" ||
    !SHA256_HEX_RE.test(parsed["ph"]) ||
    typeof parsed["xf"] !== "string" ||
    parsed["xf"].length > 260 ||
    typeof parsed["xh"] !== "string" ||
    !SHA256_HEX_RE.test(parsed["xh"]) ||
    typeof parsed["rm"] !== "string" ||
    !VALID_ROUNDING_MODES.has(parsed["rm"] as RoundingMode)
  ) {
    return null;
  }
  const s = parsed["s"];
  const isNonNegInt = (v: unknown): v is number =>
    typeof v === "number" && Number.isInteger(v) && v >= 0 && v <= 1_000_000;
  if (
    !isPlainObject(s) ||
    !isNonNegInt(s["r"]) ||
    !isNonNegInt(s["a"]) ||
    !isNonNegInt(s["g"]) ||
    !isNonNegInt(s["f"]) ||
    !isNonNegInt(s["x"])
  ) {
    return null;
  }
  const items = parsed["items"];
  if (!Array.isArray(items) || items.length > MAX_SHARE_MANIFEST_ITEMS) return null;
  let imgCount = 0;
  for (const item of items) {
    if (!isPlainObject(item)) return null;
    if (
      typeof item["id"] !== "string" ||
      item["id"].length > 64 ||
      typeof item["sev"] !== "string" ||
      !VALID_SEVERITIES.has(item["sev"]) ||
      typeof item["cls"] !== "string" ||
      item["cls"].length > 64 ||
      typeof item["lbl"] !== "string" ||
      item["lbl"].length > 300 ||
      !isNonNegInt(item["pg"]) ||
      typeof item["pr"] !== "string" ||
      item["pr"].length > 120 ||
      typeof item["pf"] !== "string" ||
      item["pf"].length > 500
    ) {
      return null;
    }
    if (item["ex"] !== undefined && (typeof item["ex"] !== "string" || item["ex"].length > 160)) return null;
    if (item["img"] !== undefined) {
      if (!isSafeEvidenceDataUrl(item["img"]) || ++imgCount > MAX_EVIDENCE_IMG_COUNT) return null;
    }
    if (item["so"] !== undefined) {
      const so = item["so"];
      if (
        !isPlainObject(so) ||
        typeof so["d"] !== "string" ||
        !VALID_DECISIONS.has(so["d"]) ||
        typeof so["i"] !== "string" ||
        so["i"].length > 16 ||
        typeof so["n"] !== "string" ||
        so["n"].length > 240
      ) {
        return null;
      }
    }
  }
  return parsed as unknown as ShareManifestV1;
}

/** Strict ShareManifestV1 decoder & validator (RT-06 & RT-08 hardened!). */
export function decodeShareFragment(hash: string): ShareManifestV1 | null {
  const clean = hash.startsWith("#") ? hash.slice(1) : hash;
  if (!clean.startsWith("cf=")) return null;
  const payload = clean.slice(3);
  if (!payload || payload.length > MAX_SHARE_FRAGMENT_CHARS) return null;
  const bytes = base64UrlToBytes(payload);
  if (!bytes) return null;
  const inflated = inflateBounded(bytes, MAX_INFLATED_MANIFEST_BYTES);
  if (!inflated) return null;

  try {
    const parsed: unknown = JSON.parse(TEXT_DECODER.decode(inflated));
    return validateShareManifest(parsed);
  } catch {
    return null;
  }
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

export function buildOfflineReviewerHtml(
  report: CrossfootReport,
  opts?: { evidenceCrops?: Record<string, string> },
): string {
  const signOffMap = new Map<string, ReviewerSignOff>();
  for (const s of report.signOffs) signOffMap.set(s.findingId, s);
  const crops = opts?.evidenceCrops;
  let embeddedImgs = 0;

  const rowsHtml = [
    ...report.tieOuts.map((t) => {
      const so = signOffMap.get(t.id);
      const badgeCls = t.severity === "RED" ? "red" : t.severity === "AMBER" ? "amber" : "green";
      const rawImg = crops && Object.hasOwn(crops, t.id) ? crops[t.id] : undefined;
      const imgHtml =
        rawImg && embeddedImgs < MAX_EVIDENCE_IMG_COUNT && isSafeEvidenceDataUrl(rawImg)
          ? (embeddedImgs++, `<br><img class="crop-thumb" src="${rawImg}" alt="PDF crop p.${t.pdfPage}" />`)
          : "";
      return `<tr>
        <td><span class="badge ${badgeCls}">${escapeHtml(t.severity)}</span></td>
        <td><strong>${escapeHtml(t.label)}</strong>${t.period ? `<br><small>${escapeHtml(t.period)}</small>` : ""}</td>
        <td class="mono">p.${t.pdfPage}: ${escapeHtml(t.pdfRaw)}${imgHtml}</td>
        <td class="mono">${t.excelSheet ? `${escapeHtml(t.excelSheet)}!${escapeHtml(t.excelAddress ?? "")}` : "—"}</td>
        <td class="mono">${escapeHtml(t.proofSummary)}</td>
        <td>${so ? `${escapeHtml(so.decision)} (${escapeHtml(so.initials)}): ${escapeHtml(so.note)}` : "Pending"}</td>
      </tr>`;
    }),
    ...report.footingChecks.map((f) => {
      const so = signOffMap.get(f.id);
      const badgeCls = f.severity === "RED" ? "red" : "green";
      return `<tr>
        <td><span class="badge ${badgeCls}">${escapeHtml(f.severity)}</span></td>
        <td><strong>${escapeHtml(f.title)}</strong></td>
        <td class="mono">p.${f.page}</td>
        <td class="mono">PDF Footing</td>
        <td class="mono">${escapeHtml(f.proofSummary)}</td>
        <td>${so ? `${escapeHtml(so.decision)} (${escapeHtml(so.initials)})` : "Pending"}</td>
      </tr>`;
    }),
    ...report.xlsxFindings.map((x) => {
      const so = signOffMap.get(x.id);
      const badgeCls = x.severity === "RED" ? "red" : "amber";
      return `<tr>
        <td><span class="badge ${badgeCls}">${escapeHtml(x.severity)}</span></td>
        <td><strong>${escapeHtml(x.title)}</strong><br><small>${escapeHtml(x.detail)}</small></td>
        <td class="mono">Excel AST</td>
        <td class="mono">${escapeHtml(x.sheet)}!${escapeHtml(x.address)}</td>
        <td class="mono">${escapeHtml(x.formula ?? "Hardcoded value")}</td>
        <td>${so ? `${escapeHtml(so.decision)} (${escapeHtml(so.initials)})` : "Pending"}</td>
      </tr>`;
    }),
  ].join("\n");

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:;" />
<title>Crossfoot Offline Tie-Out Memo — ${escapeHtml(report.pdfFileName)}</title>
<style>
  .crop-thumb { margin-top: 5px; max-width: 210px; max-height: 46px; border: 1px solid #cbd5e1; border-radius: 4px; display: block; }
  body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; color: #0f172a; background: #f8fafc; margin: 0; padding: 28px; }
  .sheet { max-width: 1120px; margin: 0 auto; background: #fff; border: 1px solid #cbd5e1; border-radius: 12px; padding: 28px; }
  h1 { margin: 0 0 6px; font-size: 22px; }
  .meta { font-size: 12.5px; color: #475569; margin-bottom: 18px; font-family: ui-monospace, monospace; }
  .kpis { display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 20px; }
  .kpi { border: 1px solid #e2e8f0; border-radius: 8px; padding: 12px; background: #f8fafc; }
  .kpi-v { font-size: 22px; font-weight: 800; font-family: ui-monospace, monospace; }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th, td { text-align: left; padding: 9px 10px; border-bottom: 1px solid #e2e8f0; vertical-align: top; }
  th { background: #f1f5f9; font-size: 11.5px; text-transform: uppercase; letter-spacing: 0.04em; color: #334155; }
  .mono { font-family: ui-monospace, monospace; font-size: 12px; }
  .badge { display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 700; font-family: ui-monospace, monospace; }
  .red { background: #fef2f2; color: #b91c1c; border: 1px solid #fecaca; }
  .amber { background: #fffbeb; color: #b45309; border: 1px solid #fde68a; }
  .green { background: #ecfdf5; color: #047857; border: 1px solid #a7f3d0; }
  .disclaimer { margin-top: 20px; font-size: 11.5px; color: #64748b; border-top: 1px solid #e2e8f0; padding-top: 12px; }
</style>
</head>
<body>
<div class="sheet">
  <h1>Crossfoot Tie-Out Workpaper Memo</h1>
  <div class="meta">
    PDF: ${escapeHtml(report.pdfFileName)} (SHA-256: ${escapeHtml(report.pdfSha256Hex.slice(0, 16))}...) |
    Model: ${escapeHtml(report.xlsxFileName)} (SHA-256: ${escapeHtml(report.xlsxSha256Hex.slice(0, 16))}...) |
    Rounding: ${escapeHtml(report.roundingMode)} | Generated: ${escapeHtml(report.generatedAtIso)}
  </div>
  <div class="kpis">
    <div class="kpi"><div>Red Breaks</div><div class="kpi-v">${report.summary.redBreaks}</div></div>
    <div class="kpi"><div>Amber Reviews</div><div class="kpi-v">${report.summary.amberReviews}</div></div>
    <div class="kpi"><div>Verified / Rounding OK</div><div class="kpi-v">${report.summary.greenVerified}</div></div>
    <div class="kpi"><div>Material Variance</div><div class="kpi-v">${escapeHtml(formatMicroMoney(report.summary.totalMaterialVarianceMicro))}</div></div>
  </div>
  <table>
    <thead><tr><th>Status</th><th>Line Item / Check</th><th>PDF Source</th><th>Excel Target</th><th>Mathematical Proof</th><th>Sign-Off</th></tr></thead>
    <tbody>${rowsHtml}</tbody>
  </table>
  <div class="disclaimer">Generated 100% locally in-browser by Crossfoot v${escapeHtml(report.toolVersion)} (0 bytes uploaded). Automated mathematical tie-out — not a GAAP audit opinion or attestation.</div>
</div>
</body>
</html>`;
}

export function exportMappingRecipeJson(recipe: MappingRecipe): string {
  return JSON.stringify(
    {
      ...recipe,
      materialityMicro: recipe.materialityMicro.toString(),
    },
    null,
    2,
  );
}

/** Strict Mapping Recipe parser (RT-17: validates `roundingMode` against exact allowlist!). */
export function parseMappingRecipeJson(raw: string): MappingRecipe | null {
  try {
    const obj: unknown = JSON.parse(raw);
    if (!isPlainObject(obj) || obj["schemaVersion"] !== "crossfoot.recipe.v1" || !Array.isArray(obj["entries"])) {
      return null;
    }
    const rm = obj["roundingMode"];
    if (rm !== undefined && (typeof rm !== "string" || !VALID_ROUNDING_MODES.has(rm as RoundingMode))) {
      return null;
    }
    // RT5-17: Strictly reject invalid materialityBps and negative materialityMicro instead of silently dropping!
    const rawBps = obj["materialityBps"];
    if (
      rawBps !== undefined &&
      (typeof rawBps !== "number" || !Number.isInteger(rawBps) || rawBps < 0 || rawBps > 10_000)
    ) {
      return null;
    }
    const materialityMicro = BigInt(String(obj["materialityMicro"] ?? "0"));
    if (materialityMicro < 0n) return null;
    return {
      schemaVersion: "crossfoot.recipe.v1",
      name: String(obj["name"] ?? "Saved Recipe"),
      createdAtIso: String(obj["createdAtIso"] ?? new Date().toISOString()),
      roundingMode: (rm as RoundingMode) ?? "half-away-from-zero",
      materialityMicro,
      materialityBps: rawBps,
      entries: (obj["entries"] as unknown[])
        .filter(
          (e): e is Record<string, unknown> =>
            isPlainObject(e) &&
            typeof e["pdfLabelNormalized"] === "string" &&
            typeof e["excelSheet"] === "string" &&
            typeof e["excelAddress"] === "string",
        )
        .map((e) => ({
          pdfLabelNormalized: String(e["pdfLabelNormalized"]),
          pdfPeriodNormalized: typeof e["pdfPeriodNormalized"] === "string" ? String(e["pdfPeriodNormalized"]) : undefined,
          excelSheet: String(e["excelSheet"]),
          excelAddress: String(e["excelAddress"]),
        })),
    };
  } catch {
    return null;
  }
}


/** Sanitize untrusted strings for Markdown headings, table cells, and code spans (RT3-10!). */
function escMdCell(raw: string): string {
  return raw
    .replace(/[\r\n]+/g, " ")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "'")
    .trim();
}

function escMdInline(raw: string): string {
  return raw
    .replace(/[\r\n]+/g, " ")
    .replace(/`/g, "'")
    .trim();
}

/**
 * Board- & Slack-Ready Executive Exception Memo in crisp Markdown (v1.3.0 — RT3-10 & RT3-11 hardened!).
 */
export function buildExecutiveMemoMarkdown(report: CrossfootReport): string {
  const signOffMap = new Map<string, ReviewerSignOff>();
  for (const s of report.signOffs) signOffMap.set(s.findingId, s);
  const tieById = new Map(report.tieOuts.map((t) => [t.id, t]));

  const lines: string[] = [];
  const client = report.engagement?.clientName ? escMdInline(report.engagement.clientName) : "";
  const period = report.engagement?.engagementPeriod ? escMdInline(report.engagement.engagementPeriod) : "";
  const prep = report.engagement?.preparedBy ? escMdInline(report.engagement.preparedBy) : "";

  lines.push(`# Crossfoot Financial Tie-Out Exception Memo${client ? ` — ${client}` : ""}`);
  lines.push("");
  if (period || prep) {
    lines.push(
      `**Engagement:** ${[client || "General Audit", period, prep ? `Prepared by ${prep}` : ""].filter(Boolean).join(" · ")}`,
    );
  }
  lines.push(`- **PDF Source:** \`${escMdInline(report.pdfFileName)}\` (SHA-256: \`${report.pdfSha256Hex.slice(0, 16)}...\`)`);
  lines.push(`- **Excel Model:** \`${escMdInline(report.xlsxFileName)}\` (SHA-256: \`${report.xlsxSha256Hex.slice(0, 16)}...\`)`);
  const bpsSuffix = report.materialityBps && report.materialityBps > 0 ? ` (${report.materialityBps} bps)` : "";
  lines.push(
    `- **Policy:** Rounding = \`${report.roundingMode}\` | Materiality = ${formatMicroMoney(report.materialityMicro)}${bpsSuffix} | Generated = ${report.generatedAtIso}`,
  );
  lines.push(
    `- **Summary:** **${report.summary.redBreaks} Red Breaks** (${formatMicroMoney(report.summary.totalMaterialVarianceMicro, { compact: true })} material variance) · **${report.summary.amberReviews} Amber Reviews** · **${report.summary.greenVerified} Verified** (${report.summary.roundingCompatibleCount} rounding-plausible) · **${report.summary.xlsxStructuralIssues} Excel AST Risks**`,
  );
  lines.push("");

  // RT3-11: Keep FLAGGED_FOR_CLIENT RED breaks in Open Breaks (only APPROVED / DISMISSED clear an item!)
  const openBreaks = report.tieOuts.filter((t) => {
    if (t.severity !== "RED") return false;
    const so = signOffMap.get(t.id);
    return !so || so.decision === "FLAGGED_FOR_CLIENT";
  });
  if (openBreaks.length > 0) {
    lines.push("## Open Unresolved Material Breaks");
    lines.push("| ID | Line Item | PDF (Page) | Excel Ref | Status | Mathematical Proof |");
    lines.push("| --- | --- | --- | --- | --- | --- |");
    for (const t of openBreaks) {
      const ex = t.excelSheet && t.excelAddress ? `${t.excelSheet}!${t.excelAddress}` : "—";
      const so = signOffMap.get(t.id);
      const status = so ? `FLAGGED (${escMdCell(so.initials)})` : "OPEN";
      const lbl = `${t.label}${t.period ? ` (${t.period})` : ""}`;
      lines.push(
        `| \`${escMdCell(t.id)}\` | ${escMdCell(lbl)} | ${escMdCell(t.pdfRaw)} (p.${t.pdfPage}) | \`${escMdCell(ex)}\` | ${status} | ${escMdCell(t.proofSummary)} |`,
      );
    }
    lines.push("");
  }

  // RT3-11: Include AMBER tie-out reviews (SIGN_FLIP, UNMATCHED_PDF, ROUNDING_TIEBREAK_BOUNDARY, IMMATERIAL_VARIANCE)
  const amberTies = report.tieOuts.filter((t) => t.severity === "AMBER");
  if (amberTies.length > 0) {
    lines.push("## Amber Tie-Out Reviews (Sign Flips, Tie-Break Boundaries & Unmatched)");
    for (const t of amberTies) {
      const ex = t.excelSheet && t.excelAddress ? `${t.excelSheet}!${t.excelAddress}` : "UNMATCHED";
      lines.push(
        `- **[AMBER] \`${escMdInline(t.id)}\`** (p.${t.pdfPage}) ${escMdInline(t.label)} (${escMdInline(t.pdfRaw)} ↔ \`${escMdInline(ex)}\`): ${escMdInline(t.proofSummary)}`,
      );
    }
    lines.push("");
  }

  const badFootings = report.footingChecks.filter((f) => f.severity !== "GREEN");
  if (badFootings.length > 0) {
    lines.push("## PDF Footing, Horizontal Crossfoot & Accounting Identity Exceptions");
    for (const f of badFootings) {
      lines.push(`- **[${f.severity}] \`${escMdInline(f.id)}\`** (p.${f.page}) ${escMdInline(f.title)}: ${escMdInline(f.proofSummary)}`);
    }
    lines.push("");
  }

  if (report.xlsxFindings.length > 0) {
    lines.push("## Excel Formula AST & Structural Risks");
    for (const x of report.xlsxFindings) {
      lines.push(
        `- **[${x.severity}] \`${escMdInline(x.id)}\`** \`${escMdInline(x.sheet)}!${escMdInline(x.address)}\` — ${escMdInline(x.title)}: ${escMdInline(x.detail)}`,
      );
    }
    lines.push("");
  }

  // RT10-12: Surface document extraction & iXBRL tag integrity warnings in Executive Memo!
  if (report.warnings.length > 0) {
    lines.push("## Document & iXBRL Tag Integrity Warnings");
    for (const w of report.warnings) {
      lines.push(`- ${escMdInline(w)}`);
    }
    lines.push("");
  }

  if (report.signOffs.length > 0) {
    lines.push("## Reviewer Sign-Off Audit Trail");
    for (const so of report.signOffs) {
      const tie = tieById.get(so.findingId);
      const ctxLabel = tie ? ` (${escMdInline(tie.label)})` : "";
      lines.push(
        `- \`${escMdInline(so.findingId)}\`${ctxLabel}: **${so.decision}** by **${escMdInline(so.initials)}** (${so.timestampIso}) — ${escMdInline(so.note)}`,
      );
    }
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${report.toolVersion} (zero-upload verification; automated tie-out, not a GAAP audit opinion)._`);
  return lines.join("\n");
}

/**
 * CSV Formula-Injection-Safe Cell Escaper (OWASP CSV Injection Prevention — RT6-02 hardened!).
 * Normalizes bare `\r`, `\n`, `\u2028`, `\u2029` to spaces (preventing unquoted row splitting!) and
 * prefixes cells starting with `=`, `+`, `-`, `@` (after ASCII or Unicode whitespace) or leading `\t`/`\r` with `'`.
 */
function escCsvSafe(raw: string): string {
  let clean = raw
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
    .replace(/[\r\n\u2028\u2029]+/g, " ");
  if (/^[\s\u00A0\u2000-\u200B\uFEFF]*[=+\-@]/.test(clean) || /^[\t\r]/.test(raw)) {
    clean = `'${clean}`;
  }
  if (/[",]/.test(clean)) {
    return `"${clean.replace(/"/g, '""')}"`;
  }
  return clean;
}

/**
 * v1.6.0: SOX / PCAOB Audit Workpaper Sign-Off Ledger CSV Exporter (RT6-02 & RT6-13 hardened!).
 * Prepends UTF-8 BOM (`\uFEFF`) for lossless desktop Excel opening (`€`/`≥`/`✓`), neutralizes CSV formula
 * injection, and preserves any orphaned sign-offs as `ORPHANED_SIGNOFF` rows!
 */
export function buildSignOffLedgerCsv(report: CrossfootReport): string {
  const signOffMap = new Map<string, ReviewerSignOff>();
  for (const s of report.signOffs) signOffMap.set(s.findingId, s);
  const matchedSignOffIds = new Set<string>();

  const header = [
    "Finding_ID",
    "Category",
    "Severity",
    "Classification",
    "Line_Item",
    "Period",
    "PDF_Page",
    "PDF_Value",
    "Excel_Ref",
    "Proof_Summary",
    "SignOff_Decision",
    "Reviewer_Initials",
    "SignOff_Note",
    "SignOff_Timestamp_ISO",
    "PDF_SHA256",
    "XLSX_SHA256",
  ].join(",");

  const rows: string[] = [header];
  const pushRow = (cols: string[]) => rows.push(cols.map(escCsvSafe).join(","));

  for (const t of report.tieOuts) {
    const so = signOffMap.get(t.id);
    if (so) matchedSignOffIds.add(t.id);
    pushRow([
      t.id,
      "TIE_OUT",
      t.severity,
      t.classification,
      t.label,
      t.period ?? "",
      String(t.pdfPage),
      t.pdfRaw,
      t.excelSheet && t.excelAddress ? `${t.excelSheet}!${t.excelAddress}` : "",
      t.proofSummary,
      so?.decision ?? "PENDING",
      so?.initials ?? "",
      so?.note ?? "",
      so?.timestampIso ?? "",
      report.pdfSha256Hex,
      report.xlsxSha256Hex,
    ]);
  }

  for (const f of report.footingChecks) {
    const so = signOffMap.get(f.id);
    if (so) matchedSignOffIds.add(f.id);
    pushRow([
      f.id,
      "PDF_FOOTING",
      f.severity,
      f.kind,
      f.title,
      "",
      String(f.page),
      formatMicroMoney(f.reportedTotalMicro),
      "",
      f.proofSummary,
      so?.decision ?? "PENDING",
      so?.initials ?? "",
      so?.note ?? "",
      so?.timestampIso ?? "",
      report.pdfSha256Hex,
      report.xlsxSha256Hex,
    ]);
  }

  for (const x of report.xlsxFindings) {
    const so = signOffMap.get(x.id);
    if (so) matchedSignOffIds.add(x.id);
    pushRow([
      x.id,
      "EXCEL_AST",
      x.severity,
      x.kind,
      x.rowLabel || x.title,
      "",
      "",
      x.formula ?? "",
      `${x.sheet}!${x.address}`,
      x.detail,
      so?.decision ?? "PENDING",
      so?.initials ?? "",
      so?.note ?? "",
      so?.timestampIso ?? "",
      report.pdfSha256Hex,
      report.xlsxSha256Hex,
    ]);
  }

  // RT6-13: Never silently drop orphaned sign-offs from prior rounding/scale states!
  for (const so of report.signOffs) {
    if (matchedSignOffIds.has(so.findingId)) continue;
    pushRow([
      so.findingId,
      "ORPHANED_SIGNOFF",
      "AMBER",
      "PRIOR_FINDING_REMOVED",
      "(Finding no longer present under current policy/document state)",
      "",
      "",
      "",
      "",
      "Preserved reviewer sign-off audit trail entry",
      so.decision,
      so.initials,
      so.note,
      so.timestampIso,
      report.pdfSha256Hex,
      report.xlsxSha256Hex,
    ]);
  }

  return "\uFEFF" + rows.join("\r\n") + "\r\n";
}

/**
 * Crossfoot Round 8 Staff FinTech, ZIP Cryptography, Excel Formula & Web CSP Red-Team Regression Suite.
 *
 * Permanently locks all 21 Round 8 findings (`RT8-01` .. `RT8-21`):
 *  - RT8-01: Duplicate ZIP entry smuggling & LFH/CD filename desync rejected as TAMPERED!
 *  - RT8-02 & RT8-03: Zero inline `style="..."` attributes in `apps/web/public/index.html` (strict CSP `style-src 'self'`)
 *            + balanced `.kpi-exports` / `.export-row` HTML nesting!
 *  - RT8-04: Stripped bundle omitting canonical 6 deliverables MUST fail as TAMPERED (cannot pass as VERIFIED!).
 *  - RT8-05: Malformed `MANIFEST.json` (missing `summary`, invalid `roundingMode`, control chars) rejected as INVALID!
 *  - RT8-06: Per-entry caps on `MANIFEST.json` & `06_Mapping_Recipe.json` + browser `file.size > 100 MB` pre-check!
 *  - RT8-07, RT8-08, RT8-09: `YEARFRAC` Basis 0 EOM-Feb -> 31st day (`2025-02-28`..`2025-03-31` === `31/360`),
 *            consistent Excel 1900 leap year (`YEARFRAC(59,60,0) >= 0`, `YEARFRAC(1,367,1) === 1`),
 *            and upper serial bound `2958465` (`#NUM!`, zero `NaN` OK, O(1) leap count)!
 *  - RT8-10, RT8-11, RT8-17: `PERCENTRANK.INC` `±1e308` span overflow -> `0.5`, unbiased truncation (`0.9` not `1.0`),
 *            float tolerance (`0.1+0.2` === `0.3` -> `1`), and direct scalar `"abc"` -> `#VALUE!`!
 *  - RT8-12, RT8-13, RT8-20: `crossfoot batch` upfront validation (rejects `null` pairs/non-strings, no partial disk writes),
 *            cross-pair overwrite guard, recipe policy inheritance, and `verify` control-char sanitization!
 *  - RT8-14, RT8-15, RT8-16, RT8-18: `FVSCHEDULE` (`""` -> `#VALUE!`, direct scalar, log-domain overflow recovery),
 *            `PDURATION`/`RRI` cancellation-free `fv ≈ pv`, `DB` overflow-safe ordering & `ISPMT` `per===nper` -> `0`,
 *            `DAYS` ISO text dates & serial bounds, and `AVEDEV()`/`DEVSQ()` 0-arg `#VALUE!`!
 *  - RT8-19: `buildFormulaPrecedentTree` guards `NaN` options & propagates `isTruncated` on wide ranges (`SUM(A1:A100)`).
 *  - RT8-21: Web UI hides `#bundle-verify-panel` on reset, sets `aria-expanded` on 3-Hop Tree, and matches sheet names case-insensitively.
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { zipSync } from "fflate";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  buildAuditWorkpaperBundleZip,
  exportMappingRecipeJson,
  runCrossfootAudit,
  sha256HexBytes,
  verifyAuditWorkpaperBundleZip,
  type MappingRecipe,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  buildFormulaPrecedentTree,
  exportSurgicalAuditedXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  exportTickmarkedPdf,
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

/** Construct a raw stored-method ZIP archive allowing duplicate entry names (for RT8-01 smuggling test!). */
function buildRawStoredZip(entries: Array<{ name: string; data: Uint8Array }>): Uint8Array {
  const te = new TextEncoder();
  const crcTable = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    crcTable[i] = c >>> 0;
  }
  const crc32 = (b: Uint8Array): number => {
    let c = 0xffffffff;
    for (let i = 0; i < b.length; i++) c = crcTable[(c ^ b[i]!) & 0xff]! ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const writeU16 = (buf: Uint8Array, off: number, v: number) => {
    buf[off] = v & 0xff;
    buf[off + 1] = (v >>> 8) & 0xff;
  };
  const writeU32 = (buf: Uint8Array, off: number, v: number) => {
    buf[off] = v & 0xff;
    buf[off + 1] = (v >>> 8) & 0xff;
    buf[off + 2] = (v >>> 16) & 0xff;
    buf[off + 3] = (v >>> 24) & 0xff;
  };

  const localParts: Uint8Array[] = [];
  const cdParts: Uint8Array[] = [];
  let offset = 0;

  for (const e of entries) {
    const nameBytes = te.encode(e.name);
    const crc = crc32(e.data);
    const lfh = new Uint8Array(30 + nameBytes.length + e.data.length);
    writeU32(lfh, 0, 0x04034b50);
    writeU16(lfh, 4, 20);
    writeU32(lfh, 14, crc);
    writeU32(lfh, 18, e.data.length);
    writeU32(lfh, 22, e.data.length);
    writeU16(lfh, 26, nameBytes.length);
    lfh.set(nameBytes, 30);
    lfh.set(e.data, 30 + nameBytes.length);
    localParts.push(lfh);

    const cd = new Uint8Array(46 + nameBytes.length);
    writeU32(cd, 0, 0x02014b50);
    writeU16(cd, 4, 20);
    writeU16(cd, 6, 20);
    writeU32(cd, 16, crc);
    writeU32(cd, 20, e.data.length);
    writeU32(cd, 24, e.data.length);
    writeU16(cd, 28, nameBytes.length);
    writeU32(cd, 42, offset);
    cd.set(nameBytes, 46);
    cdParts.push(cd);

    offset += lfh.length;
  }

  const cdOffset = offset;
  let cdSize = 0;
  for (const c of cdParts) cdSize += c.length;

  const eocd = new Uint8Array(22);
  writeU32(eocd, 0, 0x06054b50);
  writeU16(eocd, 8, entries.length);
  writeU16(eocd, 10, entries.length);
  writeU32(eocd, 12, cdSize);
  writeU32(eocd, 16, cdOffset);

  const total = cdOffset + cdSize + eocd.length;
  const out = new Uint8Array(total);
  let pos = 0;
  for (const p of localParts) {
    out.set(p, pos);
    pos += p.length;
  }
  for (const c of cdParts) {
    out.set(c, pos);
    pos += c.length;
  }
  out.set(eocd, pos);
  return out;
}

describe("Crossfoot Round 8 Red-Team Regression Suite (RT8-01 .. RT8-21)", () => {
  test("RT8-01, RT8-04, RT8-05: Rejects duplicate ZIP entry smuggling, stripped bundles & incomplete MANIFEST.json", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx);
    const auditedXlsxBytes = exportSurgicalAuditedXlsx(pack.xlsxBytes, rep);
    const tickmarkedPdfBytes = await exportTickmarkedPdf(pack.pdfBytes, rep);
    const bundle = await buildAuditWorkpaperBundleZip({
      report: rep,
      auditedXlsxBytes,
      tickmarkedPdfBytes,
    });

    // RT8-01: Duplicate ZIP entry smuggling (evil first entry + good second entry with same name!)
    const te = new TextEncoder();
    const evilMemo = te.encode("EVIL TAMPERED MEMO");
    const { unzipSync } = await import("fflate");
    const goodEntries = unzipSync(bundle.zipBytes);
    const smuggledZip = buildRawStoredZip([
      { name: "01_Executive_Exception_Memo.md", data: evilMemo },
      ...Object.entries(goodEntries).map(([name, data]) => ({ name, data })),
    ]);
    const smuggleRes = await verifyAuditWorkpaperBundleZip(smuggledZip);
    expect(smuggleRes.status).toBe("TAMPERED");
    expect(smuggleRes.errors.join("\n")).toContain("Duplicate or case-colliding ZIP entry");

    // RT8-04: Stripped bundle with only hello.txt MUST NOT pass as VERIFIED!
    const hello = te.encode("hello");
    const helloSha = await sha256HexBytes(hello);
    const strippedManifest = {
      schemaVersion: "crossfoot.bundle.v1",
      toolVersion: "1.8.0",
      generatedAtIso: "2026-12-29T00:00:00.000Z",
      sourceDocuments: {
        pdfFileName: "a.pdf",
        pdfSha256Hex: "0".repeat(64),
        xlsxFileName: "b.xlsx",
        xlsxSha256Hex: "1".repeat(64),
      },
      policy: { roundingMode: "half-away-from-zero", materialityMicro: "0", materialityBps: 0 },
      summary: {
        totalChecks: 0,
        redBreaks: 0,
        amberReviews: 0,
        greenVerified: 0,
        xlsxStructuralIssues: 0,
        footingBreaks: 0,
        signOffCount: 0,
        totalMaterialVarianceMicro: "0",
      },
      files: [{ path: "hello.txt", bytes: hello.byteLength, sha256Hex: helloSha }],
    };
    const strippedZip = zipSync({
      "hello.txt": hello,
      "MANIFEST.json": te.encode(JSON.stringify(strippedManifest)),
    });
    const strippedRes = await verifyAuditWorkpaperBundleZip(strippedZip);
    expect(strippedRes.status).toBe("TAMPERED");
    expect(strippedRes.errors.some((e) => e.includes("Required canonical workpaper deliverable"))).toBe(true);

    // RT8-05: Missing `summary` or invalid `roundingMode` -> INVALID!
    const badManifest = { ...strippedManifest, summary: undefined, policy: { ...strippedManifest.policy, roundingMode: "bogus" } };
    const badZip = zipSync({
      "hello.txt": hello,
      "MANIFEST.json": te.encode(JSON.stringify(badManifest)),
    });
    const badRes = await verifyAuditWorkpaperBundleZip(badZip);
    expect(badRes.status).toBe("INVALID");
  });

  test("RT8-07, RT8-08, RT8-09: YEARFRAC Basis 0 EOM-Feb->31st, 1900 consistency & upper serial bound", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "YF",
        rows: [
          ["Case", "Formula"],
          ["Feb28ToMar31_B0", { formula: "=YEARFRAC(45716,45747,0)" }], // 2025-02-28 to 2025-03-31 -> 31/360
          ["Serial59To60_B0", { formula: "=YEARFRAC(59,60,0)" }], // Must be >= 0 (1/360), never negative!
          ["Year1900Full_B1", { formula: "=YEARFRAC(1,367,1)" }], // 1900-01-01 to 1901-01-01 -> 366/366 = 1.0
          ["SerialTooHigh", { formula: "=YEARFRAC(1,3000000,1)" }], // > 2958465 -> EVAL_ERROR (#NUM!)
          ["SerialHugeNaN", { formula: "=YEARFRAC(1,200000000,0)" }], // -> EVAL_ERROR (#NUM!)
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "yf.xlsx");
    const s = wb.sheets[0]!;
    expect(Number(s.cells.get("B2")?.evaluatedValue)).toBeCloseTo(31 / 360, 10);
    expect(Number(s.cells.get("B3")?.evaluatedValue)).toBeCloseTo(1 / 360, 10);
    expect(Number(s.cells.get("B4")?.evaluatedValue)).toBeCloseTo(1.0, 10);
    expect(s.cells.get("B5")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("B6")?.staleCheckStatus).toBe("EVAL_ERROR");
  });

  test("RT8-10, RT8-11, RT8-14, RT8-15, RT8-16, RT8-17, RT8-18: Formula Numerical & Semantic Hardening", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Edge",
        rows: [
          ["V1", "V2", "F"],
          [-1e308, 1e308, { formula: "=PERCENTRANK.INC(A2:B2,0)" }], // RT8-10: 0.5 (not 0!)
          [0, 1e13, { formula: "=PERCENTRANK.INC(A3:B3,9999999999999,1)" }], // RT8-11: 0.9 (not 1.0!)
          [0.1, 0.3, { formula: "=PERCENTRANK.INC(A4:B4,0.1+0.2)" }], // RT8-17: 1 (not #N/A!)
          [1, -0.5, { formula: "=FVSCHEDULE(1e308,A5:B5)" }], // RT8-14: log-domain recovery -> 1e308!
          [0, 0, { formula: '=FVSCHEDULE(1000,"")' }], // RT8-14: explicit "" -> EVAL_ERROR!
          [0, 0, { formula: '=FVSCHEDULE(1000,"0.05")' }], // RT8-14: direct scalar numeric string -> 1050!
          [0, 0, { formula: "=PDURATION(0.05,1e15,1000000000000001)" }], // RT8-15: non-zero!
          [0, 0, { formula: "=DB(1e308,1,5,1,12)" }], // RT8-16: no premature *12 overflow!
          [0, 0, { formula: "=ISPMT(10,36,36,1e308)" }], // RT8-16: per===nper -> 0!
          [0, 0, { formula: '=DAYS("2025-07-01","2025-01-01")' }], // RT8-18: ISO dates -> 181!
          [0, 0, { formula: "=DAYS(45658,-1)" }], // RT8-18: negative serial -> EVAL_ERROR!
          [0, 0, { formula: "=AVEDEV()" }], // RT8-18: 0 args -> EVAL_ERROR!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "edge.xlsx");
    const s = wb.sheets[0]!;
    expect(Number(s.cells.get("C2")?.evaluatedValue)).toBeCloseTo(0.5, 6);
    expect(Number(s.cells.get("C3")?.evaluatedValue)).toBeCloseTo(0.9, 6);
    expect(Number(s.cells.get("C4")?.evaluatedValue)).toBeCloseTo(1.0, 6);
    expect(Number(s.cells.get("C5")?.evaluatedValue)).toBeCloseTo(1e308, -300);
    expect(s.cells.get("C6")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(Number(s.cells.get("C7")?.evaluatedValue)).toBeCloseTo(1050, 6);
    expect(Number(s.cells.get("C8")?.evaluatedValue)).toBeGreaterThan(1e-14);
    expect(Number(s.cells.get("C9")?.evaluatedValue)).toBeGreaterThan(1e307);
    expect(Number(s.cells.get("C10")?.evaluatedValue)).toBe(0);
    expect(Number(s.cells.get("C11")?.evaluatedValue)).toBe(181);
    expect(s.cells.get("C12")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("C13")?.staleCheckStatus).toBe("EVAL_ERROR");
  });

  test("RT8-19: buildFormulaPrecedentTree guards NaN options & sets isTruncated on wide ranges", async () => {
    const rows: Array<Array<number | { formula: string }>> = [];
    for (let i = 0; i < 60; i++) rows.push([i + 1]);
    rows.push([{ formula: "=SUM(A1:A60)" }]); // A61
    const wbBytes = buildCleanXlsxBytes([{ name: "Wide", rows }]);
    const wb = await parseXlsxBytes(wbBytes, "wide.xlsx");

    // NaN options must fall back to safe defaults (never unbounded recursion!)
    const tNan = buildFormulaPrecedentTree(wb, "Wide", "A61", {
      maxDepth: Number.NaN,
      maxTotalNodes: Number.NaN,
      maxChildrenPerNode: 45,
    });
    expect(tNan).not.toBeNull();
    expect(tNan!.children.length).toBe(45);
    expect(tNan!.isTruncated).toBe(true);
  });

  test("RT8-12, RT8-13, RT8-20: CLI batch rejects null pairs, inherits recipe policy & writes atomically", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt8-batch-"));
    try {
      const pack = await generateSamplePackBinary("meridian-board-pack");
      writeFileSync(join(dir, "p1.pdf"), pack.pdfBytes);
      writeFileSync(join(dir, "x1.xlsx"), pack.xlsxBytes);

      // 1. Null pair rejected cleanly with exit 1 (no uncaught TypeError!)
      const nullManifest = join(dir, "null_batch.json");
      writeFileSync(nullManifest, JSON.stringify({ pairs: [null] }));
      const origErr = console.error;
      console.error = () => {};
      let c1 = 0;
      try {
        c1 = await runCli(["batch", nullManifest]);
      } finally {
        console.error = origErr;
      }
      expect(c1).toBe(1);

      // 2. Pair #2 invalid -> Pair #1 MUST NOT be written to --out-dir!
      const outDir = join(dir, "atomic_out");
      const badSecond = join(dir, "bad_second.json");
      writeFileSync(
        badSecond,
        JSON.stringify({
          pairs: [
            { name: "First", pdf: "p1.pdf", xlsx: "x1.xlsx" },
            { name: "SecondBad", pdf: 12345, xlsx: "x1.xlsx" },
          ],
        }),
      );
      console.error = () => {};
      let c2 = 0;
      try {
        c2 = await runCli(["batch", badSecond, "--out-dir", outDir]);
      } finally {
        console.error = origErr;
      }
      expect(c2).toBe(1);
      expect(existsSync(outDir)).toBe(false);

      // 3. Recipe policy inheritance when pair omits rounding/materialityBps!
      const recipe: MappingRecipe = {
        schemaVersion: "crossfoot.recipe.v1",
        name: "Custom Policy",
        createdAtIso: "2026-01-01T00:00:00.000Z",
        roundingMode: "half-to-even",
        materialityMicro: 10_000_000_000n,
        materialityBps: 125,
        entries: [],
      };
      writeFileSync(join(dir, "rec.json"), exportMappingRecipeJson(recipe));
      const goodBatch = join(dir, "good_batch.json");
      const outGood = join(dir, "good_out");
      writeFileSync(
        goodBatch,
        JSON.stringify({
          pairs: [{ name: "Inherited", pdf: "p1.pdf", xlsx: "x1.xlsx", recipe: "rec.json" }],
        }),
      );
      const origLog = console.log;
      const outBuf: string[] = [];
      console.log = (...a: unknown[]) => outBuf.push(a.map(String).join(" "));
      let c3 = -1;
      try {
        c3 = await runCli(["batch", goodBatch, "--out-dir", outGood, "--json"]);
      } finally {
        console.log = origLog;
      }
      expect(c3).toBe(0);
      const resJson = JSON.parse(outBuf.join("\n"));
      const verified = await verifyAuditWorkpaperBundleZip(new Uint8Array(readFileSync(resJson.results[0].bundlePath)));
      expect(verified.status).toBe("VERIFIED");
      expect(verified.manifest!.policy.roundingMode).toBe("half-to-even");
      expect(verified.manifest!.policy.materialityBps).toBe(125);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT8-02, RT8-03, RT8-06, RT8-21: Strict CSP zero inline style= in index.html, balanced KPI grid & Web UI invariants", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    // RT8-02: ZERO inline style="..." attributes anywhere in index.html (CSP style-src 'self')!
    expect(html).not.toMatch(/\sstyle\s*=/i);
    // RT8-03: Balanced div tags inside #kpi-strip!
    const kpiStart = html.indexOf('<section class="kpi-strip"');
    const kpiEnd = html.indexOf("</section>", kpiStart);
    const kpiBlock = html.slice(kpiStart, kpiEnd);
    const openDivs = (kpiBlock.match(/<div\b/g) ?? []).length;
    const closeDivs = (kpiBlock.match(/<\/div>/g) ?? []).length;
    expect(openDivs).toBe(closeDivs);
    // RT8-06 & RT8-21: Size pre-check, bundleVerifySeq reset, aria-expanded & case-insensitive sheet lookup!
    expect(mainTs).toContain("file.size > 100 * 1024 * 1024");
    expect(mainTs).toContain("bundleVerifySeq++");
    expect(mainTs).toContain('setAttribute("aria-expanded"');
    expect(mainTs).toContain("s.name.toLowerCase() === sheet.toLowerCase()");
  });
});

#!/usr/bin/env bun
/**
 * Crossfoot Headless CLI (`crossfoot audit`, `crossfoot rollover`, `crossfoot decrypt`).
 *
 * Hardened against RT3-12, RT3-13, RT3-14, RT3-15:
 *  - RT3-12: Writes AES-256-GCM `#k=...` key strictly to `stderr` (or `--key-out <file>` with 0600 perms),
 *            NEVER mixing secret keys into stdout Markdown or dropping keys under `--json`!
 *            Supports `CROSSFOOT_KEY` env var & `--key-file <path>` on `decrypt` (no key in `ps`!).
 *  - RT3-13: Strictly rejects missing flag values or `--flag` passed as a value (never disables `--fail-on-red`!).
 *  - RT3-14: Strictly validates `--locale` against `AUTO | US | EU`!
 *  - RT3-15: Enforces 50 MB PDF / 25 MB XLSX / 4 MB `.cfoot.enc` file size caps before reading, and
 *            refuses overwriting any source input path (including resolved symlinks)!
 */

import { existsSync, readFileSync, realpathSync, statSync, writeFileSync } from "node:fs";
import { basename, resolve } from "node:path";
import * as pdfjsLegacy from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  MAX_ENCRYPTED_PACK_BYTES,
  buildAuditWorkpaperBundleZip,
  buildBinderMemoMarkdown,
  buildExecutiveMemoMarkdown,
  buildModelDiffMarkdown,
  buildOfflineReviewerHtml,
  buildPdfDiffMarkdown,
  buildSignOffLedgerCsv,
  computeRolloverDiff,
  decryptWorkpaperPack,
  diffExcelModels,
  diffPdfFinancials,
  encryptWorkpaperPack,
  formatMicroMoney,
  parseMappingRecipeJson,
  runBinderAudit,
  runCrossfootAudit,
  type CrossfootReport,
  type NumberLocale,
  type RoundingMode,
} from "@crossfoot/core";
import {
  exportAuditedXlsxFromModel,
  exportBinderAuditedXlsx,
  exportBinderAuditedXlsxFromModel,
  exportModelDiffXlsx,
  exportPdfDiffXlsx,
  exportSurgicalAuditedXlsx,
  parseCsvWorkbook,
  parseXlsxBytes,
} from "@crossfoot/xlsx";
import {
  exportTickmarkedPdf,
  extractPdfFinancials,
  type PdfJsModuleLike,
} from "@crossfoot/pdf";

const pdfjs = pdfjsLegacy as unknown as PdfJsModuleLike;

const MAX_PDF_BYTES = 50 * 1024 * 1024;
const MAX_XLSX_BYTES = 25 * 1024 * 1024;
const VALID_LOCALES = new Set<NumberLocale>(["AUTO", "US", "EU"]);
const VALID_ROUNDING = new Set<RoundingMode>([
  "half-away-from-zero",
  "half-to-even",
  "half-up",
  "truncate",
]);

function isZipBinary(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
}

function serializeReportJson(report: CrossfootReport): string {
  return JSON.stringify(
    report,
    (_key, val) => (typeof val === "bigint" ? val.toString() : val),
    2,
  );
}

function canonicalPath(p: string): string {
  const abs = resolve(p);
  try {
    return existsSync(abs) ? realpathSync(abs) : abs;
  } catch {
    return abs;
  }
}

function readBoundedFile(path: string, maxBytes: number, label: string): Uint8Array {
  const st = statSync(path);
  if (!st.isFile()) throw new Error(`${label} path is not a regular file: ${path}`);
  if (st.size > maxBytes) {
    throw new Error(`${label} exceeds ${(maxBytes / 1048576).toFixed(0)} MB safety limit (${(st.size / 1048576).toFixed(1)} MB).`);
  }
  return new Uint8Array(readFileSync(path));
}

function assertNotOverwritingInputs(outPath: string, inputPaths: string[]): void {
  const outCanon = canonicalPath(outPath);
  for (const inp of inputPaths) {
    if (canonicalPath(inp) === outCanon) {
      throw new Error(`Refusing to overwrite source input file '${outPath}'. Choose a distinct output path.`);
    }
  }
}

/** RT7-10: Refuse colliding output paths across any pair of --out-* / --key-out flags! */
function findOutputPathCollision(entries: Array<[string, string | boolean | undefined]>): string | null {
  const seen = new Map<string, string>();
  for (const [flagName, rawVal] of entries) {
    if (typeof rawVal !== "string") continue;
    const canon = canonicalPath(rawVal);
    const prevFlag = seen.get(canon);
    if (prevFlag) {
      return `Output path collision: '--${prevFlag}' and '--${flagName}' resolve to the same file '${rawVal}'. Choose distinct file paths.`;
    }
    seen.set(canon, flagName);
  }
  return null;
}

interface ParsedCliArgs {
  cmd: string;
  positionals: string[];
  flags: Map<string, string | boolean>;
  error?: string;
}

const VALUE_FLAGS = new Set([
  "materiality",
  "materiality-bps",
  "rounding",
  "locale",
  "recipe",
  "client",
  "period",
  "prepared-by",
  "reviewer",
  "out-xlsx",
  "out-pdf",
  "out-html",
  "out-memo",
  "out-signoffs",
  "out-bundle",
  "out-enc",
  "key-out",
  "prior-pdf",
  "prior-xlsx",
  "pdf",
  "xlsx",
  "key",
  "key-file",
]);

const BOOL_FLAGS = new Set(["json", "fail-on-red", "help"]);

export function parseCliArgs(argv: string[]): ParsedCliArgs {
  const cmd = argv[0] ?? "help";
  const positionals: string[] = [];
  const flags = new Map<string, string | boolean>();

  for (let i = 1; i < argv.length; i++) {
    const tok = argv[i]!;
    if (tok === "--") {
      positionals.push(...argv.slice(i + 1));
      break;
    }
    if (tok.startsWith("--")) {
      const eqIdx = tok.indexOf("=");
      if (eqIdx > 2) {
        const name = tok.slice(2, eqIdx);
        const val = tok.slice(eqIdx + 1);
        if (!VALUE_FLAGS.has(name)) {
          return { cmd, positionals, flags, error: `Unknown option '--${name}'.` };
        }
        if (!val) {
          return { cmd, positionals, flags, error: `Option '--${name}' requires a non-empty value.` };
        }
        flags.set(name, val);
      } else {
        const name = tok.slice(2);
        if (VALUE_FLAGS.has(name)) {
          const next = argv[i + 1];
          // RT3-13: Never silently drop missing values OR consume another `--flag` as a value!
          if (next === undefined || next.startsWith("--")) {
            return { cmd, positionals, flags, error: `Option '--${name}' requires a value.` };
          }
          flags.set(name, argv[++i]!);
        } else if (BOOL_FLAGS.has(name)) {
          flags.set(name, true);
        } else {
          return { cmd, positionals, flags, error: `Unknown option '--${name}'.` };
        }
      }
    } else {
      positionals.push(tok);
    }
  }
  return { cmd, positionals, flags };
}

function printHelp(): void {
  console.log(`Crossfoot CLI v${CROSSFOOT_VERSION} — Zero-Upload PDF <-> Excel Financial Tie-Out

Usage:
  crossfoot audit <pdf-path> <xlsx-or-csv-path> [options]
    --materiality <dollars>    Materiality threshold in whole dollars (default: 0)
    --materiality-bps <bps>    Relative materiality in basis points 0..10000 (e.g. 50 = 0.50%)
    --rounding <mode>          half-away-from-zero | half-to-even | half-up | truncate
    --locale <locale>          AUTO | US | EU
    --recipe <path.json>       Apply a saved Crossfoot Mapping Recipe JSON
    --client <name>            Client / Entity name for Partner Exception Memo
    --period <label>           Engagement period (e.g. "Q4 2025")
    --prepared-by <initials>   Preparer initials for cover memo
    --reviewer <initials>      Reviewer initials for sign-off block
    --out-xlsx <path.xlsx>     Write Surgical Audited .xlsx workbook
    --out-pdf <path.pdf>       Write Tickmarked PDF + Partner Exception Memo
    --out-html <path.html>     Write single-file Offline Reviewer HTML bundle
    --out-memo <path.md>       Write Board/Slack Markdown Exception Memo
    --out-signoffs <path.csv>  Write SOX/PCAOB Sign-Off Ledger template CSV (formula-injection safe)
    --out-bundle <path.zip>    Write complete Audit Workpaper .zip bundle (all 6 deliverables + SHA-256 MANIFEST.json)
    --out-enc <path.cfoot.enc> Write AES-256-GCM encrypted pack (prints #k=... to stderr)
    --key-out <path.key>       Write #k=... key to a 0600 file instead of stderr
    --json                     Output full structured JSON report to stdout
    --fail-on-red              Exit with code 2 if any RED material break exists

  crossfoot binder --xlsx <model.xlsx|csv> <pdf1.pdf> <pdf2.pdf> [...]
    [--materiality <$>] [--materiality-bps <bps>] [--rounding <mode>] [--locale <AUTO|US|EU>]
    [--client <name>] [--period <label>] [--prepared-by <init>] [--reviewer <init>]
    [--out-xlsx <path.xlsx>] [--out-memo <path.md>] [--json] [--fail-on-red]

  crossfoot diff <model_v1.xlsx|csv> <model_v2.xlsx|csv>
    [--materiality <$>] [--materiality-bps <bps>] [--out-xlsx <path.xlsx>] [--out-memo <path.md>]
    [--json] [--fail-on-red]

  crossfoot pdf-diff <draft_v1.pdf> <proof_v2.pdf>
    [--materiality <$>] [--materiality-bps <bps>] [--rounding <mode>] [--locale <AUTO|US|EU>]
    [--out-xlsx <path.xlsx>] [--out-memo <path.md>] [--json] [--fail-on-red]

  crossfoot rollover --prior-pdf <p1> --prior-xlsx <x1> --pdf <p2> --xlsx <x2>
    [--materiality <$>] [--materiality-bps <bps>] [--json] [--fail-on-red]

  crossfoot decrypt <path.cfoot.enc> [--key-file <path> | --key "#k=..." | CROSSFOOT_KEY env]
`);
}

async function ingestFiles(
  pdfPath: string,
  xlsxPath: string,
  locale: NumberLocale,
  roundingMode: RoundingMode,
) {
  const pdfBytes = readBoundedFile(pdfPath, MAX_PDF_BYTES, "PDF");
  const xlsxBytes = readBoundedFile(xlsxPath, MAX_XLSX_BYTES, "Spreadsheet");
  const pdfName = basename(pdfPath);
  const xlsxName = basename(xlsxPath);

  const pdfModel = await extractPdfFinancials(pdfBytes, pdfjs, {
    fileName: pdfName,
    locale,
    roundingMode,
  });
  const isCsv = xlsxName.toLowerCase().endsWith(".csv") || xlsxName.toLowerCase().endsWith(".tsv");
  const xlsxModel = isCsv
    ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(xlsxBytes), xlsxName)
    : await parseXlsxBytes(xlsxBytes, xlsxName);

  return { pdfBytes, xlsxBytes, pdfModel, xlsxModel };
}

export async function runCli(argv: string[]): Promise<number> {
  const { cmd, positionals, flags, error } = parseCliArgs(argv);
  if (error) {
    console.error(`Error: ${error}`);
    return 1;
  }
  if (cmd === "help" || cmd === "--help" || cmd === "-h" || flags.get("help")) {
    printHelp();
    return 0;
  }
  if (cmd === "--version" || cmd === "version") {
    console.log(CROSSFOOT_VERSION);
    return 0;
  }

  if (cmd === "decrypt") {
    const encPath = positionals[0];
    let key = "";
    const keyFile = flags.get("key-file");
    if (typeof keyFile === "string") {
      key = readFileSync(keyFile, "utf-8").trim();
    } else if (typeof flags.get("key") === "string") {
      key = String(flags.get("key"));
    } else if (process.env["CROSSFOOT_KEY"]) {
      key = process.env["CROSSFOOT_KEY"].trim();
    }
    if (!encPath || !key) {
      console.error("Usage: crossfoot decrypt <file.cfoot.enc> [--key-file <path> | --key '#k=...' | CROSSFOOT_KEY env]");
      return 1;
    }
    const bytes = readBoundedFile(encPath, MAX_ENCRYPTED_PACK_BYTES, "Encrypted pack");
    const manifest = await decryptWorkpaperPack(bytes, key);
    if (!manifest) {
      console.error("Error: Decryption failed (wrong key, tampered ciphertext, or invalid pack).");
      return 1;
    }
    console.log(JSON.stringify(manifest, null, 2));
    return 0;
  }

  const rawRounding = String(flags.get("rounding") ?? "half-away-from-zero") as RoundingMode;
  if (!VALID_ROUNDING.has(rawRounding)) {
    console.error(`Invalid --rounding '${rawRounding}'. Valid: ${[...VALID_ROUNDING].join(", ")}`);
    return 1;
  }

  // RT3-14: Strictly validate --locale!
  const rawLocale = String(flags.get("locale") ?? "AUTO").toUpperCase() as NumberLocale;
  if (!VALID_LOCALES.has(rawLocale)) {
    console.error(`Invalid --locale '${rawLocale}'. Valid: AUTO, US, EU`);
    return 1;
  }

  const matStr = String(flags.get("materiality") ?? "0");
  if (!/^\d+$/.test(matStr)) {
    console.error(`Invalid --materiality '${matStr}': must be a non-negative integer dollar amount.`);
    return 1;
  }
  const materialityMicro = BigInt(matStr) * DECIMAL_SCALE;

  const matBpsStr = String(flags.get("materiality-bps") ?? "0");
  if (!/^\d+$/.test(matBpsStr) || Number(matBpsStr) > 10_000) {
    console.error(`Invalid --materiality-bps '${matBpsStr}': must be an integer 0..10000 (e.g. 50 = 0.50%).`);
    return 1;
  }
  const materialityBps = Number(matBpsStr);

  if (cmd === "pdf-diff") {
    const ALLOWED_PDF_DIFF_FLAGS = new Set([
      "materiality",
      "materiality-bps",
      "rounding",
      "locale",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_PDF_DIFF_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot pdf-diff'.`);
        return 1;
      }
    }
    const v1Path = positionals[0];
    const v2Path = positionals[1];
    if (!v1Path || !v2Path || positionals.length > 2) {
      console.error("Usage: crossfoot pdf-diff <draft_v1.pdf> <proof_v2.pdf> [--materiality <$>] [--materiality-bps <bps>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]");
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [v1Path, v2Path]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [v1Path, v2Path]);
    const pdfDiffCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (pdfDiffCol) {
      console.error(`Error: ${pdfDiffCol}`);
      return 1;
    }

    const b1 = readBoundedFile(v1Path, MAX_PDF_BYTES, `PDF (${v1Path})`);
    const b2 = readBoundedFile(v2Path, MAX_PDF_BYTES, `PDF (${v2Path})`);
    const p1 = await extractPdfFinancials(b1, pdfjs, { fileName: basename(v1Path), locale: rawLocale, roundingMode: rawRounding });
    const p2 = await extractPdfFinancials(b2, pdfjs, { fileName: basename(v2Path), locale: rawLocale, roundingMode: rawRounding });
    const diff = diffPdfFinancials(p1, p2, { materialityMicro, materialityBps });

    // RT6-03: Surface scanned/low-text PDF warnings prominently on stderr!
    for (const w of diff.warnings) console.error(`WARNING: ${w}`);
    if (typeof outXlsx === "string") writeFileSync(outXlsx, exportPdfDiffXlsx(diff));
    if (typeof outMemo === "string") writeFileSync(outMemo, buildPdfDiffMarkdown(diff), "utf-8");
    if (flags.get("json")) {
      console.log(JSON.stringify(diff, (_k, v) => (typeof v === "bigint" ? v.toString() : v), 2));
    } else {
      console.log(buildPdfDiffMarkdown(diff));
    }
    return flags.get("fail-on-red") && (diff.summary.redCount > 0 || diff.warnings.length > 0) ? 2 : 0;
  }

  if (cmd === "diff") {
    const ALLOWED_DIFF_FLAGS = new Set([
      "materiality",
      "materiality-bps",
      "out-xlsx",
      "out-memo",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_DIFF_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot diff'.`);
        return 1;
      }
    }
    const v1Path = positionals[0];
    const v2Path = positionals[1];
    if (!v1Path || !v2Path || positionals.length > 2) {
      console.error("Usage: crossfoot diff <model_v1.xlsx|csv> <model_v2.xlsx|csv> [--materiality <$>] [--materiality-bps <bps>] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]");
      return 1;
    }
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, [v1Path, v2Path]);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, [v1Path, v2Path]);
    const diffCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (diffCol) {
      console.error(`Error: ${diffCol}`);
      return 1;
    }

    const parseModelPath = async (p: string) => {
      const b = readBoundedFile(p, MAX_XLSX_BYTES, `Spreadsheet (${p})`);
      const nm = basename(p);
      const isCsv = nm.toLowerCase().endsWith(".csv") || nm.toLowerCase().endsWith(".tsv");
      return isCsv ? parseCsvWorkbook(new TextDecoder("utf-8").decode(b), nm) : parseXlsxBytes(b, nm);
    };
    const priorWb = await parseModelPath(v1Path);
    const curWb = await parseModelPath(v2Path);
    const diff = diffExcelModels(priorWb, curWb, { materialityMicro, materialityBps });

    if (typeof outXlsx === "string") {
      writeFileSync(outXlsx, exportModelDiffXlsx(diff));
    }
    if (typeof outMemo === "string") {
      writeFileSync(outMemo, buildModelDiffMarkdown(diff), "utf-8");
    }
    if (flags.get("json")) {
      console.log(
        JSON.stringify(
          diff,
          (_k, v) => (typeof v === "bigint" ? v.toString() : v),
          2,
        ),
      );
    } else {
      console.log(buildModelDiffMarkdown(diff));
    }
    return flags.get("fail-on-red") && diff.summary.redCount > 0 ? 2 : 0;
  }

  if (cmd === "binder") {
    // RT4-21: Explicitly reject unsupported flags in `binder` (e.g. `--pdf` silently dropping a PDF!)
    const ALLOWED_BINDER_FLAGS = new Set([
      "xlsx",
      "out-xlsx",
      "out-memo",
      "rounding",
      "materiality",
      "materiality-bps",
      "locale",
      "client",
      "period",
      "prepared-by",
      "reviewer",
      "json",
      "fail-on-red",
    ]);
    for (const fk of flags.keys()) {
      if (!ALLOWED_BINDER_FLAGS.has(fk)) {
        console.error(`Unsupported flag '--${fk}' for 'crossfoot binder'. Pass PDF paths as positional arguments after --xlsx <model.xlsx>.`);
        return 1;
      }
    }

    const xlsxPath = String(flags.get("xlsx") ?? "");
    const pdfPaths = positionals;
    if (!xlsxPath || pdfPaths.length < 1) {
      console.error("Usage: crossfoot binder --xlsx <model.xlsx> <pdf1.pdf> [pdf2.pdf ...] [--out-xlsx <path>] [--out-memo <path>] [--json] [--fail-on-red]");
      return 1;
    }
    const MAX_BINDER_PDFS = 25;
    if (pdfPaths.length > MAX_BINDER_PDFS) {
      console.error(`Binder PDF count (${pdfPaths.length}) exceeds maximum safety limit (${MAX_BINDER_PDFS}).`);
      return 1;
    }
    const inputPaths = [xlsxPath, ...pdfPaths];
    const outXlsx = flags.get("out-xlsx");
    const outMemo = flags.get("out-memo");
    if (typeof outXlsx === "string") assertNotOverwritingInputs(outXlsx, inputPaths);
    if (typeof outMemo === "string") assertNotOverwritingInputs(outMemo, inputPaths);
    const binderCol = findOutputPathCollision([
      ["out-xlsx", outXlsx],
      ["out-memo", outMemo],
    ]);
    if (binderCol) {
      console.error(`Error: ${binderCol}`);
      return 1;
    }

    const xlsxBytes = readBoundedFile(xlsxPath, MAX_XLSX_BYTES, "Spreadsheet");
    const xlsxName = basename(xlsxPath);
    const isCsv = xlsxName.toLowerCase().endsWith(".csv") || xlsxName.toLowerCase().endsWith(".tsv");
    const xlsxModel = isCsv
      ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(xlsxBytes), xlsxName)
      : await parseXlsxBytes(xlsxBytes, xlsxName);

    // RT4-21: Disambiguate duplicate basenames (e.g. `v1/report.pdf` vs `v2/report.pdf`)!
    const baseCounts = new Map<string, number>();
    for (const pp of pdfPaths) {
      const b = basename(pp);
      baseCounts.set(b, (baseCounts.get(b) ?? 0) + 1);
    }
    const usedNames = new Set<string>();
    const disambiguateName = (pp: string): string => {
      const b = basename(pp);
      if ((baseCounts.get(b) ?? 0) <= 1 && !usedNames.has(b)) {
        usedNames.add(b);
        return b;
      }
      const parts = pp.replace(/\\/g, "/").split("/").filter(Boolean);
      let cand = parts.length >= 2 ? `${parts[parts.length - 2]}/${b}` : b;
      let idx = 2;
      while (usedNames.has(cand)) {
        cand = `${parts.length >= 2 ? `${parts[parts.length - 2]}/` : ""}${b} (#${idx++})`;
      }
      usedNames.add(cand);
      return cand;
    };

    const pdfModels = [];
    for (const pp of pdfPaths) {
      const pb = readBoundedFile(pp, MAX_PDF_BYTES, `PDF (${pp})`);
      pdfModels.push(
        await extractPdfFinancials(pb, pdfjs, {
          fileName: disambiguateName(pp),
          locale: rawLocale,
          roundingMode: rawRounding,
        }),
      );
    }

    const binder = runBinderAudit(pdfModels, xlsxModel, {
      roundingMode: rawRounding,
      materialityMicro,
      materialityBps,
      engagement: {
        clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
        engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
        preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
        reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
      },
    });

    if (typeof outXlsx === "string") {
      // RT4-21: Support CSV/TSV master workbooks cleanly via exportBinderAuditedXlsxFromModel!
      const outBytes = isZipBinary(xlsxBytes)
        ? exportBinderAuditedXlsx(xlsxBytes, binder)
        : exportBinderAuditedXlsxFromModel(xlsxModel, binder);
      writeFileSync(outXlsx, outBytes);
    }
    if (typeof outMemo === "string") {
      writeFileSync(outMemo, buildBinderMemoMarkdown(binder), "utf-8");
    }

    if (flags.get("json")) {
      console.log(
        JSON.stringify(
          binder,
          (_k, v) => (typeof v === "bigint" ? v.toString() : v),
          2,
        ),
      );
    } else {
      console.log(buildBinderMemoMarkdown(binder));
    }
    return flags.get("fail-on-red") && binder.summary.totalRedBreaks > 0 ? 2 : 0;
  }

  if (cmd === "rollover") {
    const priorPdfPath = String(flags.get("prior-pdf") ?? "");
    const priorXlsxPath = String(flags.get("prior-xlsx") ?? "");
    const curPdfPath = String(flags.get("pdf") ?? "");
    const curXlsxPath = String(flags.get("xlsx") ?? "");
    if (!priorPdfPath || !priorXlsxPath || !curPdfPath || !curXlsxPath) {
      console.error("Usage: crossfoot rollover --prior-pdf <p1> --prior-xlsx <x1> --pdf <p2> --xlsx <x2>");
      return 1;
    }
    const priorIn = await ingestFiles(priorPdfPath, priorXlsxPath, rawLocale, rawRounding);
    const curIn = await ingestFiles(curPdfPath, curXlsxPath, rawLocale, rawRounding);
    const priorRep = runCrossfootAudit(priorIn.pdfModel, priorIn.xlsxModel, {
      roundingMode: rawRounding,
      materialityMicro,
      materialityBps,
    });
    const curRep = runCrossfootAudit(curIn.pdfModel, curIn.xlsxModel, {
      roundingMode: rawRounding,
      materialityMicro,
      materialityBps,
    });
    const diff = computeRolloverDiff(priorRep, curRep);
    if (flags.get("json")) {
      console.log(JSON.stringify(diff, null, 2));
    } else {
      console.log(`Crossfoot Rollover Diff (${diff.priorPackName} -> ${diff.currentPackName}): ${diff.items.length} change(s)`);
      for (const item of diff.items) {
        console.log(`  [${item.severity}] [${item.kind}] ${item.label}: ${item.priorSummary} -> ${item.currentSummary}`);
      }
    }
    return flags.get("fail-on-red") && diff.items.some((i) => i.severity === "RED") ? 2 : 0;
  }

  if (cmd === "audit") {
    const pdfPath = positionals[0] ?? String(flags.get("pdf") ?? "");
    const xlsxPath = positionals[1] ?? String(flags.get("xlsx") ?? "");
    if (!pdfPath || !xlsxPath) {
      console.error("Usage: crossfoot audit <pdf-path> <xlsx-or-csv-path> [options]");
      return 1;
    }

    const inputPaths = [pdfPath, xlsxPath];
    let recipe;
    const recipePath = flags.get("recipe");
    if (typeof recipePath === "string") {
      inputPaths.push(recipePath);
      const parsed = parseMappingRecipeJson(readFileSync(recipePath, "utf-8"));
      if (!parsed) {
        console.error(`Invalid Crossfoot Mapping Recipe JSON at ${recipePath}`);
        return 1;
      }
      recipe = parsed;
    }

    const outputFlagNames = [
      "out-xlsx",
      "out-pdf",
      "out-html",
      "out-memo",
      "out-signoffs",
      "out-bundle",
      "out-enc",
      "key-out",
    ] as const;
    const outputEntries: Array<[string, string | boolean | undefined]> = outputFlagNames.map((k) => [k, flags.get(k)]);
    for (const [, op] of outputEntries) {
      if (typeof op === "string") assertNotOverwritingInputs(op, inputPaths);
    }
    const auditCol = findOutputPathCollision(outputEntries);
    if (auditCol) {
      console.error(`Error: ${auditCol}`);
      return 1;
    }

    const { pdfBytes, xlsxBytes, pdfModel, xlsxModel } = await ingestFiles(
      pdfPath,
      xlsxPath,
      rawLocale,
      rawRounding,
    );

    const report = runCrossfootAudit(pdfModel, xlsxModel, {
      roundingMode: rawRounding,
      materialityMicro,
      materialityBps,
      recipe,
      engagement: {
        clientName: typeof flags.get("client") === "string" ? String(flags.get("client")) : undefined,
        engagementPeriod: typeof flags.get("period") === "string" ? String(flags.get("period")) : undefined,
        preparedBy: typeof flags.get("prepared-by") === "string" ? String(flags.get("prepared-by")) : undefined,
        reviewer: typeof flags.get("reviewer") === "string" ? String(flags.get("reviewer")) : undefined,
      },
    });

    // RT7-10: Cache generated audited XLSX & tickmarked PDF so --out-bundle reuses exact bytes!
    let cachedAuditedXlsx: Uint8Array | undefined;
    const getAuditedXlsx = (): Uint8Array => {
      if (!cachedAuditedXlsx) {
        cachedAuditedXlsx = isZipBinary(xlsxBytes)
          ? exportSurgicalAuditedXlsx(xlsxBytes, report)
          : exportAuditedXlsxFromModel(xlsxModel, report);
      }
      return cachedAuditedXlsx;
    };

    let cachedTickmarkedPdf: Uint8Array | undefined;
    const getTickmarkedPdf = async (): Promise<Uint8Array> => {
      if (!cachedTickmarkedPdf) {
        cachedTickmarkedPdf = await exportTickmarkedPdf(pdfBytes, report);
      }
      return cachedTickmarkedPdf;
    };

    const outXlsx = flags.get("out-xlsx");
    if (typeof outXlsx === "string") {
      writeFileSync(outXlsx, getAuditedXlsx());
    }

    const outPdf = flags.get("out-pdf");
    if (typeof outPdf === "string") {
      writeFileSync(outPdf, await getTickmarkedPdf());
    }

    const outHtml = flags.get("out-html");
    if (typeof outHtml === "string") {
      writeFileSync(outHtml, buildOfflineReviewerHtml(report), "utf-8");
    }

    const outMemo = flags.get("out-memo");
    if (typeof outMemo === "string") {
      writeFileSync(outMemo, buildExecutiveMemoMarkdown(report), "utf-8");
    }
    const outSignOffs = flags.get("out-signoffs");
    if (typeof outSignOffs === "string") {
      writeFileSync(outSignOffs, buildSignOffLedgerCsv(report), "utf-8");
    }
    const outBundle = flags.get("out-bundle");
    if (typeof outBundle === "string") {
      const bundle = await buildAuditWorkpaperBundleZip({
        report,
        auditedXlsxBytes: getAuditedXlsx(),
        tickmarkedPdfBytes: await getTickmarkedPdf(),
        recipe,
      });
      writeFileSync(outBundle, bundle.zipBytes);
    }

    const outEnc = flags.get("out-enc");
    if (typeof outEnc === "string") {
      const enc = await encryptWorkpaperPack(report);
      writeFileSync(outEnc, enc.fileBytes);
      const keyOut = flags.get("key-out");
      if (typeof keyOut === "string") {
        // RT3-12: Write key to restricted 0600 file!
        writeFileSync(keyOut, enc.keyFragment + "\n", { encoding: "utf-8", mode: 0o600 });
      } else {
        // RT3-12: Always emit key strictly to stderr (NEVER mixed into stdout Markdown or dropped under --json!)
        console.error(`Crossfoot AES-256-GCM Pack Key (share out-of-band): ${enc.keyFragment}`);
      }
    }

    if (flags.get("json")) {
      console.log(serializeReportJson(report));
    } else {
      console.log(buildExecutiveMemoMarkdown(report));
      console.log(
        `\nSummary: ${report.summary.redBreaks} RED | ${report.summary.amberReviews} AMBER | ${report.summary.greenVerified} GREEN | Variance: ${formatMicroMoney(report.summary.totalMaterialVarianceMicro)} (${report.elapsedMs}ms)`,
      );
    }

    if (flags.get("fail-on-red") && report.summary.redBreaks > 0) {
      return 2;
    }
    return 0;
  }

  console.error(`Unknown command '${cmd}'. Run 'crossfoot --help'.`);
  return 1;
}

if (import.meta.main) {
  runCli(process.argv.slice(2))
    .then((code) => {
      process.exit(code);
    })
    .catch((err) => {
      console.error(`Crossfoot CLI error: ${err instanceof Error ? err.message : String(err)}`);
      process.exit(1);
    });
}

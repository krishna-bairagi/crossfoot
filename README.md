# Crossfoot — Zero-Upload PDF ↔ Excel Financial Tick-and-Tie Studio (`v1.6.0`)

**Live Studio:** [https://crossfoot-krishna-bairagis-projects-3d510404.vercel.app](https://crossfoot-krishna-bairagis-projects-3d510404.vercel.app)

Crossfoot is a browser-native + headless-CLI, zero-upload financial tick-and-tie studio for CFOs, FP&A teams, CPAs, and M&A analysts on **Mac & Windows**. Drop any digital financial PDF — or an entire **Multi-Document PBC Binder** (board deck + investor memo + 10-Q/10-K + IFRS filing) — alongside your Excel model (`.xlsx` or `.csv`) and verify every single number in milliseconds with **exact-decimal BigInt rounding-interval arithmetic**, while enforcing `Content-Security-Policy: connect-src 'none'` so **0 KB ever leave your browser**.

## Why Crossfoot Exists

| Dimension | Legacy Excel Add-Ins (e.g. DataSnipper / Trullion) | Crossfoot Studio `v1.6.0` |
| --- | --- | --- |
| **Platform** | Windows-only Excel desktop add-in | **Mac & Windows** in any modern browser + **Headless CI CLI** |
| **Data Privacy** | Cloud uploads or enterprise IT install | **Zero-upload (`CSP connect-src 'none'`)** + **AES-256-GCM `.cfoot.enc`** |
| **Multi-PDF Binder** | One document at a time | **Multi-Document PBC Binder** catches **Cross-PDF Contradictions** automatically |
| **Rounding Math** | Heuristic tolerances or manual eyeballing | **Sound BigInt rounding-interval proofs** across all 4 rounding modes |
| **Excel Formula Audit** | Relies on Excel cached values | **60-function MIT-safe OOXML formula AST evaluator** verified against live LibreOffice Calc + **Excel v1 vs v2 Model Diff** + **PDF-to-PDF Financial Redline** |
| **Reviewer Sharing** | Paid per-seat reviewer licenses | **Unlimited FREE read-only `#cf=` links**, **AES-256-GCM `.cfoot.enc`** & **Offline `.html`** with **cropped visual PDF evidence snips** |
| **Workpaper Exports** | Proprietary add-in artifacts | **Surgical OOXML `.xlsx`** (live `=COUNTIF` `_Crossfoot_Audit` / `_Crossfoot_Binder`) + **Branded Partner Memo Tickmarked PDF** |

## Core Verification Engines

1. **`@crossfoot/core` — Exact-Decimal BigInt, Multi-PDF Binder & Accounting Identity Engine**
   - Zero IEEE-754 floating-point drift (`1.000000 = 1_000_000n` micro-units, safe across the full IEEE-754 float range).
   - Mathematically exact pre-image intervals for `half-away-from-zero`, `half-to-even` (Banker's), `half-up`, and `truncate`, with exact open-boundary `ROUNDING_TIEBREAK_BOUNDARY` detection.
   - Internal PDF accounting identities: vertical column footing, **Horizontal Cross-Footing** (`Q1+Q2+Q3+Q4 = FY`), **Balance Sheet** (`Assets = Liabilities + Equity`), **3-leg Income Statement**, and **Cash Flow Statement Identities** (`Operating + Investing + Financing = Net Change` & `Beginning + Net Change = Ending Cash`).
   - **Multi-Document PBC Binder (`runBinderAudit`)**: audits N PDFs simultaneously against 1 master Excel model, detects **Cross-PDF Contradictions** (`SAME_EXCEL_CELL` & `SAME_CONCEPT_PERIOD`) with consensus-anchor deduplication, GAAP vs Non-GAAP separation, unit-class guards (`$`/`%`/`bps`), and cross-PDF sign-flip classification.
   - **PDF-to-PDF Financial Redline Diff (`diffPdfFinancials`)**: compares `10Q_Draft_v1.pdf` vs `10Q_Proof_v2.pdf` across both table cells and executive narrative claims, catching silent `SIGN_FLIPPED`, `SCALE_CHANGED` (including combined sign+scale & `<$10K` banner shifts), currency flips (`USD` → `EUR`), `FOOTING_REGRESSION`, and scanned-PDF coverage gaps with live `=COUNTIF` Redline `.xlsx` export.
   - **SOX / PCAOB Sign-Off Workpaper Ledger CSV (`buildSignOffLedgerCsv`)**: exports UTF-8 BOM CSV with full OWASP CSV formula-injection neutralization (bare `\r`, Unicode whitespace, leading `= + - @ \t`) and preserves `ORPHANED_SIGNOFF` audit trail rows.
   - **Excel-to-Excel Model Diff (`diffExcelModels`)**: compares `Model_v1.xlsx` vs `Model_v2.xlsx` cell-by-cell & formula-by-formula, flagging `FORMULA_HARDCODED` plugs, `ERROR_INTRODUCED`, newly introduced `STALE_CACHE` corruptions, quote-aware formula edits, text↔number flips, and sheet changes with live `=COUNTIF` Diff `.xlsx` export.
   - **Zero-Knowledge AES-256-GCM `.cfoot.enc` & Offline `.html`** with **multi-page offscreen cropped visual PDF evidence thumbnails** (PNG/WebP magic-byte verified, zero SVG/script XSS), **custom dollar & relative basis-point (`bps`) materiality**, and Q-over-Q **Rollover Diff**.

2. **`@crossfoot/xlsx` — MIT-Safe OOXML Parser, 60-Function Formula AST Evaluator & Surgical Exporter**
   - Built strictly on MIT/Apache-2.0 dependencies (`fflate`, `pdf-lib`, `pdfjs-dist` — **ZERO GPL-3**).
   - Evaluates **60 institutional financial Excel functions** (`SUM`, `SUMIF`, `SUMIFS`, `SUMSQ`, `COUNTIF`, `COUNTIFS`, `AVERAGE`, `MEDIAN`, `PERCENTILE`/`PERCENTILE.INC`, `PERCENTILE.EXC`, `QUARTILE`/`QUARTILE.INC`, `RANK`/`RANK.EQ`, `STDEV`/`STDEV.S`, `VAR`/`VAR.S`, `COVAR`/`COVARIANCE.P`/`COVARIANCE.S`, `CORREL`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `IF`, `IFS`, `IFERROR`, `AND`, `OR`, `ABS`, `INT`, `SIGN`, `MOD`, `SQRT`, `POWER`, `PRODUCT`, `LN`, `LOG`, `EXP`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `NPV`, `XNPV`, `IRR`, `XIRR`, `MIRR`, `PMT`, `IPMT`, `PPMT`, `CUMIPMT`, `CUMPRINC`, `NPER`, `FV`, `PV`, `RATE`, `EFFECT`, `NOMINAL`, `SLN`, `DDB`, `SYD`, `SUBTOTAL`, `SUMPRODUCT`, `CHOOSE`, `XLOOKUP`, `INDEX`, `MATCH`, `VLOOKUP`, `HLOOKUP`) with O(1) closed-form cumulative amortization, log-sum-exp `MIRR`, overflow-safe scaled `CORREL`/`COVAR`, omitted optional arguments, Excel wildcard semantics, 1-click **Formula Precedent Drill-Down**, and token-aware ECMA-376 `_xlfn.`/`_xlfn._xlws.` emission.
   - Explicitly flags unsupported functions as `STALE_CHECK_UNSUPPORTED` rather than guessing.
   - **Surgical OOXML export** injects `_Crossfoot_Audit` / `_Crossfoot_Binder` (with live `=COUNTIF(...)` formulas) without touching original worksheets, styles, charts, or macros. CSV/TSV uploads cleanly export via `exportAuditedXlsxFromModel` / `exportBinderAuditedXlsxFromModel`.

3. **`@crossfoot/pdf` — Spatial Geometry, Vector Underline & Branded Partner Memo PDF Engine**
   - Real `pdfjs-dist` text-item clustering with x-coordinate column anchors, wrapped multi-line label stitching, split-kerning repair, superscript footnote stripping (`$12.4M³`), vector underline classification, `/Rotate 0/90/180/270` + `CropBox` coordinate mapping, and a hard gate on scanned / image-only PDFs.
   - **Branded Partner Exception Memo** prepended to every Tickmarked PDF export with engagement metadata, KPI summary, and sign-off ledger.

4. **`@crossfoot/cli` — Headless CI/CD & Batch Workpaper CLI**
   ```bash
   # Single-PDF audit with CI gate + all workpaper exports
   bun run packages/cli/src/index.ts audit deck.pdf model.xlsx --out-xlsx audited.xlsx --out-pdf tickmarked.pdf --out-memo memo.md --fail-on-red

   # Multi-Document PBC Binder audit across N PDFs sharing 1 master model
   bun run packages/cli/src/index.ts binder --xlsx model.xlsx board_deck.pdf investor_memo.pdf --out-xlsx binder.xlsx --out-memo binder_memo.md --fail-on-red

   # PDF-to-PDF Financial Redline Diff (Draft v1 -> Printer Proof v2)
   bun run packages/cli/src/index.ts pdf-diff draft_v1.pdf proof_v2.pdf --out-xlsx redline.xlsx --out-memo redline.md --fail-on-red

   # Excel-to-Excel Model Diff (v1 vs v2) with basis-point materiality & live =COUNTIF Diff .xlsx
   bun run packages/cli/src/index.ts diff model_v1.xlsx model_v2.xlsx --materiality-bps 50 --out-xlsx diff.xlsx --out-memo diff.md --fail-on-red

   # Q-over-Q Rollover Diff & Zero-Knowledge .cfoot.enc Decryption
   bun run packages/cli/src/index.ts rollover --prior-pdf q3.pdf --prior-xlsx q3.xlsx --pdf q4.pdf --xlsx q4.xlsx
   bun run packages/cli/src/index.ts decrypt workpaper.cfoot.enc --key "#k=..."
   ```

## Verification & Quality Gates

- **67 automated test suites (`65,393` assertions)** passing in ~1.1s
- **10,000-case Mulberry32 property fuzzer** (`0.0%` false mathematical errors across all 4 rounding modes)
- **Live LibreOffice Calc differential oracle** in GitHub Actions CI (`libreoffice-calc` `soffice --headless`) verifying **60/60 financial Excel functions** and surgical `.xlsx` reload integrity
- **6 Rounds of Independent Staff Red-Team Audits** (**123 hardened fixes** across `RT-01`..`RT-20`, `RT2-01`..`RT2-24`, `RT3-01`..`RT3-18`, `RT4-01`..`RT4-22`, `RT5-01`..`RT5-20`, `RT6-01`..`RT6-15` + live oracle catches) permanently locked in `tests/regression/`
- **Real Headless Chrome E2E** verifying `CSP connect-src 'none'`, 2-PDF Binder Demo, full-workbook Excel jump search, Batch Approve All Verified, Web Worker off-thread parsing, and zero console/network errors

## Development

```bash
bun install
bun run typecheck
bun run build:web
bun test
```

> **Disclaimer:** Crossfoot provides automated mathematical tie-out and structural workbook verification. It does not constitute a GAAP/IFRS audit opinion, review, or formal attestation.

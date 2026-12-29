# Crossfoot — Zero-Upload PDF, Inline XBRL & Excel Financial Tick-and-Tie Studio (`v2.0.0`)

**Live Studio:** [https://crossfoot-krishna-bairagis-projects-3d510404.vercel.app](https://crossfoot-krishna-bairagis-projects-3d510404.vercel.app)

Crossfoot is a browser-native + headless-CLI, zero-upload financial tick-and-tie studio for CFOs, FP&A teams, CPAs, and M&A analysts on **Mac & Windows**. Drop any digital financial PDF — or an entire **Multi-Document PBC Binder** (board deck + investor memo + 10-Q/10-K + IFRS filing) — alongside your Excel model (`.xlsx` or `.csv`) and verify every single number in milliseconds with **exact-decimal BigInt rounding-interval arithmetic**, while enforcing `Content-Security-Policy: connect-src 'none'` so **0 KB ever leave your browser**.

## Why Crossfoot Exists

| Dimension | Legacy Excel Add-Ins (e.g. DataSnipper / Trullion) | Crossfoot Studio `v2.0.0` |
| --- | --- | --- |
| **Platform** | Windows-only Excel desktop add-in | **Mac & Windows** in any modern browser + **Headless CI, SEC iXBRL, SARIF 2.1.0, JUnit XML & Batch CLI** |
| **Data Privacy** | Cloud uploads or enterprise IT install | **Zero-upload (`CSP connect-src 'none'`)** + **AES-256-GCM `.cfoot.enc`** |
| **Multi-PDF & SEC iXBRL** | One PDF at a time, no XBRL tag audits | **Multi-Document PBC Binder** + **Linear-Time SEC/ESEF Inline XBRL (`ix:nonFraction`) Parser & Tag Integrity Auditor** |
| **Rounding Math** | Heuristic tolerances or manual eyeballing | **Sound BigInt rounding-interval proofs** + **Exact-Interval Financial Ratio Cross-Checks** + **Live Audit Readiness Score (`0..100`, `A+..F`)** |
| **Excel Formula Audit** | Relies on Excel cached values | **111-function MIT-safe OOXML formula AST evaluator** verified against live LibreOffice Calc + **3-Hop Precedent Tree** + **Tarjan SCC Circular/Volatile/Plug Risks** |
| **Reviewer Sharing** | Paid per-seat reviewer licenses | **Unlimited FREE read-only `#cf=` links**, **AES-256-GCM `.cfoot.enc`** & **Offline `.html`** with **cropped visual PDF evidence snips** |
| **Workpaper Exports** | Proprietary add-in artifacts | **Tamper-Evident Audit Workpaper `.zip` Bundle + Cryptographic `.zip` Verifier**, **SARIF 2.1.0 / JUnit XML**, **Surgical OOXML `.xlsx`** & **Branded Partner Memo PDF** |

## Core Verification Engines

1. **`@crossfoot/core` — Exact-Decimal BigInt, Multi-PDF Binder & Accounting Identity Engine**
   - Zero IEEE-754 floating-point drift (`1.000000 = 1_000_000n` micro-units, safe across the full IEEE-754 float range).
   - Mathematically exact pre-image intervals for `half-away-from-zero`, `half-to-even` (Banker's), `half-up`, and `truncate`, with exact open-boundary `ROUNDING_TIEBREAK_BOUNDARY` detection.
   - Internal PDF accounting identities: vertical column footing, **Horizontal Cross-Footing** (`Q1+Q2+Q3+Q4 = FY`), **Balance Sheet** (`Assets = Liabilities + Equity`), **3-leg Income Statement**, and **Cash Flow Statement Identities** (`Operating + Investing + Financing = Net Change` & `Beginning + Net Change = Ending Cash`).
   - **Multi-Document PBC Binder (`runBinderAudit`)**: audits N PDFs simultaneously against 1 master Excel model, detects **Cross-PDF Contradictions** (`SAME_EXCEL_CELL` & `SAME_CONCEPT_PERIOD`) with consensus-anchor deduplication, GAAP vs Non-GAAP separation, unit-class guards (`$`/`%`/`bps`), and cross-PDF sign-flip classification.
   - **PDF-to-PDF Financial Redline Diff (`diffPdfFinancials`)**: compares `10Q_Draft_v1.pdf` vs `10Q_Proof_v2.pdf` across both table cells and executive narrative claims, catching silent `SIGN_FLIPPED`, `SCALE_CHANGED` (including combined sign+scale & `<$10K` banner shifts), currency flips (`USD` → `EUR`), `FOOTING_REGRESSION`, and scanned-PDF coverage gaps with live `=COUNTIF` Redline `.xlsx` export.
   - **SOX / PCAOB Sign-Off Workpaper Ledger CSV (`buildSignOffLedgerCsv`)**: exports UTF-8 BOM CSV with full OWASP CSV formula-injection neutralization (bare `\r`, Unicode whitespace, leading `= + - @ \t`) and preserves `ORPHANED_SIGNOFF` audit trail rows.
   - **Complete Tamper-Evident Audit Workpaper Package (`.zip`) & Cryptographic Verifier (`buildAuditWorkpaperBundleZip` / `verifyAuditWorkpaperBundleZip`)**: packages all 6 audit deliverables + cryptographic SHA-256 `MANIFEST.json` into a byte-deterministic `.zip` archive, and verifies bundles locally in-browser or via CLI with strict ZIP Central Directory / Local File Header anti-smuggling validation (rejects duplicate entries, LFH/CD filename desync, missing deliverables, unmanifested rogue files, and recipe policy tampering).
   - **Inline XBRL (SEC 10-Q/10-K & EU ESEF HTML) Parser & Tag Integrity Auditor (`parseInlineXbrlBytes`)**: single-pass O(N) XML/HTML state-machine tokenizer (supports custom namespace prefixes, nested `ix:nonFraction`/`ix:exclude`, self-closing nil tags, EU `ixt:numcommadecimal`, compound `<xbrli:divide>` units, `iso4217:*` currency extraction, exact BigInt `scale` + `decimals` rounding intervals), catches `IXBRL_DUPLICATE_CONFLICT`, `IXBRL_SIGN_TAG_MISMATCH`, `IXBRL_INVALID_CONTEXT`, and `IXBRL_INVALID_SCALE`, and ties consolidated facts directly to Excel!
   - **Audit Readiness Score (`0..100`, `A+..F`) & Exact-Interval Financial Ratio Cross-Check Engine (`computeAuditReadinessScore` / `computeFinancialRatioCrossChecks`)**: live Studio Readiness Badge + Ratio Pills (`Gross/Operating/Adjusted EBITDA/EBITDA/Net Margins`, `Current Ratio`, `Debt-to-Equity`, `Liabilities-to-Equity`) backed by exact BigInt `RoundingInterval` quotients, latest-decision-wins sign-offs, and insufficient-coverage gates.
   - **SARIF 2.1.0 & JUnit XML Enterprise CI Exporters (`buildAuditSarif210Json` / `buildAuditJunitXml`)**: RFC-3986 safe SARIF 2.1.0 with content-addressed XLSX fingerprints, iXBRL/document warnings, and unit-aware variance + JUnit XML 1.0 with `<system-out>` AMBER warnings for GitHub Code Scanning, GitLab CI, Jenkins, and CircleCI.
   - **Excel-to-Excel Model Diff (`diffExcelModels`)**: compares `Model_v1.xlsx` vs `Model_v2.xlsx` cell-by-cell & formula-by-formula, flagging `FORMULA_HARDCODED` plugs, `ERROR_INTRODUCED`, newly introduced `STALE_CACHE` corruptions, quote-aware formula edits, text↔number flips, and sheet changes with live `=COUNTIF` Diff `.xlsx` export.
   - **Zero-Knowledge AES-256-GCM `.cfoot.enc` & Offline `.html`** with **multi-page offscreen cropped visual PDF evidence thumbnails** (PNG/WebP magic-byte verified, zero SVG/script XSS), **custom dollar & relative basis-point (`bps`) materiality**, and Q-over-Q **Rollover Diff**.

2. **`@crossfoot/xlsx` — MIT-Safe OOXML Parser, 111-Function Formula AST Evaluator, 3-Hop Precedent Tree, Structural Risk Detectors & Surgical Exporter**
   - Built strictly on MIT/Apache-2.0 dependencies (`fflate`, `pdf-lib`, `pdfjs-dist` — **ZERO GPL-3**).
   - Evaluates **111 institutional financial, date, treasury/bond & statistical Excel functions** (`SUM`, `SUMIF`, `SUMIFS`, `SUMSQ`, `COUNTIF`, `COUNTIFS`, `AVERAGE`, `AVERAGEIF`, `AVERAGEIFS`, `TRIMMEAN`, `MAXIFS`, `MINIFS`, `MEDIAN`, `GEOMEAN`, `HARMEAN`, `LARGE`, `SMALL`, `SLOPE`, `INTERCEPT`, `RSQ`, `STEYX`, `FORECAST`/`FORECAST.LINEAR`, `AVEDEV`, `DEVSQ`, `SKEW`, `KURT`, `PERCENTILE`/`PERCENTILE.INC`, `PERCENTILE.EXC`, `PERCENTRANK`/`PERCENTRANK.INC`, `PERCENTRANK.EXC`, `QUARTILE`/`QUARTILE.INC`, `QUARTILE.EXC`, `RANK`/`RANK.EQ`, `STDEV`/`STDEV.S`, `STDEVP`/`STDEV.P`, `VAR`/`VAR.S`, `VARP`/`VAR.P`, `COVAR`/`COVARIANCE.P`/`COVARIANCE.S`, `CORREL`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `IF`, `IFS`, `IFERROR`, `IFNA`, `AND`, `OR`, `ABS`, `INT`, `SIGN`, `MOD`, `SQRT`, `POWER`, `PRODUCT`, `LN`, `LOG`, `EXP`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `CEILING.MATH`, `FLOOR.MATH`, `DOLLARDE`, `DOLLARFR`, `NPV`, `XNPV`, `IRR`, `XIRR`, `MIRR`, `PMT`, `IPMT`, `PPMT`, `CUMIPMT`, `CUMPRINC`, `ISPMT`, `NPER`, `FV`, `FVSCHEDULE`, `PV`, `RATE`, `PDURATION`, `RRI`, `EFFECT`, `NOMINAL`, `SLN`, `DB`, `DDB`, `SYD`, `DISC`, `INTRATE`, `RECEIVED`, `PRICEDISC`, `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `DATE`, `YEAR`, `MONTH`, `DAY`, `WEEKDAY`, `NETWORKDAYS`, `EOMONTH`, `EDATE`, `DAYS`, `DAYS360`, `YEARFRAC` across all 5 ISDA/Excel day-count bases `0..4`, `SUBTOTAL`, `SUMPRODUCT`, `CHOOSE`, `XLOOKUP`, `INDEX`, `MATCH`, `VLOOKUP`, `HLOOKUP`) with **Interactive 3-Hop Formula Dependency Precedent Tree** (`buildFormulaPrecedentTree`) and token-aware ECMA-376 `_xlfn.`/`_xlfn._xlws.` emission.
   - **Excel Formula AST Structural Risk Detectors**: static **Tarjan SCC `CIRCULAR_REFERENCE`** detection (isolates true cycle members without poisoning downstream cells; catches cycles hidden inside `IFERROR` or untaken `IF` branches), **`VOLATILE_FUNCTION`** (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `OFFSET`, `INDIRECT`, `CELL`, `INFO`), and **`MAGIC_CONSTANT_IN_FORMULA`** (detects embedded manual plug constants like `+450000` or `+(1000+250)` while skipping benign divisors `/1000` and calendar years).
   - Explicitly flags unsupported functions as `STALE_CHECK_UNSUPPORTED` rather than guessing.
   - **Surgical OOXML export** injects `_Crossfoot_Audit` / `_Crossfoot_Binder` (with live `=COUNTIF(...)` formulas) without touching original worksheets, styles, charts, or macros. CSV/TSV uploads cleanly export via `exportAuditedXlsxFromModel` / `exportBinderAuditedXlsxFromModel`.

3. **`@crossfoot/pdf` — Spatial Geometry, Vector Underline & Branded Partner Memo PDF Engine**
   - Real `pdfjs-dist` text-item clustering with x-coordinate column anchors, wrapped multi-line label stitching, split-kerning repair, superscript footnote stripping (`$12.4M³`), vector underline classification, `/Rotate 0/90/180/270` + `CropBox` coordinate mapping, and a hard gate on scanned / image-only PDFs.
   - **Branded Partner Exception Memo** prepended to every Tickmarked PDF export with engagement metadata, KPI summary, and sign-off ledger.

4. **`@crossfoot/cli` — Headless CI/CD & Batch Workpaper CLI**
   ```bash
   # Single-PDF audit with CI gate + complete SHA-256 Workpaper .zip Bundle + SARIF 2.1.0 & JUnit XML
   bun run packages/cli/src/index.ts audit deck.pdf model.xlsx --out-bundle workpaper_bundle.zip --out-sarif report.sarif --out-junit junit.xml --fail-on-red

   # Multi-Document PBC Binder audit across N PDFs sharing 1 master model
   bun run packages/cli/src/index.ts binder --xlsx model.xlsx board_deck.pdf investor_memo.pdf --out-xlsx binder.xlsx --out-memo binder_memo.md --fail-on-red

   # PDF-to-PDF Financial Redline Diff (Draft v1 -> Printer Proof v2)
   bun run packages/cli/src/index.ts pdf-diff draft_v1.pdf proof_v2.pdf --out-xlsx redline.xlsx --out-memo redline.md --fail-on-red

   # Excel-to-Excel Model Diff (v1 vs v2) with basis-point materiality & live =COUNTIF Diff .xlsx
   bun run packages/cli/src/index.ts diff model_v1.xlsx model_v2.xlsx --materiality-bps 50 --out-xlsx diff.xlsx --out-memo diff.md --fail-on-red

   # SEC 10-Q/10-K & EU ESEF Inline XBRL (.htm/.xhtml) Tie-Out & Tag Integrity Audit
   bun run packages/cli/src/index.ts ixbrl acme_10k.htm model.xlsx --out-sarif ixbrl.sarif --out-junit ixbrl.xml --fail-on-red

   # Cryptographically verify any Crossfoot Workpaper .zip bundle & run Multi-Pair Portfolio Batch Audits
   bun run packages/cli/src/index.ts verify workpaper_bundle.zip
   bun run packages/cli/src/index.ts batch quarter_end_manifest.json --out-dir ./workpapers --fail-on-red

   # Q-over-Q Rollover Diff & Zero-Knowledge .cfoot.enc Decryption
   bun run packages/cli/src/index.ts rollover --prior-pdf q3.pdf --prior-xlsx q3.xlsx --pdf q4.pdf --xlsx q4.xlsx
   bun run packages/cli/src/index.ts decrypt workpaper.cfoot.enc --key "#k=..."
   ```

## Verification & Quality Gates

- **98 automated test suites (`65,741` assertions)** passing in ~1.3s
- **10,000-case Mulberry32 property fuzzer** (`0.0%` false mathematical errors across all 4 rounding modes)
- **Live LibreOffice Calc differential oracle** in GitHub Actions CI (`libreoffice-calc` `soffice --headless`) verifying **111/111 financial, date, treasury/bond & statistical Excel functions** and surgical `.xlsx` reload integrity
- **10 Rounds of Independent Staff Red-Team Audits** (**191 hardened fixes** across `RT-01`..`RT10-18` + live oracle catches) permanently locked in `tests/regression/`
- **Real Headless Chrome E2E** verifying `CSP connect-src 'none'`, 2-PDF Binder Demo, full-workbook Excel jump search, Batch Approve All Verified, Web Worker off-thread parsing, and zero console/network errors

## Development

```bash
bun install
bun run typecheck
bun run build:web
bun test
```

> **Disclaimer:** Crossfoot provides automated mathematical tie-out and structural workbook verification. It does not constitute a GAAP/IFRS audit opinion, review, or formal attestation.

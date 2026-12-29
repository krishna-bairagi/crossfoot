# Crossfoot — Zero-Upload PDF, Inline XBRL & Excel Financial Tick-and-Tie Studio (`v2.7.0`)

**Live Studio:** [https://crossfoot-krishna-bairagis-projects-3d510404.vercel.app](https://crossfoot-krishna-bairagis-projects-3d510404.vercel.app)

Crossfoot is a browser-native + headless-CLI, zero-upload financial tick-and-tie studio for CFOs, FP&A teams, CPAs, and M&A analysts on **Mac & Windows**. Drop any digital financial PDF — or an entire **Multi-Document PBC Binder** (board deck + investor memo + 10-Q/10-K + IFRS filing) — alongside your Excel model (`.xlsx` or `.csv`) and verify every single number in milliseconds with **exact-decimal BigInt rounding-interval arithmetic**, while enforcing `Content-Security-Policy: connect-src 'none'` so **0 KB ever leave your browser**.

## Why Crossfoot Exists

| Dimension | Legacy Excel Add-Ins (e.g. DataSnipper / Trullion) | Crossfoot Studio `v2.7.0` |
| --- | --- | --- |
| **Platform** | Windows-only Excel desktop add-in | **Mac & Windows** in any modern browser + **Headless CI, 3-Statement Model Audit, CFO KPIs, SEC iXBRL, Sensitivity, Variance Bridge, SARIF 2.1.0, JUnit XML & Batch CLI** |
| **Data Privacy** | Cloud uploads or enterprise IT install | **Zero-upload (`CSP connect-src 'none'`)** + **AES-256-GCM `.cfoot.enc`** |
| **Multi-PDF & SEC iXBRL** | One PDF at a time, no XBRL tag audits | **Multi-Document PBC Binder** + **Browser-Native SEC/ESEF Inline XBRL Drop & Live Fact Viewer** + Tag Integrity Auditor |
| **Rounding Math** | Heuristic tolerances or manual eyeballing | **Sound BigInt proofs** + **3-Statement Model Audit** + **CFO Working Capital & KPIs** + **Variance Bridge** + **Debt Covenants** + **Benford Forensics** |
| **Excel Formula Audit** | Relies on Excel cached values | **260-function MIT-safe OOXML formula AST evaluator** verified against live LibreOffice Calc (282/282 rows!) + **Interactive 1-Way/2-Way Sensitivity Heatmap** + **Excel AST Risk Filter** + **3-Hop Precedent Tree** |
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
   - **Working Capital Efficiency & CFO KPI Benchmark Engine (`computeWorkingCapitalAndKpis` / `buildKpiBenchmarkMarkdown` / `exportKpiBenchmarkXlsx`)**: automatically computes institutional DSO, DIO, DPO, Cash Conversion Cycle (CCC), Cash-Free/Debt-Free Net Working Capital (NWC), Free Cash Flow (FCF), FCF Margin %, FCF / EBITDA Conversion %, annualized ROA/ROE, Rule of 40, and sequential-period SaaS Burn Multiple — with exact period day counts (`3M`/`6M`/`9M`/`Q`/`H`/`FY`), currency preservation & mixed-currency guards, credit-negative BS support, `EVAL_ERROR` fail-closed checks, Web Studio `#kpis-panel`, live `=COUNTIF` KPI `.xlsx` export, and CLI (`crossfoot kpis`).
   - **3-Statement Integrated Financial Model Audit Engine (`runThreeStatementModelAudit` / `buildModelAuditMarkdown` / `exportModelAuditXlsx`)**: audits any single-sheet or multi-sheet P&L / Balance Sheet / Cash Flow Excel model per period with exact BigInt micro-units — Balance Sheet identity (`Assets = Liabilities + Equity`, including credit-negative convention), Cash Flow footing (`CFO + CFI + CFF (+ FX) = Net Change` with unsigned `"used in"` outflow handling), Cash Roll-Forward (`Beginning + Change = Ending`), Cross-Statement BS↔CF Cash Tie, Cross-Statement P&L↔CF Net Income Tie, consecutive Retained Earnings Roll-Forward (with Share Repurchase/OCI awareness), `MODEL_EVAL_ERROR` fail-closed checks, sheet-level `$M`/`$K` normalization, hardcoded bridge link warnings, clickable Excel jump buttons (`#model-audit-panel`), and CLI (`crossfoot model-audit --fail-on-red`).
   - **Multi-Period Financial Variance Bridge (`computePeriodVarianceBridge` / `buildVarianceBridgeMarkdown` / `exportVarianceBridgeXlsx`)**: automatically compares any two reporting periods (e.g., `Q4 2024 → Q1 2025`, `FY2024 → FY2025`) with exact BigInt micro-unit deltas, cost/liability polarity awareness (`Cost of Revenue`, `R&D`, `SG&A`, `Cash Burn`, `ARR Churn`, tax credit reversals), currency preservation (`$`/`€`/`£`/`¥`), same-table/sheet pairing, Pure-SVG driver waterfall (`#variance-panel`), live `=COUNTIF` Variance `.xlsx` export, and CLI (`crossfoot variance`).
   - **Forensic Audit & Benford's Law Anomaly Engine (`runForensicAudit` / `buildForensicMemoMarkdown` / `exportForensicReportXlsx`)**: Big-4 Quality of Earnings (QoE) statistical screening locally in RAM — First-Digit Benford's Law (Nigrini `1/(2N)` continuity-corrected Z-scores, MAD conformity, `N >= 110` χ² gate, date/percent exclusion), unscaled Round-Number `$1K` Plug Clustering, sorted Exact Non-Round Duplicate detection, and Iglewicz-Hoaglin Log-MAD Outlier scanning, rendered as a pure-SVG chart inside Web Studio (`#forensics-panel`) and CLI (`crossfoot forensics`).
   - **Exact-Interval Debt Covenant & Credit Agreement Compliance Engine (`evaluateDebtCovenants` / `buildCovenantCertificateMarkdown` / `exportCovenantCertificateXlsx`)**: evaluates maintenance covenants (`Max Leverage <= 4.0x`, `Min Interest Coverage >= 3.0x`, `Min Current Ratio >= 1.25x`, `Max Debt/Equity <= 2.0x`, `Min Liquidity Cash`, `Gross/EBITDA Margins`, or custom JSON schedules) using sound BigInt `RoundingInterval` proofs — catching guaranteed `BREACH`, `AMBIGUOUS_ROUNDING` boundary straddles, straddle-zero EBITDA breaches, currency mismatches, and scanned-PDF gaps directly in Browser Studio (`#covenants-panel`) and CLI (`crossfoot covenants --fail-on-breach`).
   - **Audit Readiness Score (`0..100`, `A+..F`) & Exact-Interval Financial Ratio Cross-Check Engine (`computeAuditReadinessScore` / `computeFinancialRatioCrossChecks`)**: live Studio Readiness Badge + Ratio Pills (`Gross/Operating/Adjusted EBITDA/EBITDA/Net Margins`, `Current Ratio`, `Debt-to-Equity`, `Liabilities-to-Equity`) backed by exact BigInt `RoundingInterval` quotients, latest-decision-wins sign-offs, and insufficient-coverage gates.
   - **SARIF 2.1.0 & JUnit XML Enterprise CI Exporters (`buildAuditSarif210Json` / `buildAuditJunitXml`)**: RFC-3986 safe SARIF 2.1.0 with content-addressed XLSX fingerprints, iXBRL/document warnings, and unit-aware variance + JUnit XML 1.0 with `<system-out>` AMBER warnings for GitHub Code Scanning, GitLab CI, Jenkins, and CircleCI.
   - **Excel-to-Excel Model Diff (`diffExcelModels`)**: compares `Model_v1.xlsx` vs `Model_v2.xlsx` cell-by-cell & formula-by-formula, flagging `FORMULA_HARDCODED` plugs, `ERROR_INTRODUCED`, newly introduced `STALE_CACHE` corruptions, quote-aware formula edits, text↔number flips, and sheet changes with live `=COUNTIF` Diff `.xlsx` export.
   - **Zero-Knowledge AES-256-GCM `.cfoot.enc` & Offline `.html`** with **multi-page offscreen cropped visual PDF evidence thumbnails** (PNG/WebP magic-byte verified, zero SVG/script XSS), **custom dollar & relative basis-point (`bps`) materiality**, and Q-over-Q **Rollover Diff**.

2. **`@crossfoot/xlsx` — MIT-Safe OOXML Parser, 260-Function Formula AST Evaluator, What-If Sensitivity Engine, 3-Hop Precedent Tree, Structural Risk Detectors & Surgical Exporter**
   - Built strictly on MIT/Apache-2.0 dependencies (`fflate`, `pdf-lib`, `pdfjs-dist` — **ZERO GPL-3**).
   - Evaluates **260 institutional financial, fixed-income bond, quant/statistical, inverse distribution, trig/hyperbolic/series, international business-day, date, treasury, bitwise/radix, logical & text Excel functions** (adding log-space `CHISQ.INV`/`CHISQ.INV.RT`, `GAMMA.INV`, `BETA.INV`, `F.INV`/`F.INV.RT`, exact-dyadic `BINOM.INV`, `CHISQ.TEST`, Basis-1 quasi-coupon `ACCRINT`, `MODE.SNGL`, `RANK.AVG`, 2D-shape `PROB`, `SKEW.P`, `ERF.PRECISE`/`ERFC.PRECISE`, 48-bit `BITLSHIFT`/`BITRSHIFT`, `BASE`/`DECIMAL`, signed 10/40-bit `BIN2DEC`/`DEC2BIN`/`HEX2DEC`/`DEC2HEX`, CP1252 `CHAR`/`CODE`, `CLEAN`, `T`, `N`, and `ARABIC`) + **Interactive Browser & CLI 1-Way/2-Way What-If Sensitivity Stress-Test Engine** (`runModelSensitivityTable` & `exportSensitivityXlsx`), **Excel Formula AST Risk Filter Bar**, **Interactive 3-Hop Formula Dependency Precedent Tree** (`buildFormulaPrecedentTree`), and string/boolean/numeric `STALE_CACHED_VALUE` detection.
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

   # 1-Way & 2-Way Excel Model What-If Sensitivity Stress Test (e.g. WACC x Terminal Growth)
   bun run packages/cli/src/index.ts sensitivity dcf.xlsx --output DCF!B5 --row-input DCF!B3 --row-values 0.08,0.10,0.12 --col-input DCF!B4 --col-values 0.02,0.03 --out-xlsx sensitivity.xlsx

   # SEC 10-Q/10-K & EU ESEF Inline XBRL (.htm/.xhtml) Tie-Out & Tag Integrity Audit
   bun run packages/cli/src/index.ts ixbrl acme_10k.htm model.xlsx --out-sarif ixbrl.sarif --out-junit ixbrl.xml --fail-on-red

   # Debt Covenant Compliance Certificate (PDF or SEC iXBRL + optional Excel tightening)
   bun run packages/cli/src/index.ts covenants credit_filing.pdf model.xlsx --covenants credit_agreement.json --out-xlsx covenant_cert.xlsx --out-memo covenant_cert.md --fail-on-breach

   # Forensic Benford's Law, Round-Number Plug & Log-MAD Outlier Audit (Excel, CSV, PDF or iXBRL)
   bun run packages/cli/src/index.ts forensics trial_balance.xlsx --out-xlsx forensics.xlsx --out-memo forensics.md --fail-on-red

   # Multi-Period Financial Variance Bridge (YoY / QoQ Exact BigInt Drivers)
   bun run packages/cli/src/index.ts variance financials.xlsx --prior-period "Q4 2024" --current-period "Q1 2025" --out-xlsx variance.xlsx --out-memo variance.md

   # 3-Statement Integrated Financial Model Audit (P&L <-> Balance Sheet <-> Cash Flow)
   bun run packages/cli/src/index.ts model-audit lbo_3stmt.xlsx --out-xlsx model_audit.xlsx --out-memo model_audit.md --fail-on-red

   # Working Capital (DSO/DIO/DPO/CCC/NWC), FCF Quality & Rule of 40 CFO KPI Benchmarks
   bun run packages/cli/src/index.ts kpis financials.xlsx --period FY2025 --out-xlsx kpis.xlsx --out-memo kpis.md --fail-on-red

   # Cryptographically verify any Crossfoot Workpaper .zip bundle & run Multi-Pair Portfolio Batch Audits
   bun run packages/cli/src/index.ts verify workpaper_bundle.zip
   bun run packages/cli/src/index.ts batch quarter_end_manifest.json --out-dir ./workpapers --fail-on-red

   # Q-over-Q Rollover Diff & Zero-Knowledge .cfoot.enc Decryption
   bun run packages/cli/src/index.ts rollover --prior-pdf q3.pdf --prior-xlsx q3.xlsx --pdf q4.pdf --xlsx q4.xlsx
   bun run packages/cli/src/index.ts decrypt workpaper.cfoot.enc --key "#k=..."
   ```

## Verification & Quality Gates

- **144 automated test suites (`66,480+` assertions)** passing in ~1.8s
- **10,000-case Mulberry32 property fuzzer** (`0.0%` false mathematical errors across all 4 rounding modes)
- **Live LibreOffice Calc differential oracle** (`libreoffice-calc` `soffice --headless`) verifying **282/282 oracle rows across 260 financial, fixed-income bond, quant/statistical, inverse distribution, trig/hyperbolic/series, international business-day, date, bitwise/radix, logical & text Excel functions** and surgical `.xlsx` reload integrity
- **17 Rounds of Independent Staff Red-Team Audits** (**309 hardened fixes** across `RT-01`..`RT17-20` + live oracle catches) permanently locked in `tests/regression/`
- **Real Headless Chrome E2E** verifying `CSP connect-src 'none'`, 2-PDF Binder Demo, full-workbook Excel jump search, Batch Approve All Verified, Web Worker off-thread parsing, and zero console/network errors

## Development

```bash
bun install
bun run typecheck
bun run build:web
bun test
```

> **Disclaimer:** Crossfoot provides automated mathematical tie-out and structural workbook verification. It does not constitute a GAAP/IFRS audit opinion, review, or formal attestation.

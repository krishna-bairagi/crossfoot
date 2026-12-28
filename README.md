# Crossfoot — Zero-Upload PDF ↔ Excel Financial Tick-and-Tie Studio

**Live Studio:** [https://crossfoot-krishna-bairagis-projects-3d510404.vercel.app](https://crossfoot-krishna-bairagis-projects-3d510404.vercel.app)

Crossfoot is a browser-native, zero-upload financial tick-and-tie studio for CFOs, FP&A teams, CPAs, and M&A analysts on **Mac & Windows**. Drop any digital financial PDF (board deck, 10-Q/10-K, investor memo, IFRS filing) alongside your Excel model (`.xlsx` or `.csv`) and verify every single number in milliseconds with **exact-decimal BigInt rounding-interval arithmetic** — while enforcing `Content-Security-Policy: connect-src 'none'` so **0 KB ever leave your browser**.

## Why Crossfoot Exists

| Dimension | Legacy Excel Add-Ins (e.g. DataSnipper / Trullion) | Crossfoot Studio |
| --- | --- | --- |
| **Platform** | Windows-only Excel desktop add-in | **Mac & Windows** in any modern browser |
| **Data Privacy** | Cloud uploads or enterprise IT install | **Zero-upload (`CSP connect-src 'none'`)** verifiable in DevTools |
| **Rounding Math** | Heuristic tolerances or manual eyeballing | **Sound BigInt rounding-interval proofs** across all 4 rounding modes |
| **Excel Formula Audit** | Relies on Excel cached values | **MIT-safe OOXML formula AST evaluator** catches stale caches, hardcoded overrides, skipped trailing rows, and broken totals |
| **Reviewer Sharing** | Paid per-seat reviewer licenses | **Unlimited FREE read-only `#cf=` reviewer links** + single-file Offline `.html` workpapers |
| **Workpaper Exports** | Proprietary add-in artifacts | **Surgical OOXML `.xlsx`** (preserves your charts, macros & styles byte-for-byte) + **Tickmarked `pdf-lib` PDF** |

## Core Verification Engines

1. **`@crossfoot/core` — Exact-Decimal BigInt & Rounding-Interval Proof Engine**
   - Zero IEEE-754 floating-point drift (`1.000000 = 1_000_000n` micro-units).
   - Computes mathematically exact pre-image intervals for `half-away-from-zero`, `half-to-even` (Banker's), `half-up`, and `truncate`.
   - Classifies every tie-out cleanly: `EXACT_MATCH`, `ROUNDING_PLAUSIBLE`, `IMMATERIAL_DIFF`, `SIGN_FLIP`, `UNIT_SCALE_FLIP`, `TRANSPOSITION_MOD9` (digit-multiset verified), `MATERIAL_BREAK`, or `UNMATCHED`.
   - Internal PDF accounting identity engine: vertical column footing (`Sum(details) vs Subtotal/Total`), Balance Sheet (`Assets = Liabilities + Equity`), and 3-leg Income Statement (`Revenue - COGS = Gross Profit`).
   - Q-over-Q **Rollover Diff** detects restated prior-period comparatives and persistent hardcoded Excel overrides.

2. **`@crossfoot/xlsx` — MIT-Safe OOXML Parser, Formula AST Evaluator & Surgical Exporter**
   - Built strictly on MIT/Apache-2.0 dependencies (`fflate`, `pdf-lib`, `pdfjs-dist` — **ZERO GPL-3**).
   - Evaluates 23 core financial Excel functions (`SUM`, `SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `IF`, `IFS`, `IFERROR`, `ABS`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, `NPV`, `XLOOKUP`, `INDEX`, `MATCH`, `VLOOKUP`) with Excel wildcard support and relative shared-formula expansion.
   - Explicitly flags unsupported functions as `STALE_CHECK_UNSUPPORTED` rather than guessing.
   - **Surgical OOXML export** injects `_Crossfoot_Audit` into your original `.xlsx` zip archive without touching a single byte of your original worksheets, styles, charts, or macros (and drops stale `xl/calcChain.xml`). CSV uploads cleanly fall back to full workbook generation via `exportAuditedXlsxFromModel`.

3. **`@crossfoot/pdf` — Spatial Geometry, Vector Underline & Tickmarked PDF Engine**
   - Real `pdfjs-dist` text-item clustering with x-coordinate column anchors (blank cells never shift left), wrapped multi-line label stitching, split-kerning repair, elevated superscript footnote stripping (`$12.4M³`), and vector stroke/fill underline classification (correctly attributing top-of-total horizontal rules to the Total row).
   - Full `/Rotate 0/90/180/270` and non-zero `CropBox` coordinate normalization + inverse mapping for pixel-accurate `pdf-lib` tickmark annotations.
   - Hard gate on scanned / image-only PDFs (refuses silent green passes and routes to Manual Drag-to-Snip).

## Verification & Quality Gates

- **10,000-case Mulberry32 property fuzzer** (`0.0%` false mathematical errors across all 4 rounding modes)
- **Live LibreOffice Calc differential oracle** in GitHub Actions CI (`libreoffice-calc` `soffice --headless`) verifying formula parity and surgical `.xlsx` integrity
- **20/20 Pre-GA Staff FinTech, OOXML, PDF & Security Red-Team regressions** (`RT-01`..`RT-20`) permanently locked in `tests/regression/redteam_hardening.test.ts`
- **Real Headless Chrome E2E** verifying `CSP connect-src 'none'`, PDF canvas rendering, animated SVG laser beam clipping, Q-over-Q Rollover Diff, Reviewer Sign-Off, and `#cf=` Zero-Seat Reviewer Links

## Development

```bash
bun install
bun run typecheck
bun run build:web
bun test
```

> **Disclaimer:** Crossfoot provides automated mathematical tie-out and structural workbook verification. It does not constitute a GAAP/IFRS audit opinion, review, or formal attestation.

/**
 * Real `pdfjs-dist` Spatial Geometry, Affine-Transform, Superscript-Exclusion,
 * Vector Operator-List Underline Detector & Hard Scanned-PDF Gate!
 *
 * Hardened against RT-01, RT-03, RT-15:
 *  - RT-01: Top-of-total horizontal line above `Total ...` is recognized as the total's TOP border,
 *           NEVER misclassifying the last detail row above it as a subtotal! Cleanly separates
 *           intermediate `isSubtotal` vs grand `isTotal` (`Total Operating Expenses`, `Total Assets`).
 *  - RT-03: Assigns `colIndex` and `colHeader` by nearest x-coordinate column anchor (NEVER dense
 *           array position!), so blank cells in Q3 NEVER shift Q4 left!
 *  - RT-15: Resets `currentHeaders` on `flushTable()` so post-table narrative KPI claims are preserved;
 *           stitches wrapped multi-line row labels; detects EU integer-only tables (`1.234` + `EUR`/`€`/`GmbH`);
 *           discards clipped-only `W n` paths in `extractHorizontalLines()`!
 */

import {
  detectRowScaleOverride,
  detectScaleBanner,
  parseFinancialNumber,
  sha256HexBytes,
  type NumberLocale,
  type PdfExtractedTable,
  type PdfExtractionResult,
  type PdfNarrativeClaim,
  type PdfNumericCell,
  type PdfTableRow,
  type RoundingMode,
} from "@crossfoot/core";

export interface PdfJsModuleLike {
  getDocument: (src: Record<string, unknown>) => { promise: Promise<PdfJsDocLike> };
  Util: {
    transform: (m1: number[], m2: number[]) => number[];
  };
  OPS: Record<string, number>;
}

interface PdfJsDocLike {
  numPages: number;
  getPage: (pageNum: number) => Promise<PdfJsPageLike>;
  destroy?: () => Promise<void>;
}

interface PdfJsPageLike {
  getViewport: (opts: { scale: number }) => { width: number; height: number; transform: number[] };
  getTextContent: () => Promise<{
    items: Array<{
      str?: string;
      transform?: number[];
      width?: number;
      height?: number;
      hasEOL?: boolean;
    }>;
  }>;
  getOperatorList: () => Promise<{ fnArray: number[]; argsArray: unknown[] }>;
}

interface PositionedGlyph {
  str: string;
  x: number;
  y: number;
  baselineY: number;
  w: number;
  h: number;
  fontSize: number;
}

interface HorizontalRuleLine {
  x1: number;
  x2: number;
  y: number;
}

const MAX_PDF_PAGES = 150;
const TOTAL_KEYWORD_RE = /^(?:total\b|net\s+income\b|ending\s+cash\b|operating\s+income\b)/i;
const SUBTOTAL_KEYWORD_RE = /^(?:subtotal\b|gross\s+profit\b)/i;

function applyAffinePoint(m: number[], x: number, y: number): [number, number] {
  return [m[0]! * x + m[2]! * y + m[4]!, m[1]! * x + m[3]! * y + m[5]!];
}

/**
 * Extract painted (stroked/filled — NOT clipping-only `W n`!) horizontal vector lines (RT-15!).
 */
function extractHorizontalLines(
  opList: { fnArray: number[]; argsArray: unknown[] },
  viewportTransform: number[],
  OPS: Record<string, number>,
  Util: { transform: (m1: number[], m2: number[]) => number[] },
): HorizontalRuleLine[] {
  const lines: HorizontalRuleLine[] = [];
  const stack: number[][] = [];
  let ctm: number[] = [...viewportTransform];
  let pending: HorizontalRuleLine[] = [];

  const PAINT_OPS = new Set<number>(
    [
      OPS["stroke"],
      OPS["closeStroke"],
      OPS["fill"],
      OPS["eoFill"],
      OPS["fillStroke"],
      OPS["eoFillStroke"],
      OPS["closeFillStroke"],
      OPS["closeEOFillStroke"],
    ].filter((x): x is number => typeof x === "number"),
  );
  const DISCARD_OPS = new Set<number>(
    [OPS["endPath"], OPS["clip"], OPS["eoClip"]].filter((x): x is number => typeof x === "number"),
  );

  const stageSegment = (px1: number, py1: number, px2: number, py2: number) => {
    const [x1, y1] = applyAffinePoint(ctm, px1, py1);
    const [x2, y2] = applyAffinePoint(ctm, px2, py2);
    if (Math.abs(y1 - y2) <= 2.5 && Math.abs(x2 - x1) >= 18) {
      pending.push({ x1: Math.min(x1, x2), x2: Math.max(x1, x2), y: (y1 + y2) / 2 });
    }
  };

  let curX = 0;
  let curY = 0;

  for (let i = 0; i < opList.fnArray.length; i++) {
    const fn = opList.fnArray[i]!;
    const args = opList.argsArray[i] as unknown[];

    if (fn === OPS["save"]) {
      stack.push([...ctm]);
    } else if (fn === OPS["restore"]) {
      ctm = stack.pop() ?? [...viewportTransform];
    } else if (fn === OPS["transform"] && Array.isArray(args) && args.length >= 6) {
      ctm = Util.transform(ctm, args as number[]);
    } else if (fn === OPS["constructPath"] && Array.isArray(args) && args.length >= 2) {
      const ops = args[0] as number[];
      const coords = args[1] as number[];
      let ci = 0;
      for (const op of ops) {
        if (op === OPS["moveTo"]) {
          curX = coords[ci++] ?? 0;
          curY = coords[ci++] ?? 0;
        } else if (op === OPS["lineTo"]) {
          const nx = coords[ci++] ?? 0;
          const ny = coords[ci++] ?? 0;
          stageSegment(curX, curY, nx, ny);
          curX = nx;
          curY = ny;
        } else if (op === OPS["curveTo"]) {
          ci += 4;
          curX = coords[ci++] ?? 0;
          curY = coords[ci++] ?? 0;
        } else if (op === OPS["curveTo2"] || op === OPS["curveTo3"]) {
          ci += 2;
          curX = coords[ci++] ?? 0;
          curY = coords[ci++] ?? 0;
        } else if (op === OPS["rectangle"]) {
          const rx = coords[ci++] ?? 0;
          const ry = coords[ci++] ?? 0;
          const rw = coords[ci++] ?? 0;
          const rh = coords[ci++] ?? 0;
          if (Math.abs(rh) <= 3.0 && Math.abs(rw) >= 18) {
            stageSegment(rx, ry + rh / 2, rx + rw, ry + rh / 2);
          }
        }
      }
      // In pdfjs-dist v4, constructPath is followed immediately by paint/clip op — check next op!
      const nextFn = opList.fnArray[i + 1];
      if (nextFn === undefined || (!PAINT_OPS.has(nextFn) && !DISCARD_OPS.has(nextFn))) {
        lines.push(...pending);
        pending = [];
      }
    } else if (PAINT_OPS.has(fn)) {
      if (pending.length > 0) {
        lines.push(...pending);
        pending = [];
      }
    } else if (DISCARD_OPS.has(fn)) {
      pending = [];
    } else if (fn === OPS["moveTo"] && Array.isArray(args)) {
      curX = Number(args[0] ?? 0);
      curY = Number(args[1] ?? 0);
    } else if (fn === OPS["lineTo"] && Array.isArray(args)) {
      const nx = Number(args[0] ?? 0);
      const ny = Number(args[1] ?? 0);
      stageSegment(curX, curY, nx, ny);
      curX = nx;
      curY = ny;
    } else if (fn === OPS["rectangle"] && Array.isArray(args)) {
      const rx = Number(args[0] ?? 0);
      const ry = Number(args[1] ?? 0);
      const rw = Number(args[2] ?? 0);
      const rh = Number(args[3] ?? 0);
      if (Math.abs(rh) <= 3.0 && Math.abs(rw) >= 18) {
        stageSegment(rx, ry + rh / 2, rx + rw, ry + rh / 2);
      }
    }
  }

  return lines;
}

function detectUnderlineBelow(
  lines: HorizontalRuleLine[],
  yBottom: number,
  xMin: number,
  xMax: number,
): "none" | "single" | "double" {
  const nearby = lines.filter(
    (l) =>
      l.y >= yBottom - 2 &&
      l.y <= yBottom + 10 &&
      l.x2 >= xMin - 15 &&
      l.x1 <= xMax + 15,
  );
  if (nearby.length === 0) return "none";
  const ys = nearby.map((l) => l.y).sort((a, b) => a - b);
  const distinctYs: number[] = [];
  for (const y of ys) {
    if (distinctYs.length === 0 || y - distinctYs[distinctYs.length - 1]! > 1.3) {
      distinctYs.push(y);
    }
  }
  return distinctYs.length >= 2 ? "double" : "single";
}

interface VisualLine {
  y: number;
  baselineY: number;
  fontSize: number;
  tokens: Array<{ text: string; x: number; y: number; w: number; h: number }>;
  fullText: string;
}

function buildVisualLines(glyphs: PositionedGlyph[]): VisualLine[] {
  if (glyphs.length === 0) return [];
  const sorted = [...glyphs].sort((a, b) => {
    if (Math.abs(a.baselineY - b.baselineY) <= 3.2) return a.x - b.x;
    return a.baselineY - b.baselineY;
  });

  const rawLines: PositionedGlyph[][] = [];
  for (const g of sorted) {
    let placed = false;
    for (let i = rawLines.length - 1; i >= Math.max(0, rawLines.length - 4); i--) {
      const line = rawLines[i]!;
      const ref = line[0]!;
      const dy = ref.baselineY - g.baselineY;
      const maxTol = Math.max(3.5, Math.max(ref.fontSize, g.fontSize) * 0.45);
      if (Math.abs(dy) <= maxTol || (dy > 0 && dy <= ref.fontSize * 0.65 && g.fontSize <= ref.fontSize * 0.8)) {
        line.push(g);
        placed = true;
        break;
      }
    }
    if (!placed) rawLines.push([g]);
  }

  const result: VisualLine[] = [];

  for (const lineGlyphs of rawLines) {
    lineGlyphs.sort((a, b) => a.x - b.x);
    const sizes = lineGlyphs.map((g) => g.fontSize).sort((a, b) => a - b);
    const medFont = sizes[Math.floor(sizes.length / 2)] ?? 10;
    const mainGlyphs = lineGlyphs.filter((g) => g.fontSize >= medFont * 0.8);
    const medBaseline =
      mainGlyphs.length > 0
        ? mainGlyphs.reduce((s, g) => s + g.baselineY, 0) / mainGlyphs.length
        : lineGlyphs[0]!.baselineY;

    const filtered: PositionedGlyph[] = [];
    for (const g of lineGlyphs) {
      const trimmed = g.str.trim();
      if (!trimmed) continue;
      const isElevated = medBaseline - g.baselineY >= Math.max(1.8, medFont * 0.16);
      const isSmaller = g.fontSize <= medFont * 0.82;
      const isFootnoteGlyph = /^[0-9¹²³⁴⁵⁶⁷⁸⁹⁰†‡§*]+$/.test(trimmed) && trimmed.length <= 2;
      if (isElevated && isSmaller && isFootnoteGlyph) continue;
      filtered.push(g);
    }

    if (filtered.length === 0) continue;

    const tokens: VisualLine["tokens"] = [];
    for (const g of filtered) {
      const prev = tokens[tokens.length - 1];
      if (!prev) {
        tokens.push({ text: g.str, x: g.x, y: g.y, w: g.w, h: g.h });
        continue;
      }
      const gap = g.x - (prev.x + prev.w);
      const isCurrencyOrParenPrefix = /^[$€£¥(−-]$/.test(prev.text.trim()) && gap <= medFont * 1.2;
      const isNumericSuffix = /^[)%KMBkmb]$/.test(g.str.trim()) && gap <= medFont * 0.8;
      if (gap <= medFont * 0.45 || isCurrencyOrParenPrefix || isNumericSuffix) {
        const sep = gap > medFont * 0.18 && !isCurrencyOrParenPrefix && !isNumericSuffix ? " " : "";
        prev.text = prev.text + sep + g.str;
        prev.w = Math.max(prev.x + prev.w, g.x + g.w) - prev.x;
        prev.y = Math.min(prev.y, g.y);
        prev.h = Math.max(prev.h, g.h);
      } else {
        tokens.push({ text: g.str, x: g.x, y: g.y, w: g.w, h: g.h });
      }
    }

    for (const t of tokens) t.text = t.text.trim();
    const cleanTokens = tokens.filter((t) => t.text.length > 0);
    if (cleanTokens.length === 0) continue;

    result.push({
      y: Math.min(...cleanTokens.map((t) => t.y)),
      baselineY: medBaseline,
      fontSize: medFont,
      tokens: cleanTokens,
      fullText: cleanTokens.map((t) => t.text).join("  "),
    });
  }

  return result.sort((a, b) => a.y - b.y);
}

/** Detect US vs EU locale including EU integer-only tables (`1.234` + `EUR`/`€`/`GmbH`) (RT-15!). */
function detectDocumentLocale(allTokenTexts: string[]): "US" | "EU" {
  let usVotes = 0;
  let euVotes = 0;
  const fullJoined = allTokenTexts.join(" ");
  const hasEuCue = /\b(?:EUR|GmbH|AG|SARL|IFRS|€)\b/.test(fullJoined);

  for (const t of allTokenTexts) {
    if (/\d,\d{3}\.\d{1,2}/.test(t)) usVotes += 3;
    else if (/\d\.\d{3},\d{1,2}/.test(t)) euVotes += 3;
    else if (/\d+,\d{2}(?:\s|$|%)/.test(t) && !/\d,\d{3}/.test(t)) euVotes += 2;
    else if (/€/.test(t) && /\d,\d{1,2}/.test(t)) euVotes += 2;
    else if (hasEuCue && /^\(?[$€£¥]?\s*\d{1,3}(?:\.\d{3})+\)?$/.test(t.trim())) euVotes += 2;
  }
  return euVotes > usVotes ? "EU" : "US";
}

interface ColumnAnchor {
  colIndex: number;
  header: string;
  xCenter: number;
}

/** Match a numeric token's x-coordinate to persistent column anchors (RT-03: blank cells NEVER shift columns left!). */
function assignColumnAnchor(
  tok: { x: number; w: number },
  anchors: ColumnAnchor[],
): ColumnAnchor {
  const cx = tok.x + tok.w / 2;
  if (anchors.length > 0) {
    let best = anchors[0]!;
    let bestDist = Math.abs(cx - best.xCenter);
    for (let i = 1; i < anchors.length; i++) {
      const d = Math.abs(cx - anchors[i]!.xCenter);
      if (d < bestDist) {
        bestDist = d;
        best = anchors[i]!;
      }
    }
    if (bestDist <= 65) return best;
  }
  // Dynamically add new column anchor if none within tolerance
  const created: ColumnAnchor = {
    colIndex: anchors.length,
    header: `Col ${anchors.length + 1}`,
    xCenter: cx,
  };
  anchors.push(created);
  anchors.sort((a, b) => a.xCenter - b.xCenter);
  anchors.forEach((a, idx) => {
    a.colIndex = idx;
  });
  return created;
}

export async function extractPdfFinancials(
  pdfBytes: Uint8Array,
  pdfjs: PdfJsModuleLike,
  opts?: {
    fileName?: string;
    locale?: NumberLocale;
    roundingMode?: RoundingMode;
  },
): Promise<PdfExtractionResult> {
  const fileName = opts?.fileName ?? "document.pdf";
  const sha256Hex = await sha256HexBytes(pdfBytes);
  const roundingMode = opts?.roundingMode ?? "half-away-from-zero";
  const warnings: string[] = [];

  const bytesCopy = new Uint8Array(pdfBytes.byteLength);
  bytesCopy.set(pdfBytes);

  const loadingTask = pdfjs.getDocument({
    data: bytesCopy,
    useSystemFonts: true,
    isEvalSupported: false,
  });
  const doc = await loadingTask.promise;

  const pageCount = doc.numPages;
  const pagesToRead = Math.min(pageCount, MAX_PDF_PAGES);
  if (pageCount > MAX_PDF_PAGES) {
    warnings.push(`PDF has ${pageCount} pages; capped extraction at first ${MAX_PDF_PAGES} pages.`);
  }

  const scannedPages: number[] = [];
  const brokenCmapPages: number[] = [];
  const pageDataList: Array<{
    pageNum: number;
    width: number;
    height: number;
    lines: VisualLine[];
    hLines: HorizontalRuleLine[];
  }> = [];
  const allTokenTexts: string[] = [];

  try {
    for (let pageNum = 1; pageNum <= pagesToRead; pageNum++) {
      const page = await doc.getPage(pageNum);
      const viewport = page.getViewport({ scale: 1.0 });
      const textContent = await page.getTextContent();
      const opList = await page.getOperatorList();

      const glyphs: PositionedGlyph[] = [];
      let nonWsChars = 0;
      let badChars = 0;

      for (const rawItem of textContent.items) {
        const str = rawItem.str ?? "";
        if (!str.trim()) continue;
        for (const ch of str) {
          if (!/\s/.test(ch)) {
            nonWsChars++;
            const code = ch.charCodeAt(0);
            if (code === 0xfffd || (code >= 0xe000 && code <= 0xf8ff)) badChars++;
          }
        }
        allTokenTexts.push(str);

        const tf = rawItem.transform ?? [1, 0, 0, 1, 0, 0];
        const m = pdfjs.Util.transform(viewport.transform, tf);
        const fontSize = Math.max(4, Math.hypot(m[2]!, m[3]!));
        const width = Math.max(2, rawItem.width ?? str.length * fontSize * 0.52);
        const baselineY = m[5]!;
        const x = m[4]!;
        const y = baselineY - fontSize * 0.85;

        glyphs.push({
          str,
          x,
          y,
          baselineY,
          w: width,
          h: fontSize * 1.1,
          fontSize,
        });
      }

      if (nonWsChars < 10) {
        scannedPages.push(pageNum);
      } else if (badChars / nonWsChars > 0.25) {
        brokenCmapPages.push(pageNum);
      }

      const hLines = extractHorizontalLines(opList, viewport.transform, pdfjs.OPS, pdfjs.Util);
      const lines = buildVisualLines(glyphs);
      pageDataList.push({
        pageNum,
        width: viewport.width,
        height: viewport.height,
        lines,
        hLines,
      });
    }
  } finally {
    if (doc.destroy) {
      try {
        await doc.destroy();
      } catch {
        /* ignore */
      }
    }
  }

  if (brokenCmapPages.length > 0) {
    warnings.push(
      `Broken ToUnicode CMap / garbled glyphs detected on page(s) ${brokenCmapPages.join(", ")}.`,
    );
  }

  const detectedLocale: "US" | "EU" =
    opts?.locale === "US" || opts?.locale === "EU"
      ? opts.locale
      : detectDocumentLocale(allTokenTexts);

  const tables: PdfExtractedTable[] = [];
  const narrativeClaims: PdfNarrativeClaim[] = [];
  const allNumericCells: PdfNumericCell[] = [];
  let cellSeq = 1;
  let tableSeq = 1;
  let claimSeq = 1;

  const CLAIM_PATTERNS: Array<{ concept: string; re: RegExp }> = [
    { concept: "Annual Recurring Revenue (ARR)", re: /\b(?:ending\s+)?arr\b/i },
    { concept: "Gross Margin", re: /\bgross\s+margin\b/i },
    { concept: "Net Dollar Retention (NRR)", re: /\b(?:nrr|ndr|net\s+dollar\s+retention|net\s+revenue\s+retention)\b/i },
    { concept: "Ending Cash", re: /\b(?:ending\s+cash|cash\s+balance|cash\s+and\s+cash\s+equivalents)\b/i },
    { concept: "Total Revenue", re: /\b(?:total\s+revenue|q[1-4]\s+revenue|fy\d{2,4}\s+revenue)\b/i },
  ];

  const INLINE_NUM_RE = /(?:\(?[$€£¥]\s*[\d.,]+(?:\s*(?:MM|[KMBT]))?\)?|\(?[\d.,]+%\)?)/gi;

  for (const pd of pageDataList) {
    let currentBannerScale = 1n;
    let currentBannerText: string | undefined;
    let currentTitle = `Page ${pd.pageNum} Financial Table`;
    let currentColumnAnchors: ColumnAnchor[] = [];
    let currentRows: PdfTableRow[] = [];
    let pendingWrappedLabel: { text: string; y: number; fontSize: number } | null = null;

    const flushTable = () => {
      if (currentRows.length >= 2) {
        tables.push({
          id: `TBL-${tableSeq++}`,
          page: pd.pageNum,
          title: currentTitle,
          bannerScale: currentBannerScale,
          bannerText: currentBannerText,
          headers: currentColumnAnchors.map((a) => a.header),
          rows: [...currentRows],
        });
      }
      currentRows = [];
      // RT-15: Reset column anchors when table ends so post-table narrative callouts are NOT swallowed!
      currentColumnAnchors = [];
      pendingWrappedLabel = null;
    };

    for (let li = 0; li < pd.lines.length; li++) {
      const line = pd.lines[li]!;
      const text = line.fullText;
      const nextLine = pd.lines[li + 1];

      // Vertical gap > 28pt after a completed table breaks into a new section cleanly
      if (currentRows.length >= 2) {
        const lastRowLine = pd.lines[li - 1];
        if (lastRowLine && line.y - lastRowLine.y > 32 && currentRows[currentRows.length - 1]!.isTotal) {
          flushTable();
        }
      }

      const detectedScale = detectScaleBanner(text);
      if (detectedScale > 1n && line.tokens.length <= 3) {
        if (currentRows.length > 0) flushTable();
        currentBannerScale = detectedScale;
        currentBannerText = text;
        pendingWrappedLabel = null;
        continue;
      }

      // Narrative KPI callouts (outside active table column headers — RT-15!)
      const matchedClaimPattern = CLAIM_PATTERNS.find((cp) => cp.re.test(text));
      if (currentRows.length === 0 && currentColumnAnchors.length === 0 && matchedClaimPattern) {
        INLINE_NUM_RE.lastIndex = 0;
        const inlineMatch = INLINE_NUM_RE.exec(text);
        if (inlineMatch) {
          const numRaw = inlineMatch[0]!;
          const parsed = parseFinancialNumber(numRaw, {
            locale: detectedLocale,
            bannerScale: 1n,
            roundingMode,
          });
          if (parsed) {
            const hostTok =
              line.tokens.find((t) => t.text.includes(numRaw)) ?? line.tokens[line.tokens.length - 1]!;
            const idxInTok = hostTok.text.indexOf(numRaw);
            const tokLen = Math.max(1, hostTok.text.length);
            const subX = idxInTok >= 0 ? hostTok.x + (idxInTok / tokLen) * hostTok.w : hostTok.x;
            const subW = idxInTok >= 0 ? Math.max(18, (numRaw.length / tokLen) * hostTok.w) : hostTok.w;

            narrativeClaims.push({
              id: `CLM-${claimSeq++}`,
              page: pd.pageNum,
              label: matchedClaimPattern.concept,
              contextSnippet: text,
              rawText: numRaw,
              parsed,
              bbox: {
                page: pd.pageNum,
                x: subX,
                y: hostTok.y,
                w: subW,
                h: hostTok.h,
                pageWidth: pd.width,
                pageHeight: pd.height,
              },
            });
            pendingWrappedLabel = null;
            continue;
          }
        }
      }

      const numericTokensOnLine: Array<{
        tok: VisualLine["tokens"][number];
        idx: number;
      }> = [];
      for (let ti = 0; ti < line.tokens.length; ti++) {
        const t = line.tokens[ti]!;
        const p = parseFinancialNumber(t.text, {
          locale: detectedLocale,
          bannerScale: 1n,
          roundingMode,
          rejectBareFootnote: true,
        });
        if (p) numericTokensOnLine.push({ tok: t, idx: ti });
      }

      if (numericTokensOnLine.length === 0) {
        const periodTokens = line.tokens.filter((t) =>
          /^(?:Q[1-4]|FY\s*'?\d{2,4}|20\d{2}|H[12]\s*20\d{2}|Actual|Budget|Current|Prior|YTD)/i.test(t.text),
        );
        if (periodTokens.length >= 1 && line.tokens.length >= 2) {
          // RT-03: Build spatial column anchors directly from period header x-centers!
          currentColumnAnchors = periodTokens
            .map((pt, idx) => ({
              colIndex: idx,
              header: pt.text,
              xCenter: pt.x + pt.w / 2,
            }))
            .sort((a, b) => a.xCenter - b.xCenter);
          currentColumnAnchors.forEach((a, idx) => {
            a.colIndex = idx;
          });
          pendingWrappedLabel = null;
        } else if (
          currentColumnAnchors.length > 0 &&
          line.tokens.length === 1 &&
          line.tokens[0]!.x < 220 &&
          nextLine &&
          nextLine.y - line.y <= line.fontSize * 1.8
        ) {
          // RT-15: Wrapped multi-line row label continuation!
          pendingWrappedLabel = { text: line.tokens[0]!.text, y: line.y, fontSize: line.fontSize };
        } else if (text.length >= 4 && text.length <= 72 && !text.startsWith("Note:")) {
          if (currentRows.length >= 2) flushTable();
          currentTitle = text;
          const inlineScale = detectScaleBanner(text);
          if (inlineScale > 1n) {
            currentBannerScale = inlineScale;
            currentBannerText = text;
          }
          pendingWrappedLabel = null;
        }
        continue;
      }

      const firstNumIdx = numericTokensOnLine[0]!.idx;
      const labelTokens = line.tokens.slice(0, firstNumIdx);
      let rowLabel = labelTokens.map((t) => t.text).join(" ").trim();
      // RT-15: Stitch preceding wrapped label line if close vertically!
      if (pendingWrappedLabel && line.y - pendingWrappedLabel.y <= pendingWrappedLabel.fontSize * 2.0) {
        rowLabel = rowLabel ? `${pendingWrappedLabel.text} ${rowLabel}` : pendingWrappedLabel.text;
      }
      pendingWrappedLabel = null;
      if (!rowLabel) rowLabel = `Row ${currentRows.length + 1}`;

      const rowScaleOverride = detectRowScaleOverride(rowLabel);
      const effectiveScale = rowScaleOverride ?? currentBannerScale;

      const rowBottom = Math.max(...line.tokens.map((t) => t.y + t.h));
      const rowXMin = numericTokensOnLine[0]!.tok.x;
      const rowXMax =
        numericTokensOnLine[numericTokensOnLine.length - 1]!.tok.x +
        numericTokensOnLine[numericTokensOnLine.length - 1]!.tok.w;
      const rawUnderline = detectUnderlineBelow(pd.hLines, rowBottom, rowXMin, rowXMax);

      // RT-01: A single rule sitting immediately ABOVE a `Total`/`Subtotal` row is that total row's TOP border,
      // NOT an underline making the last detail row above it a subtotal!
      const nextLineIsTotalOrSubtotal =
        nextLine !== undefined &&
        (TOTAL_KEYWORD_RE.test(nextLine.fullText) || SUBTOTAL_KEYWORD_RE.test(nextLine.fullText));
      const selfIsTotalKeyword = TOTAL_KEYWORD_RE.test(rowLabel);
      const selfIsSubtotalKeyword = SUBTOTAL_KEYWORD_RE.test(rowLabel);

      const underlineKind: "none" | "single" | "double" =
        rawUnderline === "single" && nextLineIsTotalOrSubtotal && !selfIsTotalKeyword && !selfIsSubtotalKeyword
          ? "none"
          : rawUnderline;

      const isTotal = underlineKind === "double" || selfIsTotalKeyword;
      const isSubtotal = !isTotal && (underlineKind === "single" || selfIsSubtotalKeyword);

      const rowCells: PdfNumericCell[] = [];
      for (const { tok } of numericTokensOnLine) {
        const parsed = parseFinancialNumber(tok.text, {
          locale: detectedLocale,
          bannerScale: effectiveScale,
          roundingMode,
        });
        if (!parsed) continue;

        const hasExplicitSuffix = /[kmbt%]$/i.test(tok.text.trim()) || /mm$/i.test(tok.text.trim());
        const scaleSource: PdfNumericCell["scaleSource"] = hasExplicitSuffix
          ? "suffix"
          : rowScaleOverride !== undefined
            ? "row_override"
            : currentBannerScale > 1n
              ? "banner"
              : "none";

        // RT-03: Assign column by x-coordinate anchor (never dense positional index!)
        const anchor = assignColumnAnchor(tok, currentColumnAnchors);

        const cell: PdfNumericCell = {
          id: `PCELL-${cellSeq++}`,
          page: pd.pageNum,
          rowIndex: currentRows.length,
          colIndex: anchor.colIndex,
          rowLabel,
          colHeader: anchor.header,
          rawText: tok.text,
          parsed,
          bbox: {
            page: pd.pageNum,
            x: tok.x,
            y: tok.y,
            w: tok.w,
            h: tok.h,
            pageWidth: pd.width,
            pageHeight: pd.height,
          },
          appliedScale: parsed.scaleMultiplier,
          scaleSource,
          isSubtotal,
          isTotal,
          underlineKind,
          extractionConfidence: scaleSource === "banner" ? "ASSUMED_UNIT" : "EXACT",
        };
        rowCells.push(cell);
        allNumericCells.push(cell);
      }

      if (rowCells.length > 0) {
        currentRows.push({
          rowIndex: currentRows.length,
          label: rowLabel,
          labelBBox: labelTokens[0]
            ? {
                page: pd.pageNum,
                x: labelTokens[0].x,
                y: labelTokens[0].y,
                w:
                  labelTokens[labelTokens.length - 1]!.x +
                  labelTokens[labelTokens.length - 1]!.w -
                  labelTokens[0].x,
                h: labelTokens[0].h,
                pageWidth: pd.width,
                pageHeight: pd.height,
              }
            : undefined,
          isSubtotal,
          isTotal,
          underlineKind,
          rowScaleOverride,
          cells: rowCells,
        });
      }
    }

    flushTable();
  }

  return {
    fileName,
    sha256Hex,
    pageCount,
    isScannedOrLowText: scannedPages.length > 0,
    scannedPages,
    brokenCmapPages,
    detectedLocale,
    tables,
    narrativeClaims,
    allNumericCells,
    warnings,
  };
}

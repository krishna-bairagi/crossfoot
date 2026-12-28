/**
 * Real `pdf-lib` Tickmarked PDF & Executive Exception Memo Exporter!
 *
 * Hardened against RT-07:
 *  - Exact inverse coordinate transform from canonical rotated top-left CropBox viewport space
 *    back into raw PDF user space for ALL page rotations (`0°`, `90°`, `180°`, `270°`) AND non-zero
 *    `CropBox` offsets `(cx, cy)`!
 */

import { PDFDocument, StandardFonts, degrees, rgb } from "pdf-lib";
import { formatMicroMoney, type CrossfootReport, type PdfBBox } from "@crossfoot/core";

function sanitizePdfAscii(text: string): string {
  return text
    .replace(/✓/g, "[OK]")
    .replace(/∋/g, "contains")
    .replace(/≠/g, "!=")
    .replace(/≥/g, ">=")
    .replace(/≤/g, "<=")
    .replace(/Δ/g, "Delta")
    .replace(/−|–|—/g, "-")
    .replace(/↔/g, "<->")
    .replace(/×/g, "x")
    .replace(/€/g, "EUR ")
    .replace(/[^\x20-\x7E]/g, " ");
}

/**
 * Inverse map canonical top-left CropBox viewport rectangle `(vx, vy, vw, vh)`
 * into raw PDF page user space `(pdfX, pdfY, pdfW, pdfH, textAngle)` (RT-07!).
 */
export function mapViewportBoxToPdfUserSpace(
  b: PdfBBox,
  cropBox: { x: number; y: number; width: number; height: number },
  rotationDeg: number,
): { pdfX: number; pdfY: number; pdfW: number; pdfH: number; textX: number; textY: number; textAngle: number } {
  const rot = ((rotationDeg % 360) + 360) % 360;
  const vx1 = Math.max(0, b.x - 3);
  const vy1 = Math.max(0, b.y - 2);
  const vx2 = vx1 + Math.max(12, b.w + 6);
  const vy2 = vy1 + Math.max(10, b.h + 4);

  const cx = cropBox.x;
  const cy = cropBox.y;
  const cw = cropBox.width;
  const ch = cropBox.height;

  // Map a viewport top-left point (vx, vy) to unrotated PDF bottom-left user-space point (ux, uy)
  const vpToUser = (vx: number, vy: number): [number, number] => {
    if (rot === 90) {
      // Page rotated 90° CW: viewport width = ch, viewport height = cw
      return [cx + vy, cy + vx];
    }
    if (rot === 180) {
      return [cx + (cw - vx), cy + vy];
    }
    if (rot === 270) {
      return [cx + (cw - vy), cy + (ch - vx)];
    }
    // 0° standard
    return [cx + vx, cy + (ch - vy)];
  };

  const corners = [
    vpToUser(vx1, vy1),
    vpToUser(vx2, vy1),
    vpToUser(vx2, vy2),
    vpToUser(vx1, vy2),
  ];
  const minX = Math.min(...corners.map((c) => c[0]));
  const maxX = Math.max(...corners.map((c) => c[0]));
  const minY = Math.min(...corners.map((c) => c[1]));
  const maxY = Math.max(...corners.map((c) => c[1]));

  const [tx, ty] = vpToUser(vx2 + 3, vy2 - 2);
  return {
    pdfX: minX,
    pdfY: minY,
    pdfW: Math.max(6, maxX - minX),
    pdfH: Math.max(6, maxY - minY),
    textX: tx,
    textY: ty,
    textAngle: rot,
  };
}

export async function exportTickmarkedPdf(
  originalPdfBytes: Uint8Array,
  report: CrossfootReport,
): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.load(originalPdfBytes);
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const pages = pdfDoc.getPages();

  for (const t of report.tieOuts) {
    const page = pages[t.pdfPage - 1];
    if (!page) continue;

    const cropBox = page.getCropBox();
    const rot = page.getRotation().angle;
    const mapped = mapViewportBoxToPdfUserSpace(t.pdfBBox, cropBox, rot);

    const color =
      t.severity === "RED"
        ? rgb(0.86, 0.15, 0.15)
        : t.severity === "AMBER"
          ? rgb(0.85, 0.47, 0.02)
          : rgb(0.02, 0.59, 0.41);

    page.drawRectangle({
      x: mapped.pdfX,
      y: mapped.pdfY,
      width: mapped.pdfW,
      height: mapped.pdfH,
      borderColor: color,
      borderWidth: t.severity === "RED" ? 1.6 : 1.0,
      color,
      opacity: t.severity === "RED" ? 0.12 : 0.08,
    });

    const tag = t.severity === "RED" ? `${t.id} BREAK` : t.severity === "AMBER" ? `${t.id} REV` : `${t.id} OK`;
    page.drawText(sanitizePdfAscii(tag), {
      x: mapped.textX,
      y: mapped.textY,
      size: 6.5,
      font: fontBold,
      color,
      rotate: mapped.textAngle ? degrees(mapped.textAngle) : undefined,
    });
  }

  let memoPage = pdfDoc.addPage([612, 792]);
  let cursorY = 748;

  const drawLine = (
    text: string,
    opts?: { bold?: boolean; size?: number; color?: ReturnType<typeof rgb>; indent?: number },
  ) => {
    if (cursorY < 60) {
      memoPage = pdfDoc.addPage([612, 792]);
      cursorY = 748;
    }
    const size = opts?.size ?? 9;
    memoPage.drawText(sanitizePdfAscii(text).slice(0, 108), {
      x: 42 + (opts?.indent ?? 0),
      y: cursorY,
      size,
      font: opts?.bold ? fontBold : font,
      color: opts?.color ?? rgb(0.08, 0.12, 0.2),
    });
    cursorY -= size + 5;
  };

  drawLine("CROSSFOOT — EXECUTIVE TIE-OUT EXCEPTION MEMO", { bold: true, size: 14, color: rgb(0.11, 0.25, 0.68) });
  drawLine(
    `PDF: ${report.pdfFileName} (${report.pdfSha256Hex.slice(0, 12)})  |  Model: ${report.xlsxFileName} (${report.xlsxSha256Hex.slice(0, 12)})`,
    { size: 8, color: rgb(0.35, 0.42, 0.5) },
  );
  drawLine(
    `Rounding: ${report.roundingMode}  |  Red Breaks: ${report.summary.redBreaks}  |  Amber Reviews: ${report.summary.amberReviews}  |  Verified: ${report.summary.greenVerified}  |  Material Variance: ${formatMicroMoney(report.summary.totalMaterialVarianceMicro)}`,
    { bold: true, size: 9, color: rgb(0.15, 0.18, 0.24) },
  );
  cursorY -= 8;

  drawLine("1. Cross-Document Tie-Out Findings", { bold: true, size: 11 });
  for (const t of report.tieOuts) {
    const col =
      t.severity === "RED"
        ? rgb(0.75, 0.1, 0.1)
        : t.severity === "AMBER"
          ? rgb(0.7, 0.38, 0.02)
          : rgb(0.02, 0.48, 0.32);
    const ref = t.excelSheet && t.excelAddress ? `${t.excelSheet}!${t.excelAddress}` : "UNMATCHED";
    drawLine(`[${t.severity}] ${t.id} | p.${t.pdfPage} ${t.label} (${t.pdfRaw}) <-> ${ref}`, {
      bold: t.severity === "RED",
      size: 8.5,
      color: col,
      indent: 6,
    });
    drawLine(`    ${t.proofSummary}`, { size: 8, color: rgb(0.28, 0.33, 0.4), indent: 12 });
  }

  if (report.footingChecks.length > 0) {
    cursorY -= 6;
    drawLine("2. Internal PDF Footing & Accounting Identity Checks", { bold: true, size: 11 });
    for (const f of report.footingChecks) {
      drawLine(`[${f.severity}] ${f.title}: ${f.proofSummary}`, {
        bold: f.severity === "RED",
        size: 8.5,
        color: f.severity === "RED" ? rgb(0.75, 0.1, 0.1) : rgb(0.02, 0.48, 0.32),
        indent: 6,
      });
    }
  }

  if (report.xlsxFindings.length > 0) {
    cursorY -= 6;
    drawLine("3. Excel Formula AST Structural Findings", { bold: true, size: 11 });
    for (const x of report.xlsxFindings) {
      drawLine(`[${x.severity}] ${x.title} — ${x.detail}`, {
        bold: true,
        size: 8.5,
        color: rgb(0.75, 0.1, 0.1),
        indent: 6,
      });
    }
  }

  cursorY -= 12;
  drawLine(
    "Automated mathematical tie-out — not a GAAP audit opinion or attestation. Generated 100% locally in-browser by Crossfoot.",
    { size: 7.5, color: rgb(0.45, 0.5, 0.58) },
  );

  return new Uint8Array(await pdfDoc.save());
}

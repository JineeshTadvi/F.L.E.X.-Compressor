import * as pdfjsLib from "pdfjs-dist";
import {
  AlignmentType,
  BorderStyle,
  Document,
  ImageRun,
  Packer,
  PageOrientation,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";

const PT_TO_DXA = 20;

function detectAlignment(minX, maxX, pageWidthPt, marginPt) {
  const usableWidth = Math.max(1, pageWidthPt - marginPt * 2);
  const center = (minX + maxX) / 2;
  const pageCenter = pageWidthPt / 2;
  if (Math.abs(center - pageCenter) < usableWidth * 0.08 && maxX - minX < usableWidth * 0.85) {
    return AlignmentType.CENTER;
  }
  if (maxX > pageWidthPt - marginPt - usableWidth * 0.05 && minX > marginPt + usableWidth * 0.35) {
    return AlignmentType.RIGHT;
  }
  return AlignmentType.LEFT;
}

function groupItemsIntoLines(items, viewport) {
  const mapped = [];
  for (const it of items) {
    if (!it || typeof it.str !== "string") continue;
    const raw = it.str;
    if (!raw.trim()) continue;
    const tx = pdfjsLib.Util.transform(viewport.transform, it.transform);
    const fontHeight = Math.hypot(tx[2], tx[3]) || Math.abs(it.height) || 10;
    const x = tx[4];
    const y = tx[5];
    const w = Math.max(0, (it.width || 0) * (viewport.scale || 1));
    const fontName = String(it.fontName || "").toLowerCase();
    mapped.push({
      str: raw,
      x,
      y,
      w,
      fontSizePt: Math.max(6, Math.round(fontHeight * 10) / 10),
      bold: /bold|black|heavy|semibold|demi/.test(fontName),
      italic: /italic|oblique/.test(fontName),
    });
  }

  mapped.sort((a, b) => (Math.abs(a.y - b.y) > 4 ? a.y - b.y : a.x - b.x));

  const lines = [];
  for (const item of mapped) {
    let targetLine = null;
    for (let i = lines.length - 1; i >= 0; i--) {
      const line = lines[i];
      const tol = Math.max(3.5, Math.min(line.avgFontSize * 0.45, 8));
      if (Math.abs(line.y - item.y) <= tol) {
        targetLine = line;
        break;
      }
      if (item.y - line.y > 24) break;
    }

    if (!targetLine) {
      lines.push({
        y: item.y,
        avgFontSize: item.fontSizePt,
        items: [item],
      });
    } else {
      targetLine.items.push(item);
      targetLine.items.sort((a, b) => a.x - b.x);
      targetLine.avgFontSize =
        targetLine.items.reduce((acc, cur) => acc + cur.fontSizePt, 0) / targetLine.items.length;
    }
  }

  return lines.map((line) => {
    const minX = Math.min(...line.items.map((i) => i.x));
    const maxX = Math.max(...line.items.map((i) => i.x + i.w));
    const runs = [];
    for (const seg of line.items) {
      const prev = runs[runs.length - 1];
      const gap = prev ? seg.x - prev._endX : 0;
      const needsSpace =
        prev &&
        !prev.text.endsWith(" ") &&
        !seg.str.startsWith(" ") &&
        gap > Math.max(1.5, seg.fontSizePt * 0.18);
      const textToAdd = (needsSpace ? " " : "") + seg.str;
      if (
        prev &&
        prev.bold === seg.bold &&
        prev.italic === seg.italic &&
        Math.abs(prev.fontSizePt - seg.fontSizePt) < 0.8
      ) {
        prev.text += textToAdd;
        prev._endX = Math.max(prev._endX, seg.x + seg.w);
      } else {
        runs.push({
          text: textToAdd,
          bold: seg.bold,
          italic: seg.italic,
          fontSizePt: seg.fontSizePt,
          _endX: seg.x + seg.w,
        });
      }
    }
    return {
      y: line.y,
      minX,
      maxX,
      fontSizePt: line.avgFontSize,
      runs,
    };
  });
}

function buildRuns(lineRuns) {
  return lineRuns.map(
    (r) =>
      new TextRun({
        text: r.text,
        bold: r.bold,
        italics: r.italic,
        size: Math.max(12, Math.round(r.fontSizePt * 2)),
      })
  );
}

function isTabularRow(line, nextLine) {
  if (!line || !nextLine) return false;
  if (line.runs.length < 2 || nextLine.runs.length < 2) return false;
  return Math.abs(nextLine.y - line.y) < Math.max(28, line.fontSizePt * 2.4);
}

async function extractPageImages(page, contentWidthPt) {
  const images = [];
  try {
    const ops = await page.getOperatorList();
    if (!ops || !Array.isArray(ops.fnArray)) return images;
    const seen = new Set();

    for (let idx = 0; idx < ops.fnArray.length; idx++) {
      const fn = ops.fnArray[idx];
      if (
        fn !== pdfjsLib.OPS.paintImageXObject &&
        fn !== pdfjsLib.OPS.paintInlineImageXObject
      ) {
        continue;
      }
      const arg = ops.argsArray?.[idx]?.[0];
      if (!arg || seen.has(arg)) continue;
      seen.add(arg);

      const imgObj = await new Promise((resolve) => {
        try {
          if (page.objs?.has?.(arg)) {
            page.objs.get(arg, (obj) => resolve(obj));
          } else {
            resolve(null);
          }
        } catch {
          resolve(null);
        }
      });

      if (!imgObj || !imgObj.width || !imgObj.height) continue;

      const canvas = document.createElement("canvas");
      canvas.width = imgObj.width;
      canvas.height = imgObj.height;
      const ctx = canvas.getContext("2d");

      if (imgObj.bitmap) {
        ctx.drawImage(imgObj.bitmap, 0, 0);
      } else if (imgObj.data) {
        const imgData = ctx.createImageData(imgObj.width, imgObj.height);
        const src = imgObj.data;
        const dst = imgData.data;
        if (src.length === dst.length) {
          dst.set(src);
        } else {
          // Convert RGB (3 bytes/px) to RGBA (4 bytes/px)
          let j = 0;
          for (let k = 0; k < src.length && j < dst.length; k += 3) {
            dst[j++] = src[k];
            dst[j++] = src[k + 1];
            dst[j++] = src[k + 2];
            dst[j++] = 255;
          }
        }
        ctx.putImageData(imgData, 0, 0);
      } else {
        continue;
      }

      const dataUrl = canvas.toDataURL("image/png");
      const b64 = dataUrl.split(",")[1] || "";
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let b = 0; b < bin.length; b++) bytes[b] = bin.charCodeAt(b);

      const maxW = Math.min(contentWidthPt, 320);
      const scale = Math.min(1, maxW / Math.max(1, imgObj.width));
      images.push({
        bytes,
        width: Math.max(36, Math.round(imgObj.width * scale)),
        height: Math.max(24, Math.round(imgObj.height * scale)),
      });
    }
  } catch {
    // Fallback gracefully if an image object cannot be read directly
  }
  return images;
}

export async function convertPdfBufferToDocxBytes(pdfArrayBuffer, onProgress) {
  const copy =
    pdfArrayBuffer instanceof Uint8Array
      ? pdfArrayBuffer.slice()
      : new Uint8Array(pdfArrayBuffer).slice();
  const loadingTask = pdfjsLib.getDocument({ data: copy });
  const pdfDoc = await loadingTask.promise;
  const numPages = pdfDoc.numPages;
  const sections = [];

  for (let pageNum = 1; pageNum <= numPages; pageNum++) {
    if (typeof onProgress === "function") {
      onProgress(Math.round(((pageNum - 1) / Math.max(1, numPages)) * 85) + 5);
    }

    const page = await pdfDoc.getPage(pageNum);
    const baseViewport = page.getViewport({ scale: 1.0 });
    const pageWidthPt = baseViewport.width;
    const pageHeightPt = baseViewport.height;
    const isLandscape = pageWidthPt > pageHeightPt;

    const marginPt = 36;
    const marginDxa = marginPt * PT_TO_DXA;
    const contentWidthPt = Math.max(120, pageWidthPt - marginPt * 2);

    const textContent = await page.getTextContent();
    const lines = groupItemsIntoLines(textContent.items || [], baseViewport);

    const children = [];
    let i = 0;
    let prevY = null;

    while (i < lines.length) {
      if (
        i + 1 < lines.length &&
        lines[i].runs.length >= 2 &&
        lines[i + 1].runs.length >= 2 &&
        isTabularRow(lines[i], lines[i + 1])
      ) {
        const tableRows = [];
        const colCount = Math.max(lines[i].runs.length, lines[i + 1].runs.length);
        const cellWidthDxa = Math.floor((contentWidthPt * PT_TO_DXA) / colCount);

        while (i < lines.length && lines[i].runs.length >= 2) {
          const rowLines = lines[i].runs;
          const cells = [];
          for (let c = 0; c < colCount; c++) {
            const runObj = rowLines[c];
            cells.push(
              new TableCell({
                width: { size: cellWidthDxa, type: WidthType.DXA },
                children: [
                  new Paragraph({
                    children: runObj
                      ? [
                          new TextRun({
                            text: runObj.text.trim(),
                            bold: runObj.bold,
                            italics: runObj.italic,
                            size: Math.max(12, Math.round(runObj.fontSizePt * 2)),
                          }),
                        ]
                      : [new TextRun("")],
                  }),
                ],
              })
            );
          }
          tableRows.push(new TableRow({ children: cells }));
          if (i + 1 < lines.length && !isTabularRow(lines[i], lines[i + 1])) {
            i++;
            break;
          }
          i++;
        }

        children.push(
          new Table({
            width: { size: contentWidthPt * PT_TO_DXA, type: WidthType.DXA },
            borders: {
              top: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
              bottom: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
              left: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
              right: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
              insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: "E2E8F0" },
              insideVertical: { style: BorderStyle.SINGLE, size: 4, color: "E2E8F0" },
            },
            rows: tableRows,
          })
        );
        prevY = lines[Math.min(i - 1, lines.length - 1)]?.y ?? prevY;
        continue;
      }

      const line = lines[i];
      const spacingBeforePt =
        prevY !== null ? Math.max(0, Math.min(24, (line.y - prevY - line.fontSizePt) * 0.6)) : 0;

      children.push(
        new Paragraph({
          alignment: detectAlignment(line.minX, line.maxX, pageWidthPt, marginPt),
          spacing: {
            before: Math.round(spacingBeforePt * PT_TO_DXA),
            after: Math.round(Math.max(2, line.fontSizePt * 0.25) * PT_TO_DXA),
          },
          children: buildRuns(line.runs),
        })
      );
      prevY = line.y;
      i++;
    }

    const pageImages = await extractPageImages(page, contentWidthPt);
    for (const img of pageImages) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 100, after: 100 },
          children: [
            new ImageRun({
              type: "png",
              data: img.bytes,
              transformation: { width: img.width, height: img.height },
            }),
          ],
        })
      );
    }

    if (children.length === 0) {
      children.push(new Paragraph({ children: [new TextRun("")] }));
    }

    sections.push({
      properties: {
        page: {
          size: {
            width: Math.max(1440, Math.round(pageWidthPt * PT_TO_DXA)),
            height: Math.max(1440, Math.round(pageHeightPt * PT_TO_DXA)),
            orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
          },
          margin: {
            top: marginDxa,
            right: marginDxa,
            bottom: marginDxa,
            left: marginDxa,
          },
        },
      },
      children,
    });
  }

  const doc = new Document({ sections });
  const blob = await Packer.toBlob(doc);
  if (typeof onProgress === "function") {
    onProgress(98);
  }
  const buf = await blob.arrayBuffer();
  return new Uint8Array(buf);
}
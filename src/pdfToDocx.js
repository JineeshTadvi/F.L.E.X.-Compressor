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

function clamp(num, min, max) {
  return Math.max(min, Math.min(max, num));
}

function cleanXmlText(input) {
  return String(input || "")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "")
    .replace(/\u00A0/g, " ");
}

function rgbToHex(r, g, b) {
  const toByte = (v) => {
    const n = v <= 1 ? Math.round(clamp(v, 0, 1) * 255) : Math.round(clamp(v, 0, 255));
    return n.toString(16).padStart(2, "0").toUpperCase();
  };
  return `${toByte(r)}${toByte(g)}${toByte(b)}`;
}

function cmykToHex(c, m, y, k) {
  const cc = clamp(c <= 1 ? c : c / 100, 0, 1);
  const mm = clamp(m <= 1 ? m : m / 100, 0, 1);
  const yy = clamp(y <= 1 ? y : y / 100, 0, 1);
  const kk = clamp(k <= 1 ? k : k / 100, 0, 1);
  const r = (1 - cc) * (1 - kk);
  const g = (1 - mm) * (1 - kk);
  const b = (1 - yy) * (1 - kk);
  return rgbToHex(r, g, b);
}

async function extractPageFillColors(page) {
  // Map operator index -> hex color when fill color operators appear in page stream
  const colorMap = new Map();
  let currentHex = "111827";
  try {
    const ops = await page.getOperatorList();
    if (!ops || !Array.isArray(ops.fnArray)) return colorMap;
    for (let i = 0; i < ops.fnArray.length; i++) {
      const fn = ops.fnArray[i];
      const args = ops.argsArray?.[i] || [];
      if (fn === pdfjsLib.OPS.setFillRGBColor && args.length >= 3) {
        currentHex = rgbToHex(args[0], args[1], args[2]);
      } else if (fn === pdfjsLib.OPS.setFillGray && args.length >= 1) {
        currentHex = rgbToHex(args[0], args[0], args[0]);
      } else if (fn === pdfjsLib.OPS.setFillCMYKColor && args.length >= 4) {
        currentHex = cmykToHex(args[0], args[1], args[2], args[3]);
      } else if (fn === pdfjsLib.OPS.showText || fn === pdfjsLib.OPS.showSpacedText) {
        colorMap.set(i, currentHex);
      }
    }
  } catch {
    // Fallback to default color if operator list unavailable
  }
  return colorMap;
}

function detectParagraphAlignment(minX, maxX, pageWidthPt, marginPt) {
  const usableWidth = Math.max(1, pageWidthPt - marginPt * 2);
  const spanWidth = Math.max(0, maxX - minX);
  const centerX = (minX + maxX) / 2;
  const pageCenterX = pageWidthPt / 2;

  if (spanWidth < usableWidth * 0.85 && Math.abs(centerX - pageCenterX) <= usableWidth * 0.08) {
    return AlignmentType.CENTER;
  }
  if (minX > marginPt + usableWidth * 0.35 && maxX >= pageWidthPt - marginPt - usableWidth * 0.06) {
    return AlignmentType.RIGHT;
  }
  return AlignmentType.LEFT;
}

function collectPositionedSpans(items, viewport, defaultColorHex = "111827") {
  const spans = [];
  for (const item of items || []) {
    if (!item || typeof item.str !== "string") continue;
    const text = cleanXmlText(item.str);
    if (!text.trim()) continue;

    const tx = pdfjsLib.Util.transform(viewport.transform, item.transform);
    const fontPt = clamp(
      Math.round((Math.hypot(tx[2], tx[3]) || Math.abs(item.height) || 10) * 10) / 10,
      6,
      72
    );
    const x = Number.isFinite(tx[4]) ? tx[4] : 0;
    const y = Number.isFinite(tx[5]) ? tx[5] : 0;
    const widthPt = Math.max(2, Math.abs(item.width || 0) * (viewport.scale || 1));
    const fontName = String(item.fontName || "").toLowerCase();

    spans.push({
      text,
      x,
      endX: x + widthPt,
      y,
      widthPt,
      fontPt,
      colorHex: defaultColorHex,
      bold: /bold|black|heavy|semibold|demi/.test(fontName),
      italic: /italic|oblique/.test(fontName),
    });
  }

  spans.sort((a, b) => (Math.abs(a.y - b.y) > 3 ? a.y - b.y : a.x - b.x));
  return spans;
}

function groupSpansIntoLines(spans) {
  const lines = [];
  for (const span of spans) {
    let targetLine = null;
    for (let i = lines.length - 1; i >= 0; i--) {
      const ln = lines[i];
      const tol = clamp(Math.min(ln.avgFontPt * 0.4, 6), 2.5, 6);
      if (Math.abs(ln.y - span.y) <= tol) {
        targetLine = ln;
        break;
      }
      if (span.y - ln.y > 24) break;
    }

    if (!targetLine) {
      lines.push({
        y: span.y,
        avgFontPt: span.fontPt,
        spans: [span],
      });
    } else {
      targetLine.spans.push(span);
      targetLine.spans.sort((a, b) => a.x - b.x);
      targetLine.avgFontPt =
        targetLine.spans.reduce((acc, s) => acc + s.fontPt, 0) / targetLine.spans.length;
    }
  }
  return lines;
}

function splitLineIntoColumnCells(lineSpans) {
  const cells = [];
  for (const sp of lineSpans) {
    const prevCell = cells[cells.length - 1];
    const gap = prevCell ? sp.x - prevCell.maxX : 0;

    if (!prevCell || gap >= 22) {
      cells.push({
        minX: sp.x,
        maxX: sp.endX,
        fontPt: sp.fontPt,
        runs: [
          {
            text: sp.text,
            bold: sp.bold,
            italic: sp.italic,
            fontPt: sp.fontPt,
            colorHex: sp.colorHex,
            endX: sp.endX,
          },
        ],
      });
    } else {
      prevCell.maxX = Math.max(prevCell.maxX, sp.endX);
      prevCell.fontPt = Math.max(prevCell.fontPt, sp.fontPt);
      const lastRun = prevCell.runs[prevCell.runs.length - 1];
      const needsSpace =
        lastRun &&
        !lastRun.text.endsWith(" ") &&
        !sp.text.startsWith(" ") &&
        gap > Math.max(1.2, sp.fontPt * 0.16);
      const nextChunk = cleanXmlText((needsSpace ? " " : "") + sp.text);

      if (
        lastRun &&
        lastRun.bold === sp.bold &&
        lastRun.italic === sp.italic &&
        lastRun.colorHex === sp.colorHex &&
        Math.abs(lastRun.fontPt - sp.fontPt) < 0.8
      ) {
        lastRun.text = cleanXmlText(lastRun.text + nextChunk);
        lastRun.endX = Math.max(lastRun.endX, sp.endX);
      } else {
        prevCell.runs.push({
          text: nextChunk,
          bold: sp.bold,
          italic: sp.italic,
          fontPt: sp.fontPt,
          colorHex: sp.colorHex,
          endX: sp.endX,
        });
      }
    }
  }
  return cells;
}

function makeTextRuns(runs) {
  const valid = (runs || [])
    .map((r) => ({ ...r, text: cleanXmlText(r.text) }))
    .filter((r) => r.text.length > 0);
  if (valid.length === 0) {
    return [new TextRun({ text: " ", size: 20 })];
  }
  return valid.map(
    (r) =>
      new TextRun({
        text: r.text,
        bold: Boolean(r.bold),
        italics: Boolean(r.italic),
        color: r.colorHex || "111827",
        size: Math.max(12, Math.round(r.fontPt * 2)),
      })
  );
}

function computeTableColumnWidths(rows, contentWidthPt) {
  const colCount = Math.max(2, ...rows.map((r) => r.cells.length));
  const minByCol = Array.from({ length: colCount }, () => Infinity);
  const maxByCol = Array.from({ length: colCount }, () => -Infinity);

  for (const row of rows) {
    for (let c = 0; c < row.cells.length; c++) {
      const cell = row.cells[c];
      if (cell.minX < minByCol[c]) minByCol[c] = cell.minX;
      if (cell.maxX > maxByCol[c]) maxByCol[c] = cell.maxX;
    }
  }

  const rawWidths = [];
  for (let c = 0; c < colCount; c++) {
    const hasSpan =
      Number.isFinite(minByCol[c]) && Number.isFinite(maxByCol[c]) && maxByCol[c] > minByCol[c];
    rawWidths.push(hasSpan ? Math.max(36, maxByCol[c] - minByCol[c] + 10) : contentWidthPt / colCount);
  }

  const rawSum = rawWidths.reduce((a, b) => a + b, 0) || 1;
  const totalDxa = Math.max(1440, Math.round(contentWidthPt * PT_TO_DXA));
  const widthsDxa = rawWidths.map((w) => Math.max(480, Math.round((w / rawSum) * totalDxa)));

  const delta = totalDxa - widthsDxa.reduce((a, b) => a + b, 0);
  widthsDxa[widthsDxa.length - 1] = Math.max(480, widthsDxa[widthsDxa.length - 1] + delta);
  return widthsDxa;
}

async function extractPageImages(page, contentWidthPt) {
  const extracted = [];
  try {
    const ops = await page.getOperatorList();
    if (!ops || !Array.isArray(ops.fnArray)) return extracted;
    const seenKeys = new Set();

    for (let i = 0; i < ops.fnArray.length; i++) {
      const fn = ops.fnArray[i];
      if (
        fn !== pdfjsLib.OPS.paintImageXObject &&
        fn !== pdfjsLib.OPS.paintInlineImageXObject
      ) {
        continue;
      }
      const key = ops.argsArray?.[i]?.[0];
      if (!key || seenKeys.has(key)) continue;
      seenKeys.add(key);

      const obj = await new Promise((resolve) => {
        try {
          if (page.objs?.has?.(key)) {
            page.objs.get(key, (val) => resolve(val));
          } else {
            resolve(null);
          }
        } catch {
          resolve(null);
        }
      });

      if (!obj || !obj.width || !obj.height) continue;

      const canvas = document.createElement("canvas");
      canvas.width = Math.max(1, Math.round(obj.width));
      canvas.height = Math.max(1, Math.round(obj.height));
      const ctx = canvas.getContext("2d");

      if (obj.bitmap) {
        ctx.drawImage(obj.bitmap, 0, 0);
      } else if (obj.data) {
        const imgData = ctx.createImageData(canvas.width, canvas.height);
        const src = obj.data;
        const dst = imgData.data;
        if (src.length === dst.length) {
          dst.set(src);
        } else {
          let d = 0;
          for (let s = 0; s + 2 < src.length && d + 3 < dst.length; s += 3) {
            dst[d++] = src[s];
            dst[d++] = src[s + 1];
            dst[d++] = src[s + 2];
            dst[d++] = 255;
          }
        }
        ctx.putImageData(imgData, 0, 0);
      } else {
        continue;
      }

      const dataUrl = canvas.toDataURL("image/png");
      const base64 = dataUrl.split(",")[1];
      if (!base64) continue;
      const bin = atob(base64);
      const bytes = new Uint8Array(bin.length);
      for (let b = 0; b < bin.length; b++) bytes[b] = bin.charCodeAt(b);
      if (bytes.length < 16) continue;

      const aspect = canvas.width / Math.max(1, canvas.height);
      const maxW = Math.min(contentWidthPt, 280);
      const maxH = 240;
      let drawW = Math.min(maxW, canvas.width);
      let drawH = drawW / aspect;
      if (drawH > maxH) {
        drawH = maxH;
        drawW = drawH * aspect;
      }

      extracted.push({
        bytes,
        width: Math.max(24, Math.round(drawW)),
        height: Math.max(18, Math.round(drawH)),
      });
    }
  } catch {
    // Ignore unreadable image streams safely
  }
  return extracted;
}

export async function convertPdfBufferToDocxBytes(pdfArrayBuffer, onProgress) {
  const bytesCopy =
    pdfArrayBuffer instanceof Uint8Array
      ? pdfArrayBuffer.slice()
      : new Uint8Array(pdfArrayBuffer).slice();

  const pdfDoc = await pdfjsLib.getDocument({ data: bytesCopy }).promise;
  const pageCount = Math.max(1, pdfDoc.numPages);
  const sections = [];

  for (let pageNumber = 1; pageNumber <= pageCount; pageNumber++) {
    if (typeof onProgress === "function") {
      onProgress(Math.round(((pageNumber - 1) / pageCount) * 85) + 5);
    }

    const page = await pdfDoc.getPage(pageNumber);
    const viewport = page.getViewport({ scale: 1.0 });
    const pageWidthPt = clamp(viewport.width || 612, 200, 2000);
    const pageHeightPt = clamp(viewport.height || 792, 200, 2000);
    const isLandscape = pageWidthPt > pageHeightPt;

    const marginPt = 24;
    const marginDxa = Math.round(marginPt * PT_TO_DXA);
    const contentWidthPt = Math.max(120, pageWidthPt - marginPt * 2);

    const colorMap = await extractPageFillColors(page);
    const firstColor = colorMap.values().next().value || "111827";

    const textContent = await page.getTextContent();
    const spans = collectPositionedSpans(textContent.items || [], viewport, firstColor);
    const lines = groupSpansIntoLines(spans);

    const sectionChildren = [];
    let lineIdx = 0;
    let prevY = null;

    while (lineIdx < lines.length) {
      const curLine = lines[lineIdx];
      const curCells = splitLineIntoColumnCells(curLine.spans);
      const nextLine = lines[lineIdx + 1];
      const nextCells = nextLine ? splitLineIntoColumnCells(nextLine.spans) : [];

      if (
        curCells.length >= 2 &&
        nextCells.length >= 2 &&
        Math.abs(nextLine.y - curLine.y) < 36
      ) {
        const tableRows = [];
        while (lineIdx < lines.length) {
          const ln = lines[lineIdx];
          const rowCells = splitLineIntoColumnCells(ln.spans);
          if (rowCells.length < 2) break;
          if (tableRows.length > 0 && ln.y - tableRows[tableRows.length - 1].y > 42) break;
          tableRows.push({
            y: ln.y,
            fontPt: ln.avgFontPt,
            cells: rowCells,
          });
          lineIdx++;
        }

        const colWidthsDxa = computeTableColumnWidths(tableRows, contentWidthPt);
        const totalTableDxa = colWidthsDxa.reduce((a, b) => a + b, 0);
        const colCount = colWidthsDxa.length;

        const docxRows = tableRows.map((tRow) => {
          const cells = [];
          for (let c = 0; c < colCount; c++) {
            const cellSpec = tRow.cells[c];
            cells.push(
              new TableCell({
                width: { size: colWidthsDxa[c], type: WidthType.DXA },
                margins: { top: 30, bottom: 30, left: 60, right: 60 },
                children: [
                  new Paragraph({
                    spacing: { before: 0, after: 0 },
                    children: cellSpec ? makeTextRuns(cellSpec.runs) : [new TextRun({ text: " ", size: 20 })],
                  }),
                ],
              })
            );
          }
          return new TableRow({
            children: cells,
          });
        });

        sectionChildren.push(
          new Table({
            columnWidths: colWidthsDxa,
            width: { size: totalTableDxa, type: WidthType.DXA },
            borders: {
              top: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
              bottom: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
              left: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
              right: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
              insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: "E2E8F0" },
              insideVertical: { style: BorderStyle.SINGLE, size: 4, color: "E2E8F0" },
            },
            rows: docxRows,
          })
        );

        prevY = tableRows[tableRows.length - 1]?.y ?? prevY;
        continue;
      }

      const allRuns = curCells.flatMap((c) => c.runs);
      const minX = Math.min(...curCells.map((c) => c.minX));
      const maxX = Math.max(...curCells.map((c) => c.maxX));
      const deltaY = prevY !== null ? curLine.y - prevY : curLine.avgFontPt * 1.2;
      const beforePt = prevY !== null ? clamp(deltaY - curLine.avgFontPt * 1.05, 0, 12) : 0;

      sectionChildren.push(
        new Paragraph({
          alignment: detectParagraphAlignment(minX, maxX, pageWidthPt, marginPt),
          spacing: {
            before: Math.round(beforePt * PT_TO_DXA),
            after: Math.round(clamp(curLine.avgFontPt * 0.1, 1, 3) * PT_TO_DXA),
          },
          children: makeTextRuns(allRuns),
        })
      );

      prevY = curLine.y;
      lineIdx++;
    }

    const pageImages = await extractPageImages(page, contentWidthPt);
    for (const img of pageImages) {
      sectionChildren.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 40, after: 40 },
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

    if (sectionChildren.length === 0) {
      sectionChildren.push(new Paragraph({ children: [new TextRun({ text: " ", size: 20 })] }));
    }

    sections.push({
      properties: {
        page: {
          size: {
            width: clamp(Math.round(pageWidthPt * PT_TO_DXA), 1440, 31680),
            height: clamp(Math.round(pageHeightPt * PT_TO_DXA), 1440, 31680),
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
      children: sectionChildren,
    });
  }

  const doc = new Document({ sections });
  const blob = await Packer.toBlob(doc);
  if (typeof onProgress === "function") {
    onProgress(98);
  }
  const outBuf = await blob.arrayBuffer();
  return new Uint8Array(outBuf);
}
import * as pdfjsLib from "pdfjs-dist";
import { createWorker } from "tesseract.js";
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

function clamp(v, min, max) {
  return Math.max(min, Math.min(max, v));
}

function cleanXmlText(str) {
  return String(str || "")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "")
    .replace(/\u00A0/g, " ");
}

function detectAlignment(minX, maxX, pageWidthPt, marginPt) {
  const usable = Math.max(1, pageWidthPt - marginPt * 2);
  const center = (minX + maxX) / 2;
  if (Math.abs(center - pageWidthPt / 2) < usable * 0.08 && maxX - minX < usable * 0.85) {
    return AlignmentType.CENTER;
  }
  if (minX > marginPt + usable * 0.35 && maxX >= pageWidthPt - marginPt - usable * 0.06) {
    return AlignmentType.RIGHT;
  }
  return AlignmentType.LEFT;
}

function groupPageLines(items, viewport) {
  const spans = [];
  for (const it of items || []) {
    if (!it || typeof it.str !== "string") continue;
    const raw = cleanXmlText(it.str);
    if (!raw.trim()) continue;
    const tx = pdfjsLib.Util.transform(viewport.transform, it.transform);
    const fontPt = clamp(
      Math.round((Math.hypot(tx[2], tx[3]) || Math.abs(it.height) || 11) * 10) / 10,
      6,
      72
    );
    const x = Number.isFinite(tx[4]) ? tx[4] : 0;
    const y = Number.isFinite(tx[5]) ? tx[5] : 0;
    const w = Math.max(2, Math.abs(it.width || 0) * (viewport.scale || 1));
    const fname = String(it.fontName || "").toLowerCase();
    spans.push({
      text: raw,
      x,
      endX: x + w,
      y,
      fontPt,
      bold: /bold|black|heavy|semibold|demi/.test(fname),
      italic: /italic|oblique/.test(fname),
    });
  }

  spans.sort((a, b) => (Math.abs(a.y - b.y) > 3.5 ? a.y - b.y : a.x - b.x));

  const lines = [];
  for (const sp of spans) {
    let line = null;
    for (let i = lines.length - 1; i >= 0; i--) {
      const tol = clamp(Math.min(lines[i].avgFontPt * 0.4, 5.5), 2.5, 5.5);
      if (Math.abs(lines[i].y - sp.y) <= tol) {
        line = lines[i];
        break;
      }
      if (sp.y - lines[i].y > 24) break;
    }
    if (!line) {
      lines.push({ y: sp.y, avgFontPt: sp.fontPt, spans: [sp] });
    } else {
      line.spans.push(sp);
      line.spans.sort((a, b) => a.x - b.x);
      line.avgFontPt = line.spans.reduce((s, o) => s + o.fontPt, 0) / line.spans.length;
    }
  }
  return lines;
}

function splitIntoCells(lineSpans) {
  const cells = [];
  for (const sp of lineSpans) {
    const prev = cells[cells.length - 1];
    const gap = prev ? sp.x - prev.endX : 0;
    if (!prev || gap >= 22) {
      cells.push({
        startX: sp.x,
        endX: sp.endX,
        fontPt: sp.fontPt,
        runs: [{ text: sp.text, bold: sp.bold, italic: sp.italic, fontPt: sp.fontPt }],
      });
    } else {
      prev.endX = Math.max(prev.endX, sp.endX);
      const last = prev.runs[prev.runs.length - 1];
      const needSpace =
        last && !last.text.endsWith(" ") && !sp.text.startsWith(" ") && gap > Math.max(1.2, sp.fontPt * 0.16);
      const chunk = cleanXmlText((needSpace ? " " : "") + sp.text);
      if (last && last.bold === sp.bold && last.italic === sp.italic && Math.abs(last.fontPt - sp.fontPt) < 0.8) {
        last.text += chunk;
      } else {
        prev.runs.push({ text: chunk, bold: sp.bold, italic: sp.italic, fontPt: sp.fontPt });
      }
    }
  }
  return cells;
}

function toRuns(runs) {
  const valid = (runs || []).filter((r) => cleanXmlText(r.text).length > 0);
  if (!valid.length) return [new TextRun({ text: " ", size: 22 })];
  return valid.map(
    (r) =>
      new TextRun({
        text: cleanXmlText(r.text),
        bold: Boolean(r.bold),
        italics: Boolean(r.italic),
        color: "111827",
        size: Math.max(12, Math.round((r.fontPt || 11) * 2)),
      })
  );
}

function computeColWidthsDxa(tableRows, usableDxa, usablePt) {
  const colCount = Math.max(2, ...tableRows.map((r) => r.length));
  const mins = Array.from({ length: colCount }, () => Infinity);
  const maxs = Array.from({ length: colCount }, () => -Infinity);
  for (const row of tableRows) {
    for (let c = 0; c < row.length; c++) {
      if (row[c].startX < mins[c]) mins[c] = row[c].startX;
      if (row[c].endX > maxs[c]) maxs[c] = row[c].endX;
    }
  }
  const raw = [];
  for (let c = 0; c < colCount; c++) {
    raw.push(Number.isFinite(mins[c]) && maxs[c] > mins[c] ? Math.max(36, maxs[c] - mins[c] + 10) : usablePt / colCount);
  }
  const sum = raw.reduce((a, b) => a + b, 0) || 1;
  const widths = raw.map((w) => Math.max(480, Math.round((w / sum) * usableDxa)));
  widths[widths.length - 1] = Math.max(480, widths[widths.length - 1] + (usableDxa - widths.reduce((a, b) => a + b, 0)));
  return widths;
}

async function extractEmbeddedImages(page, usablePt) {
  const out = [];
  try {
    const ops = await page.getOperatorList();
    if (!ops || !Array.isArray(ops.fnArray)) return out;
    const seen = new Set();
    for (let i = 0; i < ops.fnArray.length; i++) {
      const fn = ops.fnArray[i];
      if (fn !== pdfjsLib.OPS.paintImageXObject && fn !== pdfjsLib.OPS.paintInlineImageXObject) continue;
      const key = ops.argsArray?.[i]?.[0];
      if (!key || seen.has(key)) continue;
      seen.add(key);

      const obj = await new Promise((resolve) => {
        try {
          if (page.objs?.has?.(key)) page.objs.get(key, (val) => resolve(val));
          else resolve(null);
        } catch {
          resolve(null);
        }
      });
      if (!obj || !obj.width || !obj.height) continue;

      const canvas = document.createElement("canvas");
      canvas.width = Math.max(1, Math.round(obj.width));
      canvas.height = Math.max(1, Math.round(obj.height));
      try {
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
        const b64 = canvas.toDataURL("image/png").split(",")[1];
        if (!b64) continue;
        const bin = atob(b64);
        const bytes = new Uint8Array(bin.length);
        for (let b = 0; b < bin.length; b++) bytes[b] = bin.charCodeAt(b);
        if (bytes.length < 16) continue;

        const aspect = canvas.width / Math.max(1, canvas.height);
        let w = Math.min(usablePt, 280, canvas.width);
        let h = w / aspect;
        if (h > 220) {
          h = 220;
          w = h * aspect;
        }
        out.push({ bytes, width: Math.max(24, Math.round(w)), height: Math.max(18, Math.round(h)) });
      } finally {
        canvas.width = 0;
        canvas.height = 0;
      }
    }
  } catch {
    // Skip unreadable image streams
  }
  return out;
}

async function ocrPageFallback(page) {
  const worker = await createWorker("eng", 1, {
    workerPath: `${window.location.origin}/tesseract/worker.min.js`,
    langPath: "https://tessdata.projectnaptha.com/4.0.0",
  });
  const viewport = page.getViewport({ scale: 1.75 });
  const canvas = document.createElement("canvas");
  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  try {
    const ctx = canvas.getContext("2d", { alpha: false });
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport }).promise;
    const { data } = await worker.recognize(canvas);
    return String(data?.text || "")
      .split(/\r?\n/)
      .map((l) => cleanXmlText(l).trim())
      .filter(Boolean);
  } finally {
    canvas.width = 0;
    canvas.height = 0;
    await worker.terminate().catch(() => {});
  }
}

export async function convertPdfBufferToDocxBytes(pdfArrayBuffer, onProgress) {
  const bytes =
    pdfArrayBuffer instanceof Uint8Array
      ? pdfArrayBuffer.slice()
      : new Uint8Array(pdfArrayBuffer).slice();
  const pdfDoc = await pdfjsLib.getDocument({ data: bytes }).promise;
  const pageCount = Math.max(1, pdfDoc.numPages);
  const sections = [];

  try {
    for (let p = 1; p <= pageCount; p++) {
      if (typeof onProgress === "function") {
        onProgress(Math.round(((p - 1) / pageCount) * 85) + 5);
      }
      const page = await pdfDoc.getPage(p);
      const viewport = page.getViewport({ scale: 1.0 });
      const pageWidthPt = clamp(viewport.width || 612, 200, 2000);
      const pageHeightPt = clamp(viewport.height || 792, 200, 2000);
      const isLandscape = pageWidthPt > pageHeightPt;

      const marginPt = 32;
      const marginDxa = marginPt * PT_TO_DXA;
      const usablePt = Math.max(120, pageWidthPt - marginPt * 2);
      const usableDxa = Math.round(usablePt * PT_TO_DXA);

      const tc = await page.getTextContent();
      const lines = groupPageLines(tc.items || [], viewport);
      const children = [];
      let idx = 0;
      let prevY = null;

      while (idx < lines.length) {
        const curCells = splitIntoCells(lines[idx].spans);
        const nextCells = lines[idx + 1] ? splitIntoCells(lines[idx + 1].spans) : [];

        if (curCells.length >= 2 && nextCells.length >= 2 && Math.abs(lines[idx + 1].y - lines[idx].y) < 36) {
          const tableRows = [];
          while (idx < lines.length) {
            const cells = splitIntoCells(lines[idx].spans);
            if (cells.length < 2) break;
            if (tableRows.length > 0 && lines[idx].y - prevY > 42) break;
            prevY = lines[idx].y;
            tableRows.push(cells);
            idx++;
          }
          const colWidths = computeColWidthsDxa(tableRows, usableDxa, usablePt);
          const colCount = colWidths.length;

          children.push(
            new Table({
              columnWidths: colWidths,
              width: { size: colWidths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
              borders: {
                top: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
                bottom: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
                left: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
                right: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
                insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: "E2E8F0" },
                insideVertical: { style: BorderStyle.SINGLE, size: 4, color: "E2E8F0" },
              },
              rows: tableRows.map(
                (r) =>
                  new TableRow({
                    children: Array.from({ length: colCount }, (_, c) =>
                      new TableCell({
                        width: { size: colWidths[c], type: WidthType.DXA },
                        margins: { top: 30, bottom: 30, left: 60, right: 60 },
                        children: [
                          new Paragraph({
                            spacing: { before: 0, after: 0 },
                            children: r[c] ? toRuns(r[c].runs) : [new TextRun({ text: " ", size: 22 })],
                          }),
                        ],
                      })
                    ),
                  })
              ),
            })
          );
          continue;
        }

        const mergedRuns = curCells.flatMap((c) => c.runs);
        const minX = Math.min(...curCells.map((c) => c.startX));
        const maxX = Math.max(...curCells.map((c) => c.endX));
        const deltaY = prevY !== null ? lines[idx].y - prevY : lines[idx].avgFontPt * 1.2;
        const beforePt = prevY !== null ? clamp(deltaY - lines[idx].avgFontPt * 1.05, 0, 14) : 0;

        children.push(
          new Paragraph({
            alignment: detectAlignment(minX, maxX, pageWidthPt, marginPt),
            indent: { left: Math.max(0, Math.round((minX - marginPt) * PT_TO_DXA)) },
            spacing: {
              before: Math.round(beforePt * PT_TO_DXA),
              after: Math.round(clamp(lines[idx].avgFontPt * 0.12, 1, 3) * PT_TO_DXA),
            },
            children: toRuns(mergedRuns),
          })
        );
        prevY = lines[idx].y;
        idx++;
      }

      const embeddedImgs = await extractEmbeddedImages(page, usablePt);
      for (const img of embeddedImgs) {
        children.push(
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

      if (!children.length) {
        const ocrLines = await ocrPageFallback(page).catch(() => []);
        if (ocrLines.length) {
          for (const line of ocrLines) {
            children.push(
              new Paragraph({
                spacing: { before: 30, after: 40 },
                children: [new TextRun({ text: line, size: 22 })],
              })
            );
          }
        } else {
          children.push(new Paragraph({ children: [new TextRun({ text: " ", size: 22 })] }));
        }
      }

      sections.push({
        properties: {
          page: {
            size: {
              width: clamp(Math.round(pageWidthPt * PT_TO_DXA), 1440, 31680),
              height: clamp(Math.round(pageHeightPt * PT_TO_DXA), 1440, 31680),
              orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
            },
            margin: { top: marginDxa, right: marginDxa, bottom: marginDxa, left: marginDxa },
          },
        },
        children,
      });
      page.cleanup?.();
    }
  } finally {
    await pdfDoc.destroy?.();
  }

  const doc = new Document({ sections });
  const blob = await Packer.toBlob(doc);
  if (typeof onProgress === "function") onProgress(98);
  return new Uint8Array(await blob.arrayBuffer());
}
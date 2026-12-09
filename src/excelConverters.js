import * as XLSX from "xlsx";
import * as pdfjsLib from "pdfjs-dist";
import { PDFDocument, StandardFonts, rgb } from "pdf-lib";

const PT_PER_IN = 72;
const EMU_PER_PT = 12700;

function clamp(value, min, max) {
  return Math.max(min, Math.min(max, value));
}

function safePdfText(value) {
  return String(value ?? "")
    .replace(/\r\n?/g, "\n")
    .replace(/[^\x09\x0A\x20-\xFF]/g, "?")
    .replace(/\u00A0/g, " ");
}

function parseHexColor(value, fallback = rgb(0.12, 0.14, 0.18)) {
  let raw = String(value || "").replace(/^#/, "");
  if (/^[0-9a-f]{8}$/i.test(raw)) raw = raw.slice(2);
  if (!/^[0-9a-f]{6}$/i.test(raw)) return fallback;
  return rgb(
    parseInt(raw.slice(0, 2), 16) / 255,
    parseInt(raw.slice(2, 4), 16) / 255,
    parseInt(raw.slice(4, 6), 16) / 255
  );
}

function getCellDisplay(cell) {
  if (!cell || cell.v == null) return "";
  if (typeof cell.w === "string") return safePdfText(cell.w);
  try {
    return safePdfText(XLSX.utils.format_cell(cell));
  } catch {
    return safePdfText(cell.v);
  }
}

function getRangeForSheet(ws, workbook, sheetName) {
  const definedNames = workbook?.Workbook?.Names || [];
  const printAreaName = definedNames.find((entry) =>
    entry?.Name === "_xlnm.Print_Area" &&
    String(entry?.Ref || "").replace(/'/g, "").startsWith(`${sheetName}!`)
  );
  const printArea = ws?.["!printArea"] || printAreaName?.Ref;
  if (typeof printArea === "string" && printArea.trim()) {
    try {
      return XLSX.utils.decode_range(printArea.replace(/^.*!/, "").replace(/'/g, ""));
    } catch {
      // Fall through to the used range.
    }
  }
  if (!ws?.["!ref"]) return null;
  try {
    return XLSX.utils.decode_range(ws["!ref"]);
  } catch {
    return null;
  }
}

function columnWidthPoints(column) {
  if (!column) return 64;
  if (Number.isFinite(column.wpx)) return clamp(column.wpx * 0.75, 12, 360);
  if (Number.isFinite(column.wch)) return clamp((column.wch + 1.2) * 5.25, 12, 360);
  if (Number.isFinite(column.width)) return clamp(column.width * 5.25, 12, 360);
  return 64;
}

function rowHeightPoints(row) {
  if (!row) return 18;
  if (Number.isFinite(row.hpt)) return clamp(row.hpt, 4, 300);
  if (Number.isFinite(row.hpx)) return clamp(row.hpx * 0.75, 4, 300);
  return 18;
}

function cellStyle(cell) {
  const style = cell?.s || {};
  const font = style.font || {};
  const fill = style.fill || {};
  const alignment = style.alignment || {};
  const borders = style.border || {};
  const fillColor = fill.fgColor?.rgb || fill.fgColor?.argb || null;
  const fontColor = font.color?.rgb || font.color?.argb || null;
  return {
    bold: Boolean(font.bold),
    italic: Boolean(font.italic),
    fontSize: clamp(Number(font.sz) || 9, 5, 24),
    fontColor: parseHexColor(fontColor, rgb(0.12, 0.14, 0.18)),
    fillColor: fillColor ? parseHexColor(fillColor, null) : null,
    horizontal: alignment.horizontal || "left",
    vertical: alignment.vertical || "center",
    wrap: Boolean(alignment.wrapText),
    borders
  };
}

function borderWidth(border) {
  if (!border || border.style === "none") return 0;
  const widths = { hair: 0.25, thin: 0.5, dotted: 0.5, dashed: 0.5, medium: 1, thick: 1.5, double: 1 };
  return widths[border.style] || 0.45;
}

function wrapPdfText(text, font, size, maxWidth) {
  const source = safePdfText(text);
  const paragraphs = source.split("\n");
  const lines = [];
  for (const paragraph of paragraphs) {
    const words = paragraph.split(/(\s+)/).filter(Boolean);
    let line = "";
    for (const word of words) {
      const candidate = line + word;
      let width = 0;
      try {
        width = font.widthOfTextAtSize(candidate, size);
      } catch {
        width = candidate.length * size * 0.5;
      }
      if (!line || width <= maxWidth) {
        line = candidate;
      } else {
        lines.push(line.trimEnd());
        line = word.trimStart();
      }
    }
    lines.push(line);
  }
  return lines.length ? lines : [""];
}

function paperSizePoints(paperCode, orientation) {
  // Common OOXML paper sizes; unknown codes use A4.
  const sizes = {
    1: [612, 792],       // Letter
    5: [612, 1008],      // Legal
    8: [595.28, 841.89], // A3
    9: [420.94, 595.28], // A4
    11: [297.64, 420.94] // A5
  };
  const size = sizes[Number(paperCode)] || [595.28, 841.89];
  const landscape = String(orientation || "").toLowerCase() === "landscape";
  return landscape ? [Math.max(...size), Math.min(...size)] : [Math.min(...size), Math.max(...size)];
}

function getPageSetup(ws) {
  const setup = ws?.["!pageSetup"] || {};
  const orientation = setup.orientation || setup.orient || "portrait";
  const [width, height] = paperSizePoints(setup.paperSize || setup.paper || 9, orientation);
  const margins = ws?.["!margins"] || {};
  const inch = (value, fallback) => Number.isFinite(Number(value)) ? Number(value) * PT_PER_IN : fallback;
  return {
    width,
    height,
    orientation,
    margins: {
      left: clamp(inch(margins.left, 36), 12, 100),
      right: clamp(inch(margins.right, 36), 12, 100),
      top: clamp(inch(margins.top, 36), 12, 100),
      bottom: clamp(inch(margins.bottom, 36), 12, 100)
    }
  };
}

function getMergedCellMap(merges) {
  const starts = new Map();
  const covered = new Set();
  for (const merge of merges || []) {
    if (!merge?.s || !merge?.e) continue;
    const key = `${merge.s.r}:${merge.s.c}`;
    starts.set(key, merge);
    for (let r = merge.s.r; r <= merge.e.r; r++) {
      for (let c = merge.s.c; c <= merge.e.c; c++) {
        if (r !== merge.s.r || c !== merge.s.c) covered.add(`${r}:${c}`);
      }
    }
  }
  return { starts, covered };
}

function getCellBorderColor(border) {
  const color = border?.color?.rgb || border?.color?.argb;
  return parseHexColor(color, rgb(0.55, 0.58, 0.62));
}

function drawCellBorder(page, x, y, width, height, borders) {
  const sides = [
    ["top", x, y + height, x + width, y + height],
    ["bottom", x, y, x + width, y],
    ["left", x, y, x, y + height],
    ["right", x + width, y, x + width, y + height]
  ];
  for (const [name, x1, y1, x2, y2] of sides) {
    const side = borders?.[name];
    const lineWidth = borderWidth(side);
    if (!lineWidth) continue;
    page.drawLine({
      start: { x: x1, y: y1 },
      end: { x: x2, y: y2 },
      thickness: lineWidth,
      color: getCellBorderColor(side)
    });
  }
}

function findPrintRange(ws, workbook, sheetName) {
  return getRangeForSheet(ws, workbook, sheetName);
}

/**
 * Browser-local XLS/XLSX/CSV to PDF conversion.
 * Uses worksheet dimensions, column/row sizing, merges, print orientation,
 * and available cell style metadata. Excel's proprietary pagination and
 * unsupported workbook features cannot be reproduced exactly in a browser.
 */
export async function excelToPDF(file) {
  if (!file) throw new Error("Choose an Excel (.xlsx/.xls) or CSV file.");
  const workbookBytes = await file.arrayBuffer();
  const workbook = XLSX.read(workbookBytes, {
    type: "array",
    cellStyles: true,
    cellNF: true,
    cellDates: true,
    dense: false
  });
  if (!workbook.SheetNames?.length) throw new Error("No worksheets were found.");

  const pdf = await PDFDocument.create();
  const regular = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
  const italic = await pdf.embedFont(StandardFonts.HelveticaOblique);
  const boldItalic = await pdf.embedFont(StandardFonts.HelveticaBoldOblique);

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const usedRange = findPrintRange(sheet, workbook, sheetName);
    if (!usedRange) continue;

    const setup = getPageSetup(sheet);
    const { width: pageWidth, height: pageHeight } = setup;
    const margins = setup.margins;
    const printableWidth = Math.max(72, pageWidth - margins.left - margins.right);
    const printableHeight = Math.max(72, pageHeight - margins.top - margins.bottom);

    const columnWidths = [];
    for (let c = usedRange.s.c; c <= usedRange.e.c; c++) {
      columnWidths.push(columnWidthPoints(sheet["!cols"]?.[c]));
    }
    const rawWidth = columnWidths.reduce((sum, value) => sum + value, 0) || printableWidth;
    const scale = Math.min(1, printableWidth / rawWidth);
    const widths = columnWidths.map((value) => Math.max(8, value * scale));
    const actualWidth = widths.reduce((sum, value) => sum + value, 0);
    const fontScale = Math.max(0.55, scale);
    const merges = getMergedCellMap(sheet["!merges"]);
    const explicitBreaks = new Set(
      (sheet["!rowBreaks"] || [])
        .map((entry) => Number(entry?.r ?? entry))
        .filter(Number.isFinite)
    );

    let currentPage = null;
    let y = 0;
    let pageRowStart = usedRange.s.r;

    const addPage = () => {
      currentPage = pdf.addPage([pageWidth, pageHeight]);
      y = pageHeight - margins.top;
      pageRowStart = nextRow;
    };

    let nextRow = usedRange.s.r;
    addPage();

    while (nextRow <= usedRange.e.r) {
      const rowIndex = nextRow;
      const baseRowHeight = rowHeightPoints(sheet["!rows"]?.[rowIndex]) * fontScale;
      const plans = [];
      let rowHeight = baseRowHeight;
      let localCol = 0;

      for (let colIndex = usedRange.s.c; colIndex <= usedRange.e.c; colIndex++) {
        const cellKey = `${rowIndex}:${colIndex}`;
        if (merges.covered.has(cellKey)) {
          localCol++;
          continue;
        }

        const merge = merges.starts.get(cellKey);
        const spanCols = merge ? Math.max(1, Math.min(merge.e.c - merge.s.c + 1, usedRange.e.c - colIndex + 1)) : 1;
        const spanRows = merge ? Math.max(1, merge.e.r - merge.s.r + 1) : 1;
        const cellWidth = widths.slice(localCol, localCol + spanCols).reduce((sum, value) => sum + value, 0);
        const cell = sheet[XLSX.utils.encode_cell({ r: rowIndex, c: colIndex })];
        const value = getCellDisplay(cell);
        const style = cellStyle(cell);
        const font = style.bold && style.italic ? boldItalic : style.bold ? bold : style.italic ? italic : regular;
        const fontSize = clamp(style.fontSize * fontScale, 4.5, 16);
        const padding = 3;
        const lines = value ? wrapPdfText(value, font, fontSize, Math.max(4, cellWidth - padding * 2)) : [];
        const lineHeight = fontSize * 1.15;
        if (lines.length) {
          rowHeight = Math.max(rowHeight, (lines.length * lineHeight + padding * 2) / spanRows);
        }

        plans.push({
          xOffset: widths.slice(0, localCol).reduce((sum, width) => sum + width, 0),
          cellWidth,
          spanRows,
          value,
          style,
          font,
          fontSize,
          padding,
          lines,
          lineHeight
        });
        localCol += spanCols;
        colIndex += spanCols - 1;
      }

      const isExplicitBreak = explicitBreaks.has(rowIndex - 1) && rowIndex > pageRowStart;
      if (isExplicitBreak || y - rowHeight < margins.bottom) {
        addPage();
      }

      for (const plan of plans) {
        const x = margins.left + plan.xOffset;
        const cellTop = y;
        const cellHeight = rowHeight * plan.spanRows;
        const cellBottom = y - cellHeight;

        if (plan.style.fillColor) {
          currentPage.drawRectangle({
            x, y: cellBottom, width: plan.cellWidth, height: cellHeight,
            color: plan.style.fillColor, borderWidth: 0
          });
        }
        drawCellBorder(currentPage, x, cellBottom, plan.cellWidth, cellHeight, plan.style.borders);

        if (plan.value) {
          const textHeight = plan.lines.length * plan.lineHeight;
          let textY = plan.style.vertical === "top"
            ? cellTop - plan.padding - plan.fontSize
            : plan.style.vertical === "bottom"
              ? cellBottom + plan.padding + Math.max(0, textHeight - plan.lineHeight)
              : cellBottom + (cellHeight + textHeight) / 2 - plan.lineHeight;

          for (const line of plan.lines) {
            let textWidth = 0;
            try { textWidth = plan.font.widthOfTextAtSize(line, plan.fontSize); } catch { textWidth = line.length * plan.fontSize * 0.5; }
            let textX = x + plan.padding;
            if (plan.style.horizontal === "center") textX = x + Math.max(plan.padding, (plan.cellWidth - textWidth) / 2);
            else if (plan.style.horizontal === "right") textX = x + Math.max(plan.padding, plan.cellWidth - plan.padding - textWidth);
            currentPage.drawText(line, {
              x: textX,
              y: textY,
              size: plan.fontSize,
              font: plan.font,
              color: plan.style.fontColor,
              maxWidth: Math.max(1, plan.cellWidth - plan.padding * 2),
              lineHeight: plan.lineHeight
            });
            textY -= plan.lineHeight;
          }
        }
      }

      y -= rowHeight;
      nextRow++;
    }
  }

  if (pdf.getPageCount() === 0) {
    pdf.addPage([595.28, 841.89]);
  }
  return await pdf.save();
}

function baselineTolerance(fontSize) {
  return clamp(fontSize * 0.32, 2.2, 5.5);
}

function groupPdfItemsIntoRows(items, viewport) {
  const spans = [];
  for (const item of items || []) {
    if (!item || typeof item.str !== "string" || !item.str.trim()) continue;
    const tx = pdfjsLib.Util.transform(viewport.transform, item.transform);
    spans.push({
      text: item.str,
      x: Number(tx[4]) || 0,
      y: Number(tx[5]) || 0,
      width: Math.max(0, Number(item.width) || 0),
      height: Math.max(4, Math.hypot(tx[2], tx[3]) || Number(item.height) || 10),
      fontName: String(item.fontName || "")
    });
  }
  spans.sort((a, b) => a.y - b.y || a.x - b.x);

  const rows = [];
  for (const span of spans) {
    let row = null;
    for (let i = rows.length - 1; i >= 0; i--) {
      const candidate = rows[i];
      const tolerance = Math.max(baselineTolerance(candidate.avgHeight), baselineTolerance(span.height));
      if (Math.abs(candidate.y - span.y) <= tolerance) {
        row = candidate;
        break;
      }
      if (span.y - candidate.y > 18) break;
    }
    if (!row) {
      rows.push({ y: span.y, avgHeight: span.height, items: [span] });
    } else {
      row.items.push(span);
      row.avgHeight = row.items.reduce((sum, item) => sum + item.height, 0) / row.items.length;
    }
  }

  return rows.map((row) => {
    row.items.sort((a, b) => a.x - b.x);
    const cells = [];
    for (const item of row.items) {
      const previous = cells[cells.length - 1];
      const gap = previous ? item.x - previous.endX : Infinity;
      const joinGap = Math.max(4, Math.min(14, item.height * 0.85));
      if (!previous || gap > joinGap) {
        cells.push({ x: item.x, endX: item.x + item.width, text: item.text });
      } else {
        const needsSpace = gap > Math.max(1.5, item.height * 0.18) &&
          !previous.text.endsWith(" ") && !item.text.startsWith(" ");
        previous.text += (needsSpace ? " " : "") + item.text;
        previous.endX = Math.max(previous.endX, item.x + item.width);
      }
    }
    return { y: row.y, cells };
  }).filter((row) => row.cells.length);
}


function inferExtractedValue(value) {
  const text = String(value ?? "").trim();
  if (!text) return "";
  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) {
    const date = new Date(`${text}T00:00:00Z`);
    if (!Number.isNaN(date.getTime())) return date;
  }
  if (/^-?(?:0|[1-9]\d{0,2}(?:,\d{3})+|[1-9]\d*)(?:\.\d+)?$/.test(text)) {
    const number = Number(text.replace(/,/g, ""));
    if (Number.isFinite(number)) return number;
  }
  return text;
}

function clusterColumnAnchors(rows) {
  const starts = rows.flatMap((row) => row.cells.map((cell) => cell.x)).sort((a, b) => a - b);
  const clusters = [];
  for (const x of starts) {
    let cluster = clusters[clusters.length - 1];
    if (!cluster || x - cluster.max > 18) {
      clusters.push({ min: x, max: x, values: [x] });
    } else {
      cluster.max = x;
      cluster.values.push(x);
    }
  }
  return clusters.map((cluster) => ({
    x: cluster.values.reduce((sum, value) => sum + value, 0) / cluster.values.length,
    min: cluster.min,
    max: cluster.max
  }));
}

/**
 * Extracts text in geometric rows and aligns recurring x-positions into columns.
 * Pages are combined in reading order so continued tables can remain on one sheet.
 * Text remains textual; scanned/image-only pages need OCR before conversion.
 */
export async function pdfToExcel(file) {
  if (!file) throw new Error("Choose a PDF file.");
  const bytes = new Uint8Array(await file.arrayBuffer());
  const loadingTask = pdfjsLib.getDocument({ data: bytes });
  const pdf = await loadingTask.promise;
  const allRows = [];
  try {
    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber++) {
      const page = await pdf.getPage(pageNumber);
      try {
        const viewport = page.getViewport({ scale: 1 });
        const content = await page.getTextContent({ includeMarkedContent: false });
        const rows = groupPdfItemsIntoRows(content.items, viewport);
        rows.forEach((row) => allRows.push({ ...row, pageNumber }));
      } finally {
        page.cleanup?.();
      }
    }
  } finally {
    await pdf.destroy?.();
  }

  if (!allRows.length) {
    throw new Error("No selectable text was found. Run OCR on scanned PDFs before converting to Excel.");
  }

  const anchors = clusterColumnAnchors(allRows);
  const aoa = [];
  let previousPage = null;
  for (const row of allRows) {
    if (previousPage !== null && row.pageNumber !== previousPage) {
      // Keep a blank separator between pages while retaining a single continuous worksheet.
      aoa.push([]);
    }
    previousPage = row.pageNumber;
    const values = Array.from({ length: Math.max(1, anchors.length) }, () => "");
    for (const cell of row.cells) {
      let bestIndex = 0;
      let bestDistance = Infinity;
      anchors.forEach((anchor, index) => {
        const distance = Math.abs(anchor.x - cell.x);
        if (distance < bestDistance) {
          bestDistance = distance;
          bestIndex = index;
        }
      });
      if (!values[bestIndex]) values[bestIndex] = cell.text.trim();
      else values[bestIndex] += ` ${cell.text.trim()}`;
    }
    while (values.length && values[values.length - 1] === "") values.pop();
    aoa.push(values.map(inferExtractedValue));
  }

  const workbook = XLSX.utils.book_new();
  const worksheet = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });
  worksheet["!cols"] = anchors.map((anchor, index) => {
    const next = anchors[index + 1];
    const estimatedPoints = next ? Math.max(36, next.x - anchor.x) : 96;
    return { wch: clamp(estimatedPoints / 5.25, 8, 48) };
  });
  XLSX.utils.book_append_sheet(workbook, worksheet, "Extracted_Tables");
  const output = XLSX.write(workbook, { bookType: "xlsx", type: "array" });
  return new Uint8Array(output);
}
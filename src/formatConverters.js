import JSZip from "jszip";
import * as XLSX from "xlsx";
import * as pdfjsLib from "pdfjs-dist";
import { PDFDocument, StandardFonts, rgb } from "pdf-lib";
import { convertPdfBufferToDocxBytes } from "./pdfToDocx.js";
import { convertDocxBufferToPdfBytes } from "./docxToPdf.js";

function escapeXml(str) {
  return String(str || "")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function sanitizeWinAnsi(str) {
  return String(str || "")
    .replace(/\u2018|\u2019/g, "'")
    .replace(/\u201c|\u201d/g, '"')
    .replace(/\u2013|\u2014/g, "-")
    .replace(/\u2026/g, "...")
    .replace(/[^\x20-\x7E\t]/g, " ");
}

function wrapLines(text, font, fontSize, maxWidth) {
  const clean = sanitizeWinAnsi(text);
  if (!clean.trim()) return [""];
  const words = clean.split(/\s+/).filter(Boolean);
  const lines = [];
  let current = "";
  for (const word of words) {
    const candidate = current ? `${current} ${word}` : word;
    let w = 0;
    try {
      w = font.widthOfTextAtSize(candidate, fontSize);
    } catch {
      w = candidate.length * fontSize * 0.5;
    }
    if (!current || w <= maxWidth) {
      current = candidate;
    } else {
      lines.push(current);
      current = word;
    }
  }
  if (current) lines.push(current);
  return lines.length ? lines : [""];
}

export async function runPdfToWord(file, onProgress) {
  if (!file) throw new Error("Please select a PDF file.");
  return await convertPdfBufferToDocxBytes(await file.arrayBuffer(), onProgress);
}

export async function runWordToPdf(file, onProgress) {
  if (!file) throw new Error("Please select a Word (.docx) file.");
  return await convertDocxBufferToPdfBytes(await file.arrayBuffer(), onProgress);
}

export async function runPdfToExcel(file, onProgress) {
  if (!file) throw new Error("Please select a PDF file.");
  const bytes = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data: bytes }).promise;
  const workbook = XLSX.utils.book_new();

  try {
    const numPages = Math.max(1, pdf.numPages);
    for (let p = 1; p <= numPages; p++) {
      if (typeof onProgress === "function") onProgress(Math.round(((p - 1) / numPages) * 85) + 5);
      const page = await pdf.getPage(p);
      const vp = page.getViewport({ scale: 1.0 });
      const tc = await page.getTextContent();

      const items = (tc.items || [])
        .filter((it) => it && typeof it.str === "string" && it.str.trim())
        .map((it) => {
          const tx = pdfjsLib.Util.transform(vp.transform, it.transform);
          return { str: it.str.trim(), x: tx[4] || 0, y: tx[5] || 0 };
        })
        .sort((a, b) => (Math.abs(a.y - b.y) > 4 ? a.y - b.y : a.x - b.x));

      const rows = [];
      for (const item of items) {
        let row = rows.find((r) => Math.abs(r.y - item.y) <= 4.5);
        if (!row) {
          row = { y: item.y, cells: [] };
          rows.push(row);
        }
        row.cells.push(item);
      }

      const aoa = rows.map((r) => r.cells.sort((a, b) => a.x - b.x).map((c) => c.str));
      if (!aoa.length) aoa.push(["(No selectable text on page)"]);

      const ws = XLSX.utils.aoa_to_sheet(aoa);
      const maxCols = Math.max(1, ...aoa.map((r) => r.length));
      ws["!cols"] = Array.from({ length: maxCols }, () => ({ wch: 24 }));
      XLSX.utils.book_append_sheet(workbook, ws, `Page ${p}`.slice(0, 31));
      page.cleanup?.();
    }
  } finally {
    await pdf.destroy?.();
  }

  if (typeof onProgress === "function") onProgress(98);
  return new Uint8Array(XLSX.write(workbook, { bookType: "xlsx", type: "array" }));
}

export async function runExcelToPdf(file, onProgress) {
  if (!file) throw new Error("Please select an Excel (.xlsx/.xls) or CSV file.");
  const wb = XLSX.read(await file.arrayBuffer(), { type: "array" });
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const boldFont = await pdf.embedFont(StandardFonts.HelveticaBold);

  const pageW = 841.89;
  const pageH = 595.28;
  const margin = 36;
  const usableW = pageW - margin * 2;
  const fontSize = 9.5;
  const lineH = 12.5;

  const sheets = wb.SheetNames || [];
  for (let sIdx = 0; sIdx < sheets.length; sIdx++) {
    if (typeof onProgress === "function") onProgress(Math.round((sIdx / Math.max(1, sheets.length)) * 85) + 8);
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheets[sIdx]], { header: 1, defval: "" });
    if (!rows.length) continue;

    const colCount = Math.max(1, ...rows.map((r) => r.length));
    const colW = usableW / colCount;
    let page = pdf.addPage([pageW, pageH]);
    let y = pageH - margin;

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      const wrappedCells = [];
      let maxLines = 1;
      for (let c = 0; c < colCount; c++) {
        const lines = wrapLines(String(row[c] ?? ""), font, fontSize, Math.max(24, colW - 8));
        wrappedCells.push(lines);
        if (lines.length > maxLines) maxLines = lines.length;
      }
      const rowH = Math.max(20, maxLines * lineH + 6);
      if (y - rowH < margin) {
        page = pdf.addPage([pageW, pageH]);
        y = pageH - margin;
      }
      for (let c = 0; c < colCount; c++) {
        const x = margin + c * colW;
        page.drawRectangle({
          x,
          y: y - rowH,
          width: colW,
          height: rowH,
          borderColor: rgb(0.76, 0.79, 0.84),
          borderWidth: 0.7,
        });
        const useFont = rIdx === 0 ? boldFont : font;
        (wrappedCells[c] || []).forEach((ln, lIdx) => {
          page.drawText(ln, {
            x: x + 4,
            y: y - 11 - lIdx * lineH,
            size: fontSize,
            font: useFont,
            color: rgb(0.12, 0.14, 0.18),
          });
        });
      }
      y -= rowH;
    }
  }

  if (pdf.getPageCount() === 0) pdf.addPage([pageW, pageH]);
  if (typeof onProgress === "function") onProgress(98);
  return await pdf.save();
}

// Editable text slides in PPTX (real <a:p>/<a:t> text boxes, not full-slide images)
export async function runPdfToPowerPoint(file, onProgress) {
  if (!file) throw new Error("Please select a PDF file.");
  const bytes = new Uint8Array(await file.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data: bytes }).promise;
  const zip = new JSZip();
  const slideCx = 12192000;
  const slideCy = 6858000;
  const slideNums = [];

  try {
    const numPages = Math.max(1, pdf.numPages);
    for (let p = 1; p <= numPages; p++) {
      if (typeof onProgress === "function") onProgress(Math.round(((p - 1) / numPages) * 82) + 5);
      const page = await pdf.getPage(p);
      const vp = page.getViewport({ scale: 1.0 });
      const tc = await page.getTextContent();

      const items = (tc.items || [])
        .filter((it) => it && typeof it.str === "string" && it.str.trim())
        .map((it) => {
          const tx = pdfjsLib.Util.transform(vp.transform, it.transform);
          return { str: it.str.trim(), x: tx[4] || 0, y: tx[5] || 0 };
        })
        .sort((a, b) => (Math.abs(a.y - b.y) > 4 ? a.y - b.y : a.x - b.x));

      const rows = [];
      for (const item of items) {
        let row = rows.find((r) => Math.abs(r.y - item.y) <= 4.5);
        if (!row) {
          row = { y: item.y, parts: [] };
          rows.push(row);
        }
        row.parts.push(item.str);
      }

      const lines = rows.map((r) => r.parts.join(" ").trim()).filter(Boolean);
      if (!lines.length) lines.push(`Page ${p}`);

      const aParas = lines
        .slice(0, 28)
        .map(
          (ln, idx) =>
            `<a:p><a:r><a:rPr lang="en-US" sz="${idx === 0 ? 2400 : 1400}" b="${idx === 0 ? 1 : 0}" dirty="0"/><a:t>${escapeXml(ln)}</a:t></a:r></a:p>`
        )
        .join("");

      const slideXml =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
        `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
        `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
        `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
        `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
        `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Content ${p}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
        `<p:spPr><a:xfrm><a:off x="685800" y="457200"/><a:ext cx="10820400" cy="5943600"/></a:xfrm>` +
        `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
        `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${aParas}</p:txBody></p:sp>` +
        `</p:spTree></p:cSld></p:sld>`;

      zip.file(`ppt/slides/slide${p}.xml`, slideXml);
      zip.file(
        `ppt/slides/_rels/slide${p}.xml.rels`,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`
      );
      slideNums.push(p);
      page.cleanup?.();
    }
  } finally {
    await pdf.destroy?.();
  }

  const sldIdList = slideNums.map((n, idx) => `<p:sldId id="${256 + idx}" r:id="rId${idx + 1}"/>`).join("");
  const presRels = slideNums
    .map((n, idx) => `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`)
    .join("");
  const slideOverrides = slideNums
    .map((n) => `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`)
    .join("");

  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>${slideOverrides}</Types>`
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`
  );
  zip.file(
    "ppt/presentation.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldIdLst>${sldIdList}</p:sldIdLst><p:sldSz cx="${slideCx}" cy="${slideCy}" type="screen16x9"/></p:presentation>`
  );
  zip.file(
    "ppt/_rels/presentation.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels}</Relationships>`
  );

  if (typeof onProgress === "function") onProgress(98);
  return await zip.generateAsync({ type: "uint8array" });
}

export async function runPowerPointToPdf(file, onProgress) {
  if (!file) throw new Error("Please select a PowerPoint (.pptx) file.");
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => Number((a.match(/slide(\d+)\.xml/i) || [])[1] || 0) - Number((b.match(/slide(\d+)\.xml/i) || [])[1] || 0));

  if (!slideFiles.length) throw new Error("No slides found inside the PowerPoint (.pptx) file.");

  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const boldFont = await pdf.embedFont(StandardFonts.HelveticaBold);
  const slideW = 841.89;
  const slideH = 595.28;
  const margin = 42;
  const usableW = slideW - margin * 2;
  const parser = new DOMParser();

  for (let i = 0; i < slideFiles.length; i++) {
    if (typeof onProgress === "function") onProgress(Math.round((i / slideFiles.length) * 85) + 8);
    const xmlText = await zip.file(slideFiles[i]).async("string");
    const doc = parser.parseFromString(xmlText, "application/xml");
    const pNodes = [...doc.getElementsByTagName("*")].filter((el) => (el.localName || el.nodeName.split(":")[1]) === "p");

    const page = pdf.addPage([slideW, slideH]);
    let y = slideH - margin;

    pNodes.forEach((pEl, pIdx) => {
      const tNodes = [...pEl.getElementsByTagName("*")].filter((el) => (el.localName || el.nodeName.split(":")[1]) === "t");
      const lineText = tNodes.map((t) => t.textContent || "").join("").trim();
      if (!lineText) {
        y -= 10;
        return;
      }
      const isTitle = pIdx === 0 && lineText.length <= 90;
      const fSize = isTitle ? 18 : 12;
      const lStep = fSize * 1.35;
      for (const ln of wrapLines(lineText, isTitle ? boldFont : font, fSize, usableW)) {
        if (y - lStep < margin) break;
        page.drawText(ln, {
          x: margin,
          y: y - fSize,
          size: fSize,
          font: isTitle ? boldFont : font,
          color: rgb(0.11, 0.13, 0.17),
        });
        y -= lStep;
      }
      y -= 6;
    });
  }

  if (typeof onProgress === "function") onProgress(98);
  return await pdf.save();
}
import { PDFDocument, degrees, rgb, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist";
import JSZip from "jszip";
import * as XLSX from "xlsx";
import { createWorker } from "tesseract.js";
import { validatePdfFile, encryptBytes } from "./security.js";

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  "pdfjs-dist/build/pdf.worker.min.mjs",
  import.meta.url
).toString();

export const MAX_FILE_MB = 500;
export const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
export const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

async function loadPdf(file) {
  await validatePdfFile(file, MAX_FILE_MB);
  try {
    return await PDFDocument.load(await file.arrayBuffer());
  } catch (e) {
    const msg = String(e?.message || "");
    if (/encrypt/i.test(msg) || e?.name === "EncryptedPDFError") {
      throw new Error(`"${file.name}" is password-protected. Use the Unlock PDF tool with its password first.`);
    }
    throw new Error(`"${file.name}" could not be opened. It may be damaged or not a valid PDF.`);
  }
}

async function openWithPdfJs(file, password = undefined) {
  await validatePdfFile(file, MAX_FILE_MB);
  try {
    return await pdfjsLib.getDocument({ data: await file.arrayBuffer(), password }).promise;
  } catch (e) {
    if (e?.name === "PasswordException") {
      throw new Error(
        password
          ? `Incorrect password for "${file.name}".`
          : `"${file.name}" is password-protected. Enter the password or use Unlock PDF.`
      );
    }
    throw new Error(`"${file.name}" could not be opened. It may be damaged or not a valid PDF.`);
  }
}

function sniffImage(bytes) {
  const b = new Uint8Array(bytes.slice(0, 4));
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return "png";
  if (b[0] === 0xff && b[1] === 0xd8) return "jpg";
  return "other";
}

async function toPngBytes(file) {
  if (typeof createImageBitmap !== "function") {
    throw new Error(`"${file.name}" is not a supported image in this browser.`);
  }
  const canvas = document.createElement("canvas");
  try {
    const bmp = await createImageBitmap(file);
    canvas.width = bmp.width;
    canvas.height = bmp.height;
    canvas.getContext("2d").drawImage(bmp, 0, 0);
    const blob = await new Promise((r) => canvas.toBlob(r, "image/png"));
    bmp.close?.();
    return await blob.arrayBuffer();
  } catch {
    throw new Error(`"${file.name}" could not be decoded as an image.`);
  } finally {
    canvas.width = 0;
    canvas.height = 0;
  }
}

async function embedAnyImage(doc, file) {
  if (file.size > MAX_FILE_MB * 1024 * 1024) {
    throw new Error(`"${file.name}" exceeds the ${MAX_FILE_MB} MB safety limit.`);
  }
  let bytes = await file.arrayBuffer();
  let kind = sniffImage(bytes);
  if (kind === "other") {
    bytes = await toPngBytes(file);
    kind = "png";
  }
  try {
    return kind === "png" ? await doc.embedPng(bytes) : await doc.embedJpg(bytes);
  } catch {
    bytes = await toPngBytes(file);
    return await doc.embedPng(bytes);
  }
}

function toWinAnsiSafe(text) {
  return String(text || "").replace(/[^\u0020-\u007E\u00A0-\u00FF]/g, "?");
}

function wrapText(text, maxChars = 88) {
  const words = toWinAnsiSafe(text).split(/\s+/).filter(Boolean);
  if (!words.length) return [""];
  const lines = [];
  let cur = "";
  for (const w of words) {
    if (!cur) {
      cur = w;
    } else if ((cur + " " + w).length <= maxChars) {
      cur += " " + w;
    } else {
      lines.push(cur);
      cur = w;
    }
  }
  if (cur) lines.push(cur);
  return lines;
}

export async function mergePDFs(files) {
  if (files.length < 2) throw new Error("Choose at least two PDF files.");
  const merged = await PDFDocument.create();
  for (const file of files) {
    const source = await loadPdf(file);
    const pages = await merged.copyPages(source, source.getPageIndices());
    pages.forEach((page) => merged.addPage(page));
  }
  return await merged.save();
}

export async function splitPDF(file, rangeText) {
  const source = await loadPdf(file);
  const indexes = parsePageRange(rangeText, source.getPageCount());
  const output = await PDFDocument.create();
  const pages = await output.copyPages(source, indexes);
  pages.forEach((page) => output.addPage(page));
  return await output.save();
}

export async function rotatePDF(file, angle) {
  const doc = await loadPdf(file);
  doc.getPages().forEach((page) => {
    const current = page.getRotation().angle;
    page.setRotation(degrees((current + Number(angle)) % 360));
  });
  return await doc.save();
}

export async function removePages(file, rangeText) {
  const doc = await loadPdf(file);
  const indexes = parsePageRange(rangeText, doc.getPageCount());
  if (indexes.length >= doc.getPageCount()) throw new Error("You cannot remove every page.");
  [...indexes].sort((a, b) => b - a).forEach((index) => doc.removePage(index));
  return await doc.save();
}

export async function imagesToPDF(files) {
  if (!files.length) throw new Error("Choose one or more images.");
  const doc = await PDFDocument.create();
  for (const file of files) {
    const image = await embedAnyImage(doc, file);
    const page = doc.addPage([image.width, image.height]);
    page.drawImage(image, { x: 0, y: 0, width: image.width, height: image.height });
  }
  return await doc.save();
}

export async function jpgToPDF(files) {
  if (!files.length) throw new Error("Choose one or more JPG/JPEG images.");
  return imagesToPDF(files);
}

export async function pdfToImages(file, scale = 1.5) {
  const pdf = await openWithPdfJs(file);
  const images = [];
  try {
    for (let pageNo = 1; pageNo <= pdf.numPages; pageNo++) {
      const page = await pdf.getPage(pageNo);
      const viewport = page.getViewport({ scale });
      const canvas = document.createElement("canvas");
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      try {
        const context = canvas.getContext("2d", { alpha: false });
        await page.render({ canvasContext: context, viewport }).promise;
        const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/png"));
        images.push({ name: `${file.name.replace(/\.pdf$/i, "")}-page-${pageNo}.png`, blob });
      } finally {
        canvas.width = 0;
        canvas.height = 0;
        page.cleanup?.();
      }
    }
  } finally {
    await pdf.destroy?.();
  }
  return images;
}

export async function addWatermark(file, watermarkText) {
  if (!watermarkText.trim()) throw new Error("Enter watermark text.");
  const doc = await loadPdf(file);
  const font = await doc.embedFont(StandardFonts.HelveticaBold);
  const safeText = toWinAnsiSafe(watermarkText);
  for (const page of doc.getPages()) {
    const { width, height } = page.getSize();
    const size = Math.max(22, Math.min(width, height) / 12);
    page.drawText(safeText, {
      x: width * 0.12,
      y: height * 0.48,
      size,
      font,
      color: rgb(0.55, 0.58, 0.64),
      opacity: 0.28,
      rotate: degrees(-35)
    });
  }
  return await doc.save();
}

export async function addPageNumbers(file) {
  const doc = await loadPdf(file);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const pages = doc.getPages();
  pages.forEach((page, index) => {
    const { width } = page.getSize();
    const label = `${index + 1}`;
    page.drawText(label, {
      x: width - 72,
      y: 24,
      size: 9,
      font,
      color: rgb(0.35, 0.38, 0.43)
    });
  });
  return await doc.save();
}

export const COMPRESS_LEVELS = {
  lossless: { mode: "lossless" },
  balanced: { dpi: 120, quality: 0.72 },
  strong: { dpi: 80, quality: 0.5 }
};

export async function compressPDF(file, level = "balanced") {
  if (level === "lossless") {
    const doc = await loadPdf(file);
    doc.setTitle("");
    doc.setAuthor("");
    doc.setSubject("");
    doc.setKeywords([]);
    doc.setProducer("F.L.E.X. PDF");
    doc.setCreator("F.L.E.X. PDF");
    const saved = await doc.save({ useObjectStreams: true });
    if (saved.byteLength >= file.size) {
      throw new Error("This PDF is already small and optimized — lossless compression cannot shrink it further.");
    }
    return saved;
  }

  const { dpi, quality } = COMPRESS_LEVELS[level] || COMPRESS_LEVELS.balanced;
  const pdf = await openWithPdfJs(file);
  const out = await PDFDocument.create();
  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      const base = page.getViewport({ scale: 1 });
      const viewport = page.getViewport({ scale: dpi / 72 });
      const canvas = document.createElement("canvas");
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      try {
        const ctx = canvas.getContext("2d", { alpha: false });
        ctx.fillStyle = "#fff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport }).promise;
        const blob = await new Promise((r) => canvas.toBlob(r, "image/jpeg", quality));
        const img = await out.embedJpg(await blob.arrayBuffer());
        const p = out.addPage([base.width, base.height]);
        p.drawImage(img, { x: 0, y: 0, width: base.width, height: base.height });
      } finally {
        canvas.width = 0;
        canvas.height = 0;
        page.cleanup?.();
      }
    }
  } finally {
    await pdf.destroy?.();
  }
  const saved = await out.save({ useObjectStreams: true });
  if (saved.byteLength >= file.size) {
    throw new Error("This PDF is already small — re-compressing it would not make it smaller.");
  }
  return saved;
}

export async function zipImages(images) {
  const zip = new JSZip();
  images.forEach((i) => zip.file(i.name, i.blob));
  return zip.generateAsync({ type: "blob", compression: "STORE" });
}

export async function extractStructuredPages(file, password = undefined) {
  const pdf = await openWithPdfJs(file, password);
  const pages = [];

  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      try {
        const content = await page.getTextContent();
        const items = content.items
          .filter((i) => typeof i.str === "string" && i.str.length)
          .map((i) => ({
            str: i.str,
            x: i.transform[4],
            y: i.transform[5],
            w: i.width || 0,
            h: Math.abs(i.transform[3]) || 11,
            fontName: i.fontName || ""
          }))
          .sort((a, b) => b.y - a.y || a.x - b.x);

        const rows = [];
        let cur = null;
        for (const it of items) {
          if (cur && Math.abs(cur.y - it.y) < 3.5) {
            const gap = it.x - cur.endX;
            cur.cells.push({ text: it.str, x: it.x });
            cur.text += (gap > 1 && !cur.text.endsWith(" ") && !it.str.startsWith(" ") ? " " : "") + it.str;
            cur.endX = it.x + it.w;
            cur.maxH = Math.max(cur.maxH, it.h);
            if (/bold/i.test(it.fontName)) cur.bold = true;
          } else {
            cur = {
              y: it.y,
              text: it.str,
              endX: it.x + it.w,
              maxH: it.h,
              bold: /bold/i.test(it.fontName),
              cells: [{ text: it.str, x: it.x }]
            };
            rows.push(cur);
          }
        }
        pages.push(rows.filter((r) => r.text.trim().length > 0));
      } finally {
        page.cleanup?.();
      }
    }
  } finally {
    await pdf.destroy?.();
  }

  const plainLines = pages.map((rows) => rows.map((r) => r.text.trimEnd()));
  return { pages, plainLines };
}

export async function extractLines(file) {
  const { plainLines } = await extractStructuredPages(file);
  return plainLines;
}

export async function pdfToText(file) {
  const pages = await extractLines(file);
  const text = pages.map((lines, i) => `--- Page ${i + 1} ---\n${lines.join("\n")}`).join("\n\n");
  if (!text.replace(/--- Page \d+ ---/g, "").trim()) {
    throw new Error("No selectable text found. Use the OCR PDF tool for scanned PDFs.");
  }
  return text;
}

const xml = (s) =>
  s
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");

export async function pdfToWord(file) {
  let { pages } = await extractStructuredPages(file);

  if (!pages.some((p) => p.length)) {
    const rawPdf = await openWithPdfJs(file);
    const worker = await createWorker("eng", 1, {
      workerPath: `${window.location.origin}/tesseract/worker.min.js`,
      langPath: "https://tessdata.projectnaptha.com/4.0.0"
    });
    try {
      const ocrPages = [];
      for (let pageNum = 1; pageNum <= rawPdf.numPages; pageNum++) {
        const page = await rawPdf.getPage(pageNum);
        const viewport = page.getViewport({ scale: 1.5 });
        const canvas = document.createElement("canvas");
        canvas.width = Math.round(viewport.width);
        canvas.height = Math.round(viewport.height);
        const ctx = canvas.getContext("2d");
        await page.render({ canvasContext: ctx, viewport }).promise;
        const { data } = await worker.recognize(canvas);
        const lines = String(data?.text || "")
          .split(/\r?\n/)
          .map((l) => l.trim())
          .filter(Boolean)
          .map((text, idx) => ({
            text,
            maxH: 11,
            bold: false,
            cells: [{ x: 40, text }],
            y: 750 - idx * 14
          }));
        ocrPages.push(lines);
      }
      pages = ocrPages;
    } finally {
      await worker.terminate().catch(() => {});
    }
  }

  if (!pages.some((p) => p.length)) {
    throw new Error("No text found even after OCR.");
  }

  const body = pages
    .map((rows, i) => {
      const paras = rows
        .map((r) => {
          const isHeading = r.maxH >= 15;
          const rPr = isHeading
            ? `<w:rPr><w:b/><w:sz w:val="${Math.min(48, Math.round(r.maxH * 2))}"/></w:rPr>`
            : r.bold
            ? "<w:rPr><w:b/></w:rPr>"
            : "";
          return `<w:p><w:r>${rPr}<w:t xml:space="preserve">${xml(r.text.trimEnd())}</w:t></w:r></w:p>`;
        })
        .join("");
      const br = i < pages.length - 1 ? '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' : "";
      return paras + br;
    })
    .join("");

  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
  );
  zip.file(
    "_rels/.rels",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
  );
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`
  );
  return await zip.generateAsync({ type: "uint8array" });
}

export async function pdfToExcel(file) {
  const { pages } = await extractStructuredPages(file);
  if (!pages.some((p) => p.length)) {
    throw new Error("No selectable text found. Run OCR PDF on scanned PDFs first.");
  }
  const wb = XLSX.utils.book_new();
  pages.forEach((rows, pageIdx) => {
    const aoa = rows.map((row) => {
      const cells = [];
      let prevEnd = null;
      for (const c of row.cells) {
        if (prevEnd !== null && c.x - prevEnd > 18) {
          cells.push(c.text.trim());
        } else if (cells.length === 0) {
          cells.push(c.text.trim());
        } else {
          cells[cells.length - 1] += " " + c.text.trim();
        }
        prevEnd = c.x + c.text.length * 4.5;
      }
      return cells;
    });
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, `Page_${pageIdx + 1}`);
  });
  const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  return new Uint8Array(out);
}

export async function ocrPDF(file, lang = "eng", options = {}) {
  const pdf = await openWithPdfJs(file);
  const worker = await createWorker(lang, 1, {
    ...(options.workerPath ? { workerPath: options.workerPath } : {}),
    ...(options.corePath ? { corePath: options.corePath } : {}),
    ...(options.langPath ? { langPath: options.langPath } : {})
  });
  const sections = [];
  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      const viewport = page.getViewport({ scale: 2.0 });
      const canvas = document.createElement("canvas");
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      try {
        const ctx = canvas.getContext("2d", { alpha: false });
        ctx.fillStyle = "#fff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport }).promise;
        const { data } = await worker.recognize(canvas);
        sections.push(`--- Page ${n} (OCR) ---\n${data.text.trim()}`);
      } finally {
        canvas.width = 0;
        canvas.height = 0;
        page.cleanup?.();
      }
    }
  } finally {
    await worker.terminate();
    await pdf.destroy?.();
  }
  return sections.join("\n\n");
}

export async function unlockPDF(file, password) {
  if (!password) throw new Error("Enter the PDF password to unlock it.");
  const pdf = await openWithPdfJs(file, password);
  const out = await PDFDocument.create();
  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      const base = page.getViewport({ scale: 1 });
      const viewport = page.getViewport({ scale: 2 });
      const canvas = document.createElement("canvas");
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      try {
        const ctx = canvas.getContext("2d", { alpha: false });
        await page.render({ canvasContext: ctx, viewport }).promise;
        const blob = await new Promise((r) => canvas.toBlob(r, "image/png"));
        const img = await out.embedPng(await blob.arrayBuffer());
        const p = out.addPage([base.width, base.height]);
        p.drawImage(img, { x: 0, y: 0, width: base.width, height: base.height });
      } finally {
        canvas.width = 0;
        canvas.height = 0;
        page.cleanup?.();
      }
    }
  } finally {
    await pdf.destroy?.();
  }
  return await out.save();
}

const PII_PATTERNS = {
  emails: /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/gi,
  phones: /(?:\+?\d{1,3}[-.\s])\(?\d{3}\)?[-.\s]\d{3}[-.\s]\d{4}\b|\b\(?\d{3}\)?[-.\s]\d{3}[-.\s]\d{4}\b/g,
  ssn_id: /\b\d{3}-\d{2}-\d{4}\b|\b\d{4}\s?\d{4}\s?\d{4}\b/g,
  cards: /\b(?:\d[ -]*?){13,16}\b/g
};

function matchesRedaction(text, customList, redactPii) {
  if (!text) return false;
  if (customList.some((term) => text.toLowerCase().includes(term.toLowerCase()))) return true;
  if (redactPii) {
    return Object.values(PII_PATTERNS).some((rx) => {
      rx.lastIndex = 0;
      return rx.test(text);
    });
  }
  return false;
}

export async function redactAndScrubPDF(file, { customTerms = "", redactPii = true } = {}) {
  const pdf = await openWithPdfJs(file);
  const out = await PDFDocument.create();
  out.setTitle("");
  out.setAuthor("");
  out.setSubject("");
  out.setKeywords([]);
  out.setProducer("");
  out.setCreator("");

  const customList = customTerms
    .split(",")
    .map((t) => t.trim())
    .filter(Boolean);

  try {
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      const base = page.getViewport({ scale: 1 });
      const scale = 2;
      const viewport = page.getViewport({ scale });
      const canvas = document.createElement("canvas");
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      try {
        const ctx = canvas.getContext("2d", { alpha: false });
        ctx.fillStyle = "#fff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport }).promise;

        const textContent = await page.getTextContent();
        const mapped = textContent.items
          .filter((i) => typeof i.str === "string" && i.str.length)
          .map((i) => ({
            str: i.str,
            x: i.transform[4],
            y: i.transform[5],
            w: i.width || i.str.length * 5,
            h: Math.max(10, Math.abs(i.transform[3]) || 11)
          }))
          .sort((a, b) => b.y - a.y || a.x - b.x);

        const lines = [];
        for (const item of mapped) {
          const prevLine = lines[lines.length - 1];
          if (prevLine && Math.abs(prevLine.y - item.y) < 3.5) {
            prevLine.items.push(item);
            prevLine.combined += item.str;
          } else {
            lines.push({ y: item.y, items: [item], combined: item.str });
          }
        }

        ctx.fillStyle = "#000000";
        for (const line of lines) {
          const lineMatched = matchesRedaction(line.combined, customList, redactPii);
          for (const item of line.items) {
            if (lineMatched || matchesRedaction(item.str, customList, redactPii)) {
              const x = item.x * scale;
              const y = canvas.height - item.y * scale - item.h * scale * 0.85;
              const w = Math.max(18, item.w * scale);
              ctx.fillRect(x - 2, y, w + 4, item.h * scale * 1.15);
            }
          }
        }

        const blob = await new Promise((r) => canvas.toBlob(r, "image/png"));
        const img = await out.embedPng(await blob.arrayBuffer());
        const p = out.addPage([base.width, base.height]);
        p.drawImage(img, { x: 0, y: 0, width: base.width, height: base.height });
      } finally {
        canvas.width = 0;
        canvas.height = 0;
        page.cleanup?.();
      }
    }
  } finally {
    await pdf.destroy?.();
  }

  return await out.save();
}

export async function wordToPDF(file) {
  if (!file) throw new Error("Choose a .docx file.");
  if (file.size > MAX_FILE_MB * 1024 * 1024) {
    throw new Error(`"${file.name}" exceeds the ${MAX_FILE_MB} MB safety limit.`);
  }
  let paragraphs = [];
  try {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const docXml = await zip.file("word/document.xml")?.async("string");
    if (!docXml) throw new Error("Missing word/document.xml inside .docx.");
    const parsed = new DOMParser().parseFromString(docXml, "application/xml");
    const pNodes = [...parsed.getElementsByTagNameNS("*", "p")];
    paragraphs = pNodes.map((p) => {
      const tNodes = [...p.getElementsByTagNameNS("*", "t")];
      return tNodes.map((t) => t.textContent || "").join("");
    });
  } catch {
    throw new Error(`"${file.name}" could not be read as a valid .docx document.`);
  }

  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const margin = 50;
  const fontSize = 11;
  const lineHeight = 16;

  let page = doc.addPage([595.28, 841.89]);
  let y = page.getHeight() - margin;

  const lines = [];
  for (const para of paragraphs) {
    if (!para.trim()) {
      lines.push("");
    } else {
      lines.push(...wrapText(para, 86));
    }
  }
  if (!lines.length) lines.push("(Empty document)");

  for (const line of lines) {
    if (y < margin + lineHeight) {
      page = doc.addPage([595.28, 841.89]);
      y = page.getHeight() - margin;
    }
    if (line) {
      page.drawText(line, { x: margin, y, size: fontSize, font, color: rgb(0.12, 0.16, 0.24) });
    }
    y -= lineHeight;
  }

  return await doc.save();
}

export async function excelToPDF(file) {
  if (!file) throw new Error("Choose an Excel (.xlsx/.xls) or CSV file.");
  if (file.size > MAX_FILE_MB * 1024 * 1024) {
    throw new Error(`"${file.name}" exceeds the ${MAX_FILE_MB} MB safety limit.`);
  }
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  if (!wb.SheetNames.length) throw new Error("No sheets found in spreadsheet.");

  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const boldFont = await doc.embedFont(StandardFonts.HelveticaBold);
  const margin = 40;
  const fontSize = 9.5;
  const rowHeight = 15;

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false });
    let page = doc.addPage([841.89, 595.28]);
    let y = page.getHeight() - margin;

    page.drawText(toWinAnsiSafe(`Sheet: ${sheetName}`), {
      x: margin,
      y,
      size: 12,
      font: boldFont,
      color: rgb(0.91, 0.28, 0.33)
    });
    y -= 22;

    for (const r of rows) {
      if (!Array.isArray(r) || !r.length) continue;
      if (y < margin + rowHeight) {
        page = doc.addPage([841.89, 595.28]);
        y = page.getHeight() - margin;
      }
      const rowText = toWinAnsiSafe(r.map((c) => (c == null ? "" : String(c))).join("  |  ")).slice(0, 140);
      page.drawText(rowText, { x: margin, y, size: fontSize, font, color: rgb(0.15, 0.2, 0.3) });
      y -= rowHeight;
    }
  }

  return await doc.save();
}

export async function compressImage(file, { quality = 0.72, maxWidth = 1920 } = {}) {
  if (!file) throw new Error("Choose an image to compress.");
  if (file.size > MAX_FILE_MB * 1024 * 1024) {
    throw new Error(`"${file.name}" exceeds the ${MAX_FILE_MB} MB safety limit.`);
  }
  if (typeof createImageBitmap !== "function") {
    throw new Error("Image compression is not supported in this browser.");
  }

  const bmp = await createImageBitmap(file);
  const scale = bmp.width > maxWidth ? maxWidth / bmp.width : 1;
  const w = Math.max(1, Math.round(bmp.width * scale));
  const h = Math.max(1, Math.round(bmp.height * scale));

  const canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  try {
    const ctx = canvas.getContext("2d", { alpha: false });
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(bmp, 0, 0, w, h);
    bmp.close?.();

    const q = Math.min(0.95, Math.max(0.2, Number(quality) || 0.72));
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/jpeg", q));
    if (!blob) throw new Error("Failed to encode compressed image.");
    const arr = new Uint8Array(await blob.arrayBuffer());
    return { bytes: arr, mime: "image/jpeg", ext: "jpg" };
  } finally {
    canvas.width = 0;
    canvas.height = 0;
  }
}

export async function extractPagesPDF(file, rangeText) {
  const source = await loadPdf(file);
  const indexes = parsePageRange(rangeText, source.getPageCount());
  const output = await PDFDocument.create();
  const pages = await output.copyPages(source, indexes);
  pages.forEach((p) => output.addPage(p));
  return await output.save();
}

export async function organizePDF(file, orderText) {
  const source = await loadPdf(file);
  const pageCount = source.getPageCount();
  const parts = String(orderText || "")
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean);
  if (!parts.length) {
    throw new Error(`Enter a page order from 1 to ${pageCount}, for example: 2,1,3`);
  }
  const indexes = [];
  for (const part of parts) {
    if (!/^\d+$/.test(part)) {
      throw new Error(`Invalid page number "${part}". Enter comma-separated page numbers like 2,1,3.`);
    }
    const p = Number(part);
    if (p < 1 || p > pageCount) {
      throw new Error(`Page ${p} is out of range (1 to ${pageCount}).`);
    }
    indexes.push(p - 1);
  }
  const output = await PDFDocument.create();
  const copied = await output.copyPages(source, indexes);
  copied.forEach((page) => output.addPage(page));
  return await output.save();
}

export async function editPDF(
  file,
  {
    text = "",
    imageFile = null,
    pageRange = "1",
    fontSize = 14,
    position = "top-left",
    xRatio = null,
    yRatio = null
  } = {}
) {
  const cleanText = String(text || "").trim();
  if (!cleanText && !imageFile) {
    throw new Error("Enter text or choose an image to add to the PDF.");
  }

  const doc = await loadPdf(file);
  const total = doc.getPageCount();
  const targetIndexes =
    String(pageRange || "").trim().toLowerCase() === "all"
      ? doc.getPageIndices()
      : parsePageRange(pageRange || "1", total);

  const font = await doc.embedFont(StandardFonts.HelveticaBold);
  const size = Math.max(8, Math.min(48, Number(fontSize) || 14));
  const wrapped = cleanText ? wrapText(cleanText, 68) : [];
  const embeddedImg = imageFile ? await embedAnyImage(doc, imageFile) : null;

  const hasCustomXY =
    typeof xRatio === "number" &&
    Number.isFinite(xRatio) &&
    typeof yRatio === "number" &&
    Number.isFinite(yRatio);

  for (const idx of targetIndexes) {
    const page = doc.getPage(idx);
    const { width, height } = page.getSize();
    const margin = 44;

    if (embeddedImg) {
      const imgW = Math.min(180, width * 0.32);
      const imgH = (embeddedImg.height / embeddedImg.width) * imgW;

      let imgX = margin;
      let imgY = height - imgH - margin;
      if (hasCustomXY) {
        const clampedX = Math.max(0, Math.min(1, xRatio));
        const clampedY = Math.max(0, Math.min(1, yRatio));
        imgX = Math.max(12, Math.min(width - imgW - 12, clampedX * width - imgW / 2));
        imgY = Math.max(12, Math.min(height - imgH - 12, height - clampedY * height - imgH / 2));
      } else if (position === "top-right") {
        imgX = Math.max(margin, width - imgW - margin);
        imgY = height - imgH - margin;
      } else if (position === "center") {
        imgX = (width - imgW) / 2;
        imgY = (height - imgH) / 2;
      } else if (position === "bottom-left") {
        imgX = margin;
        imgY = margin;
      } else if (position === "bottom-right") {
        imgX = Math.max(margin, width - imgW - margin);
        imgY = margin;
      }

      page.drawImage(embeddedImg, { x: imgX, y: imgY, width: imgW, height: imgH });
    }

    if (wrapped.length) {
      let textX = margin;
      let textY = height - margin - size;

      if (hasCustomXY) {
        const clampedX = Math.max(0, Math.min(1, xRatio));
        const clampedY = Math.max(0, Math.min(1, yRatio));
        textX = Math.max(16, Math.min(width - 240, clampedX * width));
        textY = Math.max(24, Math.min(height - 24, height - clampedY * height));
      } else if (position === "top-right") {
        textX = Math.max(margin, width - 240);
        textY = height - margin - size;
      } else if (position === "center") {
        textX = Math.max(margin, width * 0.15);
        textY = height * 0.5 + ((wrapped.length - 1) * (size + 6)) / 2;
      } else if (position === "bottom-left") {
        textX = margin;
        textY = margin + wrapped.length * (size + 6);
      } else if (position === "bottom-right") {
        textX = Math.max(margin, width - 240);
        textY = margin + wrapped.length * (size + 6);
      }

      for (const line of wrapped) {
        page.drawText(line, {
          x: textX,
          y: Math.max(20, Math.min(height - 20, textY)),
          size,
          font,
          color: rgb(0.1, 0.14, 0.24)
        });
        textY -= size + 6;
      }
    }
  }

  return await doc.save();
}

export async function signPDF(file, { signatureText = "", signatureImageFile = null, pageRange = "1" } = {}) {
  const hasText = Boolean(String(signatureText || "").trim());
  const hasImg = Boolean(signatureImageFile);
  if (!hasText && !hasImg) {
    throw new Error("Enter a signature name/text or attach a signature image.");
  }

  const doc = await loadPdf(file);
  const total = doc.getPageCount();
  const targetIndexes =
    String(pageRange || "").trim().toLowerCase() === "all"
      ? doc.getPageIndices()
      : parsePageRange(pageRange || "1", total);

  const font = await doc.embedFont(StandardFonts.HelveticaOblique);
  const sigImg = hasImg ? await embedAnyImage(doc, signatureImageFile) : null;

  for (const idx of targetIndexes) {
    const page = doc.getPage(idx);
    const { width } = page.getSize();
    if (sigImg) {
      const targetW = Math.min(160, width * 0.28);
      const targetH = (sigImg.height / sigImg.width) * targetW;
      page.drawImage(sigImg, {
        x: Math.max(40, width - targetW - 50),
        y: 44,
        width: targetW,
        height: targetH
      });
    }
    if (hasText) {
      const safeSig = toWinAnsiSafe(signatureText.trim());
      page.drawText(`Signed: ${safeSig}`, {
        x: Math.max(40, width - 220),
        y: 34,
        size: 12,
        font,
        color: rgb(0.11, 0.22, 0.48)
      });
    }
  }

  return await doc.save();
}

// --- Real PDF Standard Security Handler (RC4-128 / V=2 R=3) for native viewer password prompts ---
const PDF_PAD_BYTES = new Uint8Array([
  0x28, 0xBF, 0x4E, 0x5E, 0x4E, 0x75, 0x8A, 0x41, 0x64, 0x00, 0x4E, 0x56, 0xFF, 0xFA, 0x01, 0x08,
  0x2E, 0x2E, 0x00, 0xB6, 0xD0, 0x68, 0x3E, 0x80, 0x2F, 0x0C, 0xA9, 0xFE, 0x64, 0x53, 0x69, 0x7A
]);

function md5Bytes(input) {
  const bytes = input instanceof Uint8Array ? input : new TextEncoder().encode(String(input));
  const origLenBits = bytes.length * 8;
  const padLen = (((bytes.length + 8) + 63) & ~63);
  const msg = new Uint8Array(padLen);
  msg.set(bytes);
  msg[bytes.length] = 0x80;
  const view = new DataView(msg.buffer);
  view.setUint32(padLen - 8, origLenBits >>> 0, true);
  view.setUint32(padLen - 4, Math.floor(origLenBits / 0x100000000), true);

  const S = [
    7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22,
    5,  9, 14, 20, 5,  9, 14, 20, 5,  9, 14, 20, 5,  9, 14, 20,
    4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23,
    6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21
  ];
  const K = new Uint32Array(64);
  for (let i = 0; i < 64; i++) {
    K[i] = Math.floor(Math.abs(Math.sin(i + 1)) * 0x100000000) >>> 0;
  }

  let a0 = 0x67452301;
  let b0 = 0xefcdab89;
  let c0 = 0x98badcfe;
  let d0 = 0x10325476;
  const rotl = (x, c) => ((x << c) | (x >>> (32 - c))) >>> 0;

  for (let offset = 0; offset < padLen; offset += 64) {
    const M = new Uint32Array(16);
    for (let j = 0; j < 16; j++) {
      M[j] = view.getUint32(offset + j * 4, true);
    }
    let A = a0, B = b0, C = c0, D = d0;
    for (let i = 0; i < 64; i++) {
      let F, g;
      if (i < 16) { F = (B & C) | (~B & D); g = i; }
      else if (i < 32) { F = (D & B) | (~D & C); g = (5 * i + 1) % 16; }
      else if (i < 48) { F = B ^ C ^ D; g = (3 * i + 5) % 16; }
      else { F = C ^ (B | ~D); g = (7 * i) % 16; }
      const temp = D;
      D = C;
      C = B;
      B = (B + rotl((A + F + K[i] + M[g]) >>> 0, S[i])) >>> 0;
      A = temp;
    }
    a0 = (a0 + A) >>> 0;
    b0 = (b0 + B) >>> 0;
    c0 = (c0 + C) >>> 0;
    d0 = (d0 + D) >>> 0;
  }

  const out = new Uint8Array(16);
  const outView = new DataView(out.buffer);
  outView.setUint32(0, a0, true);
  outView.setUint32(4, b0, true);
  outView.setUint32(8, c0, true);
  outView.setUint32(12, d0, true);
  return out;
}

function rc4Crypt(key, data) {
  const S = new Uint8Array(256);
  for (let i = 0; i < 256; i++) S[i] = i;
  let j = 0;
  for (let i = 0; i < 256; i++) {
    j = (j + S[i] + key[i % key.length]) & 0xff;
    const tmp = S[i]; S[i] = S[j]; S[j] = tmp;
  }
  const out = new Uint8Array(data.length);
  let i = 0;
  j = 0;
  for (let k = 0; k < data.length; k++) {
    i = (i + 1) & 0xff;
    j = (j + S[i]) & 0xff;
    const tmp = S[i]; S[i] = S[j]; S[j] = tmp;
    out[k] = data[k] ^ S[(S[i] + S[j]) & 0xff];
  }
  return out;
}

function padPdfPassword(pw) {
  const raw = new TextEncoder().encode(String(pw || ""));
  const out = new Uint8Array(32);
  const copyLen = Math.min(raw.length, 32);
  out.set(raw.subarray(0, copyLen));
  if (copyLen < 32) {
    out.set(PDF_PAD_BYTES.subarray(0, 32 - copyLen), copyLen);
  }
  return out;
}

function toPdfHexString(bytes) {
  return "<" + Array.from(bytes, (b) => b.toString(16).padStart(2, "0").toUpperCase()).join("") + ">";
}

function buildStandardSecurityKeys(userPassword, ownerPassword, permissions, fileIdBytes) {
  const keyLen = 16; // 128-bit RC4 (V=2, R=3)
  const paddedUser = padPdfPassword(userPassword);
  const paddedOwner = padPdfPassword(ownerPassword || userPassword);

  // O entry (Algorithm 3 in PDF 1.4 spec)
  let oHash = md5Bytes(paddedOwner);
  for (let k = 0; k < 50; k++) oHash = md5Bytes(oHash.subarray(0, keyLen));
  let oVal = rc4Crypt(oHash.subarray(0, keyLen), paddedUser);
  for (let i = 1; i <= 19; i++) {
    const xKey = new Uint8Array(keyLen);
    for (let idx = 0; idx < keyLen; idx++) xKey[idx] = oHash[idx] ^ i;
    oVal = rc4Crypt(xKey, oVal);
  }

  // Encryption key (Algorithm 2 in PDF 1.4 spec)
  const permBytes = new Uint8Array(4);
  new DataView(permBytes.buffer).setInt32(0, permissions | 0, true);
  const seed = new Uint8Array(paddedUser.length + oVal.length + 4 + fileIdBytes.length);
  let pos = 0;
  seed.set(paddedUser, pos); pos += paddedUser.length;
  seed.set(oVal, pos); pos += oVal.length;
  seed.set(permBytes, pos); pos += 4;
  seed.set(fileIdBytes, pos);

  let encKey = md5Bytes(seed);
  for (let k = 0; k < 50; k++) encKey = md5Bytes(encKey.subarray(0, keyLen));
  const fileKey = encKey.slice(0, keyLen);

  // U entry (Algorithm 5 for R=3 in PDF 1.4 spec)
  const uSeed = new Uint8Array(32 + fileIdBytes.length);
  uSeed.set(PDF_PAD_BYTES, 0);
  uSeed.set(fileIdBytes, 32);
  let uVal = rc4Crypt(fileKey, md5Bytes(uSeed));
  for (let i = 1; i <= 19; i++) {
    const xKey = new Uint8Array(keyLen);
    for (let idx = 0; idx < keyLen; idx++) xKey[idx] = fileKey[idx] ^ i;
    uVal = rc4Crypt(xKey, uVal);
  }
  const uFull = new Uint8Array(32);
  uFull.set(uVal, 0);
  uFull.set(md5Bytes(new TextEncoder().encode("flex-pdf-u-salt")).subarray(0, 16), 16);

  return { fileKey, oVal, uVal: uFull };
}

function objectKey(fileKey, objNum, genNum) {
  const buf = new Uint8Array(fileKey.length + 5);
  buf.set(fileKey, 0);
  buf[fileKey.length] = objNum & 0xff;
  buf[fileKey.length + 1] = (objNum >>> 8) & 0xff;
  buf[fileKey.length + 2] = (objNum >>> 16) & 0xff;
  buf[fileKey.length + 3] = genNum & 0xff;
  buf[fileKey.length + 4] = (genNum >>> 8) & 0xff;
  return md5Bytes(buf).subarray(0, Math.min(fileKey.length + 5, 16));
}

function encryptPdfBytesWithPassword(pdfBytes, password) {
  const latin1 = Array.from(pdfBytes, (b) => String.fromCharCode(b)).join("");
  const objRegex = /(\d+)\s+(\d+)\s+obj\b([\s\S]*?)endobj/g;
  const objects = [];
  let m;
  while ((m = objRegex.exec(latin1)) !== null) {
    objects.push({
      objNum: Number(m[1]),
      genNum: Number(m[2]),
      body: m[3]
    });
  }
  if (!objects.length) {
    throw new Error("Could not parse PDF objects to encrypt.");
  }

  const rootMatch = latin1.match(/\/Root\s+(\d+\s+\d+\s+R)/);
  if (!rootMatch) {
    throw new Error("PDF /Root catalog reference not found.");
  }
  const rootRef = rootMatch[1];

  const fileIdBytes = crypto.getRandomValues(new Uint8Array(16));
  // Require password on open (user password required; deny printing/modification unless unlocked)
  const permissions = -3904; // 0xFFFFF0C0
  const { fileKey, oVal, uVal } = buildStandardSecurityKeys(password, password, permissions, fileIdBytes);

  const encryptObjNum = objects.reduce((max, o) => Math.max(max, o.objNum), 0) + 1;
  const parts = [];
  const offsets = new Map();
  let curOffset = 0;

  const writeStr = (s) => {
    parts.push(s);
    curOffset += s.length;
  };
  const writeBytes = (u8) => {
    const s = Array.from(u8, (b) => String.fromCharCode(b)).join("");
    parts.push(s);
    curOffset += s.length;
  };

  writeStr("%PDF-1.4\n");

  for (const obj of objects) {
    offsets.set(obj.objNum, curOffset);
    const kObj = objectKey(fileKey, obj.objNum, obj.genNum);
    const streamMatch = obj.body.match(/^([\s\S]*?\bstream)\r?\n([\s\S]*?)\r?\nendstream(\s*)$/);
    if (streamMatch) {
      const dictPart = streamMatch[1];
      const rawStreamStr = streamMatch[2];
      const tailPart = streamMatch[3] || "";
      const rawStreamBytes = Uint8Array.from(rawStreamStr, (ch) => ch.charCodeAt(0) & 0xff);
      const encStreamBytes = rc4Crypt(kObj, rawStreamBytes);
      const cleanDict = dictPart.replace(/\/Length\s+\d+/, `/Length ${encStreamBytes.length}`);

      writeStr(`${obj.objNum} ${obj.genNum} obj\n${cleanDict}\n`);
      writeBytes(encStreamBytes);
      writeStr(`\nendstream${tailPart}endobj\n`);
    } else {
      const encBody = obj.body.replace(/\((?:\\.|[^\\)])*\)/g, (lit) => {
        const inner = lit.slice(1, -1).replace(/\\([()\\])/g, "$1");
        const raw = Uint8Array.from(inner, (ch) => ch.charCodeAt(0) & 0xff);
        return toPdfHexString(rc4Crypt(kObj, raw));
      });
      writeStr(`${obj.objNum} ${obj.genNum} obj${encBody}endobj\n`);
    }
  }

  offsets.set(encryptObjNum, curOffset);
  writeStr(
    `${encryptObjNum} 0 obj\n<< /Filter /Standard /V 2 /R 3 /Length 128 /P ${permissions} /O ${toPdfHexString(oVal)} /U ${toPdfHexString(uVal)} >>\nendobj\n`
  );

  const maxObj = encryptObjNum;
  const xrefOffset = curOffset;
  writeStr(`xref\n0 ${maxObj + 1}\n0000000000 65535 f \n`);
  for (let n = 1; n <= maxObj; n++) {
    const off = offsets.get(n) || 0;
    writeStr(`${String(off).padStart(10, "0")} 00000 n \n`);
  }

  const idHex = toPdfHexString(fileIdBytes);
  writeStr(
    `trailer\n<< /Size ${maxObj + 1} /Root ${rootRef} /Encrypt ${encryptObjNum} 0 R /ID [${idHex} ${idHex}] >>\nstartxref\n${xrefOffset}\n%%EOF\n`
  );

  const combinedStr = parts.join("");
  return Uint8Array.from(combinedStr, (ch) => ch.charCodeAt(0) & 0xff);
}

export async function protectPDF(file, password) {
  if (!file) throw new Error("Please select a PDF file.");
  if (!password || String(password).length < 4) {
    throw new Error("Password must be at least 4 characters long.");
  }
  const rawBytes = new Uint8Array(await file.arrayBuffer());
  if (!isPdfHeaderBytes(rawBytes)) {
    throw new Error("Please select a valid PDF file.");
  }
  const res = await fetch("/api/protect-pdf", {
    method: "POST",
    headers: {
      "Content-Type": "application/pdf",
      "X-PDF-Password": encodeURIComponent(String(password))
    },
    body: rawBytes
  });
  if (!res.ok) {
    const msg = await res.text().catch(() => "");
    throw new Error(msg || `PDF encryption failed (HTTP ${res.status}).`);
  }
  return new Uint8Array(await res.arrayBuffer());
}
export function parsePageRange(input, pageCount) {
  const selected = new Set();
  const parts = String(input || "")
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean);
  if (!parts.length) throw new Error("Enter pages, for example 1,3-5.");
  for (const part of parts) {
    const match = part.match(/^(\d+)(?:\s*-\s*(\d+))?$/);
    if (!match) throw new Error(`Invalid page range: ${part}`);
    const start = Number(match[1]);
    const end = Number(match[2] || match[1]);
    if (start < 1 || end < start || end > pageCount) {
      throw new Error(`Page range must be between 1 and ${pageCount}.`);
    }
    for (let p = start; p <= end; p++) selected.add(p - 1);
  }
  return [...selected].sort((a, b) => a - b);
}

export function downloadBytes(bytes, filename, mime = "application/pdf") {
  const blob = new Blob([bytes], { type: mime });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export async function renderPdfPagePreview(file, pageNumber = 1, maxWidth = 540) {
  const pdf = await openWithPdfJs(file);
  try {
    const safePage = Math.max(1, Math.min(pdf.numPages, Number(pageNumber) || 1));
    const page = await pdf.getPage(safePage);
    const canvas = document.createElement("canvas");
    try {
      const baseViewport = page.getViewport({ scale: 1 });
      const scale = Math.min(2, Math.max(0.4, maxWidth / baseViewport.width));
      const viewport = page.getViewport({ scale });
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      const ctx = canvas.getContext("2d", { alpha: false });
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport }).promise;
      const dataUrl = canvas.toDataURL("image/jpeg", 0.85);
      return {
        dataUrl,
        pageNumber: safePage,
        numPages: pdf.numPages,
        width: canvas.width,
        height: canvas.height
      };
    } finally {
      canvas.width = 0;
      canvas.height = 0;
      page.cleanup?.();
    }
  } finally {
    await pdf.destroy?.();
  }
}

// === F.L.E.X. PDF Split PDF Upgrade Helpers ===
export async function extractPagesToSinglePdf(file, pageNumbers) {
  await validatePdfFile(file, MAX_FILE_MB);
  const srcBytes = await file.arrayBuffer();
  const srcDoc = await PDFDocument.load(srcBytes);
  const total = srcDoc.getPageCount();
  const validPages = (pageNumbers || []).filter((p) => Number.isInteger(p) && p >= 1 && p <= total);
  if (!validPages.length) {
    throw new Error("Select at least one valid page number to extract.");
  }
  const outDoc = await PDFDocument.create();
  const copied = await outDoc.copyPages(srcDoc, validPages.map((p) => p - 1));
  copied.forEach((pg) => outDoc.addPage(pg));
  return await outDoc.save();
}

export async function extractPagesToZip(file, pageGroups, namingPrefix = "page") {
  await validatePdfFile(file, MAX_FILE_MB);
  const srcBytes = await file.arrayBuffer();
  const srcDoc = await PDFDocument.load(srcBytes);
  const total = srcDoc.getPageCount();
  if (!Array.isArray(pageGroups) || !pageGroups.length) {
    throw new Error("No page groups to package into a ZIP.");
  }

  const zip = new JSZip();
  let addedCount = 0;

  for (let i = 0; i < pageGroups.length; i++) {
    const group = pageGroups[i];
    const pages = (Array.isArray(group) ? group : group?.pages || []).filter(
      (p) => Number.isInteger(p) && p >= 1 && p <= total
    );
    if (!pages.length) continue;

    const singleDoc = await PDFDocument.create();
    const copied = await singleDoc.copyPages(srcDoc, pages.map((p) => p - 1));
    copied.forEach((pg) => singleDoc.addPage(pg));
    const bytes = await singleDoc.save();

    const label =
      group?.label ||
      (pages.length === 1
        ? `${namingPrefix}-${pages[0]}.pdf`
        : `${namingPrefix}-${pages[0]}-${pages[pages.length - 1]}.pdf`);
    zip.file(label, bytes);
    addedCount += 1;
  }

  if (!addedCount) {
    throw new Error("No valid pages matched for ZIP export.");
  }

  return await zip.generateAsync({ type: "blob" });
}

export async function detectSmartRanges(file) {
  await validatePdfFile(file, MAX_FILE_MB);
  const bytes = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: bytes }).promise;
  const totalPages = pdf.numPages || 1;
  const headingPattern = /^(chapter\s+\d+|part\s+\d+|section\s+\d+|\d+\.\s+[A-Z][A-Za-z0-9\s-]{2,40}|appendix\s+[A-Z0-9])/i;
  const splitStarts = [1];

  try {
    for (let p = 1; p <= totalPages; p++) {
      const page = await pdf.getPage(p);
      const textContent = await page.getTextContent();
      const lines = [];
      let currentLine = "";
      for (const item of textContent.items || []) {
        if (typeof item.str === "string") {
          currentLine += item.str;
          if (item.hasEOL) {
            const trimmed = currentLine.trim();
            if (trimmed) lines.push(trimmed);
            currentLine = "";
          }
        }
      }
      if (currentLine.trim()) lines.push(currentLine.trim());

      const hasBreakHeading = lines.slice(0, 8).some((ln) => headingPattern.test(ln));
      if (hasBreakHeading && p > 1 && !splitStarts.includes(p)) {
        splitStarts.push(p);
      }
    }
  } finally {
    await pdf.destroy?.();
  }

  splitStarts.sort((a, b) => a - b);
  if (splitStarts.length <= 1) {
    return {
      detected: false,
      reason:
        "No clear chapter or section headings were detected locally in this PDF. Review or switch to Custom or Fixed range mode.",
      ranges: [{ id: "smart-1", start: 1, end: totalPages }]
    };
  }

  const ranges = splitStarts.map((startPage, idx) => {
    const nextStart = splitStarts[idx + 1];
    const endPage = nextStart ? Math.max(startPage, nextStart - 1) : totalPages;
    return {
      id: `smart-${idx + 1}`,
      start: startPage,
      end: endPage
    };
  });

  return {
    detected: true,
    reason: `Detected ${ranges.length} logical section(s) from page headings. Verify and adjust ranges before splitting.`,
    ranges
  };
}


import {
  encodeFlxVault,
  decodeFlxVault,
  inspectFlxVaultHeader,
  isPdfHeaderBytes,
  sanitizeVaultFilename,
  sanitizeUnlockedPdfFilename
} from "./flxvault.js";

export async function protectPDFToVault(file, password, options = {}) {
  if (!file) throw new Error("Please select a PDF file.");
  if (!password || String(password).length < 4) {
    throw new Error("Password must be at least 4 characters long.");
  }
  const pdfBytes = new Uint8Array(await file.arrayBuffer());
  if (!isPdfHeaderBytes(pdfBytes)) {
    throw new Error("Selected file does not have a valid PDF header.");
  }
  const vaultBytes = await encodeFlxVault(pdfBytes, password, {
    originalFilename: file.name || "document.pdf",
    iterations: options.iterations
  });
  return {
    bytes: vaultBytes,
    filename: sanitizeVaultFilename(file.name || "document.pdf"),
    originalFilename: sanitizeUnlockedPdfFilename(file.name || "document.pdf")
  };
}

export async function unlockPDFOrVault(file, password) {
  if (!file) throw new Error("Please select a .flxvault or .pdf file.");
  const rawBytes = new Uint8Array(await file.arrayBuffer());
  const isVaultSig =
    rawBytes.length >= 8 &&
    rawBytes[0] === 0x46 && rawBytes[1] === 0x4c && rawBytes[2] === 0x58 && rawBytes[3] === 0x56 &&
    rawBytes[4] === 0x41 && rawBytes[5] === 0x55 && rawBytes[6] === 0x4c && rawBytes[7] === 0x54;

  if (isVaultSig) {
    const meta = inspectFlxVaultHeader(rawBytes);
    const decoded = await decodeFlxVault(rawBytes, password);
    return {
      format: "flxvault",
      version: meta.version,
      bytes: decoded.pdfBytes,
      filename: sanitizeUnlockedPdfFilename(decoded.originalFilename || file.name)
    };
  }

  if (/\.flxvault$/i.test(file.name || "")) {
    throw new Error("Invalid or corrupted .flxvault file: signature check failed.");
  }

  const unlockedBytes = await unlockPDF(file, password);
  return {
    format: "pdf",
    bytes: unlockedBytes,
    filename: sanitizeUnlockedPdfFilename(file.name)
  };
}


export async function batchProtectToVaultZip(fileList, password, onProgress = null) {
  const items = Array.from(fileList || []);
  if (!items.length) throw new Error("Please select at least one PDF file.");
  if (!password || String(password).length < 4) {
    throw new Error("Password must be at least 4 characters long.");
  }

  const results = [];
  const usedNames = new Map();
  const zip = new JSZip();
  let succeeded = 0;
  let failed = 0;

  for (let i = 0; i < items.length; i++) {
    const file = items[i];
    if (typeof onProgress === "function") {
      onProgress({ index: i, total: items.length, filename: file.name, status: "processing" });
    }
    try {
      const pdfBytes = new Uint8Array(await file.arrayBuffer());
      if (!isPdfHeaderBytes(pdfBytes)) throw new Error("Invalid PDF file");
      const vaultBytes = await encodeFlxVault(pdfBytes, password, { originalFilename: file.name });
      const baseVaultName = sanitizeVaultFilename(file.name);
      const count = usedNames.get(baseVaultName) || 0;
      usedNames.set(baseVaultName, count + 1);
      const finalName = count === 0 ? baseVaultName : baseVaultName.replace(/\.flxvault$/i, `-${count + 1}.flxvault`);

      zip.file(finalName, vaultBytes);
      succeeded += 1;
      results.push({ index: i, name: file.name, size: file.size || pdfBytes.length, status: "success", reason: null, outputName: finalName, bytes: vaultBytes });
    } catch (err) {
      failed += 1;
      results.push({ index: i, name: file.name, size: file.size || 0, status: "failed", reason: err?.message || "Encryption failed", outputName: null, bytes: null });
    }
  }

  return {
    total: items.length,
    succeeded,
    failed,
    results,
    zipBytes: succeeded > 0 ? await zip.generateAsync({ type: "uint8array" }) : null,
    zipFilename: "flex-protected-vaults.zip"
  };
}

export async function batchUnlockToPdfZip(fileList, password, onProgress = null) {
  const items = Array.from(fileList || []);
  if (!items.length) throw new Error("Please select at least one .flxvault or .pdf file.");
  if (!password || String(password).length === 0) throw new Error("Please enter the password.");

  const results = [];
  const usedNames = new Map();
  const zip = new JSZip();
  let succeeded = 0;
  let failed = 0;

  for (let i = 0; i < items.length; i++) {
    const file = items[i];
    if (typeof onProgress === "function") {
      onProgress({ index: i, total: items.length, filename: file.name, status: "processing" });
    }
    try {
      const rawBytes = new Uint8Array(await file.arrayBuffer());
      const isVaultMagic =
        rawBytes.length >= 8 &&
        rawBytes[0] === 0x46 && rawBytes[1] === 0x4c && rawBytes[2] === 0x58 && rawBytes[3] === 0x56 &&
        rawBytes[4] === 0x41 && rawBytes[5] === 0x55 && rawBytes[6] === 0x4c && rawBytes[7] === 0x54;

      let pdfBytes;
      let preferredName;
      if (isVaultMagic) {
        const meta = inspectFlxVaultHeader(rawBytes);
        const decoded = await decodeFlxVault(rawBytes, password);
        pdfBytes = decoded.pdfBytes;
        preferredName = sanitizeUnlockedPdfFilename(meta.originalFilename || file.name);
      } else if (/\.flxvault$/i.test(file.name || "")) {
        throw new Error("Corrupted .flxvault container");
      } else {
        pdfBytes = await unlockPDF(file, password);
        preferredName = sanitizeUnlockedPdfFilename(file.name);
      }

      if (!isPdfHeaderBytes(pdfBytes)) throw new Error("Invalid or corrupted PDF output");

      const count = usedNames.get(preferredName) || 0;
      usedNames.set(preferredName, count + 1);
      const finalName = count === 0 ? preferredName : preferredName.replace(/\.pdf$/i, `-${count + 1}.pdf`);

      zip.file(finalName, pdfBytes);
      succeeded += 1;
      results.push({ index: i, name: file.name, size: file.size || rawBytes.length, status: "success", reason: null, outputName: finalName, bytes: pdfBytes });
    } catch (err) {
      failed += 1;
      const msg = String(err?.message || "Unlock failed");
      const reason = /incorrect password|decryption failed/i.test(msg)
        ? "Incorrect password"
        : /corrupted|truncated|invalid|unsupported/i.test(msg)
          ? "Corrupted or invalid file"
          : msg;
      results.push({ index: i, name: file.name, size: file.size || 0, status: "failed", reason, outputName: null, bytes: null });
    }
  }

  return {
    total: items.length,
    succeeded,
    failed,
    results,
    zipBytes: succeeded > 0 ? await zip.generateAsync({ type: "uint8array" }) : null,
    zipFilename: "flex-unlocked-pdfs.zip"
  };
}







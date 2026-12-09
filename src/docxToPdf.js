import JSZip from "jszip";
import { PDFDocument, StandardFonts, rgb } from "pdf-lib";

function parseXml(xmlText) {
  if (!xmlText) return null;
  const doc = new DOMParser().parseFromString(xmlText, "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) return null;
  return doc;
}

function byLocal(root, name) {
  if (!root) return [];
  return [...root.getElementsByTagName("*")].filter((el) => {
    const ln = el.localName || (el.nodeName.includes(":") ? el.nodeName.split(":")[1] : el.nodeName);
    return ln === name;
  });
}

function directByLocal(parent, name) {
  if (!parent) return [];
  return [...parent.childNodes].filter((node) => {
    if (node.nodeType !== 1) return false;
    const ln = node.localName || (node.nodeName.includes(":") ? node.nodeName.split(":")[1] : node.nodeName);
    return ln === name;
  });
}

function sanitizeWinAnsi(str) {
  return String(str || "")
    .replace(/\u2018|\u2019/g, "'")
    .replace(/\u201c|\u201d/g, '"')
    .replace(/\u2013|\u2014/g, "-")
    .replace(/\u2026/g, "...")
    .replace(/[^\x20-\x7E\t]/g, " ");
}

function wrapText(text, font, size, maxWidth) {
  const clean = sanitizeWinAnsi(text);
  if (!clean.trim()) return [""];
  const words = clean.split(/\s+/).filter(Boolean);
  const lines = [];
  let cur = "";
  for (const w of words) {
    const next = cur ? `${cur} ${w}` : w;
    let width = 0;
    try {
      width = font.widthOfTextAtSize(next, size);
    } catch {
      width = next.length * size * 0.5;
    }
    if (!cur || width <= maxWidth) {
      cur = next;
    } else {
      lines.push(cur);
      cur = w;
    }
  }
  if (cur) lines.push(cur);
  return lines.length ? lines : [""];
}

export async function convertDocxBufferToPdfBytes(docxArrayBuffer, onProgress) {
  const zip = await JSZip.loadAsync(docxArrayBuffer);
  const docFile = zip.file("word/document.xml");
  if (!docFile) throw new Error("Invalid .docx file: missing word/document.xml");

  const docXml = parseXml(await docFile.async("string"));
  if (!docXml) throw new Error("Unable to parse word/document.xml");

  let pageW = 612;
  let pageH = 792;
  let margin = 48;

  const sectPr = byLocal(docXml, "sectPr")[0];
  if (sectPr) {
    const pgSz = byLocal(sectPr, "pgSz")[0];
    if (pgSz) {
      const wDxa = Number(pgSz.getAttribute("w:w") || pgSz.getAttribute("w"));
      const hDxa = Number(pgSz.getAttribute("w:h") || pgSz.getAttribute("h"));
      const orient = (pgSz.getAttribute("w:orient") || pgSz.getAttribute("orient") || "").toLowerCase();
      if (!Number.isNaN(wDxa) && wDxa > 0) pageW = wDxa / 20;
      if (!Number.isNaN(hDxa) && hDxa > 0) pageH = hDxa / 20;
      if (orient === "landscape" && pageW < pageH) {
        [pageW, pageH] = [pageH, pageW];
      }
    }
    const pgMar = byLocal(sectPr, "pgMar")[0];
    if (pgMar) {
      const l = Number(pgMar.getAttribute("w:left") || pgMar.getAttribute("left"));
      if (!Number.isNaN(l) && l >= 0) margin = Math.max(24, l / 20);
    }
  }

  const body = byLocal(docXml, "body")[0] || docXml;
  const blocks = [];

  for (const child of body.childNodes) {
    if (child.nodeType !== 1) continue;
    const ln = child.localName || (child.nodeName.includes(":") ? child.nodeName.split(":")[1] : child.nodeName);
    if (ln === "p") {
      const hasPageBreak = byLocal(child, "br").some(
        (b) => (b.getAttribute("w:type") || b.getAttribute("type")) === "page"
      );
      const runs = directByLocal(child, "r").map((r) => {
        const rPr = directByLocal(r, "rPr")[0];
        const bold = Boolean(rPr && byLocal(rPr, "b").length > 0);
        const italic = Boolean(rPr && byLocal(rPr, "i").length > 0);
        const szEl = rPr && byLocal(rPr, "sz")[0];
        const rawSz = szEl && Number(szEl.getAttribute("w:val") || szEl.getAttribute("val"));
        const fontPt = rawSz && !Number.isNaN(rawSz) ? Math.max(6, Math.min(72, rawSz / 2)) : 11;
        const text = byLocal(r, "t").map((t) => t.textContent || "").join("");
        return { text, bold, italic, fontPt };
      });
      blocks.push({ kind: "p", runs, hasPageBreak });
    } else if (ln === "tbl") {
      const rows = directByLocal(child, "tr").map((tr) =>
        directByLocal(tr, "tc").map((tc) =>
          directByLocal(tc, "p")
            .map((p) => byLocal(p, "t").map((t) => t.textContent || "").join(""))
            .join(" ")
            .trim()
        )
      );
      blocks.push({ kind: "tbl", rows });
    }
  }

  const pdfDoc = await PDFDocument.create();
  const regular = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const boldFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const italicFont = await pdfDoc.embedFont(StandardFonts.HelveticaOblique);
  const boldItalicFont = await pdfDoc.embedFont(StandardFonts.HelveticaBoldOblique);

  const pickFont = (b, i) => (b && i ? boldItalicFont : b ? boldFont : i ? italicFont : regular);
  const usableW = Math.max(120, pageW - margin * 2);

  let page = pdfDoc.addPage([pageW, pageH]);
  let y = pageH - margin;

  const newPage = () => {
    page = pdfDoc.addPage([pageW, pageH]);
    y = pageH - margin;
  };

  for (let i = 0; i < blocks.length; i++) {
    if (typeof onProgress === "function") {
      onProgress(Math.round((i / Math.max(1, blocks.length)) * 85) + 8);
    }
    const blk = blocks[i];
    if (blk.kind === "p") {
      for (const run of blk.runs) {
        const clean = sanitizeWinAnsi(run.text);
        if (!clean) continue;
        const f = pickFont(run.bold, run.italic);
        const step = run.fontPt * 1.35;
        for (const line of wrapText(clean, f, run.fontPt, usableW)) {
          if (y - step < margin) newPage();
          page.drawText(line, {
            x: margin,
            y: y - run.fontPt,
            size: run.fontPt,
            font: f,
            color: rgb(0.11, 0.13, 0.17),
          });
          y -= step;
        }
      }
      y -= blk.runs.length ? 4 : 10;
      if (blk.hasPageBreak && i < blocks.length - 1) newPage();
    } else if (blk.kind === "tbl" && blk.rows.length) {
      const cols = Math.max(1, ...blk.rows.map((r) => r.length));
      const colW = usableW / cols;
      for (const row of blk.rows) {
        const wrapped = row.map((cell) => wrapText(cell, regular, 9.5, Math.max(24, colW - 8)));
        const maxLines = Math.max(1, ...wrapped.map((w) => w.length));
        const rowH = Math.max(20, maxLines * 12.5 + 6);
        if (y - rowH < margin) newPage();
        for (let c = 0; c < cols; c++) {
          const x = margin + c * colW;
          page.drawRectangle({
            x,
            y: y - rowH,
            width: colW,
            height: rowH,
            borderColor: rgb(0.75, 0.78, 0.83),
            borderWidth: 0.7,
          });
          (wrapped[c] || []).forEach((ln, lIdx) => {
            page.drawText(ln, {
              x: x + 4,
              y: y - 11 - lIdx * 12.5,
              size: 9.5,
              font: regular,
              color: rgb(0.12, 0.14, 0.18),
            });
          });
        }
        y -= rowH;
      }
      y -= 8;
    }
  }

  if (typeof onProgress === "function") onProgress(98);
  return await pdfDoc.save();
}
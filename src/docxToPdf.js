import JSZip from "jszip";
import { PDFDocument, StandardFonts, rgb } from "pdf-lib";

function parseXml(xmlText) {
  if (!xmlText) return null;
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlText, "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) return null;
  return doc;
}

function getElementsByLocalName(root, localName) {
  if (!root) return [];
  const all = root.getElementsByTagName("*");
  const out = [];
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    const name = el.localName || (el.nodeName && el.nodeName.includes(":") ? el.nodeName.split(":")[1] : el.nodeName);
    if (name === localName) out.push(el);
  }
  return out;
}

function getDirectChildrenByLocalName(parent, localName) {
  if (!parent) return [];
  const out = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child.nodeType !== 1) continue;
    const name =
      child.localName ||
      (child.nodeName && child.nodeName.includes(":") ? child.nodeName.split(":")[1] : child.nodeName);
    if (name === localName) out.push(child);
  }
  return out;
}

function parseRelationshipMap(relsXmlText) {
  const map = new Map();
  const doc = parseXml(relsXmlText);
  if (!doc) return map;
  const rels = getElementsByLocalName(doc, "Relationship");
  for (const r of rels) {
    const id = r.getAttribute("Id");
    const target = r.getAttribute("Target");
    if (id && target) {
      map.set(id, target.replace(/^\/+/, ""));
    }
  }
  return map;
}

function extractRunsFromParagraph(pEl, relMap, pageNumPlaceholder, totalPagesPlaceholder) {
  const runs = [];
  const pPr = getDirectChildrenByLocalName(pEl, "pPr")[0];
  let align = "left";
  if (pPr) {
    const jc = getElementsByLocalName(pPr, "jc")[0];
    const val = (jc?.getAttribute("w:val") || jc?.getAttribute("val") || "").toLowerCase();
    if (val === "center") align = "center";
    else if (val === "right" || val === "end") align = "right";
  }

  let hasPageBreak = false;
  const childNodes = pEl.childNodes;
  for (let i = 0; i < childNodes.length; i++) {
    const node = childNodes[i];
    if (node.nodeType !== 1) continue;
    const name =
      node.localName ||
      (node.nodeName && node.nodeName.includes(":") ? node.nodeName.split(":")[1] : node.nodeName);

    if (name === "r") {
      const rPr = getDirectChildrenByLocalName(node, "rPr")[0];
      const bold = Boolean(rPr && getElementsByLocalName(rPr, "b").length > 0);
      const italic = Boolean(rPr && getElementsByLocalName(rPr, "i").length > 0);
      let fontSizePt = 11;
      if (rPr) {
        const sz = getElementsByLocalName(rPr, "sz")[0];
        const rawSz = sz?.getAttribute("w:val") || sz?.getAttribute("val");
        const parsedSz = rawSz ? Number(rawSz) / 2 : NaN;
        if (!Number.isNaN(parsedSz) && parsedSz >= 6 && parsedSz <= 72) {
          fontSizePt = parsedSz;
        }
      }

      const brEls = getElementsByLocalName(node, "br");
      for (const br of brEls) {
        const brType = br.getAttribute("w:type") || br.getAttribute("type");
        if (brType === "page") hasPageBreak = true;
      }

      const instrEls = getElementsByLocalName(node, "instrText");
      const instrCombined = instrEls.map((el) => el.textContent || "").join(" ");
      if (/\bPAGE\b/i.test(instrCombined)) {
        runs.push({ type: "text", text: String(pageNumPlaceholder), bold, italic, fontSizePt });
      } else if (/\bNUMPAGES\b/i.test(instrCombined)) {
        runs.push({ type: "text", text: String(totalPagesPlaceholder), bold, italic, fontSizePt });
      }

      const tEls = getElementsByLocalName(node, "t");
      const textStr = tEls.map((t) => t.textContent || "").join("");
      if (textStr.length > 0) {
        runs.push({ type: "text", text: textStr, bold, italic, fontSizePt });
      }

      const blips = getElementsByLocalName(node, "blip");
      for (const blip of blips) {
        const rId = blip.getAttribute("r:embed") || blip.getAttribute("embed");
        if (rId && relMap.has(rId)) {
          runs.push({ type: "image", target: relMap.get(rId) });
        }
      }
    } else if (name === "br") {
      const brType = node.getAttribute("w:type") || node.getAttribute("type");
      if (brType === "page") hasPageBreak = true;
    }
  }

  return { align, runs, hasPageBreak };
}

function wrapTextToWidth(text, font, fontSize, maxWidth) {
  if (!text) return [""];
  const words = text.split(/(\s+)/);
  const lines = [];
  let current = "";

  for (const token of words) {
    if (!token) continue;
    const candidate = current + token;
    let w = 0;
    try {
      w = font.widthOfTextAtSize(candidate.trimEnd(), fontSize);
    } catch {
      w = candidate.length * fontSize * 0.5;
    }
    if (w <= maxWidth || !current.trim()) {
      current = candidate;
    } else {
      lines.push(current.trimEnd());
      current = token.trimStart();
    }
  }
  if (current.trim().length > 0 || lines.length === 0) {
    lines.push(current.trimEnd());
  }
  return lines;
}

function sanitizeWinAnsi(str) {
  return String(str || "")
    .replace(/\u2018|\u2019/g, "'")
    .replace(/\u201c|\u201d/g, '"')
    .replace(/\u2013|\u2014/g, "-")
    .replace(/\u2026/g, "...")
    .replace(/[^\x20-\x7E\t]/g, " ");
}

export async function convertDocxBufferToPdfBytes(docxArrayBuffer, onProgress) {
  const zip = await JSZip.loadAsync(docxArrayBuffer);
  const docXmlFile = zip.file("word/document.xml");
  if (!docXmlFile) {
    throw new Error("Invalid .docx file: missing word/document.xml");
  }
  const docXmlText = await docXmlFile.async("string");
  const docXml = parseXml(docXmlText);
  if (!docXml) {
    throw new Error("Unable to parse word/document.xml");
  }

  const relsFile = zip.file("word/_rels/document.xml.rels");
  const relsText = relsFile ? await relsFile.async("string") : "";
  const relMap = parseRelationshipMap(relsText);

  const headerTexts = [];
  const footerTexts = [];
  for (const [pathName, fileObj] of Object.entries(zip.files)) {
    if (fileObj.dir) continue;
    if (/^word\/header\d*\.xml$/i.test(pathName)) {
      const hDoc = parseXml(await fileObj.async("string"));
      if (hDoc) {
        const txt = getElementsByLocalName(hDoc, "t")
          .map((t) => t.textContent || "")
          .join(" ")
          .trim();
        if (txt) headerTexts.push(txt);
      }
    } else if (/^word\/footer\d*\.xml$/i.test(pathName)) {
      const fDoc = parseXml(await fileObj.async("string"));
      if (fDoc) {
        const txt = getElementsByLocalName(fDoc, "t")
          .map((t) => t.textContent || "")
          .join(" ")
          .trim();
        if (txt) footerTexts.push(txt);
      }
    }
  }

  // Page size & margins from sectPr (default Letter 612 x 792 pt, 54 pt margins)
  let pageWidth = 612;
  let pageHeight = 792;
  let marginTop = 54;
  let marginBottom = 54;
  let marginLeft = 54;
  let marginRight = 54;

  const sectPr = getElementsByLocalName(docXml, "sectPr")[0];
  if (sectPr) {
    const pgSz = getElementsByLocalName(sectPr, "pgSz")[0];
    if (pgSz) {
      const wDxa = Number(pgSz.getAttribute("w:w") || pgSz.getAttribute("w"));
      const hDxa = Number(pgSz.getAttribute("w:h") || pgSz.getAttribute("h"));
      const orient = (pgSz.getAttribute("w:orient") || pgSz.getAttribute("orient") || "").toLowerCase();
      if (!Number.isNaN(wDxa) && wDxa > 0) pageWidth = wDxa / 20;
      if (!Number.isNaN(hDxa) && hDxa > 0) pageHeight = hDxa / 20;
      if (orient === "landscape" && pageWidth < pageHeight) {
        const tmp = pageWidth;
        pageWidth = pageHeight;
        pageHeight = tmp;
      }
    }
    const pgMar = getElementsByLocalName(sectPr, "pgMar")[0];
    if (pgMar) {
      const t = Number(pgMar.getAttribute("w:top") || pgMar.getAttribute("top"));
      const b = Number(pgMar.getAttribute("w:bottom") || pgMar.getAttribute("bottom"));
      const l = Number(pgMar.getAttribute("w:left") || pgMar.getAttribute("left"));
      const r = Number(pgMar.getAttribute("w:right") || pgMar.getAttribute("right"));
      if (!Number.isNaN(t) && t >= 0) marginTop = Math.max(24, t / 20);
      if (!Number.isNaN(b) && b >= 0) marginBottom = Math.max(24, b / 20);
      if (!Number.isNaN(l) && l >= 0) marginLeft = Math.max(24, l / 20);
      if (!Number.isNaN(r) && r >= 0) marginRight = Math.max(24, r / 20);
    }
  }

  // Preload embedded media bytes
  const mediaCache = new Map();
  for (const [target, relPath] of relMap.entries()) {
    const normalized = relPath.startsWith("word/") ? relPath : `word/${relPath}`;
    const entry = zip.file(normalized) || zip.file(relPath);
    if (entry && !entry.dir) {
      mediaCache.set(target, await entry.async("uint8array"));
    }
  }

  const body = getElementsByLocalName(docXml, "body")[0] || docXml;
  const blocks = [];

  for (let i = 0; i < body.childNodes.length; i++) {
    const node = body.childNodes[i];
    if (node.nodeType !== 1) continue;
    const name =
      node.localName ||
      (node.nodeName && node.nodeName.includes(":") ? node.nodeName.split(":")[1] : node.nodeName);

    if (name === "p") {
      blocks.push({ kind: "paragraph", el: node });
    } else if (name === "tbl") {
      const trs = getDirectChildrenByLocalName(node, "tr");
      const rows = trs.map((tr) => {
        const tcs = getDirectChildrenByLocalName(tr, "tc");
        return tcs.map((tc) => {
          const ps = getDirectChildrenByLocalName(tc, "p");
          return ps
            .map((p) => getElementsByLocalName(p, "t").map((t) => t.textContent || "").join(""))
            .join(" ")
            .trim();
        });
      });
      blocks.push({ kind: "table", rows });
    }
  }

  const pdfDoc = await PDFDocument.create();
  const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const fontItalic = await pdfDoc.embedFont(StandardFonts.HelveticaOblique);
  const fontBoldItalic = await pdfDoc.embedFont(StandardFonts.HelveticaBoldOblique);

  const pickFont = (bold, italic) => {
    if (bold && italic) return fontBoldItalic;
    if (bold) return fontBold;
    if (italic) return fontItalic;
    return fontRegular;
  };

  const usableWidth = Math.max(120, pageWidth - marginLeft - marginRight);
  const pages = [];

  const createNewPage = () => {
    const p = pdfDoc.addPage([pageWidth, pageHeight]);
    pages.push(p);
    return {
      page: p,
      y: pageHeight - marginTop,
    };
  };

  let cur = createNewPage();

  const ensureSpace = (neededHeight) => {
    if (cur.y - neededHeight < marginBottom + 18) {
      cur = createNewPage();
    }
  };

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    if (typeof onProgress === "function") {
      onProgress(Math.round((bIdx / Math.max(1, blocks.length)) * 80) + 10);
    }

    const block = blocks[bIdx];
    if (block.kind === "paragraph") {
      const parsed = extractRunsFromParagraph(block.el, relMap, pages.length, "?");

      for (const run of parsed.runs) {
        if (run.type === "text") {
          const clean = sanitizeWinAnsi(run.text);
          if (!clean) continue;
          const sz = run.fontSizePt || 11;
          const lineHeight = sz * 1.35;
          const f = pickFont(run.bold, run.italic);
          const wrapped = wrapTextToWidth(clean, f, sz, usableWidth);

          for (const wLine of wrapped) {
            ensureSpace(lineHeight);
            let x = marginLeft;
            let lineWidth = 0;
            try {
              lineWidth = f.widthOfTextAtSize(wLine, sz);
            } catch {
              lineWidth = wLine.length * sz * 0.5;
            }
            if (parsed.align === "center") {
              x = marginLeft + Math.max(0, (usableWidth - lineWidth) / 2);
            } else if (parsed.align === "right") {
              x = marginLeft + Math.max(0, usableWidth - lineWidth);
            }
            cur.page.drawText(wLine, {
              x,
              y: cur.y - sz,
              size: sz,
              font: f,
              color: rgb(0.1, 0.1, 0.12),
            });
            cur.y -= lineHeight;
          }
        } else if (run.type === "image") {
          const imgBytes = mediaCache.get(run.target);
          if (!imgBytes) continue;
          let embedded = null;
          try {
            embedded = await pdfDoc.embedPng(imgBytes);
          } catch {
            try {
              embedded = await pdfDoc.embedJpg(imgBytes);
            } catch {
              embedded = null;
            }
          }
          if (embedded) {
            const maxW = Math.min(usableWidth, 420);
            const maxH = Math.min(pageHeight - marginTop - marginBottom - 40, 260);
            const ratio = Math.min(1, maxW / embedded.width, maxH / embedded.height);
            const drawW = Math.max(30, embedded.width * ratio);
            const drawH = Math.max(24, embedded.height * ratio);
            ensureSpace(drawH + 12);
            const x = marginLeft + Math.max(0, (usableWidth - drawW) / 2);
            cur.page.drawImage(embedded, {
              x,
              y: cur.y - drawH,
              width: drawW,
              height: drawH,
            });
            cur.y -= drawH + 10;
          }
        }
      }

      if (parsed.runs.length === 0) {
        ensureSpace(14);
        cur.y -= 10;
      } else {
        cur.y -= 4;
      }

      if (parsed.hasPageBreak) {
        cur = createNewPage();
      }
    } else if (block.kind === "table" && block.rows.length > 0) {
      const colCount = Math.max(1, ...block.rows.map((r) => r.length));
      const colWidth = usableWidth / colCount;
      const cellFontSize = 10;
      const cellLineHeight = 13;

      for (const row of block.rows) {
        const cellLinesPerCol = [];
        let maxLinesInRow = 1;
        for (let c = 0; c < colCount; c++) {
          const cellTxt = sanitizeWinAnsi(row[c] || "");
          const wrapped = wrapTextToWidth(cellTxt, fontRegular, cellFontSize, Math.max(24, colWidth - 10));
          cellLinesPerCol.push(wrapped);
          if (wrapped.length > maxLinesInRow) maxLinesInRow = wrapped.length;
        }
        const rowHeight = Math.max(22, maxLinesInRow * cellLineHeight + 8);
        ensureSpace(rowHeight + 4);

        for (let c = 0; c < colCount; c++) {
          const cellX = marginLeft + c * colWidth;
          const cellY = cur.y - rowHeight;
          cur.page.drawRectangle({
            x: cellX,
            y: cellY,
            width: colWidth,
            height: rowHeight,
            borderColor: rgb(0.75, 0.78, 0.82),
            borderWidth: 0.75,
          });
          const linesForCell = cellLinesPerCol[c] || [];
          linesForCell.forEach((ln, idx) => {
            cur.page.drawText(ln, {
              x: cellX + 5,
              y: cur.y - 12 - idx * cellLineHeight,
              size: cellFontSize,
              font: fontRegular,
              color: rgb(0.12, 0.12, 0.14),
            });
          });
        }
        cur.y -= rowHeight;
      }
      cur.y -= 10;
    }
  }

  // Stamp headers, footers, and page numbers on every generated page
  const totalPagesCount = pages.length;
  const headerLine = sanitizeWinAnsi(headerTexts.join(" | "));
  const footerLine = sanitizeWinAnsi(footerTexts.join(" | "));

  pages.forEach((p, idx) => {
    const pNum = idx + 1;
    if (headerLine) {
      p.drawText(headerLine, {
        x: marginLeft,
        y: pageHeight - Math.max(18, marginTop - 16),
        size: 9,
        font: fontRegular,
        color: rgb(0.4, 0.43, 0.48),
      });
    }
    const pageLabel = footerLine
      ? `${footerLine}  —  Page ${pNum} of ${totalPagesCount}`
      : `Page ${pNum} of ${totalPagesCount}`;
    p.drawText(pageLabel, {
      x: marginLeft,
      y: Math.max(16, marginBottom - 20),
      size: 9,
      font: fontRegular,
      color: rgb(0.4, 0.43, 0.48),
    });
  });

  if (typeof onProgress === "function") {
    onProgress(98);
  }
  return await pdfDoc.save();
}
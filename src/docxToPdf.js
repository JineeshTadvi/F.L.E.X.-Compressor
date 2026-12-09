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
  const list = [];
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    const name =
      el.localName ||
      (el.nodeName && el.nodeName.includes(":") ? el.nodeName.split(":")[1] : el.nodeName);
    if (name === localName) list.push(el);
  }
  return list;
}

function getDirectChildrenByLocalName(parent, localName) {
  if (!parent) return [];
  const list = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType !== 1) continue;
    const name =
      node.localName ||
      (node.nodeName && node.nodeName.includes(":") ? node.nodeName.split(":")[1] : node.nodeName);
    if (name === localName) list.push(node);
  }
  return list;
}

function parseRelationshipMap(relsXml) {
  const map = new Map();
  const doc = parseXml(relsXml);
  if (!doc) return map;
  for (const rel of getElementsByLocalName(doc, "Relationship")) {
    const id = rel.getAttribute("Id");
    const target = rel.getAttribute("Target");
    if (id && target) map.set(id, target.replace(/^\/+/, ""));
  }
  return map;
}

function sanitizePdfText(str) {
  return String(str || "")
    .replace(/\u2018|\u2019/g, "'")
    .replace(/\u201c|\u201d/g, '"')
    .replace(/\u2013|\u2014/g, "-")
    .replace(/\u2026/g, "...")
    .replace(/[^\x20-\x7E\t]/g, " ");
}

function wrapLines(text, font, fontSize, maxWidth) {
  if (!text) return [""];
  const tokens = text.split(/(\s+)/);
  const lines = [];
  let cur = "";

  for (const tok of tokens) {
    if (!tok) continue;
    const next = cur + tok;
    let w = 0;
    try {
      w = font.widthOfTextAtSize(next.trimEnd(), fontSize);
    } catch {
      w = next.length * fontSize * 0.5;
    }
    if (w <= maxWidth || !cur.trim()) {
      cur = next;
    } else {
      lines.push(cur.trimEnd());
      cur = tok.trimStart();
    }
  }
  if (cur.trim().length > 0 || lines.length === 0) {
    lines.push(cur.trimEnd());
  }
  return lines;
}

function parseParagraph(pEl, relMap) {
  const runs = [];
  let align = "left";
  let pageBreakBefore = false;
  let pageBreakAfter = false;

  const pPr = getDirectChildrenByLocalName(pEl, "pPr")[0];
  if (pPr) {
    const jc = getElementsByLocalName(pPr, "jc")[0];
    const jcVal = (jc?.getAttribute("w:val") || jc?.getAttribute("val") || "").toLowerCase();
    if (jcVal === "center") align = "center";
    else if (jcVal === "right" || jcVal === "end") align = "right";

    if (getElementsByLocalName(pPr, "pageBreakBefore").length > 0) {
      pageBreakBefore = true;
    }
  }

  for (let i = 0; i < pEl.childNodes.length; i++) {
    const child = pEl.childNodes[i];
    if (child.nodeType !== 1) continue;
    const name =
      child.localName ||
      (child.nodeName && child.nodeName.includes(":") ? child.nodeName.split(":")[1] : child.nodeName);

    if (name === "r") {
      const rPr = getDirectChildrenByLocalName(child, "rPr")[0];
      const bold = Boolean(rPr && getElementsByLocalName(rPr, "b").length > 0);
      const italic = Boolean(rPr && getElementsByLocalName(rPr, "i").length > 0);
      let fontPt = 11;
      if (rPr) {
        const sz = getElementsByLocalName(rPr, "sz")[0];
        const rawSz = sz?.getAttribute("w:val") || sz?.getAttribute("val");
        const parsed = rawSz ? Number(rawSz) / 2 : NaN;
        if (!Number.isNaN(parsed) && parsed >= 6 && parsed <= 72) fontPt = parsed;
      }

      for (const br of getElementsByLocalName(child, "br")) {
        const brType = br.getAttribute("w:type") || br.getAttribute("type");
        if (brType === "page") pageBreakAfter = true;
      }

      const instr = getElementsByLocalName(child, "instrText")
        .map((el) => el.textContent || "")
        .join(" ");
      if (/\bPAGE\b/i.test(instr)) {
        runs.push({ type: "field", field: "PAGE", bold, italic, fontPt });
      } else if (/\bNUMPAGES\b/i.test(instr)) {
        runs.push({ type: "field", field: "NUMPAGES", bold, italic, fontPt });
      }

      const txt = getElementsByLocalName(child, "t")
        .map((t) => t.textContent || "")
        .join("");
      if (txt.length > 0) {
        runs.push({ type: "text", text: txt, bold, italic, fontPt });
      }

      for (const blip of getElementsByLocalName(child, "blip")) {
        const rId = blip.getAttribute("r:embed") || blip.getAttribute("embed");
        if (rId && relMap.has(rId)) {
          runs.push({ type: "image", target: relMap.get(rId) });
        }
      }
    } else if (name === "br") {
      const brType = child.getAttribute("w:type") || child.getAttribute("type");
      if (brType === "page") pageBreakAfter = true;
    }
  }

  return { align, runs, pageBreakBefore, pageBreakAfter };
}

export async function convertDocxBufferToPdfBytes(docxArrayBuffer, onProgress) {
  const zip = await JSZip.loadAsync(docxArrayBuffer);
  const docXmlFile = zip.file("word/document.xml");
  if (!docXmlFile) {
    throw new Error("Invalid .docx file: missing word/document.xml");
  }
  const docXml = parseXml(await docXmlFile.async("string"));
  if (!docXml) {
    throw new Error("Unable to parse word/document.xml");
  }

  const relsFile = zip.file("word/_rels/document.xml.rels");
  const relMap = parseRelationshipMap(relsFile ? await relsFile.async("string") : "");

  const headerParts = [];
  const footerParts = [];
  for (const [entryPath, entryFile] of Object.entries(zip.files)) {
    if (entryFile.dir) continue;
    if (/^word\/header\d*\.xml$/i.test(entryPath)) {
      const hDoc = parseXml(await entryFile.async("string"));
      if (hDoc) {
        const t = getElementsByLocalName(hDoc, "t").map((el) => el.textContent || "").join(" ").trim();
        if (t) headerParts.push(t);
      }
    } else if (/^word\/footer\d*\.xml$/i.test(entryPath)) {
      const fDoc = parseXml(await entryFile.async("string"));
      if (fDoc) {
        const t = getElementsByLocalName(fDoc, "t").map((el) => el.textContent || "").join(" ").trim();
        if (t) footerParts.push(t);
      }
    }
  }

  // Preserve original DOCX page dimensions, orientation, and margins rather than forcing A4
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
        const swap = pageWidth;
        pageWidth = pageHeight;
        pageHeight = swap;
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

  const mediaMap = new Map();
  for (const [target, relPath] of relMap.entries()) {
    const full = relPath.startsWith("word/") ? relPath : `word/${relPath}`;
    const entry = zip.file(full) || zip.file(relPath);
    if (entry && !entry.dir) {
      mediaMap.set(target, await entry.async("uint8array"));
    }
  }

  const body = getElementsByLocalName(docXml, "body")[0] || docXml;
  const blocks = [];

  for (let i = 0; i < body.childNodes.length; i++) {
    const child = body.childNodes[i];
    if (child.nodeType !== 1) continue;
    const name =
      child.localName ||
      (child.nodeName && child.nodeName.includes(":") ? child.nodeName.split(":")[1] : child.nodeName);

    if (name === "p") {
      blocks.push({ kind: "paragraph", parsed: parseParagraph(child, relMap) });
    } else if (name === "tbl") {
      const trs = getDirectChildrenByLocalName(child, "tr");
      const rows = trs.map((tr) =>
        getDirectChildrenByLocalName(tr, "tc").map((tc) =>
          getDirectChildrenByLocalName(tc, "p")
            .map((p) => getElementsByLocalName(p, "t").map((t) => t.textContent || "").join(""))
            .join(" ")
            .trim()
        )
      );
      blocks.push({ kind: "table", rows });
    }
  }

  const pdfDoc = await PDFDocument.create();
  const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
  const fontItalic = await pdfDoc.embedFont(StandardFonts.HelveticaOblique);
  const fontBoldItalic = await pdfDoc.embedFont(StandardFonts.HelveticaBoldOblique);

  const selectFont = (bold, italic) => {
    if (bold && italic) return fontBoldItalic;
    if (bold) return fontBold;
    if (italic) return fontItalic;
    return fontRegular;
  };

  const usableWidth = Math.max(120, pageWidth - marginLeft - marginRight);
  const pages = [];

  const createPage = () => {
    const p = pdfDoc.addPage([pageWidth, pageHeight]);
    pages.push(p);
    return { page: p, y: pageHeight - marginTop };
  };

  let cur = createPage();

  const ensureSpace = (neededHeight) => {
    if (cur.y - neededHeight < marginBottom + 20) {
      cur = createPage();
    }
  };

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    if (typeof onProgress === "function") {
      onProgress(Math.round((bIdx / Math.max(1, blocks.length)) * 80) + 10);
    }

    const block = blocks[bIdx];
    if (block.kind === "paragraph") {
      const { align, runs, pageBreakBefore, pageBreakAfter } = block.parsed;
      if (pageBreakBefore && pages.length > 0 && cur.y < pageHeight - marginTop - 4) {
        cur = createPage();
      }

      for (const run of runs) {
        if (run.type === "text" || run.type === "field") {
          const rawStr =
            run.type === "field"
              ? run.field === "PAGE"
                ? `Page ${pages.length}`
                : "Total Pages"
              : run.text;
          const clean = sanitizePdfText(rawStr);
          if (!clean) continue;

          const fontSize = run.fontPt || 11;
          const lineStep = fontSize * 1.35;
          const f = selectFont(run.bold, run.italic);
          const wrappedLines = wrapLines(clean, f, fontSize, usableWidth);

          for (const line of wrappedLines) {
            ensureSpace(lineStep);
            let x = marginLeft;
            let textW = 0;
            try {
              textW = f.widthOfTextAtSize(line, fontSize);
            } catch {
              textW = line.length * fontSize * 0.5;
            }
            if (align === "center") x = marginLeft + Math.max(0, (usableWidth - textW) / 2);
            else if (align === "right") x = marginLeft + Math.max(0, usableWidth - textW);

            cur.page.drawText(line, {
              x,
              y: cur.y - fontSize,
              size: fontSize,
              font: f,
              color: rgb(0.1, 0.1, 0.12),
            });
            cur.y -= lineStep;
          }
        } else if (run.type === "image") {
          const imgBytes = mediaMap.get(run.target);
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
            const drawW = Math.max(24, embedded.width * ratio);
            const drawH = Math.max(18, embedded.height * ratio);
            ensureSpace(drawH + 10);
            const x = marginLeft + Math.max(0, (usableWidth - drawW) / 2);
            cur.page.drawImage(embedded, {
              x,
              y: cur.y - drawH,
              width: drawW,
              height: drawH,
            });
            cur.y -= drawH + 8;
          }
        }
      }

      if (runs.length === 0) {
        ensureSpace(12);
        cur.y -= 8;
      } else {
        cur.y -= 3;
      }

      if (pageBreakAfter) {
        cur = createPage();
      }
    } else if (block.kind === "table" && block.rows.length > 0) {
      const colCount = Math.max(1, ...block.rows.map((r) => r.length));
      const colWidth = usableWidth / colCount;
      const cellFontSize = 10;
      const cellLineHeight = 13;

      for (const row of block.rows) {
        const cellWrapped = [];
        let maxLines = 1;
        for (let c = 0; c < colCount; c++) {
          const txt = sanitizePdfText(row[c] || "");
          const wrapped = wrapLines(txt, fontRegular, cellFontSize, Math.max(24, colWidth - 10));
          cellWrapped.push(wrapped);
          if (wrapped.length > maxLines) maxLines = wrapped.length;
        }
        const rowHeight = Math.max(22, maxLines * cellLineHeight + 8);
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
          (cellWrapped[c] || []).forEach((ln, lIdx) => {
            cur.page.drawText(ln, {
              x: cellX + 5,
              y: cur.y - 12 - lIdx * cellLineHeight,
              size: cellFontSize,
              font: fontRegular,
              color: rgb(0.12, 0.12, 0.14),
            });
          });
        }
        cur.y -= rowHeight;
      }
      cur.y -= 8;
    }
  }

  const totalPagesCount = pages.length;
  const headerStr = sanitizePdfText(headerParts.join(" | "));
  const footerStr = sanitizePdfText(footerParts.join(" | "));

  pages.forEach((p, idx) => {
    const pNum = idx + 1;
    if (headerStr) {
      p.drawText(headerStr, {
        x: marginLeft,
        y: pageHeight - Math.max(18, marginTop - 16),
        size: 9,
        font: fontRegular,
        color: rgb(0.4, 0.43, 0.48),
      });
    }
    const footerLine = footerStr
      ? `${footerStr}  —  Page ${pNum} of ${totalPagesCount}`
      : `Page ${pNum} of ${totalPagesCount}`;
    p.drawText(footerLine, {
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
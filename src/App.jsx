import React, { useEffect, useRef, useState } from "react";
import { runPdfToWord, runWordToPdf, runPdfToExcel, runExcelToPdf, runPdfToPowerPoint, runPowerPointToPdf } from "./formatConverters.js";
import { convertDocxBufferToPdfBytes } from "./docxToPdf.js";
import { convertPdfBufferToDocxBytes } from "./pdfToDocx.js";
import {
  FileText,
  Lock,
  Shield,
  Upload,
  Trash2,
  ArrowLeft,
  CheckCircle2,
  AlertCircle,
  Menu,
  X,
  Type,
  Image as ImageIcon,
  PenTool,
  MousePointer,
  ZoomIn,
  ZoomOut,
  Undo2,
  Redo2,
  Bold,
  Italic,
  AlignLeft,
  AlignCenter,
  AlignRight,
  Layers,
  Maximize2,
  Check,
  Sparkles,
  RotateCw,
  Lock as LockIcon,
  Unlock as UnlockIcon,
  ArrowUp,
  ArrowDown,
  Minimize2,
  FilePlus2,
  Scissors,
  Images,
  Pencil,
  FileOutput,
  ArrowUpDown,
  Table,
  Sheet,
  ScanText,
  Droplets,
  Hash,
  EyeOff
} from "lucide-react";
import { PDFDocument, degrees, rgb, StandardFonts } from "pdf-lib";
import * as pdfjsLib from "pdfjs-dist";
import {
  MAX_FILE_MB,
  mergePDFs,
  splitPDF,
  extractPagesToSinglePdf,
  extractPagesToZip,
  detectSmartRanges,
  rotatePDF,
  removePages,
  imagesToPDF,
  jpgToPDF,
  pdfToImages,
  zipImages,
  addWatermark,
  addPageNumbers,
  compressPDF,
  pdfToText,
  pdfToWord,
  pdfToExcel,
  ocrPDF,
  unlockPDF, batchProtectToVaultZip, batchUnlockToPdfZip, protectPDFToVault, unlockPDFOrVault,
  redactAndScrubPDF,
  wordToPDF,
  excelToPDF,
  compressImage,
  extractPagesPDF,
  organizePDF,
  signPDF,
  protectPDF,
  renderPdfPagePreview,
  downloadBytes,
  downloadBlob
} from "./pdfTools.js";
import { enforceZeroEgress, validatePdfFile } from "./security.js";

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  "pdfjs-dist/build/pdf.worker.min.mjs",
  import.meta.url
).toString();

const DRAW_COLORS = [
  { name: "Red", hex: "#e11d48", rgb: [0.88, 0.11, 0.28] },
  { name: "Blue", hex: "#2563eb", rgb: [0.15, 0.39, 0.92] },
  { name: "Green", hex: "#16a34a", rgb: [0.09, 0.64, 0.29] },
  { name: "Amber", hex: "#d97706", rgb: [0.85, 0.47, 0.02] },
  { name: "Purple", hex: "#7c3aed", rgb: [0.49, 0.23, 0.93] },
  { name: "Black", hex: "#0f172a", rgb: [0.06, 0.09, 0.16] },
  { name: "Teal", hex: "#0891b2", rgb: [0.03, 0.57, 0.7] },
  { name: "White", hex: "#ffffff", rgb: [1, 1, 1] },
];

const TEXT_COLORS = [
  { label: "Ink Black", value: "#0f172a" },
  { label: "Navy", value: "#1e3a8a" },
  { label: "Crimson", value: "#be123c" },
  { label: "Emerald", value: "#15803d" },
  { label: "Slate", value: "#475569" },
  { label: "White", value: "#ffffff" }
];

const FONT_FAMILIES = [
  { id: "sans", label: "Sans (Helvetica)", css: "Helvetica, Arial, sans-serif" },
  { id: "serif", label: "Serif (Times)", css: "'Times New Roman', Times, serif" },
  { id: "mono", label: "Mono (Courier)", css: "'Courier New', Courier, monospace" }
];

const TEXT_HANDLES = [
  { key: "nw", left: 0, top: 0, cursor: "nwse-resize" },
  { key: "n", left: 50, top: 0, cursor: "ns-resize" },
  { key: "ne", left: 100, top: 0, cursor: "nesw-resize" },
  { key: "w", left: 0, top: 50, cursor: "ew-resize" },
  { key: "e", left: 100, top: 50, cursor: "ew-resize" },
  { key: "sw", left: 0, top: 100, cursor: "nesw-resize" },
  { key: "s", left: 50, top: 100, cursor: "ns-resize" },
  { key: "se", left: 100, top: 100, cursor: "nwse-resize" }
];

const IMAGE_HANDLES = [
  { key: "nw", left: 0, top: 0, cursor: "nwse-resize" },
  { key: "n", left: 50, top: 0, cursor: "ns-resize" },
  { key: "ne", left: 100, top: 0, cursor: "nesw-resize" },
  { key: "w", left: 0, top: 50, cursor: "ew-resize" },
  { key: "e", left: 100, top: 50, cursor: "ew-resize" },
  { key: "sw", left: 0, top: 100, cursor: "nesw-resize" },
  { key: "s", left: 50, top: 100, cursor: "ns-resize" },
  { key: "se", left: 100, top: 100, cursor: "nwse-resize" }
];

const TOOLS = [
  { id: "merge", name: "Merge PDF", tag: "POPULAR", desc: "Combine multiple PDFs in custom order.", accept: ".pdf,application/pdf", multiple: true },
  { id: "compress", name: "Compress PDF", tag: "POPULAR", desc: "Lossless, balanced, or strong shrink.", accept: ".pdf,application/pdf", multiple: false },
  { id: "pdf-to-word", name: "PDF to Word", tag: "POPULAR", desc: "Convert PDF text & headings to .docx.", accept: ".pdf,application/pdf", multiple: false },
  { id: "word-to-pdf", name: "Word to PDF", tag: "POPULAR", desc: "Convert .docx documents into PDF pages.", accept: ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document", multiple: false },
  { id: "jpg-to-pdf", name: "JPG to PDF", tag: "POPULAR", desc: "Convert JPG/JPEG photos into a PDF.", accept: "image/jpeg,.jpg,.jpeg", multiple: true },
  { id: "split", name: "Split PDF", tag: "POPULAR", desc: "Extract exact pages or page ranges.", accept: ".pdf,application/pdf", multiple: false },
  { id: "pdf-to-png", name: "PDF to PNG ZIP", desc: "Render every page to high-DPI PNG.", accept: ".pdf,application/pdf", multiple: false },
  { id: "edit-pdf", name: "Edit PDF", desc: "Click or tap to add, move, resize, and rotate text, images, and drawings on PDF pages.", accept: ".pdf,application/pdf", multiple: false },
  { id: "sign-pdf", name: "Sign PDF", desc: "Stamp typed or image signature on PDF.", accept: ".pdf,application/pdf", multiple: false },
  { id: "images-to-pdf", name: "Images to PDF", desc: "Turn PNG/JPG/WebP images into a PDF.", accept: "image/*,.png,.jpg,.jpeg,.webp", multiple: true },
  { id: "compress-image", name: "Compress Image", desc: "Shrink photo size with quality control.", accept: "image/*,.png,.jpg,.jpeg,.webp", multiple: false },
  { id: "extract-pages", name: "Extract Pages", desc: "Pull specific pages into a new PDF.", accept: ".pdf,application/pdf", multiple: false },
  { id: "organize-pdf", name: "Organize PDF", desc: "Reorder or duplicate pages (e.g. 2,1,3).", accept: ".pdf,application/pdf", multiple: false },
  { id: "remove-pages", name: "Remove Pages", desc: "Delete unwanted pages cleanly.", accept: ".pdf,application/pdf", multiple: false },
  { id: "rotate", name: "Rotate PDF", desc: "Rotate all pages 90°, 180°, or 270°.", accept: ".pdf,application/pdf", multiple: false },
  { id: "pdf-to-excel", name: "PDF to Excel", desc: "Detect rows & columns into .xlsx.", accept: ".pdf,application/pdf", multiple: false },
  { id: "excel-to-pdf", name: "Excel to PDF", desc: "Export .xlsx/.csv sheets to PDF.", accept: ".xlsx,.xls,.csv", multiple: false },
  { id: "pdf-to-text", name: "PDF to Text", desc: "Extract clean UTF-8 text from PDFs.", accept: ".pdf,application/pdf", multiple: false },
  { id: "watermark", name: "Add Watermark", desc: "Stamp diagonal text across pages.", accept: ".pdf,application/pdf", multiple: false },
  { id: "page-numbers", name: "Page Numbers", desc: "Add footer numbering to every page.", accept: ".pdf,application/pdf", multiple: false },
  { id: "protect", name: "Protect PDF", tag: "LOCK", desc: "Lock PDF with AES-256-GCM passphrase.", accept: ".pdf,application/pdf", multiple: false },
  { id: "unlock", name: "Unlock PDF", tag: "SECURITY", desc: "Decrypt password-protected PDF locally.", accept: ".pdf,application/pdf", multiple: false },
  { id: "redact", name: "Redact & Scrub", tag: "PRIVACY", desc: "Black-out PII & strip PDF metadata.", accept: ".pdf,application/pdf", multiple: false },
  { id: "pdf-to-pptx", name: "PDF to PowerPoint", tag: "PPTX", desc: "Convert PDF pages into slide images/deck locally.", accept: ".pdf,application/pdf", multiple: false },
  { id: "pptx-to-pdf", name: "PowerPoint to PDF", tag: "PDF", desc: "Convert PowerPoint (.pptx) slides into a PDF locally.", accept: ".pptx,.ppt,application/vnd.openxmlformats-officedocument.presentationml.presentation,application/vnd.ms-powerpoint", multiple: false }
];

function renderToolIcon(toolId, size = 18) {
  switch (toolId) {
        case "merge": return <Layers size={size} />;
    case "compress": return <Minimize2 size={size} />;
    case "pdf-to-word": return <FileText size={size} />;
    case "word-to-pdf": return <FilePlus2 size={size} />;
    case "jpg-to-pdf": return <ImageIcon size={size} />;
    case "split": return <Scissors size={size} />;
    case "pdf-to-png": return <Images size={size} />;
    case "edit-pdf": return <Pencil size={size} />;
    case "sign-pdf": return <PenTool size={size} />;
    case "images-to-pdf": return <Images size={size} />;
    case "compress-image": return <Minimize2 size={size} />;
    case "extract-pages": return <FileOutput size={size} />;
    case "organize-pdf": return <ArrowUpDown size={size} />;
    case "remove-pages": return <Trash2 size={size} />;
    case "rotate": return <RotateCw size={size} />;
    case "pdf-to-excel": return <Table size={size} />;
    case "excel-to-pdf": return <Sheet size={size} />;
    case "ocr": return <ScanText size={size} />;
    case "pdf-to-text": return <AlignLeft size={size} />;
    case "watermark": return <Droplets size={size} />;
    case "page-numbers": return <Hash size={size} />;
    case "protect": return <LockIcon size={size} />;
    case "unlock": return <UnlockIcon size={size} />;
    case "redact": return <EyeOff size={size} />;
    default: return <FileText size={size} />;
  }
}

function clamp(val, min, max) {
  return Math.max(min, Math.min(max, val));
}

function normalizeAngle(deg) {
  const n = Number(deg) || 0;
  const wrapped = ((n + 180) % 360 + 360) % 360 - 180;
  return Math.round(wrapped * 10) / 10;
}

function hexToPdfRgb(hex) {
  const clean = String(hex || "#0f172a").replace("#", "");
  if (clean.length === 6) {
    const r = parseInt(clean.slice(0, 2), 16) / 255;
    const g = parseInt(clean.slice(2, 4), 16) / 255;
    const b = parseInt(clean.slice(4, 6), 16) / 255;
    if (!Number.isNaN(r) && !Number.isNaN(g) && !Number.isNaN(b)) {
      return rgb(r, g, b);
    }
  }
  return rgb(0.06, 0.09, 0.16);
}

function getFontFamilyCss(fontFamilyId) {
  return FONT_FAMILIES.find((f) => f.id === fontFamilyId)?.css || FONT_FAMILIES[0].css;
}

async function resolvePdfFont(doc, fontFamilyId, bold, italic) {
  if (fontFamilyId === "serif") {
    if (bold && italic) return doc.embedFont(StandardFonts.TimesRomanBoldItalic);
    if (bold) return doc.embedFont(StandardFonts.TimesRomanBold);
    if (italic) return doc.embedFont(StandardFonts.TimesRomanItalic);
    return doc.embedFont(StandardFonts.TimesRoman);
  }
  if (fontFamilyId === "mono") {
    if (bold && italic) return doc.embedFont(StandardFonts.CourierBoldOblique);
    if (bold) return doc.embedFont(StandardFonts.CourierBold);
    if (italic) return doc.embedFont(StandardFonts.CourierOblique);
    return doc.embedFont(StandardFonts.Courier);
  }
  if (bold && italic) return doc.embedFont(StandardFonts.HelveticaBoldOblique);
  if (bold) return doc.embedFont(StandardFonts.HelveticaBold);
  if (italic) return doc.embedFont(StandardFonts.HelveticaOblique);
  return doc.embedFont(StandardFonts.Helvetica);
}

function wrapParagraph(text, font, fontSize, maxWidthPt) {
  const clean = String(text || "").replace(/[^\u0020-\u007E\u00A0-\u00FF]/g, "?");
  const words = clean.split(/\s+/).filter(Boolean);
  if (!words.length) return [""];
  const lines = [];
  let current = words[0];
  for (let i = 1; i < words.length; i++) {
    const candidate = `${current} ${words[i]}`;
    if (font.widthOfTextAtSize(candidate, fontSize) <= Math.max(24, maxWidthPt)) {
      current = candidate;
    } else {
      lines.push(current);
      current = words[i];
    }
  }
  lines.push(current);
  return lines;
}

// Convert top-left PDF point coordinates (xPt, yPt from top-left of visible crop box)
// into bottom-left pdf-lib coordinates while accounting for CropBox & page rotation.
function toPdfLibPoint(page, xTopPt, yTopPt) {
  const cropBox = page.getCropBox ? page.getCropBox() : page.getMediaBox();
  const rot = ((page.getRotation?.().angle || 0) % 360 + 360) % 360;
  const boxW = cropBox.width;
  const boxH = cropBox.height;

  if (rot === 90) {
    return {
      x: cropBox.x + yTopPt,
      y: cropBox.y + xTopPt
    };
  }
  if (rot === 180) {
    return {
      x: cropBox.x + (boxW - xTopPt),
      y: cropBox.y + yTopPt
    };
  }
  if (rot === 270) {
    return {
      x: cropBox.x + (boxH - yTopPt),
      y: cropBox.y + (boxW - xTopPt)
    };
  }
  return {
    x: cropBox.x + xTopPt,
    y: cropBox.y + (boxH - yTopPt)
  };
}

async function applyVisualEditsToPdf(file, items, strokes, pageMetaList) {
  await validatePdfFile(file, MAX_FILE_MB);
  const doc = await PDFDocument.load(await file.arrayBuffer());
  const pages = doc.getPages();

  const fontCache = new Map();
  async function getEmbeddedFont(family, bold, italic) {
    const key = `${family || "sans"}|${bold ? 1 : 0}|${italic ? 1 : 0}`;
    if (!fontCache.has(key)) {
      fontCache.set(key, await resolvePdfFont(doc, family, bold, italic));
    }
    return fontCache.get(key);
  }

  const embeddedImages = new Map();
  for (const item of items) {
    if (item.type === "image" && item.file && !embeddedImages.has(item.url)) {
      const bytes = await item.file.arrayBuffer();
      const hdr = new Uint8Array(bytes.slice(0, 4));
      const isPng = hdr[0] === 0x89 && hdr[1] === 0x50 && hdr[2] === 0x4e && hdr[3] === 0x47;
      try {
        embeddedImages.set(item.url, isPng ? await doc.embedPng(bytes) : await doc.embedJpg(bytes));
      } catch {
        const bmp = await createImageBitmap(item.file);
        const c = document.createElement("canvas");
        c.width = bmp.width;
        c.height = bmp.height;
        c.getContext("2d").drawImage(bmp, 0, 0);
        const pngBuf = await (await new Promise((r) => c.toBlob(r, "image/png"))).arrayBuffer();
        c.width = 0;
        c.height = 0;
        bmp.close?.();
        embeddedImages.set(item.url, await doc.embedPng(pngBuf));
      }
    }
  }

  for (let pIdx = 0; pIdx < pages.length; pIdx++) {
    const page = pages[pIdx];
    const pageNum = pIdx + 1;
    const cropBox = page.getCropBox ? page.getCropBox() : page.getMediaBox();
    const rot = ((page.getRotation?.().angle || 0) % 360 + 360) % 360;
    const viewWidthPt = rot === 90 || rot === 270 ? cropBox.height : cropBox.width;
    const viewHeightPt = rot === 90 || rot === 270 ? cropBox.width : cropBox.height;
    const meta = pageMetaList.find((m) => m.pageNumber === pageNum);
    const refW = meta?.widthPt || viewWidthPt;
    const refH = meta?.heightPt || viewHeightPt;
    const sx = viewWidthPt / Math.max(1, refW);
    const sy = viewHeightPt / Math.max(1, refH);

    for (const item of items.filter((it) => it.page === pageNum)) {
      const xTop = (item.xPt ?? 36) * sx;
      const yTop = (item.yPt ?? 36) * sy;
      const rotDeg = normalizeAngle(item.rotation || 0);
      // PDF clockwise rotation corresponds to negative angle in pdf-lib degrees()
      const pdfAngle = degrees(-rotDeg + (rot ? -rot : 0));

      if (item.type === "text" && String(item.text || "").trim()) {
        const size = clamp(Number(item.fontSize) || 16, 8, 96);
        const usedFont = await getEmbeddedFont(item.fontFamily, Boolean(item.bold), Boolean(item.italic));
        const color = hexToPdfRgb(item.color || "#0f172a");
        const boxW = Math.max(48, (item.widthPt || 240) * sx);
        const paragraphs = String(item.text).split("\n");
        const wrappedLines = [];
        for (const para of paragraphs) {
          for (const line of wrapParagraph(para, usedFont, size, boxW)) {
            wrappedLines.push(line);
          }
        }
        const lineHeight = size * 1.25;

        wrappedLines.forEach((line, idx) => {
          const lineWidth = usedFont.widthOfTextAtSize(line, size);
          let lineOffsetX = 0;
          if (item.align === "center") {
            lineOffsetX = Math.max(0, (boxW - lineWidth) / 2);
          } else if (item.align === "right") {
            lineOffsetX = Math.max(0, boxW - lineWidth);
          }
          const pt = toPdfLibPoint(page, xTop + lineOffsetX, yTop + size * 0.85 + idx * lineHeight);
          page.drawText(line, {
            x: pt.x,
            y: pt.y,
            size,
            font: usedFont,
            color,
            rotate: pdfAngle
          });
        });
      } else if (item.type === "image") {
        const img = embeddedImages.get(item.url);
        if (img) {
          const aspect = img.height / img.width;
          const wPt = clamp((item.widthPt || 140) * sx, 16, viewWidthPt);
          const hPt = item.lockAspect === false
            ? clamp((item.heightPt || wPt * aspect) * sy, 16, viewHeightPt)
            : wPt * aspect;
          const pt = toPdfLibPoint(page, xTop, yTop + hPt);
          page.drawImage(img, {
            x: pt.x,
            y: pt.y,
            width: wPt,
            height: hPt,
            rotate: pdfAngle
          });
        }
      }
    }

    for (const stroke of strokes.filter((s) => s.page === pageNum && s.points.length > 1)) {
      const strokeColor = hexToPdfRgb(stroke.color || "#e11d48");
      for (let i = 1; i < stroke.points.length; i++) {
        const a = stroke.points[i - 1];
        const b = stroke.points[i];
        const pA = toPdfLibPoint(page, a.xPt * sx, a.yPt * sy);
        const pB = toPdfLibPoint(page, b.xPt * sx, b.yPt * sy);
        page.drawLine({
          start: { x: pA.x, y: pA.y },
          end: { x: pB.x, y: pB.y },
          thickness: 2.2,
          color: strokeColor
        });
      }
    }
  }

  return await doc.save();
}

export default function App() {
  const PROGRESS_TOOLS = ["protect", "unlock", "compress"];
  const [processProgress, setProcessProgress] = React.useState(null);
  const [navOpen, setNavOpen] = useState(false);

  const [batchItems, setBatchItems] = useState([]);
  const [batchBusy, setBatchBusy] = useState(false);
  const [batchProgress, setBatchProgress] = useState(null);
  const [batchSummary, setBatchSummary] = useState(null);
  const folderInputRef = useRef(null);

  const [activeTool, setActiveTool] = useState(null);
  const isBatchEligibleTool = activeTool?.id === "protect" || activeTool?.id === "unlock";

  function formatBatchSize(bytes) {
    const n = Number(bytes) || 0;
    if (n < 1024) return `${n} B`;
    if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
    return `${(n / (1024 * 1024)).toFixed(2)} MB`;
  }

  function handleAddBatchFiles(fileList) {
    const incoming = Array.from(fileList || []).filter((f) => {
      const name = (f?.name || "").toLowerCase();
      if (activeTool?.id === "protect") return name.endsWith(".pdf") || f.type === "application/pdf";
      return name.endsWith(".flxvault") || name.endsWith(".pdf") || f.type === "application/pdf";
    });
    if (!incoming.length) return;
    setBatchSummary(null);
    setBatchItems((prev) => {
      const seen = new Set(prev.map((x) => `${x.file.name}::${x.file.size}`));
      const next = incoming
        .filter((f) => !seen.has(`${f.name}::${f.size}`))
        .map((f, idx) => ({
          id: `${Date.now()}-${prev.length + idx}-${Math.random().toString(36).slice(2, 7)}`,
          file: f,
          name: f.name,
          size: f.size || 0,
          status: "queued",
          reason: null,
          outputName: null,
          bytes: null
        }));
      return [...prev, ...next];
    });
  }

  function handleRemoveBatchItem(id) {
    setBatchItems((prev) => prev.filter((x) => x.id !== id));
  }

  function handleClearBatchItems() {
    setBatchItems([]);
    setBatchProgress(null);
    setBatchSummary(null);
  }

  async function handleRunBatch() {
    if (!isBatchEligibleTool || !batchItems.length || batchBusy) return;
    setBatchBusy(true);
    setBatchSummary(null);
    setBatchProgress({ current: 0, total: batchItems.length, name: "" });

    try {
      const files = batchItems.map((b) => b.file);
      const outcome =
        activeTool.id === "protect"
          ? await batchProtectToVaultZip(files, password, (p) =>
              setBatchProgress({ current: (p.index || 0) + 1, total: p.total || files.length, name: p.filename || "" })
            )
          : await batchUnlockToPdfZip(files, password, (p) =>
              setBatchProgress({ current: (p.index || 0) + 1, total: p.total || files.length, name: p.filename || "" })
            );

      setBatchItems((prev) =>
        prev.map((item, idx) => {
          const r = outcome.results[idx];
          if (!r) return item;
          return {
            ...item,
            status: r.status,
            reason: r.reason,
            outputName: r.outputName,
            bytes: r.bytes
          };
        })
      );

      setBatchSummary({
        total: outcome.total,
        succeeded: outcome.succeeded,
        failed: outcome.failed,
        zipBytes: outcome.zipBytes,
        zipFilename: outcome.zipFilename
      });
    } catch (err) {
      setBatchSummary({
        total: batchItems.length,
        succeeded: 0,
        failed: batchItems.length,
        zipBytes: null,
        zipFilename: null,
        error: err?.message || "Batch operation failed."
      });
    } finally {
      setBatchBusy(false);
    }
  }
  // Split PDF state (Pages & Range modes)
  const [splitTab, setSplitTab] = useState("pages"); // "pages" | "range"
  const [splitExtractMode, setSplitExtractMode] = useState("select"); // "all" | "select"
  const [splitPagesInput, setSplitPagesInput] = useState("1");
  const [selectedPageNums, setSelectedPageNums] = useState([1]);
  const [splitPageError, setSplitPageError] = useState("");
  const [mergeSelectedPages, setMergeSelectedPages] = useState(false);

  const [rangeMethod, setRangeMethod] = useState("custom"); // "custom" | "fixed" | "smart"
  const [customRanges, setCustomRanges] = useState([{ id: "r-1", start: 1, end: 1 }]);
  const [fixedEveryN, setFixedEveryN] = useState(2);
  const [smartRanges, setSmartRanges] = useState([]);
  const [smartInfo, setSmartInfo] = useState(null);
  const [smartLoading, setSmartLoading] = useState(false);
  const [mergeAllRanges, setMergeAllRanges] = useState(false);
  const [splitThumbnails, setSplitThumbnails] = useState([]);
  const [splitTotalPages, setSplitTotalPages] = useState(1);
  const [files, setFiles] = useState([]);
  function getActiveUploadFile() {
    if (Array.isArray(files) && files.length > 0) {
      const first = files[0];
      if (first instanceof File) return first;
      if (first && first.file instanceof File) return first.file;
    }
    if (Array.isArray(batchItems) && batchItems.length > 0) {
      const bFirst = batchItems[0];
      if (bFirst instanceof File) return bFirst;
      if (bFirst && bFirst.file instanceof File) return bFirst.file;
    }
    const inputEl = document.querySelector("input[type='file']");
    if (inputEl && inputEl.files && inputEl.files.length > 0) {
      return inputEl.files[0];
    }
    return null;
  }

  function validateToolFile(file, kind) {
    if (!file || !(file instanceof File) || file.size <= 0) {
      if (kind === "pdf") {
        throw new Error("Please select a PDF file before running PDF to Word.");
      }
      throw new Error("Please select a Word (.docx) file before running Word to PDF.");
    }
    const lowerName = String(file.name || "").toLowerCase();
    const mime = String(file.type || "").toLowerCase();
    if (kind === "pdf") {
      const okExt = lowerName.endsWith(".pdf");
      const okMime = !mime || mime === "application/pdf" || mime === "application/octet-stream";
      if (!okExt || !okMime) {
        throw new Error("Selected file is not a valid PDF (.pdf). Please choose a .pdf file.");
      }
    } else if (kind === "docx") {
      const okExt = lowerName.endsWith(".docx");
      const okMime =
        !mime ||
        mime === "application/vnd.openxmlformats-officedocument.wordprocessingml.document" ||
        mime === "application/octet-stream";
      if (!okExt || !okMime) {
        throw new Error("Selected file is not a valid Word document (.docx). Please choose a .docx file.");
      }
    }
    return file;
  }
  const [busy, setBusy] = useState(false);
  const [status, setStatus] = useState(null);

  // Responsive device state
  const [viewportWidth, setViewportWidth] = useState(() =>
    typeof window !== "undefined" ? window.innerWidth : 1280
  );
  const isMobile = viewportWidth <= 768;
  const isTablet = viewportWidth > 768 && viewportWidth <= 1024;
  const isCompactTouch = viewportWidth <= 1024;

  // Standard tool options
  const [rangeText, setRangeText] = useState("1");
  const [angle, setAngle] = useState("90");
  const [watermarkText, setWatermarkText] = useState("CONFIDENTIAL");
  const [compressLevel, setCompressLevel] = useState("balanced");
  const [ocrLang, setOcrLang] = useState("eng");
  const [password, setPassword] = useState("");
  const [customRedact, setCustomRedact] = useState("");
  const [redactPii, setRedactPii] = useState(true);
  const [imgQuality, setImgQuality] = useState("0.72");
  const [signText, setSignText] = useState("");
  const [signPageRange, setSignPageRange] = useState("1");
  const [signImageFile, setSignImageFile] = useState(null);

  // Interactive Edit PDF canvas state (in PDF points)
  const [editMode, setEditMode] = useState("move"); // "move" | "text" | "image" | "draw"
  const [drawColor, setDrawColor] = useState(DRAW_COLORS[0].hex);
  const [currentPage, setCurrentPage] = useState(1);
  const [numPages, setNumPages] = useState(1);
  const [zoom, setZoom] = useState(100);
  const [pageMetaList, setPageMetaList] = useState([]);
  const [thumbnailPreviews, setThumbnailPreviews] = useState([]);
  const [activePagePreview, setActivePagePreview] = useState(null);
  const [showPageDrawer, setShowPageDrawer] = useState(false);
  const [tabletThumbsOpen, setTabletThumbsOpen] = useState(true);

  // Text style defaults for new/selected text boxes
  const [textFontFamily, setTextFontFamily] = useState("sans");
  const [textFontSize, setTextFontSize] = useState(16);
  const [textColor, setTextColor] = useState("#0f172a");
  const [textBold, setTextBold] = useState(false);
  const [textItalic, setTextItalic] = useState(false);
  const [textAlign, setTextAlign] = useState("left");

  // Image draft state
  const [draftImageFile, setDraftImageFile] = useState(null);
  const [draftImageUrl, setDraftImageUrl] = useState(null);
  const [pendingImageCoords, setPendingImageCoords] = useState(null);

  // Canvas elements, history, and pointer interactions
  const [elements, setElements] = useState([]);
  const [historyPast, setHistoryPast] = useState([]);
  const [historyFuture, setHistoryFuture] = useState([]);
  const [selectedId, setSelectedId] = useState(null);
  const [editingTextId, setEditingTextId] = useState(null);
  const [dragState, setDragState] = useState(null); // { id, offsetXPt, offsetYPt }
  const [resizeState, setResizeState] = useState(null);
  const [rotateState, setRotateState] = useState(null);
  const [strokes, setStrokes] = useState([]);
  const [activeStroke, setActiveStroke] = useState(null);

  const fileInputRef = useRef(null);
  const editImageInputRef = useRef(null);
  const pageWrapperRef = useRef(null);
  const inlineInputRef = useRef(null);
  const mobileModalInputRef = useRef(null);
  const pinchStartRef = useRef(null);
  const lastTapRef = useRef({ time: 0, x: 0, y: 0 });

  useEffect(() => {
    let cancelled = false;
    async function loadSplitThumbnails() {
      if (activeTool?.id !== "split" || !files.length) {
        setSplitThumbnails([]);
        setSplitTotalPages(1);
        return;
      }
      try {
        const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise;
        const total = pdf.numPages || 1;
        if (!cancelled) {
          setSplitTotalPages(total);
          const initialPages = splitExtractMode === "all"
            ? Array.from({ length: total }, (_, i) => i + 1)
            : [1];
          setSelectedPageNums(initialPages);
          setSplitPagesInput(formatPagesCompact(initialPages));
          setSplitPageError("");
          setCustomRanges([{ id: "r-1", start: 1, end: total }]);
          setSmartRanges([{ id: "smart-1", start: 1, end: total }]);
          setSmartInfo(null);
        }
        const thumbs = [];
        for (let p = 1; p <= total; p++) {
          const info = await renderPdfPagePreview(files[0], p, 160);
          thumbs.push(info);
        }
        if (!cancelled) setSplitThumbnails(thumbs);
        await pdf.destroy?.();
      } catch {
        if (!cancelled) setSplitThumbnails([]);
      }
    }
    loadSplitThumbnails();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files]);

  useEffect(() => {
    enforceZeroEgress();
  }, []);

  useEffect(() => {
    let cancelled = false;
    async function loadSplitThumbnails() {
      if (activeTool?.id !== "split" || !files.length) {
        setSplitThumbnails([]);
        setSplitTotalPages(1);
        return;
      }
      try {
        const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise;
        const total = pdf.numPages || 1;
        if (!cancelled) {
          setSplitTotalPages(total);
          const initialPages = splitExtractMode === "all"
            ? Array.from({ length: total }, (_, i) => i + 1)
            : [1];
          setSelectedPageNums(initialPages);
          setSplitPagesInput(formatPagesCompact(initialPages));
          setSplitPageError("");
          setCustomRanges([{ id: "r-1", start: 1, end: total }]);
          setSmartRanges([{ id: "smart-1", start: 1, end: total }]);
          setSmartInfo(null);
        }
        const thumbs = [];
        for (let p = 1; p <= total; p++) {
          const info = await renderPdfPagePreview(files[0], p, 160);
          thumbs.push(info);
        }
        if (!cancelled) setSplitThumbnails(thumbs);
        await pdf.destroy?.();
      } catch {
        if (!cancelled) setSplitThumbnails([]);
      }
    }
    loadSplitThumbnails();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files]);

  useEffect(() => {
    function handleResize() {
      setViewportWidth(window.innerWidth);
    }
    window.addEventListener("resize", handleResize);
    window.addEventListener("orientationchange", handleResize);
    return () => {
      window.removeEventListener("resize", handleResize);
      window.removeEventListener("orientationchange", handleResize);
    };
  }, []);

  useEffect(() => {
    let cancelled = false;
    async function loadSplitThumbnails() {
      if (activeTool?.id !== "split" || !files.length) {
        setSplitThumbnails([]);
        setSplitTotalPages(1);
        return;
      }
      try {
        const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise;
        const total = pdf.numPages || 1;
        if (!cancelled) {
          setSplitTotalPages(total);
          const initialPages = splitExtractMode === "all"
            ? Array.from({ length: total }, (_, i) => i + 1)
            : [1];
          setSelectedPageNums(initialPages);
          setSplitPagesInput(formatPagesCompact(initialPages));
          setSplitPageError("");
          setCustomRanges([{ id: "r-1", start: 1, end: total }]);
          setSmartRanges([{ id: "smart-1", start: 1, end: total }]);
          setSmartInfo(null);
        }
        const thumbs = [];
        for (let p = 1; p <= total; p++) {
          const info = await renderPdfPagePreview(files[0], p, 160);
          thumbs.push(info);
        }
        if (!cancelled) setSplitThumbnails(thumbs);
        await pdf.destroy?.();
      } catch {
        if (!cancelled) setSplitThumbnails([]);
      }
    }
    loadSplitThumbnails();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files]);

  useEffect(() => {
    if (!draftImageFile) {
      setDraftImageUrl(null);
      return;
    }
    const url = URL.createObjectURL(draftImageFile);
    setDraftImageUrl(url);
    return () => URL.revokeObjectURL(url);
  }, [draftImageFile]);

  // Load PDF page dimensions (in points) and thumbnails once per uploaded PDF
  useEffect(() => {
    let cancelled = false;
    async function loadSplitThumbnails() {
      if (activeTool?.id !== "split" || !files.length) {
        setSplitThumbnails([]);
        setSplitTotalPages(1);
        return;
      }
      try {
        const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise;
        const total = pdf.numPages || 1;
        if (!cancelled) {
          setSplitTotalPages(total);
          const initialPages = splitExtractMode === "all"
            ? Array.from({ length: total }, (_, i) => i + 1)
            : [1];
          setSelectedPageNums(initialPages);
          setSplitPagesInput(formatPagesCompact(initialPages));
          setSplitPageError("");
          setCustomRanges([{ id: "r-1", start: 1, end: total }]);
          setSmartRanges([{ id: "smart-1", start: 1, end: total }]);
          setSmartInfo(null);
        }
        const thumbs = [];
        for (let p = 1; p <= total; p++) {
          const info = await renderPdfPagePreview(files[0], p, 160);
          thumbs.push(info);
        }
        if (!cancelled) setSplitThumbnails(thumbs);
        await pdf.destroy?.();
      } catch {
        if (!cancelled) setSplitThumbnails([]);
      }
    }
    loadSplitThumbnails();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files]);

  useEffect(() => {
    let cancelled = false;
    async function loadDocumentPages() {
      if (activeTool?.id !== "edit-pdf" || !files.length) {
        setThumbnailPreviews([]);
        setPageMetaList([]);
        setNumPages(1);
        setCurrentPage(1);
        return;
      }
      try {
        const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise;
        const total = pdf.numPages || 1;
        if (!cancelled) setNumPages(total);
        const metas = [];
        const thumbs = [];
        for (let p = 1; p <= total; p++) {
          const pg = await pdf.getPage(p);
          const vp = pg.getViewport({ scale: 1 });
          metas.push({ pageNumber: p, widthPt: vp.width, heightPt: vp.height });
          const info = await renderPdfPagePreview(files[0], p, 140);
          thumbs.push(info);
        }
        if (!cancelled) {
          setPageMetaList(metas);
          setThumbnailPreviews(thumbs);
        }
        await pdf.destroy?.();
      } catch {
        if (!cancelled) {
          setThumbnailPreviews([]);
          setPageMetaList([]);
        }
      }
    }
    loadDocumentPages();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files]);

  // Render active page at high resolution
  useEffect(() => {
    let cancelled = false;
    async function loadSplitThumbnails() {
      if (activeTool?.id !== "split" || !files.length) {
        setSplitThumbnails([]);
        setSplitTotalPages(1);
        return;
      }
      try {
        const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise;
        const total = pdf.numPages || 1;
        if (!cancelled) {
          setSplitTotalPages(total);
          const initialPages = splitExtractMode === "all"
            ? Array.from({ length: total }, (_, i) => i + 1)
            : [1];
          setSelectedPageNums(initialPages);
          setSplitPagesInput(formatPagesCompact(initialPages));
          setSplitPageError("");
          setCustomRanges([{ id: "r-1", start: 1, end: total }]);
          setSmartRanges([{ id: "smart-1", start: 1, end: total }]);
          setSmartInfo(null);
        }
        const thumbs = [];
        for (let p = 1; p <= total; p++) {
          const info = await renderPdfPagePreview(files[0], p, 160);
          thumbs.push(info);
        }
        if (!cancelled) setSplitThumbnails(thumbs);
        await pdf.destroy?.();
      } catch {
        if (!cancelled) setSplitThumbnails([]);
      }
    }
    loadSplitThumbnails();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files]);

  useEffect(() => {
    let cancelled = false;
    async function loadActivePage() {
      if (activeTool?.id !== "edit-pdf" || !files.length) {
        setActivePagePreview(null);
        return;
      }
      try {
        const targetWidth = isMobile ? 780 : 980;
        const info = await renderPdfPagePreview(files[0], currentPage, targetWidth);
        if (!cancelled) setActivePagePreview(info);
      } catch {
        if (!cancelled) setActivePagePreview(null);
      }
    }
    loadActivePage();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files, currentPage, isMobile]);

  const currentPageMeta = pageMetaList.find((m) => m.pageNumber === currentPage) || {
    pageNumber: currentPage,
    widthPt: 595,
    heightPt: 842
  };
  const pageWidthPt = currentPageMeta.widthPt || 595;
  const pageHeightPt = currentPageMeta.heightPt || 842;

  function getRenderedWidthPx() {
    const basePx = isMobile ? Math.max(280, viewportWidth - 40) : Math.min(640, Math.max(420, viewportWidth - 360));
    return Math.round(basePx * (zoom / 100));
  }

  function getPxToPtScale() {
    const rectW = pageWrapperRef.current?.getBoundingClientRect().width || getRenderedWidthPx();
    return pageWidthPt / Math.max(1, rectW);
  }

  function getPtToPxScale() {
    const rectW = pageWrapperRef.current?.getBoundingClientRect().width || getRenderedWidthPx();
    return rectW / Math.max(1, pageWidthPt);
  }

  function clientToPdfPt(clientX, clientY) {
    const wrapper = pageWrapperRef.current;
    if (!wrapper) return { xPt: 48, yPt: 48 };
    const rect = wrapper.getBoundingClientRect();
    const scalePt = pageWidthPt / Math.max(1, rect.width);
    const xPt = (clientX - rect.left) * scalePt;
    const yPt = (clientY - rect.top) * scalePt;
    return { xPt, yPt };
  }

  function commitElementsChange(updater, recordHistory = true) {
    setElements((prev) => {
      const next = typeof updater === "function" ? updater(prev) : updater;
      if (recordHistory) {
        setHistoryPast((h) => [...h.slice(-39), { elements: prev, strokes }]);
        setHistoryFuture([]);
      }
      return next;
    });
  }

  function handleUndo() {
    if (!historyPast.length || editingTextId) return;
    const previous = historyPast[historyPast.length - 1];
    setHistoryFuture((f) => [{ elements, strokes }, ...f.slice(0, 39)]);
    setHistoryPast((h) => h.slice(0, -1));
    setElements(previous.elements);
    setStrokes(previous.strokes);
    setSelectedId(null);
  }

  function handleRedo() {
    if (!historyFuture.length || editingTextId) return;
    const next = historyFuture[0];
    setHistoryPast((h) => [...h.slice(-39), { elements, strokes }]);
    setHistoryFuture((f) => f.slice(1));
    setElements(next.elements);
    setStrokes(next.strokes);
    setSelectedId(null);
  }

  function arrowNudgeSelected(dxPt, dyPt) { moveElementByPt(selectedId, dxPt, dyPt); }
  function nudgeSelectedPt(dxPt, dyPt) {
    if (!selectedId) return;
    commitElementsChange((prev) =>
      prev.map((el) => {
        if (el.id !== selectedId) return el;
        const w = el.widthPt || 140;
        const h = el.heightPt || (el.fontSize || 16) * 1.4;
        return {
          ...el,
          xPt: clamp((el.xPt ?? 36) + dxPt, 0, Math.max(0, pageWidthPt - Math.min(w, pageWidthPt * 0.5))),
          yPt: clamp((el.yPt ?? 36) + dyPt, 0, Math.max(0, pageHeightPt - Math.min(h, pageHeightPt * 0.5)))
        };
      })
    );
  }

  function alignSelectedToPage(mode) {
    if (!selectedId) return;
    commitElementsChange((prev) =>
      prev.map((el) => {
        if (el.id !== selectedId) return el;
        const w = el.widthPt || 160;
        const h = el.heightPt || (el.fontSize || 16) * 1.5;
        let xPt = el.xPt ?? 36;
        let yPt = el.yPt ?? 36;
        if (mode === "left") xPt = 24;
        else if (mode === "center-h") xPt = Math.max(0, (pageWidthPt - w) / 2);
        else if (mode === "right") xPt = Math.max(0, pageWidthPt - w - 24);
        else if (mode === "top") yPt = 24;
        else if (mode === "middle-v") yPt = Math.max(0, (pageHeightPt - h) / 2);
        else if (mode === "bottom") yPt = Math.max(0, pageHeightPt - h - 24);
        return {
          ...el,
          xPt: Math.round(xPt * 10) / 10,
          yPt: Math.round(yPt * 10) / 10
        };
      })
    );
  }

  // Keyboard shortcuts: Arrow (1pt), Shift+Arrow (10pt), Delete/Backspace, Undo/Redo
  useEffect(() => {
    let cancelled = false;
    async function loadSplitThumbnails() {
      if (activeTool?.id !== "split" || !files.length) {
        setSplitThumbnails([]);
        setSplitTotalPages(1);
        return;
      }
      try {
        const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise;
        const total = pdf.numPages || 1;
        if (!cancelled) {
          setSplitTotalPages(total);
          const initialPages = splitExtractMode === "all"
            ? Array.from({ length: total }, (_, i) => i + 1)
            : [1];
          setSelectedPageNums(initialPages);
          setSplitPagesInput(formatPagesCompact(initialPages));
          setSplitPageError("");
          setCustomRanges([{ id: "r-1", start: 1, end: total }]);
          setSmartRanges([{ id: "smart-1", start: 1, end: total }]);
          setSmartInfo(null);
        }
        const thumbs = [];
        for (let p = 1; p <= total; p++) {
          const info = await renderPdfPagePreview(files[0], p, 160);
          thumbs.push(info);
        }
        if (!cancelled) setSplitThumbnails(thumbs);
        await pdf.destroy?.();
      } catch {
        if (!cancelled) setSplitThumbnails([]);
      }
    }
    loadSplitThumbnails();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files]);

  useEffect(() => {
    if (activeTool?.id !== "edit-pdf") return;
    function onKeyDown(e) {
      const tag = document.activeElement?.tagName?.toLowerCase();
      const isTyping =
        editingTextId !== null ||
        tag === "input" ||
        tag === "textarea" ||
        tag === "select" ||
        document.activeElement?.isContentEditable;
      if (isTyping) return;

      if ((e.key === "Delete" || e.key === "Backspace") && selectedId) {
        e.preventDefault();
        commitElementsChange((prev) => prev.filter((item) => item.id !== selectedId));
        setSelectedId(null);
      } else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "z") {
        e.preventDefault();
        if (e.shiftKey) handleRedo();
        else handleUndo();
      } else if (selectedId && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(e.key)) {
        e.preventDefault();
        const step = e.shiftKey ? 10 : 1;
        if (e.key === "ArrowLeft") nudgeSelectedPt(-step, 0);
        if (e.key === "ArrowRight") nudgeSelectedPt(step, 0);
        if (e.key === "ArrowUp") nudgeSelectedPt(0, -step);
        if (e.key === "ArrowDown") nudgeSelectedPt(0, step);
      }
    }
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  });

  function createImageElement(file, url, xPt, yPt, pageNum, naturalW, naturalH) {
    const id = `img-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    const aspect = naturalH && naturalW ? naturalH / naturalW : 0.75;
    const defaultW = Math.min(180, pageWidthPt * 0.3);
    const defaultH = Math.round(defaultW * aspect * 10) / 10;
    const safeX = clamp(xPt, 0, Math.max(0, pageWidthPt - defaultW));
    const safeY = clamp(yPt, 0, Math.max(0, pageHeightPt - defaultH));

    commitElementsChange((prev) => [
      ...prev,
      {
        id,
        type: "image",
        page: pageNum,
        file,
        url,
        aspect,
        lockAspect: true,
        xPt: Math.round(safeX * 10) / 10,
        yPt: Math.round(safeY * 10) / 10,
        widthPt: Math.round(defaultW * 10) / 10,
        heightPt: defaultH,
        rotation: 0
      }
    ]);
    setSelectedId(id);
    setEditMode("move");
  }

  // If user tapped the page in Add Image mode without a file, place at tapped PDF coords once chosen
  useEffect(() => {
    let cancelled = false;
    async function loadSplitThumbnails() {
      if (activeTool?.id !== "split" || !files.length) {
        setSplitThumbnails([]);
        setSplitTotalPages(1);
        return;
      }
      try {
        const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise;
        const total = pdf.numPages || 1;
        if (!cancelled) {
          setSplitTotalPages(total);
          const initialPages = splitExtractMode === "all"
            ? Array.from({ length: total }, (_, i) => i + 1)
            : [1];
          setSelectedPageNums(initialPages);
          setSplitPagesInput(formatPagesCompact(initialPages));
          setSplitPageError("");
          setCustomRanges([{ id: "r-1", start: 1, end: total }]);
          setSmartRanges([{ id: "smart-1", start: 1, end: total }]);
          setSmartInfo(null);
        }
        const thumbs = [];
        for (let p = 1; p <= total; p++) {
          const info = await renderPdfPagePreview(files[0], p, 160);
          thumbs.push(info);
        }
        if (!cancelled) setSplitThumbnails(thumbs);
        await pdf.destroy?.();
      } catch {
        if (!cancelled) setSplitThumbnails([]);
      }
    }
    loadSplitThumbnails();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files]);

  useEffect(() => {
    if (draftImageFile && draftImageUrl && pendingImageCoords && activeTool?.id === "edit-pdf") {
      const { xPt, yPt, page } = pendingImageCoords;
      setPendingImageCoords(null);
      const img = new Image();
      img.onload = () => {
        createImageElement(draftImageFile, draftImageUrl, xPt, yPt, page || currentPage, img.naturalWidth, img.naturalHeight);
      };
      img.onerror = () => {
        createImageElement(draftImageFile, draftImageUrl, xPt, yPt, page || currentPage, 160, 120);
      };
      img.src = draftImageUrl;
    }
  }, [draftImageFile, draftImageUrl, pendingImageCoords, activeTool, currentPage]);

  useEffect(() => {
    let cancelled = false;
    async function loadSplitThumbnails() {
      if (activeTool?.id !== "split" || !files.length) {
        setSplitThumbnails([]);
        setSplitTotalPages(1);
        return;
      }
      try {
        const pdf = await pdfjsLib.getDocument({ data: await files[0].arrayBuffer() }).promise;
        const total = pdf.numPages || 1;
        if (!cancelled) {
          setSplitTotalPages(total);
          const initialPages = splitExtractMode === "all"
            ? Array.from({ length: total }, (_, i) => i + 1)
            : [1];
          setSelectedPageNums(initialPages);
          setSplitPagesInput(formatPagesCompact(initialPages));
          setSplitPageError("");
          setCustomRanges([{ id: "r-1", start: 1, end: total }]);
          setSmartRanges([{ id: "smart-1", start: 1, end: total }]);
          setSmartInfo(null);
        }
        const thumbs = [];
        for (let p = 1; p <= total; p++) {
          const info = await renderPdfPagePreview(files[0], p, 160);
          thumbs.push(info);
        }
        if (!cancelled) setSplitThumbnails(thumbs);
        await pdf.destroy?.();
      } catch {
        if (!cancelled) setSplitThumbnails([]);
      }
    }
    loadSplitThumbnails();
    return () => {
      cancelled = true;
    };
  }, [activeTool, files]);

  useEffect(() => {
    if (!editingTextId) return;
    if (isCompactTouch && mobileModalInputRef.current) {
      mobileModalInputRef.current.focus();
      mobileModalInputRef.current.select();
    } else if (inlineInputRef.current) {
      inlineInputRef.current.focus();
      inlineInputRef.current.select();
    }
  }, [editingTextId, isCompactTouch]);

  function resetTemporaryState() {
    elements.forEach((el) => {
      if (el.url?.startsWith("blob:")) URL.revokeObjectURL(el.url);
    });
    setFiles([]);
    setPassword("");
    setSignImageFile(null);
    setDraftImageFile(null);
    setPendingImageCoords(null);
    if (editImageInputRef.current) editImageInputRef.current.value = "";
    setElements([]);
    setHistoryPast([]);
    setHistoryFuture([]);
    setStrokes([]);
    setActiveStroke(null);
    setSelectedId(null);
    setEditingTextId(null);
    setDragState(null);
    setResizeState(null);
    setRotateState(null);
    setThumbnailPreviews([]);
    setPageMetaList([]);
    setActivePagePreview(null);
    setShowPageDrawer(false);
    setCurrentPage(1);
    setZoom(100);
    setStatus(null);
  }

  function openTool(tool) {
    resetTemporaryState();
    setActiveTool(tool); setProcessProgress(null);
    setNavOpen(false);
  }

  function addSelectedFiles(fileList) {
    const incoming = [...(fileList || [])];
    if (!incoming.length) return;
    if (activeTool?.multiple) {
      setFiles((prev) => [...prev, ...incoming]);
    } else {
      setFiles([incoming[0]]);
    }
    setCurrentPage(1);
    setZoom(100);
    setStatus(null);
  }

  function createTextAt(xPt, yPt) {
    const id = `txt-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    const widthPt = Math.min(240, pageWidthPt * 0.42);
    const heightPt = Math.round(textFontSize * 1.45 * 10) / 10;
    const safeX = clamp(xPt, 8, Math.max(8, pageWidthPt - 60));
    const safeY = clamp(yPt, 0, Math.max(0, pageHeightPt - 24));
    const newItem = {
      id,
      type: "text",
      page: currentPage,
      text: "Add text",
      fontFamily: textFontFamily,
      fontSize: textFontSize,
      color: textColor,
      bold: textBold,
      italic: textItalic,
      align: textAlign,
      xPt: Math.round(safeX * 10) / 10,
      yPt: Math.round(safeY * 10) / 10,
      widthPt: Math.round(widthPt * 10) / 10,
      heightPt,
      rotation: 0
    };
    commitElementsChange((prev) => [...prev, newItem]);
    setSelectedId(id);
    setEditingTextId(id);
    setEditMode("move");
  }

  function handlePagePointerDown(e) {
    if (e.pointerType === "mouse" && e.button !== 0) return;
    if (resizeState || dragState || rotateState) return;

    if (editingTextId && !isCompactTouch) {
      setEditingTextId(null);
      return;
    }

    const { xPt, yPt } = clientToPdfPt(e.clientX, e.clientY);

    if (editMode === "draw") {
      e.currentTarget.setPointerCapture?.(e.pointerId);
      setActiveStroke({
        id: `stroke-${Date.now()}`,
        page: currentPage,
        color: drawColor,
        points: [{ xPt, yPt }]
      });
      return;
    }

    if (editMode === "text") {
      e.stopPropagation();
      createTextAt(xPt, yPt);
      return;
    }

    if (editMode === "image") {
      e.stopPropagation();
      if (!draftImageFile || !draftImageUrl) {
        setPendingImageCoords({ xPt, yPt, page: currentPage });
        editImageInputRef.current?.click();
      } else {
        const img = new Image();
        img.onload = () => {
          createImageElement(draftImageFile, draftImageUrl, xPt, yPt, currentPage, img.naturalWidth, img.naturalHeight);
        };
        img.onerror = () => {
          createImageElement(draftImageFile, draftImageUrl, xPt, yPt, currentPage, 160, 120);
        };
        img.src = draftImageUrl;
      }
      return;
    }

    if (editMode === "move") {
      const now = Date.now();
      const dt = now - lastTapRef.current.time;
      const dist = Math.hypot(e.clientX - lastTapRef.current.x, e.clientY - lastTapRef.current.y);
      if (dt < 300 && dist < 28) {
        setZoom((z) => (z > 105 ? 100 : 145));
        lastTapRef.current = { time: 0, x: 0, y: 0 };
        return;
      }
      lastTapRef.current = { time: now, x: e.clientX, y: e.clientY };
      setSelectedId(null);
    }
  }
  function moveElementByPt(targetId, dxPt, dyPt) {
    const idToMove = targetId || selectedId;
    if (!idToMove) return;
    setEditingTextId(null);
    setSelectedId(idToMove);
    setElements((prev) => {
      const next = prev.map((item) => {
        if (item.id !== idToMove) return item;
        const w = item.widthPt || 140;
        const h = item.heightPt || (item.fontSize || 16) * 1.4;
        return {
          ...item,
          xPt: Math.round(clamp((item.xPt ?? 36) + dxPt, 8, Math.max(8, pageWidthPt - Math.min(w, pageWidthPt * 0.4))) * 10) / 10,
          yPt: Math.round(clamp((item.yPt ?? 36) + dyPt, 8, Math.max(8, pageHeightPt - Math.min(h, pageHeightPt * 0.4))) * 10) / 10
        };
      });
      setHistoryPast((h) => [...h.slice(-39), { elements: prev, strokes }]);
      setHistoryFuture([]);
      return next;
    });
  }

  function handleFourWayClick(e, el) {
    e.stopPropagation();
    e.preventDefault();
    moveElementByPt(el.id, 6, 6);
  }

  function startFourWayDrag(e, el) {
    e.stopPropagation();
    e.preventDefault();
    e.currentTarget.setPointerCapture?.(e.pointerId);
    setSelectedId(el.id);
    setEditingTextId(null);
    const { xPt, yPt } = clientToPdfPt(e.clientX, e.clientY);
    setHistoryPast((h) => [...h.slice(-39), { elements, strokes }]);
    setHistoryFuture([]);
    setDragState({
      id: el.id,
      offsetXPt: xPt - (el.xPt ?? 36),
      offsetYPt: yPt - (el.yPt ?? 36)
    });
  }
  function startElementDrag(e, el) {
    e.stopPropagation();
    e.currentTarget.setPointerCapture?.(e.pointerId);
    const alreadySelected = selectedId === el.id;
    setSelectedId(el.id);

    if (el.type === "text") {
      setTextFontFamily(el.fontFamily || "sans");
      setTextFontSize(el.fontSize || 16);
      setTextColor(el.color || "#0f172a");
      setTextBold(Boolean(el.bold));
      setTextItalic(Boolean(el.italic));
      setTextAlign(el.align || "left");
      if (alreadySelected && !isCompactTouch) {
        setEditingTextId(el.id);
        return;
      }
    }

    const { xPt, yPt } = clientToPdfPt(e.clientX, e.clientY);
    setHistoryPast((h) => [...h.slice(-39), { elements, strokes }]);
    setHistoryFuture([]);
    setDragState({
      id: el.id,
      offsetXPt: xPt - (el.xPt ?? 36),
      offsetYPt: yPt - (el.yPt ?? 36)
    });
  }

  function startHandleResize(e, item, handleKey) {
    e.stopPropagation();
    e.preventDefault();
    e.currentTarget.setPointerCapture?.(e.pointerId);
    setSelectedId(item.id);
    setEditingTextId(null);
    setHistoryPast((h) => [...h.slice(-39), { elements, strokes }]);
    setHistoryFuture([]);
    const startPt = clientToPdfPt(e.clientX, e.clientY);
    setResizeState({
      id: item.id,
      type: item.type,
      handle: handleKey,
      startPtX: startPt.xPt,
      startPtY: startPt.yPt,
      startXPt: item.xPt ?? 36,
      startYPt: item.yPt ?? 36,
      startWidthPt: item.widthPt || (item.type === "image" ? 160 : 220),
      startHeightPt: item.heightPt || (item.type === "image" ? 120 : 28),
      startFontSize: item.fontSize || 16,
      aspect: item.aspect || 0.75,
      lockAspect: item.lockAspect !== false
    });
  }

  function startRotate(e, item) {
    e.stopPropagation();
    e.preventDefault();
    e.currentTarget.setPointerCapture?.(e.pointerId);
    setSelectedId(item.id);
    setEditingTextId(null);
    setHistoryPast((h) => [...h.slice(-39), { elements, strokes }]);
    setHistoryFuture([]);
    const wrapperRect = pageWrapperRef.current?.getBoundingClientRect();
    const pxScale = getPtToPxScale();
    const w = item.widthPt || 160;
    const h = item.heightPt || 40;
    const centerClientX = (wrapperRect?.left || 0) + ((item.xPt ?? 36) + w / 2) * pxScale;
    const centerClientY = (wrapperRect?.top || 0) + ((item.yPt ?? 36) + h / 2) * pxScale;
    const startAngleRad = Math.atan2(e.clientY - centerClientY, e.clientX - centerClientX);
    setRotateState({
      id: item.id,
      centerClientX,
      centerClientY,
      startAngleDeg: (startAngleRad * 180) / Math.PI,
      initialRotation: item.rotation || 0
    });
  }

  function handlePagePointerMove(e) {
    if (rotateState) {
      const curDeg = (Math.atan2(e.clientY - rotateState.centerClientY, e.clientX - rotateState.centerClientX) * 180) / Math.PI;
      const nextRot = normalizeAngle(rotateState.initialRotation + (curDeg - rotateState.startAngleDeg));
      setElements((prev) =>
        prev.map((el) => (el.id === rotateState.id ? { ...el, rotation: nextRot } : el))
      );
      return;
    }

    if (resizeState) {
      const curPt = clientToPdfPt(e.clientX, e.clientY);
      const dxPt = curPt.xPt - resizeState.startPtX;
      const dyPt = curPt.yPt - resizeState.startPtY;
      const hKey = resizeState.handle;
      const hasW = hKey.includes("w");
      const hasE = hKey.includes("e");
      const hasN = hKey.includes("n");
      const hasS = hKey.includes("s");

      if (resizeState.type === "text") {
        let nextWidth = resizeState.startWidthPt;
        let nextX = resizeState.startXPt;
        let nextY = resizeState.startYPt;
        let nextFont = resizeState.startFontSize;

        if (hasE) nextWidth = clamp(resizeState.startWidthPt + dxPt, 48, pageWidthPt - nextX);
        if (hasW) {
          const maxShift = resizeState.startWidthPt - 48;
          const shift = clamp(dxPt, -resizeState.startXPt, maxShift);
          nextX = resizeState.startXPt + shift;
          nextWidth = resizeState.startWidthPt - shift;
        }
        if (hasN || hasS) {
          const vDelta = hasN ? -dyPt : dyPt;
          nextFont = clamp(Math.round(resizeState.startFontSize + vDelta * 0.35), 8, 84);
          if (hasN) {
            nextY = clamp(resizeState.startYPt + dyPt, 0, pageHeightPt - 20);
          }
          setTextFontSize(nextFont);
        }

        const nextHeight = Math.round(nextFont * 1.45 * 10) / 10;
        setElements((prev) =>
          prev.map((el) =>
            el.id === resizeState.id
              ? {
                  ...el,
                  xPt: Math.round(nextX * 10) / 10,
                  yPt: Math.round(nextY * 10) / 10,
                  widthPt: Math.round(nextWidth * 10) / 10,
                  heightPt: nextHeight,
                  fontSize: nextFont
                }
              : el
          )
        );
        return;
      }

      if (resizeState.type === "image") {
        let nextWidth = resizeState.startWidthPt;
        let nextHeight = resizeState.startHeightPt;
        let nextX = resizeState.startXPt;
        let nextY = resizeState.startYPt;

        if (resizeState.lockAspect) {
          const deltaX = hasW ? -dxPt : hasE ? dxPt : 0;
          const deltaY = hasN ? -dyPt : hasS ? dyPt : 0;
          const primaryDelta = Math.abs(deltaX) >= Math.abs(deltaY) ? deltaX : deltaY / Math.max(0.1, resizeState.aspect);
          nextWidth = clamp(resizeState.startWidthPt + primaryDelta, 24, pageWidthPt * 0.9);
          nextHeight = nextWidth * resizeState.aspect;
          if (hasW) nextX = resizeState.startXPt + (resizeState.startWidthPt - nextWidth);
          if (hasN) nextY = resizeState.startYPt + (resizeState.startHeightPt - nextHeight);
        } else {
          if (hasE) nextWidth = clamp(resizeState.startWidthPt + dxPt, 24, pageWidthPt - nextX);
          if (hasW) {
            const shift = clamp(dxPt, -resizeState.startXPt, resizeState.startWidthPt - 24);
            nextX = resizeState.startXPt + shift;
            nextWidth = resizeState.startWidthPt - shift;
          }
          if (hasS) nextHeight = clamp(resizeState.startHeightPt + dyPt, 24, pageHeightPt - nextY);
          if (hasN) {
            const shift = clamp(dyPt, -resizeState.startHeightPt, resizeState.startHeightPt - 24);
            nextY = resizeState.startYPt + shift;
            nextHeight = resizeState.startHeightPt - shift;
          }
        }

        setElements((prev) =>
          prev.map((el) =>
            el.id === resizeState.id
              ? {
                  ...el,
                  xPt: Math.round(clamp(nextX, 0, Math.max(0, pageWidthPt - 20)) * 10) / 10,
                  yPt: Math.round(clamp(nextY, 0, Math.max(0, pageHeightPt - 20)) * 10) / 10,
                  widthPt: Math.round(nextWidth * 10) / 10,
                  heightPt: Math.round(nextHeight * 10) / 10
                }
              : el
          )
        );
        return;
      }
    }

    if (dragState) {
      const { xPt, yPt } = clientToPdfPt(e.clientX, e.clientY);
      setElements((prev) =>
        prev.map((el) => {
          if (el.id !== dragState.id) return el;
          const w = el.widthPt || 120;
          const h = el.heightPt || 30;
          return {
            ...el,
            xPt: Math.round(clamp(xPt - dragState.offsetXPt, 8, Math.max(8, pageWidthPt - Math.min(w, pageWidthPt * 0.4))) * 10) / 10,
            yPt: Math.round(clamp(yPt - dragState.offsetYPt, 0, Math.max(0, pageHeightPt - Math.min(h, pageHeightPt * 0.4))) * 10) / 10
          };
        })
      );
      return;
    }

    if (activeStroke) {
      const { xPt, yPt } = clientToPdfPt(e.clientX, e.clientY);
      setActiveStroke((prev) =>
        prev
          ? {
              ...prev,
              points: [
                ...prev.points,
                {
                  xPt: clamp(xPt, 0, pageWidthPt),
                  yPt: clamp(yPt, 0, pageHeightPt)
                }
              ]
            }
          : null
      );
    }
  }

  function handlePagePointerUp() {
    if (rotateState) setRotateState(null);
    if (resizeState) setResizeState(null);
    if (dragState) setDragState(null);
    if (activeStroke) {
      setHistoryPast((h) => [...h.slice(-39), { elements, strokes }]);
      setHistoryFuture([]);
      setStrokes((prev) => [...prev, activeStroke]);
      setActiveStroke(null);
    }
  }

  // Two-finger pinch-to-zoom on viewport (disabled during active drag/resize/rotate/draw)
  function handleViewportTouchStart(e) {
    if (dragState || resizeState || rotateState || editMode === "draw") return;
    if (e.touches.length === 2) {
      const dist = Math.hypot(
        e.touches[0].clientX - e.touches[1].clientX,
        e.touches[0].clientY - e.touches[1].clientY
      );
      pinchStartRef.current = { dist, zoom };
    }
  }

  function handleViewportTouchMove(e) {
    if (dragState || resizeState || rotateState || editMode === "draw") return;
    if (e.touches.length === 2 && pinchStartRef.current) {
      const dist = Math.hypot(
        e.touches[0].clientX - e.touches[1].clientX,
        e.touches[0].clientY - e.touches[1].clientY
      );
      const ratio = dist / Math.max(1, pinchStartRef.current.dist);
      setZoom(clamp(Math.round(pinchStartRef.current.zoom * ratio), 50, 200));
    }
  }

  function handleViewportTouchEnd() {
    pinchStartRef.current = null;
  }

  function updateSelectedElement(patch) {
    if (!selectedId) return;
    commitElementsChange((prev) =>
      prev.map((item) => {
        if (item.id !== selectedId) return item;
        const updated = { ...item, ...patch };
        if (item.type === "image" && "widthPt" in patch && updated.lockAspect !== false) {
          const aspect = updated.aspect || (updated.heightPt && updated.widthPt ? updated.heightPt / updated.widthPt : 0.75);
          updated.heightPt = Math.round(clamp(patch.widthPt, 20, pageWidthPt) * aspect * 10) / 10;
        } else if (item.type === "image" && "heightPt" in patch && updated.lockAspect !== false) {
          const aspect = updated.aspect || (updated.heightPt && updated.widthPt ? updated.heightPt / updated.widthPt : 0.75);
          updated.widthPt = Math.round(clamp(patch.heightPt / Math.max(0.05, aspect), 20, pageWidthPt) * 10) / 10;
        }
        return updated;
      })
    );
  }

  function updateSelectedTextStyle(patch) {
    if ("fontFamily" in patch) setTextFontFamily(patch.fontFamily);
    if ("fontSize" in patch) setTextFontSize(patch.fontSize);
    if ("color" in patch) setTextColor(patch.color);
    if ("bold" in patch) setTextBold(patch.bold);
    if ("italic" in patch) setTextItalic(patch.italic);
    if ("align" in patch) setTextAlign(patch.align);

    if (!selectedId) return;
    commitElementsChange((prev) =>
      prev.map((item) =>
        item.id === selectedId && item.type === "text" ? { ...item, ...patch } : item
      )
    );
  }

  function deleteSelectedElement() {
    if (!selectedId) return;
    commitElementsChange((prev) => prev.filter((item) => item.id !== selectedId));
    if (editingTextId === selectedId) setEditingTextId(null);
    setSelectedId(null);
  }

  function confirmMobileTextEdit() {
    if (!editingTextId) return;
    setElements((prev) =>
      prev.filter(
        (item) => item.id !== editingTextId || String(item.text || "").trim().length > 0
      )
    );
    setEditingTextId(null);
  }

  function parsePagesExpression(raw, total) {
    const cleaned = String(raw || "").trim();
    if (!cleaned) {
      return { pages: [], error: "Enter page numbers or ranges (e.g. 1,3,5 or 1-3)." };
    }
    const parts = cleaned.split(",").map((p) => p.trim());
    const result = [];
    const seen = new Set();

    for (const part of parts) {
      if (!part) {
        return { pages: [], error: "Malformed input: empty item around comma." };
      }
      if (/^\d+$/.test(part)) {
        const num = Number(part);
        if (num < 1 || num > total) {
          return { pages: [], error: `Page ${num} is out of range (1–${total}).` };
        }
        if (seen.has(num)) {
          return { pages: [], error: `Duplicate page ${num} is not allowed.` };
        }
        seen.add(num);
        result.push(num);
      } else if (/^(\d+)\s*-\s*(\d+)$/.test(part)) {
        const m = part.match(/^(\d+)\s*-\s*(\d+)$/);
        const start = Number(m[1]);
        const end = Number(m[2]);
        if (start < 1 || end > total || start > end) {
          return { pages: [], error: `Invalid page range "${part}" for a ${total}-page PDF.` };
        }
        for (let p = start; p <= end; p++) {
          if (seen.has(p)) {
            return { pages: [], error: `Duplicate page ${p} in "${part}".` };
          }
          seen.add(p);
          result.push(p);
        }
      } else {
        return { pages: [], error: `Invalid token "${part}". Use numbers or ranges like 1,3-5.` };
      }
    }

    return { pages: result, error: "" };
  }

  function formatPagesCompact(pages) {
    if (!pages.length) return "";
    const chunks = [];
    let start = pages[0];
    let prev = pages[0];
    for (let i = 1; i <= pages.length; i++) {
      const cur = pages[i];
      if (cur === prev + 1) {
        prev = cur;
      } else {
        chunks.push(start === prev ? `${start}` : `${start}-${prev}`);
        start = cur;
        prev = cur;
      }
    }
    return chunks.join(",");
  }

  function toggleThumbnailPage(pageNum) {
    setSplitExtractMode("select");
    const nextPages = selectedPageNums.includes(pageNum)
      ? selectedPageNums.filter((p) => p !== pageNum)
      : [...selectedPageNums, pageNum];
    setSelectedPageNums(nextPages);
    setSplitPagesInput(formatPagesCompact(nextPages));
    setSplitPageError(nextPages.length ? "" : "Select at least one page.");
  }

  function handlePagesInputChange(val) {
    setSplitExtractMode("select");
    setSplitPagesInput(val);
    const parsed = parsePagesExpression(val, splitTotalPages);
    setSplitPageError(parsed.error);
    if (!parsed.error) {
      setSelectedPageNums(parsed.pages);
    }
  }

  function handleExtractModeChange(mode) {
    setSplitExtractMode(mode);
    if (mode === "all") {
      const all = Array.from({ length: splitTotalPages }, (_, i) => i + 1);
      setSelectedPageNums(all);
      setSplitPagesInput(formatPagesCompact(all));
      setSplitPageError("");
    }
  }

  function computeFixedRanges(total, everyN) {
    const step = Math.max(1, Math.min(total, Number(everyN) || 1));
    const list = [];
    let idx = 1;
    for (let start = 1; start <= total; start += step) {
      const end = Math.min(total, start + step - 1);
      list.push({ id: `fix-${idx}`, start, end });
      idx += 1;
    }
    return list;
  }

  function validateRangesList(list, total) {
    if (!Array.isArray(list) || !list.length) {
      return "Add at least one page range.";
    }
    const sorted = [...list].sort((a, b) => a.start - b.start);
    for (let i = 0; i < sorted.length; i++) {
      const r = sorted[i];
      if (!Number.isInteger(r.start) || !Number.isInteger(r.end)) {
        return `Range ${i + 1}: start and end must be whole numbers.`;
      }
      if (r.start < 1) {
        return `Range ${i + 1}: start page must be at least 1.`;
      }
      if (r.end > total) {
        return `Range ${i + 1}: end page cannot exceed total pages (${total}).`;
      }
      if (r.start > r.end) {
        return `Range ${i + 1}: start page (${r.start}) cannot exceed end page (${r.end}).`;
      }
      if (i > 0 && r.start <= sorted[i - 1].end) {
        return `Range ${i + 1} (${r.start}–${r.end}) overlaps with an earlier range (${sorted[i - 1].start}–${sorted[i - 1].end}).`;
      }
    }
    return "";
  }

  async function runSmartDetection(targetFile) {
    const f = targetFile || files[0];
    if (!f) return;
    setSmartLoading(true);
    setSmartInfo(null);
    try {
      const res = await detectSmartRanges(f);
      setSmartInfo({ detected: res.detected, message: res.reason });
      setSmartRanges(res.ranges || [{ id: "smart-1", start: 1, end: splitTotalPages }]);
    } catch (err) {
      setSmartInfo({
        detected: false,
        message: `Smart detection could not analyze headings (${String(err?.message || err)}). Use Custom or Fixed range.`
      });
      setSmartRanges([{ id: "smart-1", start: 1, end: splitTotalPages }]);
    } finally {
      setSmartLoading(false);
    }
  }

  async function runActiveTool() {
    if (!activeTool || busy) return;
    if (!files.length) {
      setStatus({ type: "error", message: "Choose at least one file first." });
      return;
    }

    setBusy(true);
    setStatus(null);
    const f0 = files[0];
    const baseName = f0.name.replace(/\.[^.]+$/, "");

    try {
      switch (activeTool.id) {
                case "pdf-to-word": {
          const f = typeof getActiveUploadFile === "function" ? getActiveUploadFile() : (Array.isArray(files) ? files[0] : null);
          const out = await runPdfToWord(f, (pct) => { if (typeof setProcessProgress === "function") setProcessProgress(pct); });
          const base = String(f?.name || "document").replace(/\.[^/.]+$/, "");
          downloadBytes(out, `${base}.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
          if (typeof setProcessProgress === "function") setProcessProgress(100);
          break;
        }
        case "word-to-pdf": {
          const f = typeof getActiveUploadFile === "function" ? getActiveUploadFile() : (Array.isArray(files) ? files[0] : null);
          const out = await runWordToPdf(f, (pct) => { if (typeof setProcessProgress === "function") setProcessProgress(pct); });
          const base = String(f?.name || "document").replace(/\.[^/.]+$/, "");
          downloadBytes(out, `${base}.pdf`, "application/pdf");
          if (typeof setProcessProgress === "function") setProcessProgress(100);
          break;
        }
        case "pdf-to-excel": {
          const f = typeof getActiveUploadFile === "function" ? getActiveUploadFile() : (Array.isArray(files) ? files[0] : null);
          const out = await runPdfToExcel(f, (pct) => { if (typeof setProcessProgress === "function") setProcessProgress(pct); });
          const base = String(f?.name || "document").replace(/\.[^/.]+$/, "");
          downloadBytes(out, `${base}.xlsx`, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
          if (typeof setProcessProgress === "function") setProcessProgress(100);
          break;
        }
        case "excel-to-pdf": {
          const f = typeof getActiveUploadFile === "function" ? getActiveUploadFile() : (Array.isArray(files) ? files[0] : null);
          const out = await runExcelToPdf(f, (pct) => { if (typeof setProcessProgress === "function") setProcessProgress(pct); });
          const base = String(f?.name || "spreadsheet").replace(/\.[^/.]+$/, "");
          downloadBytes(out, `${base}.pdf`, "application/pdf");
          if (typeof setProcessProgress === "function") setProcessProgress(100);
          break;
        }
        case "pdf-to-pptx":
        case "pdf-to-powerpoint": {
          const f = typeof getActiveUploadFile === "function" ? getActiveUploadFile() : (Array.isArray(files) ? files[0] : null);
          const out = await runPdfToPowerPoint(f, (pct) => { if (typeof setProcessProgress === "function") setProcessProgress(pct); });
          const base = String(f?.name || "presentation").replace(/\.[^/.]+$/, "");
          downloadBytes(out, `${base}.pptx`, "application/vnd.openxmlformats-officedocument.presentationml.presentation");
          if (typeof setProcessProgress === "function") setProcessProgress(100);
          break;
        }
        case "pptx-to-pdf":
        case "powerpoint-to-pdf": {
          const f = typeof getActiveUploadFile === "function" ? getActiveUploadFile() : (Array.isArray(files) ? files[0] : null);
          const out = await runPowerPointToPdf(f, (pct) => { if (typeof setProcessProgress === "function") setProcessProgress(pct); });
          const base = String(f?.name || "presentation").replace(/\.[^/.]+$/, "");
          downloadBytes(out, `${base}.pdf`, "application/pdf");
          if (typeof setProcessProgress === "function") setProcessProgress(100);
          break;
        }
        case "merge": {
          const out = await mergePDFs(files);
          downloadBytes(out, `${baseName}-merged.pdf`);
          break;
        }
        case "compress": {
          const out = await compressPDF(f0, compressLevel);
          downloadBytes(out, `${baseName}-compressed.pdf`);
          break;
        }
        
        
        case "jpg-to-pdf": {
          const out = await jpgToPDF(files);
          downloadBytes(out, `${baseName}-jpg.pdf`);
          break;
        }
        case "split": {
          if (splitTab === "pages") {
            const parsed =
              splitExtractMode === "all"
                ? { pages: Array.from({ length: splitTotalPages }, (_, i) => i + 1), error: "" }
                : parsePagesExpression(splitPagesInput, splitTotalPages);
            if (parsed.error) {
              throw new Error(parsed.error);
            }
            if (mergeSelectedPages) {
              const out = await extractPagesToSinglePdf(f0, parsed.pages);
              downloadBytes(out, `${baseName}-pages-merged.pdf`);
            } else {
              const groups = parsed.pages.map((p) => ({ pages: [p], label: `page-${p}.pdf` }));
              const zipBlob = await extractPagesToZip(f0, groups, "page");
              downloadBlob(zipBlob, `${baseName}-pages.zip`);
            }
          } else {
            const activeRanges =
              rangeMethod === "fixed"
                ? computeFixedRanges(splitTotalPages, fixedEveryN)
                : rangeMethod === "smart"
                ? smartRanges
                : customRanges;
            const errMsg = validateRangesList(activeRanges, splitTotalPages);
            if (errMsg) {
              throw new Error(errMsg);
            }
            const expandedGroups = activeRanges.map((r, idx) => {
              const pages = [];
              for (let p = r.start; p <= r.end; p++) pages.push(p);
              return { pages, label: `range-${idx + 1}-pages-${r.start}-${r.end}.pdf` };
            });
            if (mergeAllRanges) {
              const mergedPages = expandedGroups.flatMap((g) => g.pages);
              const out = await extractPagesToSinglePdf(f0, mergedPages);
              downloadBytes(out, `${baseName}-ranges-merged.pdf`);
            } else {
              const zipBlob = await extractPagesToZip(f0, expandedGroups, "range");
              downloadBlob(zipBlob, `${baseName}-ranges.zip`);
            }
          }
          break;
        }
        case "pdf-to-png": {
          const imgs = await pdfToImages(f0, 1.5);
          const zipBlob = await zipImages(imgs);
          downloadBlob(zipBlob, `${baseName}-pages.zip`);
          break;
        }
        case "edit-pdf": {
          const nonEmptyElements = elements.filter(
            (el) => el.type !== "text" || String(el.text || "").trim().length > 0
          );
          if (!nonEmptyElements.length && !strokes.length) {
            throw new Error("Add text, an image, or a drawing on the page first.");
          }
          const out = await applyVisualEditsToPdf(f0, nonEmptyElements, strokes, pageMetaList);
          downloadBytes(out, `${baseName}-edited.pdf`);
          break;
        }
        case "sign-pdf": {
          const out = await signPDF(f0, {
            signatureText: signText,
            signatureImageFile: signImageFile,
            pageRange: signPageRange
          });
          downloadBytes(out, `${baseName}-signed.pdf`);
          break;
        }
        case "images-to-pdf": {
          const out = await imagesToPDF(files);
          downloadBytes(out, `${baseName}-images.pdf`);
          break;
        }
        case "compress-image": {
          const res = await compressImage(f0, { quality: Number(imgQuality) || 0.72 });
          downloadBytes(res.bytes, `${baseName}-compressed.${res.ext}`, res.mime);
          break;
        }
        case "extract-pages": {
          const out = await extractPagesPDF(f0, rangeText);
          downloadBytes(out, `${baseName}-extracted.pdf`);
          break;
        }
        case "organize-pdf": {
          const out = await organizePDF(f0, rangeText);
          downloadBytes(out, `${baseName}-organized.pdf`);
          break;
        }
        case "remove-pages": {
          const out = await removePages(f0, rangeText);
          downloadBytes(out, `${baseName}-trimmed.pdf`);
          break;
        }
        case "rotate": {
          const out = await rotatePDF(f0, angle);
          downloadBytes(out, `${baseName}-rotated.pdf`);
          break;
        }
        
        
        case "ocr": {
          const txt = await ocrPDF(f0, ocrLang);
          const bytes = new TextEncoder().encode(txt);
          downloadBytes(bytes, `${baseName}-ocr.txt`, "text/plain;charset=utf-8");
          break;
        }
        case "pdf-to-text": {
          const txt = await pdfToText(f0);
          const bytes = new TextEncoder().encode(txt);
          downloadBytes(bytes, `${baseName}.txt`, "text/plain;charset=utf-8");
          break;
        }
        case "watermark": {
          const out = await addWatermark(f0, watermarkText);
          downloadBytes(out, `${baseName}-watermarked.pdf`);
          break;
        }
        case "page-numbers": {
          const out = await addPageNumbers(f0);
          downloadBytes(out, `${baseName}-numbered.pdf`);
          break;
        }
        case "protect": {
          if (PROGRESS_TOOLS.includes("protect")) setProcessProgress(15);
            const out = await protectPDF(f0, password);
            downloadBytes(out, `${baseName}-protected.pdf`, "application/pdf");
            break;
          }
        case "unlock": {
            const out = await unlockPDF(f0, password);
            downloadBytes(out, `${baseName}-unlocked.pdf`);
            break;
        }
        case "redact": {
          const out = await redactAndScrubPDF(f0, {
            customTerms: customRedact,
            redactPii
          });
          downloadBytes(out, `${baseName}-redacted.pdf`);
          break;
        }
        default:
          throw new Error("Unsupported tool.");
      }

      if (activeTool.id !== "edit-pdf") {
        setFiles([]);
      }
      setPassword("");
      setSignImageFile(null);
      setStatus({
        type: "success",
        message: `${activeTool.name} completed locally. Your download started.`
      });
    } catch (err) {
      setStatus({ type: "error", message: String(err?.message || err) });
    } finally {
      setBusy(false);
    }
  }

  const currentPageElements = elements.filter((el) => el.page === currentPage);
  const currentPageStrokes = strokes.filter((s) => s.page === currentPage);
  const selectedElement = elements.find((el) => el.id === selectedId) || null;
  const activeTextSource = selectedElement?.type === "text" ? selectedElement : null;
  const modalEditingElement =
    isCompactTouch && editingTextId
      ? elements.find((el) => el.id === editingTextId && el.type === "text") || null
      : null;

  const pxScale = getPtToPxScale();
  const renderedPageWidthPx = getRenderedWidthPx();

  const canvasCursor =
    editMode === "draw"
      ? "crosshair"
      : editMode === "text"
      ? "text"
      : editMode === "image"
      ? "copy"
      : dragState
      ? "grabbing"
      : "default";

  const showDesktopOrTabletRail = !isMobile && (!isTablet || tabletThumbsOpen);

  function renderInspectorPanel() {
    return (
      <div
        style={{
          display: "flex",
          flexDirection: "column",
          gap: 10,
          padding: "10px 12px",
          border: "1px solid #d0d7e2",
          borderRadius: 12,
          background: "#ffffff"
        }}
      >
        {/* Text formatting row */}
        {(editMode === "text" || selectedElement?.type === "text") && (
          <div className="row-actions" style={{ flexWrap: "wrap", gap: 8 }}>
            <select
              aria-label="Font family"
              className="flex-editor-control"
              style={{ minHeight: 44 }}
              value={activeTextSource?.fontFamily ?? textFontFamily}
              onChange={(e) => updateSelectedTextStyle({ fontFamily: e.target.value })}
            >
              {FONT_FAMILIES.map((f) => (
                <option key={f.id} value={f.id}>
                  {f.label}
                </option>
              ))}
            </select>

            <label style={{ display: "inline-flex", alignItems: "center", gap: 4, fontSize: 12, fontWeight: 600 }}>
              Size
              <input
                type="number"
                min="8"
                max="84"
                aria-label="Font size"
                className="flex-editor-control"
                style={{ width: 66, minHeight: 44 }}
                value={activeTextSource?.fontSize ?? textFontSize}
                onChange={(e) => {
                  const sz = clamp(Number(e.target.value) || 16, 8, 84);
                  updateSelectedTextStyle({
                    fontSize: sz,
                    heightPt: Math.round(sz * 1.45 * 10) / 10
                  });
                }}
              />
            </label>

            <select
              aria-label="Text color"
              className="flex-editor-control"
              style={{ minHeight: 44 }}
              value={activeTextSource?.color ?? textColor}
              onChange={(e) => updateSelectedTextStyle({ color: e.target.value })}
            >
              {TEXT_COLORS.map((tc) => (
                <option key={tc.value} value={tc.value}>
                  {tc.label}
                </option>
              ))}
            </select>

            <button
              type="button"
              className="choose-btn flex-touch-btn"
              aria-label="Bold"
              onClick={() =>
                updateSelectedTextStyle({
                  bold: !(activeTextSource ? Boolean(activeTextSource.bold) : textBold)
                })
              }
              style={
                (activeTextSource ? activeTextSource.bold : textBold)
                  ? { borderColor: "#2563eb", fontWeight: 700 }
                  : undefined
              }
            >
              <Bold size={16} />
            </button>

            <button
              type="button"
              className="choose-btn flex-touch-btn"
              aria-label="Italic"
              onClick={() =>
                updateSelectedTextStyle({
                  italic: !(activeTextSource ? Boolean(activeTextSource.italic) : textItalic)
                })
              }
              style={
                (activeTextSource ? activeTextSource.italic : textItalic)
                  ? { borderColor: "#2563eb", fontWeight: 700 }
                  : undefined
              }
            >
              <Italic size={16} />
            </button>

            <button
              type="button"
              className="choose-btn flex-touch-btn"
              aria-label="Align left"
              onClick={() => updateSelectedTextStyle({ align: "left" })}
              style={(activeTextSource?.align ?? textAlign) === "left" ? { borderColor: "#2563eb" } : undefined}
            >
              <AlignLeft size={16} />
            </button>
            <button
              type="button"
              className="choose-btn flex-touch-btn"
              aria-label="Align center"
              onClick={() => updateSelectedTextStyle({ align: "center" })}
              style={(activeTextSource?.align ?? textAlign) === "center" ? { borderColor: "#2563eb" } : undefined}
            >
              <AlignCenter size={16} />
            </button>
            <button
              type="button"
              className="choose-btn flex-touch-btn"
              aria-label="Align right"
              onClick={() => updateSelectedTextStyle({ align: "right" })}
              style={(activeTextSource?.align ?? textAlign) === "right" ? { borderColor: "#2563eb" } : undefined}
            >
              <AlignRight size={16} />
            </button>
          </div>
        )}

        {/* Image selection & aspect lock */}
        {(editMode === "image" || selectedElement?.type === "image") && (
          <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
            <button
              type="button"
              className="choose-btn flex-touch-btn"
              onClick={() => editImageInputRef.current?.click()}
            >
              <ImageIcon size={15} />
              <span>{draftImageFile ? "Change Image" : "Select Image"}</span>
            </button>
            {draftImageFile && (
              <span style={{ fontSize: 12, maxWidth: 160, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                <strong>{draftImageFile.name}</strong>
              </span>
            )}
            {selectedElement?.type === "image" && (
              <button
                type="button"
                className="choose-btn flex-touch-btn"
                onClick={() =>
                  updateSelectedElement({ lockAspect: selectedElement.lockAspect === false })
                }
              >
                {selectedElement.lockAspect === false ? <UnlockIcon size={15} /> : <LockIcon size={15} />}
                <span>{selectedElement.lockAspect === false ? "Freeform Size" : "Keep Ratio"}</span>
              </button>
            )}
          </div>
        )}

        {/* Draw color palette */}
        {editMode === "draw" && (
          <div className="row-actions" style={{ flexWrap: "wrap", gap: 10 }}>
            <span style={{ fontSize: 13, fontWeight: 600 }}>Draw Color:</span>
            {DRAW_COLORS.map((c) => (
              <button
                key={c.hex}
                type="button"
                aria-label={c.name}
                title={c.name}
                onClick={() => setDrawColor(c.hex)}
                style={{
                  width: 34,
                  height: 34,
                  borderRadius: "50%",
                  background: c.hex,
                  border:
                    drawColor === c.hex
                      ? "3px solid #2563eb"
                      : c.hex === "#ffffff"
                      ? "2px solid #94a3b8"
                      : "1.5px solid #cbd5e1",
                  cursor: "pointer"
                }}
              />
            ))}
          </div>
        )}

        {/* Numeric Position, Size & Rotation + Page Alignment for Selected Element */}
        {selectedElement && (
          <>
            <div className="row-actions" style={{ flexWrap: "wrap", gap: 8 }}>
{selectedElement.type === "image" && (
                <label style={{ display: "inline-flex", alignItems: "center", gap: 4, fontSize: 12, fontWeight: 600 }}>
                  H (pt)
                  <input
                    type="number"
                    step="1"
                    aria-label="Height in points"
                    className="flex-editor-control"
                    style={{ width: 72, minHeight: 40 }}
                    value={Math.round((selectedElement.heightPt || 100) * 10) / 10}
                    onChange={(e) =>
                      updateSelectedElement({
                        heightPt: clamp(Number(e.target.value) || 24, 24, pageHeightPt)
                      })
                    }
                  />
                </label>
              )}

              <label style={{ display: "inline-flex", alignItems: "center", gap: 4, fontSize: 12, fontWeight: 600 }}>
                Rot (°)
                <input
                  type="number"
                  step="5"
                  min="-180"
                  max="180"
                  aria-label="Rotation angle in degrees"
                  className="flex-editor-control"
                  style={{ width: 68, minHeight: 40 }}
                  value={selectedElement.rotation || 0}
                  onChange={(e) =>
                    updateSelectedElement({ rotation: normalizeAngle(e.target.value) })
                  }
                />
              </label>

              <button
                type="button"
                className="choose-btn flex-touch-btn"
                onClick={() =>
                  updateSelectedElement({ rotation: normalizeAngle((selectedElement.rotation || 0) + 15) })
                }
                aria-label="Rotate 15 degrees"
              >
                <RotateCw size={15} /> <span>+15°</span>
              </button>
            </div>

            {/* Alignment & fine nudge row */}
            <div className="row-actions" style={{ flexWrap: "wrap", gap: 6 }}>
              <button type="button" className="choose-btn flex-touch-btn" onClick={() => alignSelectedToPage("left")}>
                Left
              </button>
              <button type="button" className="choose-btn flex-touch-btn" onClick={() => alignSelectedToPage("center-h")}>
                Center H
              </button>
              <button type="button" className="choose-btn flex-touch-btn" onClick={() => alignSelectedToPage("right")}>
                Right
              </button>
              <button type="button" className="choose-btn flex-touch-btn" onClick={() => alignSelectedToPage("top")}>
                Top
              </button>
              <button type="button" className="choose-btn flex-touch-btn" onClick={() => alignSelectedToPage("middle-v")}>
                Middle V
              </button>
              <button type="button" className="choose-btn flex-touch-btn" onClick={() => alignSelectedToPage("bottom")}>
                Bottom
              </button>

              <button type="button" className="choose-btn flex-touch-btn" aria-label="Nudge left" onClick={() => nudgeSelectedPt(-2, 0)}>
                <ArrowLeft size={15} />
              </button>
              <button type="button" className="choose-btn flex-touch-btn" aria-label="Nudge right" onClick={() => nudgeSelectedPt(2, 0)}>
                →
              </button>
              <button type="button" className="choose-btn flex-touch-btn" aria-label="Nudge up" onClick={() => nudgeSelectedPt(0, -2)}>
                <ArrowUp size={15} />
              </button>
              <button type="button" className="choose-btn flex-touch-btn" aria-label="Nudge down" onClick={() => nudgeSelectedPt(0, 2)}>
                <ArrowDown size={15} />
              </button>

              {isCompactTouch && selectedElement.type === "text" && (
                <button
                  type="button"
                  className="choose-btn flex-touch-btn"
                  onClick={() => setEditingTextId(selectedElement.id)}
                >
                  <Type size={15} /> <span>Edit Text</span>
                </button>
              )}

              <button
                type="button"
                className="choose-btn flex-touch-btn"
                onClick={deleteSelectedElement}
              >
                <Trash2 size={15} /> <span>Delete</span>
              </button>
            </div>
          </>
        )}
      </div>
    );
  }

  return (
    <div className="app-shell">
      <header className="topbar">
        <a
          className="brand"
          href="#top"
          onClick={(e) => {
            e.preventDefault();
            resetTemporaryState();
            setActiveTool(null); setProcessProgress(null);
          }}
        >
          <span className="brand-mark">
            <FileText size={18} />
          </span>
          <span>
            F.L.E.X. <span className="brand-accent">PDF</span>
          </span>
        </a>

        <nav className={`nav ${navOpen ? "nav-open" : ""}`}>
          <a
            href="#tools"
            onClick={() => {
              resetTemporaryState();
              setActiveTool(null); setProcessProgress(null);
              setNavOpen(false);
            }}
          >
            Tools
          </a>
          <a href="#privacy" onClick={() => setNavOpen(false)}>
            Privacy
          </a>
        </nav>

        <div className="private-pill">
          <Lock size={14} />
          <span>Local Browser Processing</span>
        </div>

        <button
          type="button"
          className="mobile-toggle flex-touch-btn"
          aria-label="Toggle navigation"
          onClick={() => setNavOpen((v) => !v)}
        >
          {navOpen ? <X size={20} /> : <Menu size={20} />}
        </button>
              <a
          href="https://github.com/JineeshTadvi/F.L.E.X.-PDF"
          target="_blank"
          rel="noopener noreferrer"
          style={{
            display: "inline-flex",
            alignItems: "center",
            gap: "4px", padding: "5px 10px", borderRadius: "999px", background: "#111827", color: "#ffffff", fontSize: "11.5px",
            fontWeight: 600,
            textDecoration: "none",
            border: "1px solid #374151",
            boxShadow: "0 1px 2px rgba(0,0,0,0.08)"
          }}
        >
          <span>⭐ Star on GitHub</span>
        </a>
      </header>

      {!activeTool ? (
        <>
          <section className="hero" id="top">
            <div className="eyebrow">
              <span className="eyebrow-dot" />
              <span>F.L.E.X. PDF · EPHEMERAL BROWSER PDF TOOLS</span>
            </div>
            <h1>
              Private PDF tools, <span>zero server uploads.</span>
            </h1>
            <p className="hero-copy">
              Process, redact, OCR, sign, organize, and convert PDFs, Word, Excel, and images
              directly in your browser without accounts or permanent document storage.
            </p>
            <div className="hero-actions">
              <a className="primary-btn" href="#tools">
                Explore 24 Tools
              </a>
              <span className="no-account">
                <Shield size={15} />
                <span>Up to {MAX_FILE_MB} MB per file · Process → Download → Discard</span>
              </span>
            </div>
          </section>

          <section className="tools-section" id="tools">
            <div className="section-heading">
              <div>
                <h2>Everything runs in your browser</h2>
                <p>Sorted by most popular tools first. Up to {MAX_FILE_MB} MB per file.</p>
              </div>
              <span className="tool-count">24 Local Tools</span>
            </div>

            <div className="tool-grid">
              {TOOLS.map((tool) => (
                <button
                  key={tool.id}
                  type="button"
                  className="tool-card"
                  onClick={() => openTool(tool)}
                >
                  {tool.tag && <span className="tool-tag">{tool.tag}</span>}
                  <span className="tool-icon">{renderToolIcon(tool.id, 18)}</span>
                  <b>{tool.name}</b>
                  <small>{tool.desc}</small>
                  <span className="card-arrow">→</span>
                </button>
              ))}
            </div>
          </section>
        </>
      ) : (
        <section className="workspace">
          <div className="work-panel">
            <button
              type="button"
              className="back-link flex-touch-btn"
              onClick={() => {
                resetTemporaryState();
                setActiveTool(null); setProcessProgress(null);
              }}
            >
              <ArrowLeft size={16} />
              <span>Back to all tools</span>
            </button>

            <div className="workspace-heading">
              <span className="workspace-icon">{renderToolIcon(activeTool.id, 22)}</span>
              <div>
                <h1>{activeTool.name}</h1>
                <p>{activeTool.desc}</p>
              </div>
            </div>

            <input
              ref={fileInputRef}
              type="file"
              accept={activeTool.accept}
              multiple={Boolean(activeTool.multiple)}
              style={{ display: "none" }}
              onChange={(e) => {
                addSelectedFiles(e.target.files);
                e.target.value = "";
              }}
            />

            {!(activeTool.id === "edit-pdf" && files.length > 0) && (
              <div
                className="dropzone"
                onClick={() => fileInputRef.current?.click()}
                onDragOver={(e) => e.preventDefault()}
                onDrop={(e) => {
                  e.preventDefault();
                  addSelectedFiles(e.dataTransfer?.files);
                }}
              >
                <span className="upload-icon">
                  <Upload size={20} />
                </span>
                <h3>Tap or drop {activeTool.multiple ? "files" : "a file"} here</h3>
                <p>Max {MAX_FILE_MB} MB per file · Processed locally in your browser</p>
                <button
                  type="button"
                  className="choose-btn flex-touch-btn"
                  onClick={(e) => {
                    e.stopPropagation();
                    fileInputRef.current?.click();
                  }}
                >
                  Choose {activeTool.multiple ? "Files" : "File"}
                </button>
              </div>
            )}

            {files.length > 0 && activeTool.id !== "edit-pdf" && (
              <div className="file-list">
                <div className="file-list-head">
                  <span>Selected ({files.length})</span>
                  <button
                    type="button"
                    className="remove-file flex-touch-btn"
                    onClick={() => setFiles([])}
                    aria-label="Clear files"
                  >
                    <Trash2 size={15} />
                  </button>
                </div>
                {files.map((f, idx) => (
                  <div key={`${f.name}-${idx}`} className="file-row">
                    <div className="file-meta">
                      <b>{f.name}</b>
                      <small>{(f.size / (1024 * 1024)).toFixed(2)} MB</small>
                    </div>
                  </div>
                ))}
              </div>
            )}

            {activeTool.id === "edit-pdf" && files.length > 0 && (
              <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                <input
                  ref={editImageInputRef}
                  type="file"
                  accept="image/png,image/jpeg,image/jpg,image/webp,image/*"
                  style={{ display: "none" }}
                  onChange={(e) => {
                    const chosen = e.target.files?.[0] || null;
                    setDraftImageFile(chosen);
                    if (chosen) setEditMode("image");
                    e.target.value = "";
                  }}
                />

                {/* File bar */}
                <div className="file-row" style={{ justifyContent: "space-between", alignItems: "center", gap: 8 }}>
                  <div className="file-meta" style={{ minWidth: 0 }}>
                    <b style={{ display: "block", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                      {files[0].name}
                    </b>
                    <small>
                      {numPages} page(s) · {Math.round(pageWidthPt)}×{Math.round(pageHeightPt)} pt · {(files[0].size / (1024 * 1024)).toFixed(2)} MB
                    </small>
                  </div>
                  <button
                    type="button"
                    className="choose-btn flex-touch-btn"
                    onClick={() => fileInputRef.current?.click()}
                  >
                    Change PDF
                  </button>
                </div>

                {/* Main Mode & Zoom Toolbar */}
                <div
                  className="row-actions flex-toolbar-scroll"
                  style={{
                    gap: 8,
                    padding: "8px 10px",
                    border: "1px solid #d0d7e2",
                    borderRadius: 12,
                    background: "#f8fafc"
                  }}
                >
                  <button
                    type="button"
                    className="choose-btn flex-touch-btn"
                    onClick={() => {
                      setEditMode("move");
                      setEditingTextId(null);
                    }}
                    style={editMode === "move" ? { borderColor: "#2563eb", fontWeight: 700 } : undefined}
                  >
                    <MousePointer size={16} /> <span>Move</span>
                  </button>
                  <button
                    type="button"
                    className="choose-btn flex-touch-btn"
                    onClick={() => {
                      setEditMode("text");
                      setEditingTextId(null);
                    }}
                    style={editMode === "text" ? { borderColor: "#2563eb", fontWeight: 700 } : undefined}
                  >
                    <Type size={16} /> <span>Add Text</span>
                  </button>
                  <button
                    type="button"
                    className="choose-btn flex-touch-btn"
                    onClick={() => {
                      setEditMode("image");
                      setEditingTextId(null);
                    }}
                    style={editMode === "image" ? { borderColor: "#2563eb", fontWeight: 700 } : undefined}
                  >
                    <ImageIcon size={16} /> <span>Add Image</span>
                  </button>
                  <button
                    type="button"
                    className="choose-btn flex-touch-btn"
                    onClick={() => {
                      setEditMode("draw");
                      setEditingTextId(null);
                    }}
                    style={editMode === "draw" ? { borderColor: "#2563eb", fontWeight: 700 } : undefined}
                  >
                    <PenTool size={16} /> <span>Draw</span>
                  </button>

                  {(isMobile || isTablet) && (
                    <button
                      type="button"
                      className="choose-btn flex-touch-btn"
                      onClick={() =>
                        isMobile ? setShowPageDrawer(true) : setTabletThumbsOpen((v) => !v)
                      }
                    >
                      <Layers size={16} /> <span>Pages ({currentPage}/{numPages})</span>
                    </button>
                  )}

                  {!isMobile && (
                    <>
                      <button
                        type="button"
                        className="choose-btn flex-touch-btn"
                        disabled={!historyPast.length}
                        onClick={handleUndo}
                        title="Undo (Ctrl+Z)"
                      >
                        <Undo2 size={15} /> <span>Undo</span>
                      </button>
                      <button
                        type="button"
                        className="choose-btn flex-touch-btn"
                        disabled={!historyFuture.length}
                        onClick={handleRedo}
                        title="Redo (Ctrl+Shift+Z)"
                      >
                        <Redo2 size={15} /> <span>Redo</span>
                      </button>
                    </>
                  )}

                  <button
                    type="button"
                    className="choose-btn flex-touch-btn"
                    onClick={() => setZoom((z) => clamp(z - 15, 50, 200))}
                    aria-label="Zoom out"
                  >
                    <ZoomOut size={16} />
                  </button>
                  <span style={{ fontSize: 13, fontWeight: 600, alignSelf: "center" }}>{zoom}%</span>
                  <button
                    type="button"
                    className="choose-btn flex-touch-btn"
                    onClick={() => setZoom((z) => clamp(z + 15, 50, 200))}
                    aria-label="Zoom in"
                  >
                    <ZoomIn size={16} />
                  </button>
                  <button
                    type="button"
                    className="choose-btn flex-touch-btn"
                    onClick={() => setZoom(100)}
                    title="Fit to width"
                  >
                    <Maximize2 size={15} /> <span>Fit</span>
                  </button>
                </div>

                {/* Desktop & Tablet Inspector Panel */}
                {!isMobile && renderInspectorPanel()}

                {/* Thumbnail Rail + PDF Page Canvas */}
                <div className={`flex-editor-shell ${!showDesktopOrTabletRail ? "is-collapsed" : ""}`}>
                  {showDesktopOrTabletRail && (
                    <div className="flex-thumb-rail">
                      {thumbnailPreviews.map((pg) => (
                        <button
                          key={pg.pageNumber}
                          type="button"
                          onClick={() => {
                            setEditingTextId(null);
                            setSelectedId(null);
                            setCurrentPage(pg.pageNumber);
                          }}
                          style={{
                            padding: 4,
                            borderRadius: 6,
                            border: pg.pageNumber === currentPage ? "2px solid #2563eb" : "1px solid #cbd5e1",
                            background: "#fff",
                            cursor: "pointer",
                            display: "flex",
                            flexDirection: "column",
                            alignItems: "center",
                            gap: 2
                          }}
                        >
                          <img src={pg.dataUrl} alt={`Page ${pg.pageNumber}`} style={{ width: "100%", display: "block" }} />
                          <span style={{ fontSize: 11 }}>{pg.pageNumber}</span>
                        </button>
                      ))}
                    </div>
                  )}

                  <div
                    className="flex-canvas-viewport"
                    onTouchStart={handleViewportTouchStart}
                    onTouchMove={handleViewportTouchMove}
                    onTouchEnd={handleViewportTouchEnd}
                    onPointerDown={() => {
                      if (editingTextId && !isCompactTouch) setEditingTextId(null);
                    }}
                  >
                    <div
                      style={{
                        width: "100%",
                        display: "flex",
                        justifyContent: "space-between",
                        alignItems: "center",
                        flexWrap: "wrap",
                        gap: 8,
                        fontSize: 12,
                        color: "#475569"
                      }}
                    >
                      <span>
                        Page <strong>{currentPage}</strong> / {numPages} · Mode:{" "}
                        <strong>{editMode.toUpperCase()}</strong>
                        {!isMobile && selectedElement ? " · Arrows: 1pt, Shift+Arrows: 10pt" : ""}
                      </span>
                      {numPages > 1 && (
                        <div style={{ display: "flex", gap: 6 }}>
                          <button
                            type="button"
                            className="choose-btn flex-touch-btn"
                            disabled={currentPage <= 1}
                            onClick={() => {
                              setEditingTextId(null);
                              setSelectedId(null);
                              setCurrentPage((p) => Math.max(1, p - 1));
                            }}
                          >
                            Prev
                          </button>
                          <button
                            type="button"
                            className="choose-btn flex-touch-btn"
                            disabled={currentPage >= numPages}
                            onClick={() => {
                              setEditingTextId(null);
                              setSelectedId(null);
                              setCurrentPage((p) => Math.min(numPages, p + 1));
                            }}
                          >
                            Next
                          </button>
                        </div>
                      )}
                    </div>

                    {activePagePreview?.dataUrl && (
                      <div
                        ref={pageWrapperRef}
                        onPointerDown={handlePagePointerDown}
                        onPointerMove={handlePagePointerMove}
                        onPointerUp={handlePagePointerUp}
                        onPointerCancel={handlePagePointerUp}
                        style={{
                          position: "relative",
                          width: `${renderedPageWidthPx}px`,
                          flexShrink: 0,
                          boxShadow: "0 4px 18px rgba(15,23,42,0.14)",
                          background: "#fff",
                          cursor: canvasCursor,
                          userSelect: "none",
                          touchAction:
                            editMode === "draw" || dragState || resizeState || rotateState
                              ? "none"
                              : "pan-x pan-y"
                        }}
                      >
                        <img
                          src={activePagePreview.dataUrl}
                          alt={`Page ${currentPage}`}
                          draggable={false}
                          style={{ width: "100%", display: "block", pointerEvents: "none" }}
                        />

                        {/* Freehand drawings in PDF point space */}
                        <svg
                          viewBox={`0 0 ${pageWidthPt} ${pageHeightPt}`}
                          preserveAspectRatio="none"
                          style={{ position: "absolute", inset: 0, width: "100%", height: "100%", pointerEvents: "none" }}
                        >
                          {[...currentPageStrokes, ...(activeStroke?.page === currentPage ? [activeStroke] : [])].map((s) => (
                            <polyline
                              key={s.id}
                              fill="none"
                              stroke={s.color || "#e11d48"}
                              strokeWidth="2.2"
                              points={s.points.map((pt) => `${pt.xPt},${pt.yPt}`).join(" ")}
                            />
                          ))}
                        </svg>

                        {/* Inserted Text & Image Elements in PDF point space */}
                        {currentPageElements.map((el) => {
                          const isSelected = selectedId === el.id;
                          const isInlineDesktopEditing =
                            !isCompactTouch && editingTextId === el.id && el.type === "text";
                          const handles = el.type === "image" ? IMAGE_HANDLES : TEXT_HANDLES;
                          const leftPx = (el.xPt ?? 36) * pxScale;
                          const topPx = (el.yPt ?? 36) * pxScale;
                          const widthPx = (el.widthPt || (el.type === "image" ? 160 : 220)) * pxScale;
                          const heightPx = el.type === "image" ? (el.heightPt || 120) * pxScale : undefined;
                          const fontSizePx = Math.max(10, (el.fontSize || 16) * pxScale);
                          const rotDeg = el.rotation || 0;
                          const handleHitSize = isCompactTouch ? 26 : 14;
                          const handleDotSize = isCompactTouch ? 13 : 10;

                          return (
                            <div
                              key={el.id}
                              onPointerDown={(e) => {
                                if (isInlineDesktopEditing) {
                                  e.stopPropagation();
                                  return;
                                }
                                if (editMode === "text" || editMode === "image" || editMode === "draw") {
                                  return;
                                }
                                startElementDrag(e, el);
                              }}
                              onDoubleClick={(e) => {
                                if (el.type === "text") {
                                  e.stopPropagation();
                                  setSelectedId(el.id);
                                  setEditingTextId(el.id);
                                }
                              }}
                              style={{
                                position: "absolute",
                                left: `${leftPx}px`,
                                top: `${topPx}px`,
                                width: `${widthPx}px`,
                                height: heightPx ? `${heightPx}px` : "auto",
                                transform: `rotate(${rotDeg}deg)`,
                                transformOrigin: "center center",
                                border: isSelected
                                  ? el.type === "text"
                                    ? "1.5px dashed #2563eb"
                                    : "2px solid #2563eb"
                                  : "1px dashed transparent",
                                padding: el.type === "text" ? "2px 4px" : "0px",
                                cursor: isInlineDesktopEditing ? "text" : "move",
                                background: el.type === "text" ? "rgba(255,255,255,0.85)" : "transparent",
                                touchAction: "none",
                                boxSizing: "border-box",
                                zIndex: isSelected ? 2 : 1
                              }}
                            >
                              {el.type === "text" ? (
                                isInlineDesktopEditing ? (
                                  <textarea
                                    ref={inlineInputRef}
                                    rows={Math.max(2, String(el.text || "").split("\n").length)}
                                    value={el.text}
                                    onPointerDown={(e) => e.stopPropagation()}
                                    onChange={(e) => {
                                      const val = e.target.value;
                                      setElements((prev) =>
                                        prev.map((item) => (item.id === el.id ? { ...item, text: val } : item))
                                      );
                                    }}
                                    onKeyDown={(e) => {
                                      if (e.key === "Escape") setEditingTextId(null);
                                    }}
                                    onBlur={() => {
                                      setElements((prev) =>
                                        prev.filter(
                                          (item) =>
                                            item.id !== el.id || String(item.text || "").trim().length > 0
                                        )
                                      );
                                      setEditingTextId(null);
                                    }}
                                    style={{
                                      width: "100%",
                                      minHeight: `${Math.max(28, fontSizePx * 1.4)}px`,
                                      fontFamily: getFontFamilyCss(el.fontFamily),
                                      fontSize: `${fontSizePx}px`,
                                      fontWeight: el.bold ? 700 : 500,
                                      fontStyle: el.italic ? "italic" : "normal",
                                      textAlign: el.align || "left",
                                      color: el.color || "#0f172a",
                                      border: "1px solid #2563eb",
                                      borderRadius: 4,
                                      padding: "2px 4px",
                                      background: "#ffffff",
                                      resize: "none",
                                      boxSizing: "border-box"
                                    }}
                                  />
                                ) : (
                                                                    <div
                                    style={{
                                      fontFamily: getFontFamilyCss(el.fontFamily),
                                      fontSize: `${fontSizePx}px`,
                                      fontWeight: el.bold ? 700 : 500,
                                      fontStyle: el.italic ? "italic" : "normal",
                                      textAlign: el.align || "left",
                                      color: el.color || "#0f172a",
                                      whiteSpace: "pre-wrap",
                                      wordBreak: "break-word",
                                      lineHeight: 1.25,
                                      pointerEvents: "none"
                                    }}
                                  >
                                    {el.text}
                                  </div>
                                )
                              ) : (
                                <img
                                  src={el.url}
                                  alt="Placed item"
                                  draggable={false}
                                  style={{
                                    width: "100%",
                                    height: "100%",
                                    objectFit: el.lockAspect === false ? "fill" : "contain",
                                    display: "block",
                                    pointerEvents: "none"
                                  }}
                                />
                              )}

                              {isSelected && !isInlineDesktopEditing && (
                                <>
                                  {/* Rotation handle above top edge */}
                                  <span
                                    title="Drag to rotate"
                                    onPointerDown={(e) => startRotate(e, el)}
                                    style={{
                                      position: "absolute",
                                      left: "50%",
                                      top: -26,
                                      transform: "translateX(-50%)",
                                      width: isCompactTouch ? 28 : 22,
                                      height: isCompactTouch ? 28 : 22,
                                      borderRadius: "50%",
                                      background: "#ffffff",
                                      border: "1.5px solid #2563eb",
                                      color: "#2563eb",
                                      display: "flex",
                                      alignItems: "center",
                                      justifyContent: "center",
                                      cursor: "grab",
                                      touchAction: "none",
                                      zIndex: 5
                                    }}
                                  >
                                    <RotateCw size={12} />
                                  </span>

                                                                    <button
                                    type="button"
                                    title="Drag or click 4-way arrow to move"
                                    aria-label="Move element"
                                    onPointerDown={(e) => startFourWayDrag(e, el)}
                                    onClick={(e) => handleFourWayClick(e, el)}
                                    style={{
                                      position: "absolute",
                                      left: "calc(50% + 22px)",
                                      top: -26,
                                      transform: "translateX(-50%)",
                                      width: isCompactTouch ? 28 : 22,
                                      height: isCompactTouch ? 28 : 22,
                                      borderRadius: "50%",
                                      background: "#ffffff",
                                      border: "1.5px solid #2563eb",
                                      color: "#2563eb",
                                      display: "flex",
                                      alignItems: "center",
                                      justifyContent: "center",
                                      cursor: "move",
                                      touchAction: "none",
                                      fontSize: 12,
                                      lineHeight: 1,
                                      padding: 0,
                                      zIndex: 5
                                    }}
                                  >
                                    ✥
                                  </button>

                                  {/* Resize handles */}
                                  {handles.map((h) => (
                                    <span
                                      key={h.key}
                                      onPointerDown={(e) => startHandleResize(e, el, h.key)}
                                      style={{
                                        position: "absolute",
                                        left: `${h.left}%`,
                                        top: `${h.top}%`,
                                        transform: "translate(-50%, -50%)",
                                        width: handleHitSize,
                                        height: handleHitSize,
                                        display: "flex",
                                        alignItems: "center",
                                        justifyContent: "center",
                                        cursor: h.cursor,
                                        touchAction: "none",
                                        zIndex: 4
                                      }}
                                    >
                                      <span
                                        style={{
                                          width: handleDotSize,
                                          height: handleDotSize,
                                          borderRadius: 3,
                                          background: "#2563eb",
                                          border: "1.5px solid #ffffff",
                                          boxShadow: "0 1px 3px rgba(15,23,42,0.35)"
                                        }}
                                      />
                                    </span>
                                  ))}
                                </>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    )}
                  </div>
                </div>

                {/* Mobile Bottom Action Bar */}
                {isMobile && (
                  <div className="flex-mobile-bottom-bar">
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8 }}>
                      <div style={{ display: "flex", gap: 6 }}>
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          disabled={!historyPast.length}
                          onClick={handleUndo}
                          aria-label="Undo"
                        >
                          <Undo2 size={16} /> <span>Undo</span>
                        </button>
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          disabled={!historyFuture.length}
                          onClick={handleRedo}
                          aria-label="Redo"
                        >
                          <Redo2 size={16} /> <span>Redo</span>
                        </button>
                      </div>
                      {selectedElement && (
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          onClick={deleteSelectedElement}
                          aria-label="Delete selected item"
                        >
                          <Trash2 size={16} /> <span>Delete</span>
                        </button>
                      )}
                    </div>
                    {renderInspectorPanel()}
                  </div>
                )}

                {/* Mobile Page Thumbnail Bottom Sheet */}
                {isMobile && showPageDrawer && (
                  <div
                    className="flex-mobile-sheet-backdrop"
                    onClick={() => setShowPageDrawer(false)}
                  >
                    <div
                      className="flex-mobile-sheet"
                      onClick={(e) => e.stopPropagation()}
                    >
                      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                        <strong>Pages ({numPages})</strong>
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          onClick={() => setShowPageDrawer(false)}
                        >
                          <X size={16} /> <span>Close</span>
                        </button>
                      </div>
                      <div style={{ display: "grid", gridTemplateColumns: "repeat(3, minmax(0, 1fr))", gap: 10 }}>
                        {thumbnailPreviews.map((pg) => (
                          <button
                            key={pg.pageNumber}
                            type="button"
                            onClick={() => {
                              setEditingTextId(null);
                              setSelectedId(null);
                              setCurrentPage(pg.pageNumber);
                              setShowPageDrawer(false);
                            }}
                            style={{
                              padding: 6,
                              borderRadius: 8,
                              border: pg.pageNumber === currentPage ? "2px solid #2563eb" : "1px solid #cbd5e1",
                              background: "#fff",
                              display: "flex",
                              flexDirection: "column",
                              alignItems: "center",
                              gap: 4
                            }}
                          >
                            <img src={pg.dataUrl} alt={`Page ${pg.pageNumber}`} style={{ width: "100%", display: "block" }} />
                            <span style={{ fontSize: 12, fontWeight: 600 }}>Page {pg.pageNumber}</span>
                          </button>
                        ))}
                      </div>
                    </div>
                  </div>
                )}

                {/* Mobile & Tablet Virtual-Keyboard-Safe Text Editor Sheet */}
                {modalEditingElement && (
                  <div
                    className="flex-mobile-sheet-backdrop"
                    onClick={confirmMobileTextEdit}
                  >
                    <div
                      className="flex-mobile-sheet"
                      onClick={(e) => e.stopPropagation()}
                    >
                      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                        <strong>Edit Text on Page {currentPage}</strong>
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          onClick={confirmMobileTextEdit}
                        >
                          <Check size={16} /> <span>Done</span>
                        </button>
                      </div>
                      <textarea
                        ref={mobileModalInputRef}
                        rows={3}
                        value={modalEditingElement.text}
                        placeholder="Type text..."
                        onChange={(e) => {
                          const val = e.target.value;
                          setElements((prev) =>
                            prev.map((item) =>
                              item.id === modalEditingElement.id ? { ...item, text: val } : item
                            )
                          );
                        }}
                        style={{
                          width: "100%",
                          fontSize: 16,
                          padding: 10,
                          borderRadius: 8,
                          border: "1.5px solid #2563eb"
                        }}
                      />
                    </div>
                  </div>
                )}
              </div>
            )}

                        {activeTool.id === "split" && files.length > 0 && (
              <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
                <div className="file-row" style={{ justifyContent: "space-between", alignItems: "center", gap: 8 }}>
                  <div className="file-meta">
                    <b>{files[0].name}</b>
                    <small>{splitTotalPages} page(s) · {(files[0].size / (1024 * 1024)).toFixed(2)} MB</small>
                  </div>
                  <button
                    type="button"
                    className="choose-btn flex-touch-btn"
                    onClick={() => fileInputRef.current?.click()}
                  >
                    Change PDF
                  </button>
                </div>

                {/* Main Mode Tabs: Pages | Range */}
                <div className="flex-split-tabs" role="tablist" aria-label="Split mode">
                  <button
                    type="button"
                    role="tab"
                    aria-selected={splitTab === "pages"}
                    className={`flex-split-tab ${splitTab === "pages" ? "is-active" : ""}`}
                    onClick={() => setSplitTab("pages")}
                  >
                    Pages
                  </button>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={splitTab === "range"}
                    className={`flex-split-tab ${splitTab === "range" ? "is-active" : ""}`}
                    onClick={() => setSplitTab("range")}
                  >
                    Range
                  </button>
                </div>

                {splitTab === "pages" ? (
                  <div className="flex-split-layout">
                    {/* Visual Page Grid */}
                    <div className="flex-page-grid" aria-label="PDF pages grid">
                      {splitThumbnails.map((pg) => {
                        const isPicked = selectedPageNums.includes(pg.pageNumber);
                        return (
                          <button
                            key={pg.pageNumber}
                            type="button"
                            className={`flex-page-card ${isPicked ? "is-selected" : ""}`}
                            onClick={() => toggleThumbnailPage(pg.pageNumber)}
                            aria-pressed={isPicked}
                          >
                            {isPicked && (
                              <span className="flex-page-badge" aria-hidden="true">
                                <Check size={13} />
                              </span>
                            )}
                            <img
                              src={pg.dataUrl}
                              alt={`Page ${pg.pageNumber}`}
                              style={{ width: "100%", display: "block", borderRadius: 4 }}
                            />
                            <span style={{ fontSize: 12, fontWeight: 600 }}>Page {pg.pageNumber}</span>
                          </button>
                        );
                      })}
                    </div>

                    {/* Pages Settings Panel */}
                    <div className="flex-range-card">
                      <strong>Extraction mode</strong>
                      <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          style={splitExtractMode === "all" ? { borderColor: "#2563eb", fontWeight: 700 } : undefined}
                          onClick={() => handleExtractModeChange("all")}
                        >
                          Extract all pages
                        </button>
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          style={splitExtractMode === "select" ? { borderColor: "#2563eb", fontWeight: 700 } : undefined}
                          onClick={() => handleExtractModeChange("select")}
                        >
                          Select pages
                        </button>
                      </div>

                      <label style={{ display: "flex", flexDirection: "column", gap: 6, fontSize: 13, fontWeight: 600 }}>
                        Pages to extract
                        <input
                          type="text"
                          value={splitPagesInput}
                          onChange={(e) => handlePagesInputChange(e.target.value)}
                          placeholder={`e.g. 1,3,5 or 1-${Math.min(3, splitTotalPages)}`}
                          style={{ minHeight: 44 }}
                        />
                      </label>

                      {splitPageError && (
                        <div style={{ color: "#b91c1c", fontSize: 12, fontWeight: 600 }}>
                          {splitPageError}
                        </div>
                      )}

                      <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, cursor: "pointer", minHeight: 44 }}>
                        <input
                          type="checkbox"
                          checked={mergeSelectedPages}
                          onChange={(e) => setMergeSelectedPages(e.target.checked)}
                        />
                        <span>Merge extracted pages into one PDF file</span>
                      </label>

                      <div style={{ padding: "8px 10px", borderRadius: 8, background: "#f8fafc", fontSize: 12 }}>
                        <strong>{selectedPageNums.length}</strong> page(s) selected →{" "}
                        {mergeSelectedPages
                          ? "1 combined PDF file"
                          : `${selectedPageNums.length} separate PDF file(s) in a ZIP`}
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="flex-split-layout">
                    {/* Visual Range Previews */}
                    <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                      {(rangeMethod === "fixed"
                        ? computeFixedRanges(splitTotalPages, fixedEveryN)
                        : rangeMethod === "smart"
                        ? smartRanges
                        : customRanges
                      ).map((r, idx) => {
                        const startThumb = splitThumbnails.find((t) => t.pageNumber === r.start);
                        const endThumb = splitThumbnails.find((t) => t.pageNumber === r.end);
                        const spanCount = Math.max(0, r.end - r.start + 1);
                        const middlePages =
                          spanCount > 2 && spanCount <= 5
                            ? Array.from({ length: r.end - r.start - 1 }, (_, k) => r.start + 1 + k)
                            : [];
                        return (
                          <div key={r.id || idx} className="flex-range-card">
                            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 8 }}>
                              <strong>
                                Range {idx + 1}: Pages {r.start}–{r.end}
                              </strong>
                              {rangeMethod === "custom" && customRanges.length > 1 && (
                                <button
                                  type="button"
                                  className="remove-file flex-touch-btn"
                                  aria-label={`Remove Range ${idx + 1}`}
                                  onClick={() =>
                                    setCustomRanges((prev) => prev.filter((_, i) => i !== idx))
                                  }
                                >
                                  <Trash2 size={15} />
                                </button>
                              )}
                            </div>

                            <div className="flex-range-thumbs">
                              {startThumb && (
                                <div className="flex-mini-thumb">
                                  <img src={startThumb.dataUrl} alt={`Page ${r.start}`} />
                                  <span>P.{r.start}</span>
                                </div>
                              )}
                              {middlePages.map((mp) => {
                                const mThumb = splitThumbnails.find((t) => t.pageNumber === mp);
                                return mThumb ? (
                                  <div key={mp} className="flex-mini-thumb">
                                    <img src={mThumb.dataUrl} alt={`Page ${mp}`} />
                                    <span>P.{mp}</span>
                                  </div>
                                ) : null;
                              })}
                              {spanCount > 5 && <span style={{ fontWeight: 700, padding: "0 4px" }}>...</span>}
                              {endThumb && r.end !== r.start && (
                                <div className="flex-mini-thumb">
                                  <img src={endThumb.dataUrl} alt={`Page ${r.end}`} />
                                  <span>P.{r.end}</span>
                                </div>
                              )}
                            </div>

                            {rangeMethod === "custom" && (
                              <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
                                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 12, fontWeight: 600 }}>
                                  From page
                                  <input
                                    type="number"
                                    min={1}
                                    max={splitTotalPages}
                                    value={r.start}
                                    onChange={(e) => {
                                      const val = Number(e.target.value) || 1;
                                      setCustomRanges((prev) =>
                                        prev.map((item, i) => (i === idx ? { ...item, start: val } : item))
                                      );
                                    }}
                                    style={{ width: 84, minHeight: 40 }}
                                  />
                                </label>
                                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 12, fontWeight: 600 }}>
                                  To page
                                  <input
                                    type="number"
                                    min={1}
                                    max={splitTotalPages}
                                    value={r.end}
                                    onChange={(e) => {
                                      const val = Number(e.target.value) || 1;
                                      setCustomRanges((prev) =>
                                        prev.map((item, i) => (i === idx ? { ...item, end: val } : item))
                                      );
                                    }}
                                    style={{ width: 84, minHeight: 40 }}
                                  />
                                </label>
                              </div>
                            )}
                          </div>
                        );
                      })}
                    </div>

                    {/* Range Mode Controls Panel */}
                    <div className="flex-range-card">
                      <strong>Range mode</strong>
                      <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          style={rangeMethod === "custom" ? { borderColor: "#2563eb", fontWeight: 700 } : undefined}
                          onClick={() => setRangeMethod("custom")}
                        >
                          Custom
                        </button>
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          style={rangeMethod === "fixed" ? { borderColor: "#2563eb", fontWeight: 700 } : undefined}
                          onClick={() => setRangeMethod("fixed")}
                        >
                          Fixed
                        </button>
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          style={rangeMethod === "smart" ? { borderColor: "#2563eb", fontWeight: 700 } : undefined}
                          onClick={() => {
                            setRangeMethod("smart");
                            runSmartDetection(files[0]);
                          }}
                        >
                          <Sparkles size={15} /> <span>Smart</span>
                        </button>
                      </div>

                      {rangeMethod === "custom" && (
                        <button
                          type="button"
                          className="choose-btn flex-touch-btn"
                          onClick={() => {
                            const lastEnd = customRanges[customRanges.length - 1]?.end || 1;
                            const nextStart = Math.min(splitTotalPages, lastEnd + 1);
                            setCustomRanges((prev) => [
                              ...prev,
                              { id: `r-${Date.now()}`, start: nextStart, end: splitTotalPages }
                            ]);
                          }}
                        >
                          + Add Range
                        </button>
                      )}

                      {rangeMethod === "fixed" && (
                        <label style={{ display: "flex", flexDirection: "column", gap: 6, fontSize: 13, fontWeight: 600 }}>
                          Split every N pages
                          <input
                            type="number"
                            min={1}
                            max={Math.max(1, splitTotalPages)}
                            value={fixedEveryN}
                            onChange={(e) => setFixedEveryN(Math.max(1, Number(e.target.value) || 1))}
                            style={{ minHeight: 44 }}
                          />
                        </label>
                      )}

                      {rangeMethod === "smart" && (
                        <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                          <button
                            type="button"
                            className="choose-btn flex-touch-btn"
                            disabled={smartLoading}
                            onClick={() => runSmartDetection(files[0])}
                          >
                            <Sparkles size={15} />
                            <span>{smartLoading ? "Scanning headings locally..." : "Re-scan Headings"}</span>
                          </button>
                          {smartInfo && (
                            <small style={{ color: smartInfo.detected ? "#15803d" : "#92400e" }}>
                              {smartInfo.message}
                            </small>
                          )}
                        </div>
                      )}

                      {(() => {
                        const activeList =
                          rangeMethod === "fixed"
                            ? computeFixedRanges(splitTotalPages, fixedEveryN)
                            : rangeMethod === "smart"
                            ? smartRanges
                            : customRanges;
                        const err = validateRangesList(activeList, splitTotalPages);
                        return (
                          <>
                            {err && (
                              <div style={{ color: "#b91c1c", fontSize: 12, fontWeight: 600 }}>
                                {err}
                              </div>
                            )}
                            <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, cursor: "pointer", minHeight: 44 }}>
                              <input
                                type="checkbox"
                                checked={mergeAllRanges}
                                onChange={(e) => setMergeAllRanges(e.target.checked)}
                              />
                              <span>Merge all ranges into one PDF file</span>
                            </label>
                            <div style={{ padding: "8px 10px", borderRadius: 8, background: "#f8fafc", fontSize: 12 }}>
                              <strong>{activeList.length}</strong> range(s) →{" "}
                              {mergeAllRanges
                                ? "1 combined PDF file"
                                : `${activeList.length} separate PDF file(s) in a ZIP`}
                            </div>
                          </>
                        );
                      })()}
                    </div>
                  </div>
                )}
              </div>
            )}

            <div className="option-row">
              {["split", "extract-pages", "organize-pdf", "remove-pages"].includes(activeTool.id) && (
                <label>
                  Pages / Order
                  <input
                    type="text"
                    value={rangeText}
                    onChange={(e) => setRangeText(e.target.value)}
                    placeholder="e.g. 1,3-5 or 2,1,3"
                  />
                </label>
              )}

              {activeTool.id === "rotate" && (
                <label>
                  Rotation Angle
                  <select value={angle} onChange={(e) => setAngle(e.target.value)}>
                    <option value="90">90° Clockwise</option>
                    <option value="180">180°</option>
                    <option value="270">270° Clockwise</option>
                  </select>
                </label>
              )}

              {activeTool.id === "compress" && (
                <label>
                  Compression Level
                  <select value={compressLevel} onChange={(e) => setCompressLevel(e.target.value)}>
                    <option value="lossless">Lossless Metadata/Stream Clean</option>
                    <option value="balanced">Balanced (120 DPI)</option>
                    <option value="strong">Strong (80 DPI)</option>
                  </select>
                </label>
              )}

              {activeTool.id === "compress-image" && (
                <label>
                  JPEG Quality (0.2 - 0.95)
                  <input
                    type="number"
                    step="0.05"
                    min="0.2"
                    max="0.95"
                    value={imgQuality}
                    onChange={(e) => setImgQuality(e.target.value)}
                  />
                </label>
              )}

              {activeTool.id === "watermark" && (
                <label>
                  Watermark Text
                  <input
                    type="text"
                    value={watermarkText}
                    onChange={(e) => setWatermarkText(e.target.value)}
                  />
                </label>
              )}

              {activeTool.id === "ocr" && (
                <label>
                  OCR Language
                  <input
                    type="text"
                    value={ocrLang}
                    onChange={(e) => setOcrLang(e.target.value)}
                    placeholder="eng"
                  />
                </label>
              )}

              {["protect", "unlock"].includes(activeTool.id) && (
                <label>
                  Password / Passphrase
                  <input
                    type="password"
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    placeholder="Enter passphrase"
                  />
                </label>
              )}

              {activeTool.id === "redact" && (
                <>
                  <label>
                    Custom Redact Terms (comma-separated)
                    <input
                      type="text"
                      value={customRedact}
                      onChange={(e) => setCustomRedact(e.target.value)}
                      placeholder="Name, Account ID, Address"
                    />
                  </label>
                  <label>
                    <input
                      type="checkbox"
                      checked={redactPii}
                      onChange={(e) => setRedactPii(e.target.checked)}
                    />{" "}
                    Auto-redact common PII (email, phone, ID, card)
                  </label>
                </>
              )}

              {activeTool.id === "sign-pdf" && (
                <>
                  <label>
                    Signature Text
                    <input
                      type="text"
                      value={signText}
                      onChange={(e) => setSignText(e.target.value)}
                      placeholder="Your name or initials"
                    />
                  </label>
                  <label>
                    Page Range
                    <input
                      type="text"
                      value={signPageRange}
                      onChange={(e) => setSignPageRange(e.target.value)}
                      placeholder="1 or all"
                    />
                  </label>
                  <label>
                    Signature Image (optional)
                    <input
                      type="file"
                      accept="image/*"
                      onChange={(e) => setSignImageFile(e.target.files?.[0] || null)}
                    />
                  </label>
                </>
              )}
            </div>

            <button
              type="button"
              className="process-btn flex-touch-btn"
              disabled={busy || !files.length}
              onClick={runActiveTool}
            >
              {busy
                ? "Processing locally..."
                : activeTool.id === "edit-pdf"
                ? "Save changes"
                : `Run ${activeTool.name}`}
            </button>

            {status && (
              <div className={`status ${status.type}`}>
                {status.type === "success" ? <CheckCircle2 size={18} /> : <AlertCircle size={18} />}
                <span>{status.message}</span>
              </div>
            )}
          </div>
        </section>
      )}

      <section className="workspace" id="privacy">
        <div className="work-panel">
          <div className="eyebrow">
            <span className="eyebrow-dot" />
            <span>PROCESS → DOWNLOAD → DISCARD</span>
          </div>
          <div className="section-heading">
            <div>
              <h2>Your files stay on your device.</h2>
              <p>
                F.L.E.X. PDF processes your documents locally in your browser. Your PDFs are not
                uploaded to our servers or saved in a permanent document library. Download your
                finished file, and temporary processing resources are released.
              </p>
            </div>
          </div>
        </div>
      </section>

      <footer>
        <span>F.L.E.X. PDF · Local browser PDF tools</span>
        <a
          href="https://www.instagram.com/jineesh_90/"
          target="_blank"
          rel="noopener noreferrer"
          className="choose-btn owner-btn flex-touch-btn"
        >
          Owner: Jineesh
        </a>
      </footer>
    
              {/* FLEX-BATCH-VAULT-UI */}
              {(activeTool?.id === "protect" || activeTool?.id === "unlock") && (
                <div className="panel" style={{ marginTop: 14 }}>
                  <div style={{ display: "flex", flexWrap: "wrap", alignItems: "center", justifyContent: "space-between", gap: 8 }}>
                    <div>
                      <b>{activeTool.id === "protect" ? "Batch Protect (.flxvault + ZIP)" : "Batch Unlock (.flxvault / .pdf -> .pdf + ZIP)"}</b>
                      <div className="muted" style={{ fontSize: 12 }}>
                        Local browser processing only · Passwords are never saved or logged.
                      </div>
                    </div>
                    <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
                      <label className="btn" style={{ minHeight: 40, cursor: "pointer" }}>
                        Add Files
                        <input
                          type="file"
                          multiple
                          accept={activeTool.id === "protect" ? ".pdf,application/pdf" : ".flxvault,.pdf,application/pdf"}
                          style={{ display: "none" }}
                          onChange={(e) => {
                            handleAddBatchFiles(e.target.files);
                            e.target.value = "";
                          }}
                        />
                      </label>
                      <button
                        type="button"
                        className="btn"
                        style={{ minHeight: 40 }}
                        onClick={() => folderInputRef.current?.click()}
                      >
                        Select Folder
                      </button>
                      <input
                        ref={folderInputRef}
                        type="file"
                        multiple
                        webkitdirectory="true"
                        directory="true"
                        style={{ display: "none" }}
                        onChange={(e) => {
                          handleAddBatchFiles(e.target.files);
                          e.target.value = "";
                        }}
                      />
                      {batchItems.length > 0 && (
                        <button
                          type="button"
                          className="btn"
                          style={{ minHeight: 40 }}
                          disabled={batchBusy}
                          onClick={handleClearBatchItems}
                        >
                          Clear All
                        </button>
                      )}
                    </div>
                  </div>

                  {batchItems.length > 0 && (
                    <div style={{ marginTop: 12 }}>
                      <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                        {batchItems.map((item) => (
                          <div
                            key={item.id}
                            style={{
                              display: "flex",
                              flexWrap: "wrap",
                              alignItems: "center",
                              justifyContent: "space-between",
                              gap: 8,
                              padding: "8px 10px",
                              borderRadius: 8,
                              border: "1px solid rgba(148,163,184,0.25)"
                            }}
                          >
                            <div style={{ minWidth: 180, flex: 1 }}>
                              <b>{item.name}</b>{" "}
                              <span className="muted" style={{ fontSize: 12 }}>({formatBatchSize(item.size)})</span>
                              <div style={{ fontSize: 12 }}>
                                Status: <b>{item.status}</b>
                                {item.reason ? ` — ${item.reason}` : ""}
                                {item.outputName ? ` -> ${item.outputName}` : ""}
                              </div>
                            </div>
                            <div style={{ display: "flex", gap: 6 }}>
                              {item.status === "success" && item.bytes && item.outputName && (
                                <button
                                  type="button"
                                  className="btn"
                                  style={{ minHeight: 36 }}
                                  onClick={() => downloadBytes(item.bytes, item.outputName)}
                                >
                                  Download
                                </button>
                              )}
                              {item.status === "queued" && (
                                <button
                                  type="button"
                                  className="btn"
                                  style={{ minHeight: 36 }}
                                  disabled={batchBusy}
                                  onClick={() => handleRemoveBatchItem(item.id)}
                                >
                                  Remove
                                </button>
                              )}
                            </div>
                          </div>
                        ))}
                      </div>

                      <div style={{ marginTop: 12, display: "flex", flexWrap: "wrap", alignItems: "center", gap: 10 }}>
                        <button
                          type="button"
                          className="btn primary"
                          style={{ minHeight: 44 }}
                          disabled={batchBusy || !password}
                          onClick={handleRunBatch}
                        >
                          {batchBusy
                            ? `Processing (${batchProgress?.current || 0}/${batchItems.length})...`
                            : activeTool.id === "protect"
                              ? "Protect All"
                              : "Unlock All"}
                        </button>

                        {batchSummary?.zipBytes && batchSummary?.zipFilename && (
                          <button
                            type="button"
                            className="btn"
                            style={{ minHeight: 44 }}
                            onClick={() => downloadBytes(batchSummary.zipBytes, batchSummary.zipFilename)}
                          >
                            Download ZIP ({batchSummary.succeeded})
                          </button>
                        )}
                      </div>
                    </div>
                  )}

                  {batchSummary && (
                    <div className="muted" style={{ marginTop: 10, fontSize: 13 }}>
                      {batchSummary.error
                        ? `Error: ${batchSummary.error}`
                        : `${batchSummary.total} files selected · ${batchSummary.succeeded} succeeded · ${batchSummary.failed} failed`}
                    </div>
                  )}
                </div>
              )}
</div>
  );
}




























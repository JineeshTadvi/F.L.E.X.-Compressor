import React, { useEffect, useMemo, useRef, useState } from "react";
import QRCode from "qrcode";

export const QR_GENERATOR_TOOL_DEF = {
  id: "qr-code",
  name: "QR Code Generator",
  tag: "LOCAL",
  desc: "Generate scannable QR codes locally for URLs, text, phone, email, Wi-Fi, contacts, or numbers.",
  accept: "",
  multiple: false
};

const QR_MODES = [
  { id: "url", label: "URL / Link" },
  { id: "text", label: "Plain Text" },
  { id: "phone", label: "Phone" },
  { id: "email", label: "Email" },
  { id: "wifi", label: "Wi-Fi" },
  { id: "contact", label: "Contact" },
  { id: "numeric", label: "Numeric" }
];

const ECC_LEVELS = [
  { value: "L", label: "L - Low (7%)" },
  { value: "M", label: "M - Medium (15%)" },
  { value: "Q", label: "Q - Quartile (25%)" },
  { value: "H", label: "H - High (30%)" }
];

const MAX_PAYLOAD_CHARS = 1200;

function escapeWifiField(val) {
  return String(val || "").replace(/([\\;,:"])/g, "\\$1");
}

function escapeVCardField(val) {
  return String(val || "")
    .replace(/\r?\n/g, "\\n")
    .replace(/([;\\,])/g, "\\$1");
}

function buildPayloadAndValidate(mode, fields) {
  switch (mode) {
    case "url": {
      const raw = (fields.url || "").trim();
      if (!raw) return { error: "Please enter a website URL.", payload: "", rawInput: "" };
      const normalized = /^https?:\/\//i.test(raw) ? raw : `https://${raw}`;
      try {
        const parsed = new URL(normalized);
        if (!["http:", "https:"].includes(parsed.protocol)) {
          return { error: "URL must use http:// or https://.", payload: "", rawInput: raw };
        }
        return { error: "", payload: parsed.toString(), rawInput: raw };
      } catch {
        return { error: "Please enter a valid URL (e.g. https://example.com).", payload: "", rawInput: raw };
      }
    }
    case "text": {
      const raw = String(fields.text || "");
      if (!raw.trim()) return { error: "Please enter plain text to encode.", payload: "", rawInput: "" };
      const normalizedText = raw.normalize("NFC").replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, "");
      if (!normalizedText.trim()) return { error: "Please enter readable plain text to encode.", payload: "", rawInput: "" };
      return { error: "", payload: normalizedText, rawInput: raw };
    }
    case "phone": {
      const raw = (fields.phone || "").trim();
      const digitsOnly = raw.replace(/[^\d+]/g, "");
      if (!raw || digitsOnly.replace(/\+/g, "").length < 3) {
        return { error: "Please enter a valid phone number.", payload: "", rawInput: raw };
      }
      return { error: "", payload: `tel:${digitsOnly}`, rawInput: raw };
    }
    case "email": {
      const to = (fields.email || "").trim();
      if (!to || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(to)) {
        return { error: "Please enter a valid email address.", payload: "", rawInput: to };
      }
      const subject = (fields.emailSubject || "").trim();
      const body = fields.emailBody || "";
      const params = new URLSearchParams();
      if (subject) params.set("subject", subject);
      if (body.trim()) params.set("body", body);
      const query = params.toString();
      return {
        error: "",
        payload: `mailto:${encodeURIComponent(to)}${query ? `?${query}` : ""}`,
        rawInput: to
      };
    }
    case "wifi": {
      const ssid = (fields.wifiSsid || "").trim();
      const enc = fields.wifiEncryption || "WPA";
      const pass = fields.wifiPassword || "";
      if (!ssid) return { error: "Please enter the Wi-Fi network name (SSID).", payload: "", rawInput: "" };
      if (enc !== "nopass" && !pass) {
        return { error: "Enter a Wi-Fi password or select None (Open).", payload: "", rawInput: ssid };
      }
      const hiddenFlag = fields.wifiHidden ? "H:true;" : "";
      const payload = `WIFI:T:${enc};S:${escapeWifiField(ssid)};P:${escapeWifiField(pass)};${hiddenFlag};`;
      return { error: "", payload, rawInput: ssid };
    }
    case "contact": {
      const name = (fields.contactName || "").trim();
      const phone = (fields.contactPhone || "").trim();
      const email = (fields.contactEmail || "").trim();
      const org = (fields.contactOrg || "").trim();
      if (!name && !phone && !email) {
        return { error: "Enter at least a name, phone number, or email.", payload: "", rawInput: "" };
      }
      const lines = [
        "BEGIN:VCARD",
        "VERSION:3.0",
        name ? `FN:${escapeVCardField(name)}` : "",
        name ? `N:${escapeVCardField(name)};;;;` : "",
        org ? `ORG:${escapeVCardField(org)}` : "",
        phone ? `TEL;TYPE=CELL:${escapeVCardField(phone)}` : "",
        email ? `EMAIL:${escapeVCardField(email)}` : "",
        "END:VCARD"
      ].filter(Boolean);
      return { error: "", payload: lines.join("\n"), rawInput: name || phone || email };
    }
    case "numeric": {
      const raw = (fields.numeric || "").trim();
      if (!raw || !/^\d+$/.test(raw)) {
        return { error: "Please enter digits only (0-9) for Numeric mode.", payload: "", rawInput: raw };
      }
      return { error: "", payload: raw, rawInput: raw };
    }
    default:
      return { error: "Unsupported QR mode.", payload: "", rawInput: "" };
  }
}

function getRelativeLuminance(hex) {
  const clean = String(hex || "#000000").replace("#", "");
  if (clean.length !== 6) return 0;
  const toLin = (c) => {
    const s = parseInt(c, 16) / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  };
  const r = toLin(clean.slice(0, 2));
  const g = toLin(clean.slice(2, 4));
  const b = toLin(clean.slice(4, 6));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

function getContrastRatio(fgHex, bgHex) {
  const l1 = getRelativeLuminance(fgHex);
  const l2 = getRelativeLuminance(bgHex);
  const lighter = Math.max(l1, l2);
  const darker = Math.min(l1, l2);
  return (lighter + 0.05) / (darker + 0.05);
}

const DEFAULT_FIELDS = {
  url: "https://example.com",
  text: "",
  phone: "",
  email: "",
  emailSubject: "",
  emailBody: "",
  wifiSsid: "",
  wifiPassword: "",
  wifiEncryption: "WPA",
  wifiHidden: false,
  contactName: "",
  contactPhone: "",
  contactEmail: "",
  contactOrg: "",
  numeric: ""
};

export function QrCodeGeneratorModal({ isOpen, onClose }) {
  const [mode, setMode] = useState("url");
  const [fields, setFields] = useState(DEFAULT_FIELDS);
  const [sizePx, setSizePx] = useState(260);
  const [fgColor, setFgColor] = useState("#0f172a");
  const [bgColor, setBgColor] = useState("#ffffff");
  const [ecc, setEcc] = useState("M");
  const [qrDataUrl, setQrDataUrl] = useState("");
  const [qrSvgString, setQrSvgString] = useState("");
  const [genError, setGenError] = useState("");
  const [notice, setNotice] = useState("");

  const canvasRef = useRef(null);
  const previewContainerRef = useRef(null);

  const built = useMemo(() => buildPayloadAndValidate(mode, fields), [mode, fields]);
  const contrastRatio = useMemo(() => getContrastRatio(fgColor, bgColor), [fgColor, bgColor]);
  const lowContrast = contrastRatio < 3;

  const isTooLong = !built.error && built.payload.length > MAX_PAYLOAD_CHARS;
  const activeError =
    built.error ||
    (isTooLong ? `Input is too long (${built.payload.length}/${MAX_PAYLOAD_CHARS} chars) for reliable scanning.` : "") ||
    genError;

  async function renderQrNow(targetPayload, targetSize, targetFg, targetBg, targetEcc) {
    if (!targetPayload || built.error || targetPayload.length > MAX_PAYLOAD_CHARS) {
      setQrDataUrl("");
      setQrSvgString("");
      return;
    }

    try {
      setGenError("");
      const effectiveEcc =
        mode === "text" && targetPayload.length > 140 && (targetEcc === "H" || targetEcc === "Q")
          ? "L"
          : targetEcc;
      const opts = {
        errorCorrectionLevel: effectiveEcc,
        margin: 4,
        width: Math.max(targetSize, targetPayload.length > 250 ? 320 : targetSize),
        color: {
          dark: targetFg,
          light: targetBg
        }
      };

      const dataUrl = await QRCode.toDataURL(targetPayload, opts);
      const svgText = await QRCode.toString(targetPayload, {
        errorCorrectionLevel: effectiveEcc, margin: 4, type: "svg",
        color: {
          dark: targetFg,
          light: targetBg
        }
      });

      setQrDataUrl(dataUrl);
      setQrSvgString(svgText);

      const canvas = canvasRef.current;
      if (canvas) {
        canvas.width = targetSize;
        canvas.height = targetSize;
        const ctx = canvas.getContext("2d");
        const img = new Image();
        img.onload = () => {
          ctx.clearRect(0, 0, targetSize, targetSize);
          ctx.drawImage(img, 0, 0, targetSize, targetSize);
        };
        img.src = dataUrl;
      }
    } catch (err) {
      setQrDataUrl("");
      setQrSvgString("");
      setGenError(err?.message || "Could not encode QR code.");
    }
  }

  useEffect(() => {
    if (!isOpen) return;
    renderQrNow(built.payload, sizePx, fgColor, bgColor, ecc);
  }, [isOpen, built.payload, built.error, sizePx, fgColor, bgColor, ecc]);

  useEffect(() => {
    if (!isOpen) return;
    function onKey(e) {
      if (e.key === "Escape") onClose?.();
    }
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [isOpen, onClose]);

  if (!isOpen) return null;

  function setField(key, val) {
    setNotice("");
    setFields((prev) => ({ ...prev, [key]: val }));
  }

  function handleReset() {
    setMode("url");
    setFields({ ...DEFAULT_FIELDS, url: "" });
    setSizePx(260);
    setFgColor("#0f172a");
    setBgColor("#ffffff");
    setEcc("M");
    setGenError("");
    setQrDataUrl("");
    setQrSvgString("");
    setNotice("Reset fields and QR settings.");
  }

  function triggerDownload(href, filename) {
    const a = document.createElement("a");
    a.href = href;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
  }

  function handleDownloadPng() {
    if (!qrDataUrl || activeError) return;
    triggerDownload(qrDataUrl, `flex-qr-${mode}.png`);
    setNotice("Downloaded PNG.");
  }

  function handleDownloadJpg() {
    if (activeError) return;
    const srcCanvas = canvasRef.current;
    if (!srcCanvas || !qrDataUrl) return;
    const jpgCanvas = document.createElement("canvas");
    jpgCanvas.width = srcCanvas.width;
    jpgCanvas.height = srcCanvas.height;
    const ctx = jpgCanvas.getContext("2d");
    ctx.fillStyle = bgColor || "#ffffff";
    ctx.fillRect(0, 0, jpgCanvas.width, jpgCanvas.height);
    ctx.drawImage(srcCanvas, 0, 0);
    const jpgUrl = jpgCanvas.toDataURL("image/jpeg", 0.94);
    jpgCanvas.width = 0;
    jpgCanvas.height = 0;
    triggerDownload(jpgUrl, `flex-qr-${mode}.jpg`);
    setNotice("Downloaded JPG.");
  }

  function handleDownloadSvg() {
    if (!qrSvgString || activeError) return;
    const blob = new Blob([qrSvgString], { type: "image/svg+xml;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    triggerDownload(url, `flex-qr-${mode}.svg`);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    setNotice("Downloaded SVG.");
  }

  async function handleCopyQrImage() {
    if (activeError) return;
    try {
      if (navigator.clipboard && window.ClipboardItem && canvasRef.current) {
        const blob = await new Promise((resolve) => canvasRef.current.toBlob(resolve, "image/png"));
        if (blob) {
          await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
          setNotice("Copied QR code image to clipboard.");
          return;
        }
      }
      if (qrDataUrl && navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(qrDataUrl);
        setNotice("Copied QR data URL to clipboard.");
      } else {
        setNotice("Clipboard image copy is not supported in this browser; use Download PNG.");
      }
    } catch {
      setNotice("Could not copy image automatically; use Download PNG.");
    }
  }

  async function handleCopyText() {
    const textToCopy = built.payload || built.rawInput || "";
    if (!textToCopy) {
      setNotice("Nothing to copy yet.");
      return;
    }
    try {
      await navigator.clipboard.writeText(textToCopy);
      setNotice("Copied QR content to clipboard.");
    } catch {
      setNotice("Could not copy text automatically.");
    }
  }

  function handlePrintQr() {
    if (!qrDataUrl || activeError) return;

    const existing = document.getElementById("flex-qr-print-frame");
    if (existing) existing.remove();

    const iframe = document.createElement("iframe");
    iframe.id = "flex-qr-print-frame";
    iframe.title = "Print QR Code";
    iframe.setAttribute("aria-hidden", "true");
    Object.assign(iframe.style, {
      position: "fixed",
      right: "0",
      bottom: "0",
      width: "0",
      height: "0",
      border: "0",
      opacity: "0",
      pointerEvents: "none"
    });
    document.body.appendChild(iframe);

    const frameWin = iframe.contentWindow;
    const frameDoc = iframe.contentDocument || frameWin?.document;
    if (!frameWin || !frameDoc) {
      iframe.remove();
      setNotice("Unable to prepare print preview in this browser.");
      return;
    }

    frameDoc.title = "Print QR Code - F.L.E.X. Compressor";
    frameDoc.body.textContent = "";
    Object.assign(frameDoc.body.style, {
      fontFamily: "system-ui, -apple-system, sans-serif",
      display: "flex",
      flexDirection: "column",
      alignItems: "center",
      justifyContent: "center",
      minHeight: "92vh",
      margin: "16px",
      color: "#0f172a"
    });

    const img = frameDoc.createElement("img");
    img.alt = "Generated QR Code";
    Object.assign(img.style, {
      maxWidth: "100%",
      height: "auto"
    });

    const pre = frameDoc.createElement("pre");
    pre.textContent = built.payload;
    Object.assign(pre.style, {
      maxWidth: "460px",
      whiteSpace: "pre-wrap",
      wordBreak: "break-all",
      fontSize: "12px",
      background: "#f8fafc",
      padding: "10px",
      borderRadius: "8px",
      border: "1px solid #e2e8f0",
      marginTop: "14px"
    });

    frameDoc.body.append(img, pre);

    let cleaned = false;
    const cleanup = () => {
      if (cleaned) return;
      cleaned = true;
      if (iframe.isConnected) iframe.remove();
    };
    const fallbackTimer = window.setTimeout(cleanup, 60000);
    frameWin.addEventListener(
      "afterprint",
      () => {
        window.clearTimeout(fallbackTimer);
        cleanup();
      },
      { once: true }
    );

    let printed = false;
    const triggerPrint = () => {
      if (printed) return;
      printed = true;
      try {
        frameWin.focus();
        frameWin.print();
        setNotice("Print dialog opened.");
      } catch {
        window.clearTimeout(fallbackTimer);
        cleanup();
        setNotice("Unable to open print dialog in this browser.");
      }
    };

    img.addEventListener("load", triggerPrint, { once: true });
    img.src = qrDataUrl;
    if (img.complete) {
      triggerPrint();
    } else {
      window.setTimeout(triggerPrint, 250);
    }
  }

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="QR Code Generator"
      style={{
        position: "fixed",
        inset: 0,
        backgroundColor: "rgba(15, 23, 42, 0.65)",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        padding: "14px",
        zIndex: 9999,
        overflowY: "auto"
      }}
      onClick={onClose}
    >
      <div
        style={{
          backgroundColor: "#ffffff",
          color: "#0f172a",
          borderRadius: "14px",
          padding: "20px",
          width: "100%",
          maxWidth: "780px",
          maxHeight: "92vh",
          overflowY: "auto",
          boxShadow: "0 24px 48px rgba(15, 23, 42, 0.28)",
          border: "1px solid #e2e8f0"
        }}
        onClick={(e) => e.stopPropagation()}
      >
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12, marginBottom: 14 }}>
          <div>
            <h2 style={{ margin: 0, fontSize: "1.25rem" }}>QR Code Generator (Tool #20)</h2>
            <small style={{ color: "#475569" }}>100% local browser generation · Zero server uploads</small>
          </div>
          <div style={{ display: "flex", gap: 8 }}>
            <button type="button" className="choose-btn flex-touch-btn" onClick={handleReset}>
              Reset
            </button>
            <button type="button" className="choose-btn flex-touch-btn" onClick={onClose}>
              Close
            </button>
          </div>
        </div>

        <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginBottom: 14 }}>
          {QR_MODES.map((m) => (
            <button
              key={m.id}
              type="button"
              className="choose-btn flex-touch-btn"
              onClick={() => {
                setMode(m.id);
                setNotice("");
              }}
              style={mode === m.id ? { borderColor: "#e11d48", fontWeight: 700 } : undefined}
            >
              {m.label}
            </button>
          ))}
        </div>

        <div
          style={{
            display: "grid",
            gridTemplateColumns: "repeat(auto-fit, minmax(280px, 1fr))",
            gap: 18,
            alignItems: "start"
          }}
        >
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            {mode === "url" && (
              <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                Website URL
                <input
                  type="text"
                  value={fields.url}
                  onChange={(e) => setField("url", e.target.value)}
                  placeholder="https://example.com/path"
                  style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                />
              </label>
            )}

            {mode === "text" && (
              <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                Plain Text (supports Unicode &amp; long text)
                <textarea
                  rows={4}
                  value={fields.text}
                  onChange={(e) => setField("text", e.target.value)}
                  placeholder="Enter any text or message..."
                  style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14, resize: "vertical" }}
                />
              </label>
            )}

            {mode === "phone" && (
              <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                Phone Number
                <input
                  type="tel"
                  value={fields.phone}
                  onChange={(e) => setField("phone", e.target.value)}
                  placeholder="+91 98765 43210"
                  style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                />
              </label>
            )}

            {mode === "email" && (
              <>
                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                  Email Address
                  <input
                    type="email"
                    value={fields.email}
                    onChange={(e) => setField("email", e.target.value)}
                    placeholder="name@example.com"
                    style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                  />
                </label>
                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                  Subject (optional)
                  <input
                    type="text"
                    value={fields.emailSubject}
                    onChange={(e) => setField("emailSubject", e.target.value)}
                    placeholder="Subject line"
                    style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                  />
                </label>
                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                  Body (optional)
                  <textarea
                    rows={2}
                    value={fields.emailBody}
                    onChange={(e) => setField("emailBody", e.target.value)}
                    placeholder="Message body"
                    style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                  />
                </label>
              </>
            )}

            {mode === "wifi" && (
              <>
                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                  Network Name (SSID)
                  <input
                    type="text"
                    value={fields.wifiSsid}
                    onChange={(e) => setField("wifiSsid", e.target.value)}
                    placeholder="MyHomeWiFi"
                    style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                  />
                </label>
                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                  Security Type
                  <select
                    value={fields.wifiEncryption}
                    onChange={(e) => setField("wifiEncryption", e.target.value)}
                    style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                  >
                    <option value="WPA">WPA / WPA2 / WPA3</option>
                    <option value="WEP">WEP</option>
                    <option value="nopass">None (Open)</option>
                  </select>
                </label>
                {fields.wifiEncryption !== "nopass" && (
                  <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                    Wi-Fi Password
                    <input
                      type="text"
                      value={fields.wifiPassword}
                      onChange={(e) => setField("wifiPassword", e.target.value)}
                      placeholder="Enter Wi-Fi password"
                      style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                    />
                  </label>
                )}
                <label style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, cursor: "pointer" }}>
                  <input
                    type="checkbox"
                    checked={fields.wifiHidden}
                    onChange={(e) => setField("wifiHidden", e.target.checked)}
                  />
                  <span>Hidden network</span>
                </label>
              </>
            )}

            {mode === "contact" && (
              <>
                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                  Full Name
                  <input
                    type="text"
                    value={fields.contactName}
                    onChange={(e) => setField("contactName", e.target.value)}
                    placeholder="Full Name"
                    style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                  />
                </label>
                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                  Phone
                  <input
                    type="tel"
                    value={fields.contactPhone}
                    onChange={(e) => setField("contactPhone", e.target.value)}
                    placeholder="+91 98765 43210"
                    style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                  />
                </label>
                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                  Email
                  <input
                    type="email"
                    value={fields.contactEmail}
                    onChange={(e) => setField("contactEmail", e.target.value)}
                    placeholder="contact@example.com"
                    style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                  />
                </label>
                <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                  Organization (optional)
                  <input
                    type="text"
                    value={fields.contactOrg}
                    onChange={(e) => setField("contactOrg", e.target.value)}
                    placeholder="Company or School"
                    style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                  />
                </label>
              </>
            )}

            {mode === "numeric" && (
              <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 13, fontWeight: 600 }}>
                Numeric Value (digits only)
                <input
                  type="text"
                  inputMode="numeric"
                  value={fields.numeric}
                  onChange={(e) => setField("numeric", e.target.value)}
                  placeholder="1234567890"
                  style={{ padding: "9px 11px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 14 }}
                />
              </label>
            )}

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
              <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 12, fontWeight: 600 }}>
                QR Size: {sizePx}px
                <input
                  type="range"
                  min={160}
                  max={512}
                  step={16}
                  value={sizePx}
                  onChange={(e) => setSizePx(Number(e.target.value))}
                />
              </label>

              <label style={{ display: "flex", flexDirection: "column", gap: 4, fontSize: 12, fontWeight: 600 }}>
                Error Correction
                <select
                  value={ecc}
                  onChange={(e) => setEcc(e.target.value)}
                  style={{ padding: "7px 8px", borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 13 }}
                >
                  {ECC_LEVELS.map((lvl) => (
                    <option key={lvl.value} value={lvl.value}>
                      {lvl.label}
                    </option>
                  ))}
                </select>
              </label>

              <label style={{ display: "flex", alignItems: "center", justifyContent: "space-between", fontSize: 12, fontWeight: 600, padding: "6px 8px", border: "1px solid #e2e8f0", borderRadius: 8 }}>
                <span>Foreground</span>
                <input
                  type="color"
                  value={fgColor}
                  onChange={(e) => {
                    setNotice("");
                    setFgColor(e.target.value);
                  }}
                />
              </label>

              <label style={{ display: "flex", alignItems: "center", justifyContent: "space-between", fontSize: 12, fontWeight: 600, padding: "6px 8px", border: "1px solid #e2e8f0", borderRadius: 8 }}>
                <span>Background</span>
                <input
                  type="color"
                  value={bgColor}
                  onChange={(e) => {
                    setNotice("");
                    setBgColor(e.target.value);
                  }}
                />
              </label>
            </div>

            {lowContrast && (
              <div style={{ fontSize: 12, color: "#b45309", background: "#fffbeb", border: "1px solid #fcd34d", padding: "8px 10px", borderRadius: 8 }}>
                Low contrast ({contrastRatio.toFixed(1)}:1). Dark foreground on light background scans best.
              </div>
            )}

            {activeError && (
              <div style={{ fontSize: 12, color: "#b91c1c", background: "#fef2f2", border: "1px solid #fecaca", padding: "8px 10px", borderRadius: 8 }}>
                {activeError}
              </div>
            )}

            <button
              type="button"
              className="process-btn flex-touch-btn"
              onClick={() => renderQrNow(built.payload, sizePx, fgColor, bgColor, ecc)}
            >
              Generate QR
            </button>
          </div>

          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 12 }}>
            <div
              ref={previewContainerRef}
              style={{
                width: "100%",
                minHeight: 240,
                display: "flex",
                alignItems: "center",
                justifyContent: "center",
                border: "1px solid #e2e8f0",
                borderRadius: 12,
                background: "#f8fafc",
                padding: 14,
                overflow: "auto"
              }}
            >
              {qrDataUrl && !activeError ? (
                <img
                  src={qrDataUrl}
                  alt="Live QR code preview"
                  style={{
                    width: Math.min(sizePx, 320),
                    height: Math.min(sizePx, 320),
                    maxWidth: "100%",
                    objectFit: "contain",
                    background: bgColor,
                    borderRadius: 8
                  }}
                />
              ) : (
                <span style={{ fontSize: 13, color: "#64748b", textAlign: "center" }}>
                  {activeError ? "Fix input above to generate QR preview." : "Enter details to preview QR code."}
                </span>
              )}
              <canvas ref={canvasRef} style={{ display: "none" }} />
            </div>

            <div style={{ display: "flex", flexWrap: "wrap", gap: 8, justifyContent: "center", width: "100%" }}>
              <button
                type="button"
                className="choose-btn flex-touch-btn"
                disabled={!qrDataUrl || Boolean(activeError)}
                onClick={handleDownloadPng}
              >
                Download PNG
              </button>
              <button
                type="button"
                className="choose-btn flex-touch-btn"
                disabled={!qrDataUrl || Boolean(activeError)}
                onClick={handleDownloadJpg}
              >
                Download JPG
              </button>
              <button
                type="button"
                className="choose-btn flex-touch-btn"
                disabled={!qrSvgString || Boolean(activeError)}
                onClick={handleDownloadSvg}
              >
                Download SVG
              </button>
              <button
                type="button"
                className="choose-btn flex-touch-btn"
                disabled={!qrDataUrl || Boolean(activeError)}
                onClick={handleCopyQrImage}
              >
                Copy QR
              </button>
              <button
                type="button"
                className="choose-btn flex-touch-btn"
                disabled={!built.payload && !built.rawInput}
                onClick={handleCopyText}
              >
                Copy Text
              </button>
              <button
                type="button"
                className="choose-btn flex-touch-btn"
                disabled={!qrDataUrl || Boolean(activeError)}
                onClick={handlePrintQr}
              >
                Print QR
              </button>
            </div>

            {notice && (
              <div style={{ fontSize: 12, color: "#0f172a", background: "#f1f5f9", padding: "6px 10px", borderRadius: 8, width: "100%", textAlign: "center" }}>
                {notice}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

export default QrCodeGeneratorModal;
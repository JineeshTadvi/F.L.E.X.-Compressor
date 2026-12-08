const FORMAT_MAGIC = new Uint8Array([0x46, 0x4c, 0x58, 0x32]); // "FLX2"
const FORMAT_VERSION = 2;
const PBKDF2_ITERATIONS = 250000;
const MIN_PDF_BYTES = 5;

let zeroEgressInstalled = false;

export function enforceZeroEgress() {
  if (zeroEgressInstalled || typeof window === "undefined") return;
  zeroEgressInstalled = true;

  const origin = window.location.origin;
  const isAllowed = (url) => {
    try {
      const parsed = new URL(String(url || ""), origin);
      return (
        parsed.origin === origin ||
        parsed.protocol === "blob:" ||
        parsed.protocol === "data:"
      );
    } catch {
      return false;
    }
  };

  if (typeof window.fetch === "function") {
    const origFetch = window.fetch.bind(window);
    window.fetch = (input, init) => {
      const url = typeof input === "string" ? input : input?.url || "";
      if (!isAllowed(url)) {
        return Promise.reject(new Error(`Blocked non-local fetch to ${url}`));
      }
      return origFetch(input, init);
    };
  }

  if (typeof XMLHttpRequest !== "undefined") {
    const origOpen = XMLHttpRequest.prototype.open;
    XMLHttpRequest.prototype.open = function (method, url, ...rest) {
      if (!isAllowed(url)) {
        throw new Error(`Blocked non-local XHR to ${url}`);
      }
      return origOpen.call(this, method, url, ...rest);
    };
  }

  if (typeof WebSocket !== "undefined") {
    const OrigWS = WebSocket;
    window.WebSocket = function BlockedWebSocket(url, protocols) {
      if (!isAllowed(url)) {
        throw new Error(`Blocked non-local WebSocket to ${url}`);
      }
      return protocols !== undefined ? new OrigWS(url, protocols) : new OrigWS(url);
    };
    window.WebSocket.prototype = OrigWS.prototype;
  }

  if (typeof navigator !== "undefined" && typeof navigator.sendBeacon === "function") {
    const origBeacon = navigator.sendBeacon.bind(navigator);
    navigator.sendBeacon = (url, data) => {
      if (!isAllowed(url)) {
        throw new Error(`Blocked non-local sendBeacon to ${url}`);
      }
      return origBeacon(url, data);
    };
  }
}

export async function validatePdfFile(file, maxMb = 500) {
  if (!file) throw new Error("No file selected.");
  if (typeof file.size !== "number" || file.size < MIN_PDF_BYTES) {
    throw new Error(`"${file.name || "File"}" is empty or too small to be a valid PDF.`);
  }
  if (file.size > maxMb * 1024 * 1024) {
    throw new Error(`"${file.name}" exceeds the ${maxMb} MB safety limit.`);
  }
  const header = new Uint8Array(await file.slice(0, 8).arrayBuffer());
  const sig = String.fromCharCode(...header.slice(0, 5));
  if (sig !== "%PDF-") {
    throw new Error(`"${file.name}" is not a valid PDF file (missing %PDF- header).`);
  }
}

async function deriveKey(passphrase, salt, iterations = PBKDF2_ITERATIONS) {
  const enc = new TextEncoder();
  const baseKey = await crypto.subtle.importKey(
    "raw",
    enc.encode(passphrase),
    "PBKDF2",
    false,
    ["deriveKey"]
  );
  return crypto.subtle.deriveKey(
    { name: "PBKDF2", salt, iterations, hash: "SHA-256" },
    baseKey,
    { name: "AES-GCM", length: 256 },
    false,
    ["encrypt", "decrypt"]
  );
}

// Used by Protect PDF tool in memory only (never persisted)
export async function encryptBytes(plainBytes, passphrase) {
  if (typeof passphrase !== "string" || passphrase.length < 4) {
    throw new Error("Passphrase must be at least 4 characters.");
  }
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const key = await deriveKey(passphrase, salt, PBKDF2_ITERATIONS);
  const input = plainBytes instanceof Uint8Array ? plainBytes : new Uint8Array(plainBytes);
  const cipher = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, input);

  const headerLen = 37;
  const out = new Uint8Array(headerLen + cipher.byteLength);
  out.set(FORMAT_MAGIC, 0);
  out[4] = FORMAT_VERSION;
  new DataView(out.buffer).setUint32(5, PBKDF2_ITERATIONS, false);
  out.set(salt, 9);
  out.set(iv, 25);
  out.set(new Uint8Array(cipher), headerLen);
  return out;
}

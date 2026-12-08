// Shared FLXVAULT v1 container format:
// [8B Magic "FLXVAULT"] [2B Version=1] [1B Cipher=1 (AES-256-GCM)] [1B Kdf=1 (PBKDF2-SHA256)]
// [4B Iterations] [1B SaltLen] [SaltBytes] [1B IvLen] [IvBytes]
// [2B NameLen] [Utf8OriginalFilename] [4B CipherLen] [CipherBytesWithAuthTag]

const MAGIC = new TextEncoder().encode("FLXVAULT");
export const FLXVAULT_VERSION = 1;
const CIPHER_AES_GCM = 1;
const KDF_PBKDF2_SHA256 = 1;
const DEFAULT_ITERATIONS = 250000;
const PDF_MAGIC = [0x25, 0x50, 0x44, 0x46]; // %PDF

function getSubtleCrypto() {
  const subtle = globalThis.crypto?.subtle;
  if (!subtle) {
    throw new Error("Web Crypto API is unavailable in this environment.");
  }
  return subtle;
}

function concatBytes(chunks) {
  const total = chunks.reduce((sum, c) => sum + c.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.length;
  }
  return out;
}

function writeUint16BE(val) {
  const b = new Uint8Array(2);
  new DataView(b.buffer).setUint16(0, val, false);
  return b;
}

function writeUint32BE(val) {
  const b = new Uint8Array(4);
  new DataView(b.buffer).setUint32(0, val, false);
  return b;
}

export function sanitizeVaultFilename(rawName, fallbackBase = "document") {
  const base = String(rawName || fallbackBase)
    .split(/[/\\]/)
    .pop()
    .replace(/\.(flxvault|pdf)$/i, "")
    .replace(/\s*\(\d+\)\s*$/, "").replace(/[^\w.\-]+/g, "_").replace(/^_+\vert{}_+$/g, "").replace(/^_+\vert{}_+$/g, "")
    .trim();
  return `${base || fallbackBase}.flxvault`;
}

export function sanitizeUnlockedPdfFilename(rawName, fallbackBase = "document") {
  const base = String(rawName || fallbackBase)
    .split(/[/\\]/)
    .pop()
    .replace(/\.flxvault$/i, "")
    .replace(/\.pdf$/i, "")
    .replace(/\s*\(\d+\)\s*$/, "").replace(/[^\w.\-]+/g, "_").replace(/^_+\vert{}_+$/g, "").replace(/^_+\vert{}_+$/g, "")
    .trim();
  return `${base || fallbackBase}.pdf`;
}

export function isPdfHeaderBytes(bytes) {
  if (!(bytes instanceof Uint8Array) || bytes.length < 5) return false;
  for (let i = 0; i < PDF_MAGIC.length; i++) {
    if (bytes[i] !== PDF_MAGIC[i]) return false;
  }
  return true;
}

async function deriveAesKey(password, salt, iterations, subtle) {
  const keyMaterial = await subtle.importKey(
    "raw",
    new TextEncoder().encode(String(password)),
    "PBKDF2",
    false,
    ["deriveKey"]
  );
  return subtle.deriveKey(
    {
      name: "PBKDF2",
      salt,
      iterations,
      hash: "SHA-256"
    },
    keyMaterial,
    { name: "AES-GCM", length: 256 },
    false,
    ["encrypt", "decrypt"]
  );
}

function buildHeaderWithoutPayload(version, cipherId, kdfId, iterations, salt, iv, nameBytes) {
  return concatBytes([
    MAGIC,
    writeUint16BE(version),
    new Uint8Array([cipherId, kdfId]),
    writeUint32BE(iterations),
    new Uint8Array([salt.length]),
    salt,
    new Uint8Array([iv.length]),
    iv,
    writeUint16BE(nameBytes.length),
    nameBytes
  ]);
}

export function inspectFlxVaultHeader(inputBytes) {
  const bytes = inputBytes instanceof Uint8Array ? inputBytes : new Uint8Array(inputBytes);
  if (bytes.length < 24) {
    throw new Error("Invalid FLXVAULT file: container is truncated.");
  }
  for (let i = 0; i < MAGIC.length; i++) {
    if (bytes[i] !== MAGIC[i]) {
      throw new Error("Invalid FLXVAULT signature: magic header mismatch.");
    }
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let pos = MAGIC.length;

  const version = view.getUint16(pos, false);
  pos += 2;
  if (version !== FLXVAULT_VERSION) {
    throw new Error(`Unsupported FLXVAULT container version: ${version}.`);
  }

  const cipherId = bytes[pos++];
  const kdfId = bytes[pos++];
  if (cipherId !== CIPHER_AES_GCM) {
    throw new Error(`Unsupported FLXVAULT encryption algorithm ID: ${cipherId}.`);
  }
  if (kdfId !== KDF_PBKDF2_SHA256) {
    throw new Error(`Unsupported FLXVAULT KDF ID: ${kdfId}.`);
  }

  const iterations = view.getUint32(pos, false);
  pos += 4;
  if (iterations < 10000 || iterations > 5000000) {
    throw new Error("Invalid FLXVAULT KDF iteration count.");
  }

  if (pos >= bytes.length) throw new Error("Invalid FLXVAULT salt length.");
  const saltLen = bytes[pos++];
  if (saltLen < 8 || saltLen > 64 || pos + saltLen > bytes.length) {
    throw new Error("Invalid FLXVAULT salt segment.");
  }
  const salt = bytes.slice(pos, pos + saltLen);
  pos += saltLen;

  if (pos >= bytes.length) throw new Error("Invalid FLXVAULT IV length.");
  const ivLen = bytes[pos++];
  if (ivLen < 12 || ivLen > 32 || pos + ivLen > bytes.length) {
    throw new Error("Invalid FLXVAULT IV/nonce segment.");
  }
  const iv = bytes.slice(pos, pos + ivLen);
  pos += ivLen;

  if (pos + 2 > bytes.length) throw new Error("Invalid FLXVAULT metadata header.");
  const nameLen = view.getUint16(pos, false);
  pos += 2;
  if (nameLen > 1024 || pos + nameLen + 4 > bytes.length) {
    throw new Error("Invalid or truncated FLXVAULT original filename metadata.");
  }
  const nameBytes = bytes.slice(pos, pos + nameLen);
  const originalFilename = nameLen > 0 ? new TextDecoder("utf-8", { fatal: true }).decode(nameBytes) : "";
  pos += nameLen;

  const cipherLen = view.getUint32(pos, false);
  pos += 4;
  if (cipherLen < 16 || pos + cipherLen !== bytes.length) {
    throw new Error("Corrupted or truncated FLXVAULT encrypted payload.");
  }

  const aad = bytes.slice(0, pos);
  const ciphertext = bytes.slice(pos, pos + cipherLen);

  return {
    version,
    cipherId,
    kdfId,
    iterations,
    salt,
    iv,
    originalFilename,
    aad,
    ciphertext
  };
}

export async function encodeFlxVault(pdfBytes, password, options = {}) {
  const plain = pdfBytes instanceof Uint8Array ? pdfBytes : new Uint8Array(pdfBytes);
  if (!plain.length) {
    throw new Error("Cannot pack empty PDF data into FLXVAULT.");
  }
  if (!password || String(password).length === 0) {
    throw new Error("A password is required to create a FLXVAULT container.");
  }

  const subtle = getSubtleCrypto();
  const iterations = Number(options.iterations) || DEFAULT_ITERATIONS;
  const salt = globalThis.crypto.getRandomValues(new Uint8Array(16));
  const iv = globalThis.crypto.getRandomValues(new Uint8Array(12));
  const cleanName = options.originalFilename
    ? sanitizeUnlockedPdfFilename(options.originalFilename)
    : "";
  const nameBytes = cleanName ? new TextEncoder().encode(cleanName) : new Uint8Array(0);

  const key = await deriveAesKey(password, salt, iterations, subtle);

  const header = buildHeaderWithoutPayload(
    FLXVAULT_VERSION,
    CIPHER_AES_GCM,
    KDF_PBKDF2_SHA256,
    iterations,
    salt,
    iv,
    nameBytes
  );
  const preliminaryAad = concatBytes([header, writeUint32BE(0)]);
  const encryptedBuf = await subtle.encrypt(
    { name: "AES-GCM", iv, additionalData: preliminaryAad },
    key,
    plain
  );
  const cipherBytes = new Uint8Array(encryptedBuf);

  const finalLenBytes = writeUint32BE(cipherBytes.length);
  const finalAad = concatBytes([header, finalLenBytes]);
  const reEncryptedBuf = await subtle.encrypt(
    { name: "AES-GCM", iv, additionalData: finalAad },
    key,
    plain
  );
  const finalCipher = new Uint8Array(reEncryptedBuf);

  return concatBytes([header, finalLenBytes, finalCipher]);
}

export async function decodeFlxVault(vaultBytes, password) {
  if (!password || String(password).length === 0) {
    throw new Error("Please enter the vault password.");
  }
  const parsed = inspectFlxVaultHeader(vaultBytes);
  const subtle = getSubtleCrypto();
  const key = await deriveAesKey(password, parsed.salt, parsed.iterations, subtle);

  let decryptedBuf;
  try {
    decryptedBuf = await subtle.decrypt(
      { name: "AES-GCM", iv: parsed.iv, additionalData: parsed.aad },
      key,
      parsed.ciphertext
    );
  } catch {
    throw new Error("Decryption failed: incorrect password or tampered FLXVAULT container.");
  }

  const recovered = new Uint8Array(decryptedBuf);
  if (!isPdfHeaderBytes(recovered)) {
    throw new Error("Recovered payload is not a valid PDF document.");
  }

  return {
    pdfBytes: recovered,
    originalFilename: parsed.originalFilename || null,
    version: parsed.version
  };
}




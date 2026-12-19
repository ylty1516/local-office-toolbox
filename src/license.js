/**
 * 极速离线办公箱 — Isolated License & Upgrade Module
 *
 * - Uses 100% offline Ed25519 signature verification (public key only, ZERO private key).
 * - Compatible with QingZhou Tools (轻舟效率工坊) QZ-OFF-* and QZ-ALL-* license keys.
 * - Delegates to window.QZLicense when injected by web-hub, and includes the exact
 *   built-in pure-JS Ed25519 verifier so standalone builds work 100% offline.
 */

export const STORE_URL = 'https://qingzhou-tools.moyushe.workers.dev/buy?sku=OFF';
export const PRODUCT_SKU = 'OFF';
export const FREE_BATCH_LIMIT = 3;
export const PUBLIC_KEY_HEX = '7b146193768cb52fc54336fdd2398f703710e4d1e87b7a1e2f2bf6344cfad5d9';

const VALID_SKUS = {
  LOT: '星耀年会 3D 专业版',
  INV: '票汇通专业版',
  OFF: '极速离线办公箱专业版',
  ALL: '轻舟效率工坊 全家桶专业版',
};

const B32_ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567';
const B32_MAP = Object.create(null);
for (let i = 0; i < B32_ALPHABET.length; i++) B32_MAP[B32_ALPHABET[i]] = i;

// ---- Pure-JS SHA-512 (FIPS 180-4) using BigInt ----
const MASK64 = 0xffffffffffffffffn;
const SHA512_K = [
  0x428a2f98d728ae22n, 0x7137449123ef65cdn, 0xb5c0fbcfec4d3b2fn, 0xe9b5dba58189dbbcn,
  0x3956c25bf348b538n, 0x59f111f1b605d019n, 0x923f82a4af194f9bn, 0xab1c5ed5da6d8118n,
  0xd807aa98a3030242n, 0x12835b0145706fben, 0x243185be4ee4b28cn, 0x550c7dc3d5ffb4e2n,
  0x72be5d74f27b896fn, 0x80deb1fe3b1696b1n, 0x9bdc06a725c71235n, 0xc19bf174cf692694n,
  0xe49b69c19ef14ad2n, 0xefbe4786384f25e3n, 0x0fc19dc68b8cd5b5n, 0x240ca1cc77ac9c65n,
  0x2de92c6f592b0275n, 0x4a7484aa6ea6e483n, 0x5cb0a9dcbd41fbd4n, 0x76f988da831153b5n,
  0x983e5152ee66dfabn, 0xa831c66d2db43210n, 0xb00327c898fb213fn, 0xbf597fc7beef0ee4n,
  0xc6e00bf33da88fc2n, 0xd5a79147930aa725n, 0x06ca6351e003826fn, 0x142929670a0e6e70n,
  0x27b70a8546d22ffcn, 0x2e1b21385c26c926n, 0x4d2c6dfc5ac42aedn, 0x53380d139d95b3dfn,
  0x650a73548baf63den, 0x766a0abb3c77b2a8n, 0x81c2c92e47edaee6n, 0x92722c851482353bn,
  0xa2bfe8a14cf10364n, 0xa81a664bbc423001n, 0xc24b8b70d0f89791n, 0xc76c51a30654be30n,
  0xd192e819d6ef5218n, 0xd69906245565a910n, 0xf40e35855771202an, 0x106aa07032bbd1b8n,
  0x19a4c116b8d2d0c8n, 0x1e376c085141ab53n, 0x2748774cdf8eeb99n, 0x34b0bcb5e19b48a8n,
  0x391c0cb3c5c95a63n, 0x4ed8aa4ae3418acbn, 0x5b9cca4f7763e373n, 0x682e6ff3d6b2b8a3n,
  0x748f82ee5defb2fcn, 0x78a5636f43172f60n, 0x84c87814a1f0ab72n, 0x8cc702081a6439ecn,
  0x90befffa23631e28n, 0xa4506cebde82bde9n, 0xbef9a3f7b2c67915n, 0xc67178f2e372532bn,
  0xca273eceea26619cn, 0xd186b8c721c0c207n, 0xeada7dd6cde0eb1en, 0xf57d4f7fee6ed178n,
  0x06f067aa72176fban, 0x0a637dc5a2c898a6n, 0x113f9804bef90daen, 0x1b710b35131c471bn,
  0x28db77f523047d84n, 0x32caab7b40c72493n, 0x3c9ebe0a15c9bebcn, 0x431d67c49c100d4cn,
  0x4cc5d4becb3e42b6n, 0x597f299cfc657e2an, 0x5fcb6fab3ad6faecn, 0x6c44198c4a475817n,
];
const SHA512_IV = [
  0x6a09e667f3bcc908n, 0xbb67ae8584caa73bn, 0x3c6ef372fe94f82bn, 0xa54ff53a5f1d36f1n,
  0x510e527fade682d1n, 0x9b05688c2b3e6c1fn, 0x1f83d9abfb41bd6bn, 0x5be0cd19137e2179n,
];

function rotr64(x, n) {
  return ((x >> BigInt(n)) | (x << BigInt(64 - n))) & MASK64;
}

function sha512(msg) {
  const len = msg.length;
  const bitLen = BigInt(len) * 8n;
  const paddedLen = ((len + 17 + 127) >> 7) << 7;
  const padded = new Uint8Array(paddedLen);
  padded.set(msg);
  padded[len] = 0x80;
  for (let i = 0; i < 8; i++) {
    padded[paddedLen - 1 - i] = Number((bitLen >> BigInt(i * 8)) & 0xffn);
  }
  const H = SHA512_IV.slice();
  const W = new Array(80);
  for (let off = 0; off < paddedLen; off += 128) {
    for (let t = 0; t < 16; t++) {
      const j = off + t * 8;
      W[t] =
        (BigInt(padded[j]) << 56n) | (BigInt(padded[j + 1]) << 48n) |
        (BigInt(padded[j + 2]) << 40n) | (BigInt(padded[j + 3]) << 32n) |
        (BigInt(padded[j + 4]) << 24n) | (BigInt(padded[j + 5]) << 16n) |
        (BigInt(padded[j + 6]) << 8n) | BigInt(padded[j + 7]);
    }
    for (let t2 = 16; t2 < 80; t2++) {
      const s0 = rotr64(W[t2 - 15], 1) ^ rotr64(W[t2 - 15], 8) ^ (W[t2 - 15] >> 7n);
      const s1 = rotr64(W[t2 - 2], 19) ^ rotr64(W[t2 - 2], 61) ^ (W[t2 - 2] >> 6n);
      W[t2] = (W[t2 - 16] + s0 + W[t2 - 7] + s1) & MASK64;
    }
    let [a, b, c, d, e, f, g, h] = H;
    for (let r = 0; r < 80; r++) {
      const S1 = rotr64(e, 14) ^ rotr64(e, 18) ^ rotr64(e, 41);
      const ch = (e & f) ^ ((~e & MASK64) & g);
      const temp1 = (h + S1 + ch + SHA512_K[r] + W[r]) & MASK64;
      const S0 = rotr64(a, 28) ^ rotr64(a, 34) ^ rotr64(a, 39);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (S0 + maj) & MASK64;
      h = g; g = f; f = e; e = (d + temp1) & MASK64;
      d = c; c = b; b = a; a = (temp1 + temp2) & MASK64;
    }
    H[0] = (H[0] + a) & MASK64; H[1] = (H[1] + b) & MASK64;
    H[2] = (H[2] + c) & MASK64; H[3] = (H[3] + d) & MASK64;
    H[4] = (H[4] + e) & MASK64; H[5] = (H[5] + f) & MASK64;
    H[6] = (H[6] + g) & MASK64; H[7] = (H[7] + h) & MASK64;
  }
  const out = new Uint8Array(64);
  for (let k = 0; k < 8; k++) {
    for (let bIdx = 0; bIdx < 8; bIdx++) {
      out[k * 8 + bIdx] = Number((H[k] >> BigInt((7 - bIdx) * 8)) & 0xffn);
    }
  }
  return out;
}

// ---- Pure-JS Ed25519 Verification (RFC 8032) ----
const P = (1n << 255n) - 19n;
const L = (1n << 252n) + 27742317777372353535851937790883648493n;
const D = 37095705934669439343138083508754565189542113879843219016388785533085940283555n;
const D2 = (D * 2n) % P;
const SQRT_M1 = 19681161376707505956807079304988542015446066515923890162744021073123829784752n;
const BX = 15112221349535400772501151409588531511454012693041857206046113283949847762202n;
const BY = 46316835694926478169428394003475163141307993866256225615783033603165251855960n;
const BASE_POINT = [BX, BY, 1n, (BX * BY) % P];
const ZERO_POINT = [0n, 1n, 1n, 0n];

const mod = (a) => {
  const r = a % P;
  return r >= 0n ? r : r + P;
};

function modPow(base, exp) {
  let result = 1n;
  let b = mod(base);
  let e = exp;
  while (e > 0n) {
    if (e & 1n) result = (result * b) % P;
    b = (b * b) % P;
    e >>= 1n;
  }
  return result;
}

function pointAdd(p1, p2) {
  const A = mod((p1[1] - p1[0]) * (p2[1] - p2[0]));
  const B = mod((p1[1] + p1[0]) * (p2[1] + p2[0]));
  const C = mod(p1[3] * D2 * p2[3]);
  const DD = mod(p1[2] * 2n * p2[2]);
  const E = mod(B - A);
  const F = mod(DD - C);
  const G = mod(DD + C);
  const H = mod(B + A);
  return [mod(E * F), mod(G * H), mod(F * G), mod(E * H)];
}

function pointMul(point, scalar) {
  let acc = ZERO_POINT;
  let addend = point;
  let k = scalar;
  while (k > 0n) {
    if (k & 1n) acc = pointAdd(acc, addend);
    addend = pointAdd(addend, addend);
    k >>= 1n;
  }
  return acc;
}

function pointEqual(p1, p2) {
  return mod(p1[0] * p2[2] - p2[0] * p1[2]) === 0n &&
         mod(p1[1] * p2[2] - p2[1] * p1[2]) === 0n;
}

function leBytesToBigInt(bytes) {
  let res = 0n;
  for (let i = bytes.length - 1; i >= 0; i--) {
    res = (res << 8n) | BigInt(bytes[i]);
  }
  return res;
}

function decodePoint(bytes) {
  if (!bytes || bytes.length !== 32) return null;
  const copy = new Uint8Array(bytes);
  const xSign = (copy[31] >> 7) & 1;
  copy[31] &= 0x7f;
  const y = leBytesToBigInt(copy);
  if (y >= P) return null;
  const y2 = (y * y) % P;
  const u = mod(y2 - 1n);
  const v = mod(D * y2 + 1n);
  const v3 = mod(v * v * v);
  const v7 = mod(v3 * v3 * v);
  let x = mod(u * v3 * modPow(mod(u * v7), (P - 5n) >> 3n));
  const vx2 = mod(v * x * x);
  if (vx2 !== u) {
    if (vx2 === mod(-u)) x = mod(x * SQRT_M1);
    else return null;
  }
  if (x === 0n && xSign === 1) return null;
  if ((x & 1n) !== BigInt(xSign)) x = P - x;
  return [x, y, 1n, (x * y) % P];
}

function hexToBytes(hex) {
  if (typeof hex !== 'string' || hex.length % 2 !== 0) return null;
  const out = new Uint8Array(hex.length / 2);
  for (let i = 0; i < out.length; i++) out[i] = Number.parseInt(hex.slice(i * 2, i * 2 + 2), 16);
  return out;
}

function decodeBase32(str) {
  let bits = 0;
  let value = 0;
  const out = [];
  for (let i = 0; i < str.length; i++) {
    const idx = B32_MAP[str[i]];
    if (idx === undefined) return null;
    value = (value << 5) | idx;
    bits += 5;
    if (bits >= 8) {
      out.push((value >>> (bits - 8)) & 0xff);
      bits -= 8;
    }
  }
  if (bits > 0 && (value & ((1 << bits) - 1)) !== 0) return null;
  return new Uint8Array(out);
}

function ed25519Verify(signature, message, publicKeyBytes) {
  if (!signature || signature.length !== 64 || !publicKeyBytes || publicKeyBytes.length !== 32) return false;
  const A = decodePoint(publicKeyBytes);
  if (!A) return false;
  const Rbytes = signature.subarray(0, 32);
  const Sbytes = signature.subarray(32, 64);
  const R = decodePoint(Rbytes);
  if (!R) return false;
  const S = leBytesToBigInt(Sbytes);
  if (S >= L) return false;

  const buf = new Uint8Array(64 + message.length);
  buf.set(Rbytes, 0);
  buf.set(publicKeyBytes, 32);
  buf.set(message, 64);
  const k = leBytesToBigInt(sha512(buf)) % L;
  return pointEqual(pointMul(BASE_POINT, S), pointAdd(R, pointMul(A, k)));
}

const PUBKEY_BYTES = hexToBytes(PUBLIC_KEY_HEX);

function verifyBuiltIn(rawKey, expectedSku = PRODUCT_SKU) {
  const fail = (reason, sku = null, keyId = null) => ({
    valid: false,
    sku,
    keyId,
    isBundle: sku === 'ALL',
    productName: (sku && VALID_SKUS[sku]) || null,
    normalizedKey: null,
    reason,
  });

  if (typeof rawKey !== 'string' || !rawKey.trim()) return fail('empty');
  const compact = rawKey.trim().replace(/\s+/g, '').toUpperCase();
  const parts = compact.split('-');
  if (parts.length < 4 || parts[0] !== 'QZ') return fail('invalid_format');
  const sku = parts[1];
  const keyId = parts[2];
  const sigB32 = parts.slice(3).join('');
  if (!VALID_SKUS[sku]) return fail('invalid_sku', sku);
  if (!/^[A-Z0-9]{8}$/.test(keyId) || !/^[A-Z2-7]{103}$/.test(sigB32)) return fail('invalid_format', sku);
  if (expectedSku && sku !== expectedSku && sku !== 'ALL') return fail('sku_mismatch', sku, keyId);

  const sigBytes = decodeBase32(sigB32);
  if (!sigBytes || sigBytes.length !== 64) return fail('invalid_format', sku, keyId);

  const message = new TextEncoder().encode(`QINGZHOU:LICENSE:V1:${sku}:${keyId}`);
  if (!ed25519Verify(sigBytes, message, PUBKEY_BYTES)) {
    return fail('invalid_signature', sku, keyId);
  }

  return {
    valid: true,
    sku,
    keyId,
    isBundle: sku === 'ALL',
    productName: VALID_SKUS[sku],
    normalizedKey: `QZ-${sku}-${keyId}-${sigB32}`,
    reason: 'ok',
  };
}

// ---- Public License API for Office Suite ----

const STORAGE_KEY_OFF = 'qz_license_v1_OFF';
const STORAGE_KEY_ALL = 'qz_license_v1_ALL';

const REASON_MESSAGES = {
  empty: '请输入激活码（格式：QZ-OFF-XXXXXXXX-... 或 QZ-ALL-...）',
  invalid_format: '激活码格式无效，请确认已完整复制（无遗漏字符）',
  invalid_sku: '激活码产品代码无效',
  sku_mismatch: '该激活码属于其他产品，不适用于「极速离线办公箱」',
  invalid_signature: '激活码校验未通过（签名无效或已被篡改）',
  ok: '专业版已成功激活！已解锁无限文件批量处理、完整 ZIP 导出与桌面端支持',
};

export function isBuiltInProEdition() {
  return String(import.meta.env?.VITE_PRO_EDITION || '').toLowerCase() === 'true';
}

export function getStoreUrl() {
  return STORE_URL;
}

export function isStoreUrlConfigured() {
  return Boolean(STORE_URL) && !STORE_URL.includes('{{STORE_URL_');
}

export function verifyLicenseKey(rawKey) {
  const externalVerify = typeof window !== 'undefined' && typeof window.QZ_VERIFY_KEY === 'function'
    ? window.QZ_VERIFY_KEY
    : null;
  const result = externalVerify ? externalVerify(rawKey, PRODUCT_SKU) : verifyBuiltIn(rawKey, PRODUCT_SKU);
  return {
    ...result,
    message: REASON_MESSAGES[result.reason] || (result.valid ? REASON_MESSAGES.ok : '激活码无效'),
  };
}

let cachedState = null;

export function getLicenseState() {
  if (isBuiltInProEdition()) {
    return {
      isPro: true,
      builtInPro: true,
      sku: PRODUCT_SKU,
      keyId: 'PRO-OFFLINE',
      productName: '极速离线办公箱 · 离线专业版',
      isBundle: false,
    };
  }
  if (cachedState) return cachedState;

  try {
    const savedOff = localStorage.getItem(STORAGE_KEY_OFF);
    if (savedOff) {
      const r1 = verifyLicenseKey(savedOff);
      if (r1.valid) {
        cachedState = {
          isPro: true,
          builtInPro: false,
          sku: r1.sku,
          keyId: r1.keyId,
          productName: r1.productName,
          isBundle: r1.isBundle,
        };
        return cachedState;
      }
      // Remove tampered/invalid stored value
      localStorage.removeItem(STORAGE_KEY_OFF);
    }
    const savedAll = localStorage.getItem(STORAGE_KEY_ALL);
    if (savedAll) {
      const r2 = verifyLicenseKey(savedAll);
      if (r2.valid) {
        cachedState = {
          isPro: true,
          builtInPro: false,
          sku: r2.sku,
          keyId: r2.keyId,
          productName: r2.productName,
          isBundle: true,
        };
        return cachedState;
      }
      localStorage.removeItem(STORAGE_KEY_ALL);
    }
  } catch {
    // storage disabled
  }

  cachedState = {
    isPro: false,
    builtInPro: false,
    sku: null,
    keyId: null,
    productName: '免费体验版',
    isBundle: false,
  };
  return cachedState;
}

export function isProUnlocked() {
  return getLicenseState().isPro;
}

export function activateLicense(rawKey) {
  const res = verifyLicenseKey(rawKey);
  if (!res.valid) {
    return res;
  }
  try {
    const targetStorage = res.sku === 'ALL' ? STORAGE_KEY_ALL : STORAGE_KEY_OFF;
    localStorage.setItem(targetStorage, res.normalizedKey);
  } catch {
    // ignore storage errors
  }
  cachedState = {
    isPro: true,
    builtInPro: false,
    sku: res.sku,
    keyId: res.keyId,
    productName: res.productName,
    isBundle: res.isBundle,
  };
  // Optional lightweight funnel ping if hosted on QingZhou hub
  try {
    if (typeof window !== 'undefined' && typeof window.QZ_TRACK === 'function') {
      window.QZ_TRACK('license_activate', { sku: res.sku });
    }
  } catch {}
  return res;
}

export function deactivateLicense() {
  try {
    localStorage.removeItem(STORAGE_KEY_OFF);
    localStorage.removeItem(STORAGE_KEY_ALL);
  } catch {}
  cachedState = null;
}

export function checkBatchLimit(fileCount) {
  if (isProUnlocked()) return { allowed: true, limit: Infinity };
  if (fileCount <= FREE_BATCH_LIMIT) return { allowed: true, limit: FREE_BATCH_LIMIT };
  return {
    allowed: false,
    limit: FREE_BATCH_LIMIT,
    reason: `免费体验版每批最多处理 ${FREE_BATCH_LIMIT} 个文件（当前 ${fileCount} 个）。激活专业版即可解锁无限文件批量处理与完整 ZIP 导出！`,
  };
}

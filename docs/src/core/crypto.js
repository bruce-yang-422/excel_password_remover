/**
 * Pure JavaScript cryptographic primitives for offline OOXML & ZIP decryption.
 * Zero external dependencies; works identically in browsers, Web Workers, and Node.js.
 *
 * Implements:
 * - CRC-32 (IEEE 802.3)
 * - SHA-1, SHA-256, SHA-384, SHA-512
 * - HMAC-SHA1, PBKDF2-HMAC-SHA1
 * - AES-128 / AES-192 / AES-256 (ECB, CBC, CFB, WinZip CTR)
 */

// ---------------------------------------------------------------------------
// CRC-32
// ---------------------------------------------------------------------------

export const CRC32_TABLE = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
  let c = i;
  for (let k = 0; k < 8; k++) {
    c = (c & 1) !== 0 ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
  }
  CRC32_TABLE[i] = c >>> 0;
}

export function crc32(data, initial = 0) {
  let crc = (initial ^ 0xffffffff) >>> 0;
  for (let i = 0; i < data.length; i++) {
    crc = CRC32_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

// ---------------------------------------------------------------------------
// SHA-1
// ---------------------------------------------------------------------------

const SHA1_W = new Int32Array(80);

export function sha1(data) {
  const len = data.length;
  const bitLenHi = Math.floor(len / 0x20000000);
  const bitLenLo = (len << 3) >>> 0;
  const paddedLen = (((len + 9) + 63) & ~63);
  const buf = new Uint8Array(paddedLen);
  buf.set(data);
  buf[len] = 0x80;
  const view = new DataView(buf.buffer);
  view.setUint32(paddedLen - 8, bitLenHi, false);
  view.setUint32(paddedLen - 4, bitLenLo, false);

  let h0 = 0x67452301 | 0;
  let h1 = 0xefcdab89 | 0;
  let h2 = 0x98badcfe | 0;
  let h3 = 0x10325476 | 0;
  let h4 = 0xc3d2e1f0 | 0;

  const w = SHA1_W;
  for (let offset = 0; offset < paddedLen; offset += 64) {
    for (let i = 0; i < 16; i++) {
      w[i] = view.getInt32(offset + i * 4, false);
    }
    for (let i = 16; i < 80; i++) {
      const t = w[i - 3] ^ w[i - 8] ^ w[i - 14] ^ w[i - 16];
      w[i] = (t << 1) | (t >>> 31);
    }

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;

    for (let i = 0; i < 80; i++) {
      let f;
      let k;
      if (i < 20) {
        f = (b & c) | (~b & d);
        k = 0x5a827999 | 0;
      } else if (i < 40) {
        f = b ^ c ^ d;
        k = 0x6ed9eba1 | 0;
      } else if (i < 60) {
        f = (b & c) | (b & d) | (c & d);
        k = 0x8f1bbcdc | 0;
      } else {
        f = b ^ c ^ d;
        k = 0xca62c1d6 | 0;
      }
      const temp = (((a << 5) | (a >>> 27)) + f + e + k + w[i]) | 0;
      e = d;
      d = c;
      c = (b << 30) | (b >>> 2);
      b = a;
      a = temp;
    }

    h0 = (h0 + a) | 0;
    h1 = (h1 + b) | 0;
    h2 = (h2 + c) | 0;
    h3 = (h3 + d) | 0;
    h4 = (h4 + e) | 0;
  }

  const out = new Uint8Array(20);
  const outView = new DataView(out.buffer);
  outView.setInt32(0, h0, false);
  outView.setInt32(4, h1, false);
  outView.setInt32(8, h2, false);
  outView.setInt32(12, h3, false);
  outView.setInt32(16, h4, false);
  return out;
}

/**
 * Fast SHA-1 for fixed 24-byte input (4-byte LE counter + 20-byte hash) used in
 * 50,000-iteration Standard Encryption key derivation. Avoids per-iteration allocations.
 */
export function sha1IterateStandard(initial20, iterations) {
  const block = new Uint8Array(64);
  block.set(initial20, 4);
  block[24] = 0x80;
  // Length = 24 bytes = 192 bits
  block[63] = 192;
  const view = new DataView(block.buffer);
  const w = SHA1_W;

  for (let iter = 0; iter < iterations; iter++) {
    view.setUint32(0, iter, true);
    for (let i = 0; i < 16; i++) {
      w[i] = view.getInt32(i * 4, false);
    }
    for (let i = 16; i < 80; i++) {
      const t = w[i - 3] ^ w[i - 8] ^ w[i - 14] ^ w[i - 16];
      w[i] = (t << 1) | (t >>> 31);
    }

    let a = 0x67452301 | 0;
    let b = 0xefcdab89 | 0;
    let c = 0x98badcfe | 0;
    let d = 0x10325476 | 0;
    let e = 0xc3d2e1f0 | 0;

    for (let i = 0; i < 80; i++) {
      let f;
      let k;
      if (i < 20) {
        f = (b & c) | (~b & d);
        k = 0x5a827999 | 0;
      } else if (i < 40) {
        f = b ^ c ^ d;
        k = 0x6ed9eba1 | 0;
      } else if (i < 60) {
        f = (b & c) | (b & d) | (c & d);
        k = 0x8f1bbcdc | 0;
      } else {
        f = b ^ c ^ d;
        k = 0xca62c1d6 | 0;
      }
      const temp = (((a << 5) | (a >>> 27)) + f + e + k + w[i]) | 0;
      e = d;
      d = c;
      c = (b << 30) | (b >>> 2);
      b = a;
      a = temp;
    }

    view.setInt32(4, (0x67452301 + a) | 0, false);
    view.setInt32(8, (0xefcdab89 + b) | 0, false);
    view.setInt32(12, (0x98badcfe + c) | 0, false);
    view.setInt32(16, (0x10325476 + d) | 0, false);
    view.setInt32(20, (0xc3d2e1f0 + e) | 0, false);
  }

  return block.slice(4, 24);
}

// ---------------------------------------------------------------------------
// SHA-256
// ---------------------------------------------------------------------------

const SHA256_K = new Int32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

const SHA256_W = new Int32Array(64);

export function sha256(data) {
  const len = data.length;
  const bitLenHi = Math.floor(len / 0x20000000);
  const bitLenLo = (len << 3) >>> 0;
  const paddedLen = (((len + 9) + 63) & ~63);
  const buf = new Uint8Array(paddedLen);
  buf.set(data);
  buf[len] = 0x80;
  const view = new DataView(buf.buffer);
  view.setUint32(paddedLen - 8, bitLenHi, false);
  view.setUint32(paddedLen - 4, bitLenLo, false);

  let h0 = 0x6a09e667 | 0;
  let h1 = 0xbb67ae85 | 0;
  let h2 = 0x3c6ef372 | 0;
  let h3 = 0xa54ff53a | 0;
  let h4 = 0x510e527f | 0;
  let h5 = 0x9b05688c | 0;
  let h6 = 0x1f83d9ab | 0;
  let h7 = 0x5be0cd19 | 0;

  const w = SHA256_W;
  for (let offset = 0; offset < paddedLen; offset += 64) {
    for (let i = 0; i < 16; i++) {
      w[i] = view.getInt32(offset + i * 4, false);
    }
    for (let i = 16; i < 64; i++) {
      const w15 = w[i - 15];
      const s0 = ((w15 >>> 7) | (w15 << 25)) ^ ((w15 >>> 18) | (w15 << 14)) ^ (w15 >>> 3);
      const w2 = w[i - 2];
      const s1 = ((w2 >>> 17) | (w2 << 15)) ^ ((w2 >>> 19) | (w2 << 13)) ^ (w2 >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) | 0;
    }

    let a = h0, b = h1, c = h2, d = h3, e = h4, f = h5, g = h6, h = h7;
    for (let i = 0; i < 64; i++) {
      const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
      const ch = (e & f) ^ (~e & g);
      const t1 = (h + S1 + ch + SHA256_K[i] + w[i]) | 0;
      const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const t2 = (S0 + maj) | 0;

      h = g;
      g = f;
      f = e;
      e = (d + t1) | 0;
      d = c;
      c = b;
      b = a;
      a = (t1 + t2) | 0;
    }

    h0 = (h0 + a) | 0;
    h1 = (h1 + b) | 0;
    h2 = (h2 + c) | 0;
    h3 = (h3 + d) | 0;
    h4 = (h4 + e) | 0;
    h5 = (h5 + f) | 0;
    h6 = (h6 + g) | 0;
    h7 = (h7 + h) | 0;
  }

  const out = new Uint8Array(32);
  const outView = new DataView(out.buffer);
  outView.setInt32(0, h0, false);
  outView.setInt32(4, h1, false);
  outView.setInt32(8, h2, false);
  outView.setInt32(12, h3, false);
  outView.setInt32(16, h4, false);
  outView.setInt32(20, h5, false);
  outView.setInt32(24, h6, false);
  outView.setInt32(28, h7, false);
  return out;
}

export function sha256IterateAgile(initial32, iterations) {
  const block = new Uint8Array(64);
  block.set(initial32, 4);
  block[36] = 0x80;
  // Length = 36 bytes = 288 bits (0x0120)
  block[62] = 0x01;
  block[63] = 0x20;
  const view = new DataView(block.buffer);
  const w = SHA256_W;

  for (let iter = 0; iter < iterations; iter++) {
    view.setUint32(0, iter, true);
    for (let i = 0; i < 16; i++) {
      w[i] = view.getInt32(i * 4, false);
    }
    for (let i = 16; i < 64; i++) {
      const w15 = w[i - 15];
      const s0 = ((w15 >>> 7) | (w15 << 25)) ^ ((w15 >>> 18) | (w15 << 14)) ^ (w15 >>> 3);
      const w2 = w[i - 2];
      const s1 = ((w2 >>> 17) | (w2 << 15)) ^ ((w2 >>> 19) | (w2 << 13)) ^ (w2 >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) | 0;
    }

    let a = 0x6a09e667 | 0, b = 0xbb67ae85 | 0, c = 0x3c6ef372 | 0, d = 0xa54ff53a | 0;
    let e = 0x510e527f | 0, f = 0x9b05688c | 0, g = 0x1f83d9ab | 0, h = 0x5be0cd19 | 0;
    for (let i = 0; i < 64; i++) {
      const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
      const ch = (e & f) ^ (~e & g);
      const t1 = (h + S1 + ch + SHA256_K[i] + w[i]) | 0;
      const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const t2 = (S0 + maj) | 0;
      h = g; g = f; f = e; e = (d + t1) | 0;
      d = c; c = b; b = a; a = (t1 + t2) | 0;
    }

    view.setInt32(4, (0x6a09e667 + a) | 0, false);
    view.setInt32(8, (0xbb67ae85 + b) | 0, false);
    view.setInt32(12, (0x3c6ef372 + c) | 0, false);
    view.setInt32(16, (0xa54ff53a + d) | 0, false);
    view.setInt32(20, (0x510e527f + e) | 0, false);
    view.setInt32(24, (0x9b05688c + f) | 0, false);
    view.setInt32(28, (0x1f83d9ab + g) | 0, false);
    view.setInt32(32, (0x5be0cd19 + h) | 0, false);
  }

  return block.slice(4, 36);
}

// ---------------------------------------------------------------------------
// SHA-512 & SHA-384 (split 32-bit hi/lo arithmetic for maximum V8 speed)
// ---------------------------------------------------------------------------

const SHA512_K_HI = new Int32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
  0xca273ece, 0xd186b8c7, 0xeada7dd6, 0xf57d4f7f, 0x06f067aa, 0x0a637dc5, 0x113f9804, 0x1b710b35,
  0x28db77f5, 0x32caab7b, 0x3c9ebe0a, 0x431d67c4, 0x4cc5d4be, 0x597f299c, 0x5fcb6fab, 0x6c44198c,
]);

const SHA512_K_LO = new Int32Array([
  0xd728ae22, 0x23ef65cd, 0xec4d3b2f, 0x8189dbbc, 0xf348b538, 0xb605d019, 0xaf194f9b, 0xda6d8118,
  0xa3030242, 0x45706fbe, 0x4ee4b28c, 0xd5ffb4e2, 0xf27b896f, 0x3b1696b1, 0x25c71235, 0xcf692694,
  0x9ef14ad2, 0x384f25e3, 0x8b8cd5b5, 0x77ac9c65, 0x592b0275, 0x6ea6e483, 0xbd41fbd4, 0x831153b5,
  0xee66dfab, 0x2db43210, 0x98fb213f, 0xbeef0ee4, 0x3da88fc2, 0x930aa725, 0xe003826f, 0x0a0e6e70,
  0x46d22ffc, 0x5c26c926, 0x5ac42aed, 0x9d95b3df, 0x8baf63de, 0x3c77b2a8, 0x47edaee6, 0x1482353b,
  0x4cf10364, 0xbc423001, 0xd0f89791, 0x0654be30, 0xd6ef5218, 0x5565a910, 0x5771202a, 0x32bbd1b8,
  0xb8d2d0c8, 0x5141ab53, 0xdf8eeb99, 0xe19b48a8, 0xc5c95a63, 0xe3418acb, 0x7763e373, 0xd6b2b8a3,
  0x5defb2fc, 0x43172f60, 0xa1f0ab72, 0x1a6439ec, 0x23631e28, 0xde82bde9, 0xb2c67915, 0xe372532b,
  0xea26619c, 0x21c0c207, 0xcde0eb1e, 0xee6ed178, 0x72176fba, 0xa2c898a6, 0xbef90dae, 0x131c471b,
  0x23047d84, 0x40c72493, 0x15c9bebc, 0x9c100d4c, 0xcb3e42b6, 0xfc657e2a, 0x3ad6faec, 0x4a475817,
]);

const SHA512_IV_HI = new Int32Array([
  0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a,
  0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19,
]);
const SHA512_IV_LO = new Int32Array([
  0xf3bcc908, 0x84caa73b, 0xfe94f82b, 0x5f1d36f1,
  0xade682d1, 0x2b3e6c1f, 0xfb41bd6b, 0x137e2179,
]);

const SHA384_IV_HI = new Int32Array([
  0xcbbb9d5d, 0x629a292a, 0x9159015a, 0x152fecd8,
  0x67332667, 0x8eb44a87, 0xdb0c2e0d, 0x47b5481d,
]);
const SHA384_IV_LO = new Int32Array([
  0xc1059ed8, 0x367cd507, 0x3070dd17, 0xf70e5939,
  0xffc00b31, 0x68581511, 0x64f98fa7, 0xbefa4fa4,
]);

const SHA512_W_HI = new Int32Array(80);
const SHA512_W_LO = new Int32Array(80);

function sha512Compress(view, offset, hHi, hLo) {
  const wHi = SHA512_W_HI;
  const wLo = SHA512_W_LO;

  for (let i = 0; i < 16; i++) {
    wHi[i] = view.getInt32(offset + i * 8, false);
    wLo[i] = view.getInt32(offset + i * 8 + 4, false);
  }
  for (let i = 16; i < 80; i++) {
    // s0 = rotr(1) ^ rotr(8) ^ shr(7)
    const xh = wHi[i - 15], xl = wLo[i - 15];
    const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7);
    const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));

    // s1 = rotr(19) ^ rotr(61) ^ shr(6)
    const yh = wHi[i - 2], yl = wLo[i - 2];
    const s1h = ((yh >>> 19) | (yl << 13)) ^ ((yl >>> 29) | (yh << 3)) ^ (yh >>> 6);
    const s1l = ((yl >>> 19) | (yh << 13)) ^ ((yh >>> 29) | (yl << 3)) ^ ((yl >>> 6) | (yh << 26));

    // w[i] = w[i-16] + s0 + w[i-7] + s1
    const aL = wLo[i - 16] >>> 0, bL = s0l >>> 0, cL = wLo[i - 7] >>> 0, dL = s1l >>> 0;
    const sumL = aL + bL + cL + dL;
    const carry = Math.floor(sumL / 0x100000000);
    wLo[i] = sumL | 0;
    wHi[i] = (wHi[i - 16] + s0h + wHi[i - 7] + s1h + carry) | 0;
  }

  let ah = hHi[0], al = hLo[0];
  let bh = hHi[1], bl = hLo[1];
  let ch = hHi[2], cl = hLo[2];
  let dh = hHi[3], dl = hLo[3];
  let eh = hHi[4], el = hLo[4];
  let fh = hHi[5], fl = hLo[5];
  let gh = hHi[6], gl = hLo[6];
  let hh = hHi[7], hl = hLo[7];

  for (let i = 0; i < 80; i++) {
    // S1 = rotr(14) ^ rotr(18) ^ rotr(41)
    const S1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
    const S1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));

    const chh = (eh & fh) ^ (~eh & gh);
    const chl = (el & fl) ^ (~el & gl);

    const t1SumL = (hl >>> 0) + (S1l >>> 0) + (chl >>> 0) + (SHA512_K_LO[i] >>> 0) + (wLo[i] >>> 0);
    const t1Carry = Math.floor(t1SumL / 0x100000000);
    const t1l = t1SumL | 0;
    const t1h = (hh + S1h + chh + SHA512_K_HI[i] + wHi[i] + t1Carry) | 0;

    // S0 = rotr(28) ^ rotr(34) ^ rotr(39)
    const S0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
    const S0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));

    const majh = (ah & bh) ^ (ah & ch) ^ (bh & ch);
    const majl = (al & bl) ^ (al & cl) ^ (bl & cl);

    const t2SumL = (S0l >>> 0) + (majl >>> 0);
    const t2Carry = t2SumL >= 0x100000000 ? 1 : 0;
    const t2l = t2SumL | 0;
    const t2h = (S0h + majh + t2Carry) | 0;

    hh = gh; hl = gl;
    gh = fh; gl = fl;
    fh = eh; fl = el;

    const eSumL = (dl >>> 0) + (t1l >>> 0);
    el = eSumL | 0;
    eh = (dh + t1h + (eSumL >= 0x100000000 ? 1 : 0)) | 0;

    dh = ch; dl = cl;
    ch = bh; cl = bl;
    bh = ah; bl = al;

    const aSumL = (t1l >>> 0) + (t2l >>> 0);
    al = aSumL | 0;
    ah = (t1h + t2h + (aSumL >= 0x100000000 ? 1 : 0)) | 0;
  }

  let s;
  s = (hLo[0] >>> 0) + (al >>> 0); hLo[0] = s | 0; hHi[0] = (hHi[0] + ah + (s >= 0x100000000 ? 1 : 0)) | 0;
  s = (hLo[1] >>> 0) + (bl >>> 0); hLo[1] = s | 0; hHi[1] = (hHi[1] + bh + (s >= 0x100000000 ? 1 : 0)) | 0;
  s = (hLo[2] >>> 0) + (cl >>> 0); hLo[2] = s | 0; hHi[2] = (hHi[2] + ch + (s >= 0x100000000 ? 1 : 0)) | 0;
  s = (hLo[3] >>> 0) + (dl >>> 0); hLo[3] = s | 0; hHi[3] = (hHi[3] + dh + (s >= 0x100000000 ? 1 : 0)) | 0;
  s = (hLo[4] >>> 0) + (el >>> 0); hLo[4] = s | 0; hHi[4] = (hHi[4] + eh + (s >= 0x100000000 ? 1 : 0)) | 0;
  s = (hLo[5] >>> 0) + (fl >>> 0); hLo[5] = s | 0; hHi[5] = (hHi[5] + fh + (s >= 0x100000000 ? 1 : 0)) | 0;
  s = (hLo[6] >>> 0) + (gl >>> 0); hLo[6] = s | 0; hHi[6] = (hHi[6] + gh + (s >= 0x100000000 ? 1 : 0)) | 0;
  s = (hLo[7] >>> 0) + (hl >>> 0); hLo[7] = s | 0; hHi[7] = (hHi[7] + hh + (s >= 0x100000000 ? 1 : 0)) | 0;
}

function sha512Family(data, ivHi, ivLo, outBytes) {
  const len = data.length;
  const bitLenHi = Math.floor(len / 0x20000000);
  const bitLenLo = (len << 3) >>> 0;
  const paddedLen = (((len + 17) + 127) & ~127);
  const buf = new Uint8Array(paddedLen);
  buf.set(data);
  buf[len] = 0x80;
  const view = new DataView(buf.buffer);
  view.setUint32(paddedLen - 8, bitLenHi, false);
  view.setUint32(paddedLen - 4, bitLenLo, false);

  const hHi = new Int32Array(ivHi);
  const hLo = new Int32Array(ivLo);

  for (let offset = 0; offset < paddedLen; offset += 128) {
    sha512Compress(view, offset, hHi, hLo);
  }

  const out = new Uint8Array(outBytes);
  const outView = new DataView(out.buffer);
  const words = outBytes >>> 3;
  for (let i = 0; i < words; i++) {
    outView.setInt32(i * 8, hHi[i], false);
    outView.setInt32(i * 8 + 4, hLo[i], false);
  }
  return out;
}

export function sha512(data) {
  return sha512Family(data, SHA512_IV_HI, SHA512_IV_LO, 64);
}

export function sha384(data) {
  return sha512Family(data, SHA384_IV_HI, SHA384_IV_LO, 48);
}

export function sha512IterateAgile(initial, iterations, is384 = false) {
  const hashBytes = is384 ? 48 : 64;
  const ivHi = is384 ? SHA384_IV_HI : SHA512_IV_HI;
  const ivLo = is384 ? SHA384_IV_LO : SHA512_IV_LO;
  const block = new Uint8Array(128);
  block.set(initial, 4);
  block[4 + hashBytes] = 0x80;
  // Total input length = (4 + hashBytes) bytes -> bits
  const totalBits = (4 + hashBytes) * 8;
  const view = new DataView(block.buffer);
  view.setUint32(124, totalBits, false);

  const hHi = new Int32Array(8);
  const hLo = new Int32Array(8);
  const words = hashBytes >>> 3;

  for (let iter = 0; iter < iterations; iter++) {
    view.setUint32(0, iter, true);
    for (let i = 0; i < 8; i++) {
      hHi[i] = ivHi[i];
      hLo[i] = ivLo[i];
    }
    sha512Compress(view, 0, hHi, hLo);
    for (let i = 0; i < words; i++) {
      view.setInt32(4 + i * 8, hHi[i], false);
      view.setInt32(8 + i * 8, hLo[i], false);
    }
  }

  return block.slice(4, 4 + hashBytes);
}

export function getHashFunction(algorithm) {
  const normalized = String(algorithm || 'SHA1').toUpperCase().replace(/[^A-Z0-9]/g, '');
  switch (normalized) {
    case 'SHA1':
      return { hash: sha1, digestSize: 20, iterateAgile: sha1IterateStandard };
    case 'SHA256':
      return { hash: sha256, digestSize: 32, iterateAgile: sha256IterateAgile };
    case 'SHA384':
      return { hash: sha384, digestSize: 48, iterateAgile: (init, n) => sha512IterateAgile(init, n, true) };
    case 'SHA512':
      return { hash: sha512, digestSize: 64, iterateAgile: (init, n) => sha512IterateAgile(init, n, false) };
    default:
      throw new Error(`不支援的雜湊演算法：${algorithm}`);
  }
}

// ---------------------------------------------------------------------------
// HMAC-SHA1 & PBKDF2-HMAC-SHA1 (used by WinZip AES)
// ---------------------------------------------------------------------------

export function hmacSha1(key, message) {
  let k = key;
  if (k.length > 64) {
    k = sha1(k);
  }
  const ipad = new Uint8Array(64 + message.length);
  const opad = new Uint8Array(64 + 20);
  for (let i = 0; i < 64; i++) {
    const kb = i < k.length ? k[i] : 0;
    ipad[i] = kb ^ 0x36;
    opad[i] = kb ^ 0x5c;
  }
  ipad.set(message, 64);
  opad.set(sha1(ipad), 64);
  return sha1(opad);
}

export function pbkdf2Sha1(passwordBytes, salt, iterations, keyLen) {
  const blocks = Math.ceil(keyLen / 20);
  const out = new Uint8Array(blocks * 20);
  const saltBlock = new Uint8Array(salt.length + 4);
  saltBlock.set(salt, 0);
  const sbView = new DataView(saltBlock.buffer);

  // Precompute HMAC ipad/opad key blocks once
  let k = passwordBytes;
  if (k.length > 64) k = sha1(k);
  const ipadPrefix = new Uint8Array(64);
  const opadPrefix = new Uint8Array(64);
  for (let i = 0; i < 64; i++) {
    const kb = i < k.length ? k[i] : 0;
    ipadPrefix[i] = kb ^ 0x36;
    opadPrefix[i] = kb ^ 0x5c;
  }

  const innerBuf = new Uint8Array(64 + 20);
  innerBuf.set(ipadPrefix, 0);
  const outerBuf = new Uint8Array(64 + 20);
  outerBuf.set(opadPrefix, 0);

  for (let b = 1; b <= blocks; b++) {
    sbView.setUint32(salt.length, b, false);
    let u = hmacSha1(passwordBytes, saltBlock);
    const t = new Uint8Array(u);
    for (let iter = 1; iter < iterations; iter++) {
      innerBuf.set(u, 64);
      outerBuf.set(sha1(innerBuf), 64);
      u = sha1(outerBuf);
      for (let j = 0; j < 20; j++) {
        t[j] ^= u[j];
      }
    }
    out.set(t, (b - 1) * 20);
  }
  return out.subarray(0, keyLen);
}

// ---------------------------------------------------------------------------
// AES-128 / AES-192 / AES-256 (FIPS 197)
// ---------------------------------------------------------------------------

const AES_SBOX = new Uint8Array([
  0x63, 0x7c, 0x77, 0x7b, 0xf2, 0x6b, 0x6f, 0xc5, 0x30, 0x01, 0x67, 0x2b, 0xfe, 0xd7, 0xab, 0x76,
  0xca, 0x82, 0xc9, 0x7d, 0xfa, 0x59, 0x47, 0xf0, 0xad, 0xd4, 0xa2, 0xaf, 0x9c, 0xa4, 0x72, 0xc0,
  0xb7, 0xfd, 0x93, 0x26, 0x36, 0x3f, 0xf7, 0xcc, 0x34, 0xa5, 0xe5, 0xf1, 0x71, 0xd8, 0x31, 0x15,
  0x04, 0xc7, 0x23, 0xc3, 0x18, 0x96, 0x05, 0x9a, 0x07, 0x12, 0x80, 0xe2, 0xeb, 0x27, 0xb2, 0x75,
  0x09, 0x83, 0x2c, 0x1a, 0x1b, 0x6e, 0x5a, 0xa0, 0x52, 0x3b, 0xd6, 0xb3, 0x29, 0xe3, 0x2f, 0x84,
  0x53, 0xd1, 0x00, 0xed, 0x20, 0xfc, 0xb1, 0x5b, 0x6a, 0xcb, 0xbe, 0x39, 0x4a, 0x4c, 0x58, 0xcf,
  0xd0, 0xef, 0xaa, 0xfb, 0x43, 0x4d, 0x33, 0x85, 0x45, 0xf9, 0x02, 0x7f, 0x50, 0x3c, 0x9f, 0xa8,
  0x51, 0xa3, 0x40, 0x8f, 0x92, 0x9d, 0x38, 0xf5, 0xbc, 0xb6, 0xda, 0x21, 0x10, 0xff, 0xf3, 0xd2,
  0xcd, 0x0c, 0x13, 0xec, 0x5f, 0x97, 0x44, 0x17, 0xc4, 0xa7, 0x7e, 0x3d, 0x64, 0x5d, 0x19, 0x73,
  0x60, 0x81, 0x4f, 0xdc, 0x22, 0x2a, 0x90, 0x88, 0x46, 0xee, 0xb8, 0x14, 0xde, 0x5e, 0x0b, 0xdb,
  0xe0, 0x32, 0x3a, 0x0a, 0x49, 0x06, 0x24, 0x5c, 0xc2, 0xd3, 0xac, 0x62, 0x91, 0x95, 0xe4, 0x79,
  0xe7, 0xc8, 0x37, 0x6d, 0x8d, 0xd5, 0x4e, 0xa9, 0x6c, 0x56, 0xf4, 0xea, 0x65, 0x7a, 0xae, 0x08,
  0xba, 0x78, 0x25, 0x2e, 0x1c, 0xa6, 0xb4, 0xc6, 0xe8, 0xdd, 0x74, 0x1f, 0x4b, 0xbd, 0x8b, 0x8a,
  0x70, 0x3e, 0xb5, 0x66, 0x48, 0x03, 0xf6, 0x0e, 0x61, 0x35, 0x57, 0xb9, 0x86, 0xc1, 0x1d, 0x9e,
  0xe1, 0xf8, 0x98, 0x11, 0x69, 0xd9, 0x8e, 0x94, 0x9b, 0x1e, 0x87, 0xe9, 0xce, 0x55, 0x28, 0xdf,
  0x8c, 0xa1, 0x89, 0x0d, 0xbf, 0xe6, 0x42, 0x68, 0x41, 0x99, 0x2d, 0x0f, 0xb0, 0x54, 0xbb, 0x16,
]);

const AES_INV_SBOX = new Uint8Array(256);
for (let i = 0; i < 256; i++) {
  AES_INV_SBOX[AES_SBOX[i]] = i;
}

const AES_RCON = new Uint8Array([0x00, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80, 0x1b, 0x36]);

function xtime(x) {
  return ((x << 1) ^ ((x & 0x80) ? 0x1b : 0)) & 0xff;
}

function gfMul(a, b) {
  let p = 0;
  let aa = a;
  let bb = b;
  for (let i = 0; i < 8; i++) {
    if (bb & 1) p ^= aa;
    aa = xtime(aa);
    bb >>>= 1;
  }
  return p;
}

// Precompute 32-bit T-tables for fast encryption & decryption
const TE0 = new Uint32Array(256);
const TE1 = new Uint32Array(256);
const TE2 = new Uint32Array(256);
const TE3 = new Uint32Array(256);
const TD0 = new Uint32Array(256);
const TD1 = new Uint32Array(256);
const TD2 = new Uint32Array(256);
const TD3 = new Uint32Array(256);

for (let i = 0; i < 256; i++) {
  const s = AES_SBOX[i];
  const s2 = xtime(s);
  const s3 = s2 ^ s;
  const te = ((s2 << 24) | (s << 16) | (s << 8) | s3) >>> 0;
  TE0[i] = te;
  TE1[i] = ((te >>> 8) | (te << 24)) >>> 0;
  TE2[i] = ((te >>> 16) | (te << 16)) >>> 0;
  TE3[i] = ((te >>> 24) | (te << 8)) >>> 0;

  const is = AES_INV_SBOX[i];
  const td = (
    (gfMul(is, 0x0e) << 24) |
    (gfMul(is, 0x09) << 16) |
    (gfMul(is, 0x0d) << 8) |
    gfMul(is, 0x0b)
  ) >>> 0;
  TD0[i] = td;
  TD1[i] = ((td >>> 8) | (td << 24)) >>> 0;
  TD2[i] = ((td >>> 16) | (td << 16)) >>> 0;
  TD3[i] = ((td >>> 24) | (td << 8)) >>> 0;
}

export class AesCipher {
  constructor(key) {
    const keyLen = key.length;
    if (keyLen !== 16 && keyLen !== 24 && keyLen !== 32) {
      throw new Error(`不支援的 AES 金鑰長度：${keyLen * 8} bits`);
    }
    this.nk = keyLen >>> 2;
    this.nr = this.nk + 6;
    const totalWords = (this.nr + 1) * 4;
    const encKey = new Uint32Array(totalWords);

    for (let i = 0; i < this.nk; i++) {
      encKey[i] = (
        (key[i * 4] << 24) |
        (key[i * 4 + 1] << 16) |
        (key[i * 4 + 2] << 8) |
        key[i * 4 + 3]
      ) >>> 0;
    }

    for (let i = this.nk; i < totalWords; i++) {
      let temp = encKey[i - 1];
      if (i % this.nk === 0) {
        temp = (
          (AES_SBOX[(temp >>> 16) & 0xff] << 24) |
          (AES_SBOX[(temp >>> 8) & 0xff] << 16) |
          (AES_SBOX[temp & 0xff] << 8) |
          AES_SBOX[(temp >>> 24) & 0xff]
        ) >>> 0;
        temp = (temp ^ (AES_RCON[i / this.nk] << 24)) >>> 0;
      } else if (this.nk > 6 && i % this.nk === 4) {
        temp = (
          (AES_SBOX[(temp >>> 24) & 0xff] << 24) |
          (AES_SBOX[(temp >>> 16) & 0xff] << 16) |
          (AES_SBOX[(temp >>> 8) & 0xff] << 8) |
          AES_SBOX[temp & 0xff]
        ) >>> 0;
      }
      encKey[i] = (encKey[i - this.nk] ^ temp) >>> 0;
    }

    this.encKey = encKey;
    this.decKey = null;
  }

  _ensureDecKey() {
    if (this.decKey) return this.decKey;
    const nr = this.nr;
    const encKey = this.encKey;
    const decKey = new Uint32Array(encKey.length);

    // First and last round keys reversed directly
    for (let i = 0; i < 4; i++) {
      decKey[i] = encKey[nr * 4 + i];
      decKey[nr * 4 + i] = encKey[i];
    }
    // Middle round keys get InvMixColumns applied
    for (let r = 1; r < nr; r++) {
      const srcOffset = (nr - r) * 4;
      const dstOffset = r * 4;
      for (let i = 0; i < 4; i++) {
        const w = encKey[srcOffset + i];
        decKey[dstOffset + i] = (
          TD0[AES_SBOX[(w >>> 24) & 0xff]] ^
          TD1[AES_SBOX[(w >>> 16) & 0xff]] ^
          TD2[AES_SBOX[(w >>> 8) & 0xff]] ^
          TD3[AES_SBOX[w & 0xff]]
        ) >>> 0;
      }
    }
    this.decKey = decKey;
    return decKey;
  }

  encryptBlock(input, inOffset, output, outOffset) {
    const rk = this.encKey;
    const nr = this.nr;
    let s0 = (((input[inOffset] << 24) | (input[inOffset + 1] << 16) | (input[inOffset + 2] << 8) | input[inOffset + 3]) ^ rk[0]) >>> 0;
    let s1 = (((input[inOffset + 4] << 24) | (input[inOffset + 5] << 16) | (input[inOffset + 6] << 8) | input[inOffset + 7]) ^ rk[1]) >>> 0;
    let s2 = (((input[inOffset + 8] << 24) | (input[inOffset + 9] << 16) | (input[inOffset + 10] << 8) | input[inOffset + 11]) ^ rk[2]) >>> 0;
    let s3 = (((input[inOffset + 12] << 24) | (input[inOffset + 13] << 16) | (input[inOffset + 14] << 8) | input[inOffset + 15]) ^ rk[3]) >>> 0;

    let k = 4;
    for (let r = 1; r < nr; r++) {
      const t0 = (TE0[(s0 >>> 24) & 0xff] ^ TE1[(s1 >>> 16) & 0xff] ^ TE2[(s2 >>> 8) & 0xff] ^ TE3[s3 & 0xff] ^ rk[k]) >>> 0;
      const t1 = (TE0[(s1 >>> 24) & 0xff] ^ TE1[(s2 >>> 16) & 0xff] ^ TE2[(s3 >>> 8) & 0xff] ^ TE3[s0 & 0xff] ^ rk[k + 1]) >>> 0;
      const t2 = (TE0[(s2 >>> 24) & 0xff] ^ TE1[(s3 >>> 16) & 0xff] ^ TE2[(s0 >>> 8) & 0xff] ^ TE3[s1 & 0xff] ^ rk[k + 2]) >>> 0;
      const t3 = (TE0[(s3 >>> 24) & 0xff] ^ TE1[(s0 >>> 16) & 0xff] ^ TE2[(s1 >>> 8) & 0xff] ^ TE3[s2 & 0xff] ^ rk[k + 3]) >>> 0;
      s0 = t0; s1 = t1; s2 = t2; s3 = t3;
      k += 4;
    }

    const r0 = (((AES_SBOX[(s0 >>> 24) & 0xff] << 24) | (AES_SBOX[(s1 >>> 16) & 0xff] << 16) | (AES_SBOX[(s2 >>> 8) & 0xff] << 8) | AES_SBOX[s3 & 0xff]) ^ rk[k]) >>> 0;
    const r1 = (((AES_SBOX[(s1 >>> 24) & 0xff] << 24) | (AES_SBOX[(s2 >>> 16) & 0xff] << 16) | (AES_SBOX[(s3 >>> 8) & 0xff] << 8) | AES_SBOX[s0 & 0xff]) ^ rk[k + 1]) >>> 0;
    const r2 = (((AES_SBOX[(s2 >>> 24) & 0xff] << 24) | (AES_SBOX[(s3 >>> 16) & 0xff] << 16) | (AES_SBOX[(s0 >>> 8) & 0xff] << 8) | AES_SBOX[s1 & 0xff]) ^ rk[k + 2]) >>> 0;
    const r3 = (((AES_SBOX[(s3 >>> 24) & 0xff] << 24) | (AES_SBOX[(s0 >>> 16) & 0xff] << 16) | (AES_SBOX[(s1 >>> 8) & 0xff] << 8) | AES_SBOX[s2 & 0xff]) ^ rk[k + 3]) >>> 0;

    output[outOffset] = (r0 >>> 24) & 0xff;
    output[outOffset + 1] = (r0 >>> 16) & 0xff;
    output[outOffset + 2] = (r0 >>> 8) & 0xff;
    output[outOffset + 3] = r0 & 0xff;
    output[outOffset + 4] = (r1 >>> 24) & 0xff;
    output[outOffset + 5] = (r1 >>> 16) & 0xff;
    output[outOffset + 6] = (r1 >>> 8) & 0xff;
    output[outOffset + 7] = r1 & 0xff;
    output[outOffset + 8] = (r2 >>> 24) & 0xff;
    output[outOffset + 9] = (r2 >>> 16) & 0xff;
    output[outOffset + 10] = (r2 >>> 8) & 0xff;
    output[outOffset + 11] = r2 & 0xff;
    output[outOffset + 12] = (r3 >>> 24) & 0xff;
    output[outOffset + 13] = (r3 >>> 16) & 0xff;
    output[outOffset + 14] = (r3 >>> 8) & 0xff;
    output[outOffset + 15] = r3 & 0xff;
  }

  decryptBlock(input, inOffset, output, outOffset) {
    const rk = this._ensureDecKey();
    const nr = this.nr;
    let s0 = (((input[inOffset] << 24) | (input[inOffset + 1] << 16) | (input[inOffset + 2] << 8) | input[inOffset + 3]) ^ rk[0]) >>> 0;
    let s1 = (((input[inOffset + 4] << 24) | (input[inOffset + 5] << 16) | (input[inOffset + 6] << 8) | input[inOffset + 7]) ^ rk[1]) >>> 0;
    let s2 = (((input[inOffset + 8] << 24) | (input[inOffset + 9] << 16) | (input[inOffset + 10] << 8) | input[inOffset + 11]) ^ rk[2]) >>> 0;
    let s3 = (((input[inOffset + 12] << 24) | (input[inOffset + 13] << 16) | (input[inOffset + 14] << 8) | input[inOffset + 15]) ^ rk[3]) >>> 0;

    let k = 4;
    for (let r = 1; r < nr; r++) {
      const t0 = (TD0[(s0 >>> 24) & 0xff] ^ TD1[(s3 >>> 16) & 0xff] ^ TD2[(s2 >>> 8) & 0xff] ^ TD3[s1 & 0xff] ^ rk[k]) >>> 0;
      const t1 = (TD0[(s1 >>> 24) & 0xff] ^ TD1[(s0 >>> 16) & 0xff] ^ TD2[(s3 >>> 8) & 0xff] ^ TD3[s2 & 0xff] ^ rk[k + 1]) >>> 0;
      const t2 = (TD0[(s2 >>> 24) & 0xff] ^ TD1[(s1 >>> 16) & 0xff] ^ TD2[(s0 >>> 8) & 0xff] ^ TD3[s3 & 0xff] ^ rk[k + 2]) >>> 0;
      const t3 = (TD0[(s3 >>> 24) & 0xff] ^ TD1[(s2 >>> 16) & 0xff] ^ TD2[(s1 >>> 8) & 0xff] ^ TD3[s0 & 0xff] ^ rk[k + 3]) >>> 0;
      s0 = t0; s1 = t1; s2 = t2; s3 = t3;
      k += 4;
    }

    const r0 = (((AES_INV_SBOX[(s0 >>> 24) & 0xff] << 24) | (AES_INV_SBOX[(s3 >>> 16) & 0xff] << 16) | (AES_INV_SBOX[(s2 >>> 8) & 0xff] << 8) | AES_INV_SBOX[s1 & 0xff]) ^ rk[k]) >>> 0;
    const r1 = (((AES_INV_SBOX[(s1 >>> 24) & 0xff] << 24) | (AES_INV_SBOX[(s0 >>> 16) & 0xff] << 16) | (AES_INV_SBOX[(s3 >>> 8) & 0xff] << 8) | AES_INV_SBOX[s2 & 0xff]) ^ rk[k + 1]) >>> 0;
    const r2 = (((AES_INV_SBOX[(s2 >>> 24) & 0xff] << 24) | (AES_INV_SBOX[(s1 >>> 16) & 0xff] << 16) | (AES_INV_SBOX[(s0 >>> 8) & 0xff] << 8) | AES_INV_SBOX[s3 & 0xff]) ^ rk[k + 2]) >>> 0;
    const r3 = (((AES_INV_SBOX[(s3 >>> 24) & 0xff] << 24) | (AES_INV_SBOX[(s2 >>> 16) & 0xff] << 16) | (AES_INV_SBOX[(s1 >>> 8) & 0xff] << 8) | AES_INV_SBOX[s0 & 0xff]) ^ rk[k + 3]) >>> 0;

    output[outOffset] = (r0 >>> 24) & 0xff;
    output[outOffset + 1] = (r0 >>> 16) & 0xff;
    output[outOffset + 2] = (r0 >>> 8) & 0xff;
    output[outOffset + 3] = r0 & 0xff;
    output[outOffset + 4] = (r1 >>> 24) & 0xff;
    output[outOffset + 5] = (r1 >>> 16) & 0xff;
    output[outOffset + 6] = (r1 >>> 8) & 0xff;
    output[outOffset + 7] = r1 & 0xff;
    output[outOffset + 8] = (r2 >>> 24) & 0xff;
    output[outOffset + 9] = (r2 >>> 16) & 0xff;
    output[outOffset + 10] = (r2 >>> 8) & 0xff;
    output[outOffset + 11] = r2 & 0xff;
    output[outOffset + 12] = (r3 >>> 24) & 0xff;
    output[outOffset + 13] = (r3 >>> 16) & 0xff;
    output[outOffset + 14] = (r3 >>> 8) & 0xff;
    output[outOffset + 15] = r3 & 0xff;
  }

  decryptEcb(data) {
    if (data.length % 16 !== 0) {
      throw new Error('AES-ECB 解密資料長度不是 16 的倍數');
    }
    const out = new Uint8Array(data.length);
    for (let offset = 0; offset < data.length; offset += 16) {
      this.decryptBlock(data, offset, out, offset);
    }
    return out;
  }

  decryptCbc(data, iv) {
    if (data.length % 16 !== 0) {
      throw new Error('AES-CBC 解密資料長度不是 16 的倍數');
    }
    const out = new Uint8Array(data.length);
    let prev = iv;
    let prevOffset = 0;
    for (let offset = 0; offset < data.length; offset += 16) {
      this.decryptBlock(data, offset, out, offset);
      for (let j = 0; j < 16; j++) {
        out[offset + j] ^= prev[prevOffset + j];
      }
      prev = data;
      prevOffset = offset;
    }
    return out;
  }

  decryptCfb(data, iv) {
    const out = new Uint8Array(data.length);
    const feedback = new Uint8Array(16);
    feedback.set(iv.subarray(0, 16));
    const keystream = new Uint8Array(16);
    for (let offset = 0; offset < data.length; offset += 16) {
      this.encryptBlock(feedback, 0, keystream, 0);
      const chunkLen = Math.min(16, data.length - offset);
      for (let j = 0; j < chunkLen; j++) {
        const c = data[offset + j];
        out[offset + j] = c ^ keystream[j];
        feedback[j] = c;
      }
    }
    return out;
  }

  /**
   * WinZip AES-CTR mode: little-endian 128-bit counter starting at 1.
   */
  decryptWinZipCtr(data) {
    const out = new Uint8Array(data.length);
    const counter = new Uint8Array(16);
    const keystream = new Uint8Array(16);
    let blockCount = 1;
    for (let offset = 0; offset < data.length; offset += 16) {
      // Write little-endian counter
      let c = blockCount;
      for (let i = 0; i < 8; i++) {
        counter[i] = c & 0xff;
        c = Math.floor(c / 256);
      }
      this.encryptBlock(counter, 0, keystream, 0);
      const chunkLen = Math.min(16, data.length - offset);
      for (let j = 0; j < chunkLen; j++) {
        out[offset + j] = data[offset + j] ^ keystream[j];
      }
      blockCount++;
    }
    return out;
  }
}

export function encodeUtf16Le(str) {
  const out = new Uint8Array(str.length * 2);
  for (let i = 0; i < str.length; i++) {
    const code = str.charCodeAt(i);
    out[i * 2] = code & 0xff;
    out[i * 2 + 1] = (code >>> 8) & 0xff;
  }
  return out;
}

export function concatBytes(...arrays) {
  let total = 0;
  for (const arr of arrays) total += arr.length;
  const out = new Uint8Array(total);
  let offset = 0;
  for (const arr of arrays) {
    out.set(arr, offset);
    offset += arr.length;
  }
  return out;
}

export function bytesEqual(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) {
    diff |= a[i] ^ b[i];
  }
  return diff === 0;
}

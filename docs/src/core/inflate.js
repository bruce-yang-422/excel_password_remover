/**
 * Pure JavaScript RFC 1951 raw DEFLATE Inflate implementation.
 * Fast, synchronous, zero dependencies, and validates stream structure strictly
 * (important for rejecting ZipCrypto false-positive passwords).
 */

const LEN_BASE = new Uint16Array([
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
  35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258,
]);
const LEN_EXTRA = new Uint8Array([
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
  3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
]);
const DIST_BASE = new Uint16Array([
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
  257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577,
]);
const DIST_EXTRA = new Uint8Array([
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
  7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
]);
const CL_ORDER = new Uint8Array([
  16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15,
]);

function buildHuffmanTable(lengths, numSyms) {
  let maxBits = 0;
  const counts = new Uint16Array(16);
  for (let i = 0; i < numSyms; i++) {
    const len = lengths[i];
    if (len > 15) throw new Error('DEFLATE 編碼長度無效');
    counts[len]++;
    if (len > maxBits) maxBits = len;
  }

  if (maxBits === 0) {
    return { maxBits: 1, table: new Int32Array(2).fill(-1) };
  }

  // Validate Huffman tree isn't oversubscribed
  let left = 1;
  for (let bits = 1; bits <= maxBits; bits++) {
    left <<= 1;
    left -= counts[bits];
    if (left < 0) {
      throw new Error('DEFLATE Huffman 樹無效');
    }
  }

  const nextCode = new Uint16Array(16);
  let code = 0;
  for (let bits = 1; bits <= maxBits; bits++) {
    code = (code + counts[bits - 1]) << 1;
    nextCode[bits] = code;
  }

  const size = 1 << maxBits;
  const table = new Int32Array(size).fill(-1);

  for (let sym = 0; sym < numSyms; sym++) {
    const len = lengths[sym];
    if (len === 0) continue;
    let c = nextCode[len]++;
    // Reverse bits of c of length len
    let rev = 0;
    for (let b = 0; b < len; b++) {
      rev = (rev << 1) | (c & 1);
      c >>>= 1;
    }
    const entry = (sym << 4) | len;
    const step = 1 << len;
    for (let idx = rev; idx < size; idx += step) {
      table[idx] = entry;
    }
  }

  return { maxBits, table };
}

// Prebuild fixed Huffman tables (RFC 1951 section 3.2.6)
const FIXED_LIT_LENGTHS = new Uint8Array(288);
FIXED_LIT_LENGTHS.fill(8, 0, 144);
FIXED_LIT_LENGTHS.fill(9, 144, 256);
FIXED_LIT_LENGTHS.fill(7, 256, 280);
FIXED_LIT_LENGTHS.fill(8, 280, 288);
const FIXED_LIT_TABLE = buildHuffmanTable(FIXED_LIT_LENGTHS, 288);

const FIXED_DIST_LENGTHS = new Uint8Array(32).fill(5);
const FIXED_DIST_TABLE = buildHuffmanTable(FIXED_DIST_LENGTHS, 32);

export function inflateRaw(input, expectedSize = null) {
  let bytePos = 0;
  let bitBuf = 0;
  let bitCount = 0;
  const inLen = input.length;

  let outCap = expectedSize && expectedSize > 0 ? expectedSize : Math.max(4096, inLen * 3);
  let out = new Uint8Array(outCap);
  let outPos = 0;

  const ensureOut = (extra) => {
    if (outPos + extra <= outCap) return;
    let newCap = outCap;
    while (newCap < outPos + extra) {
      newCap = Math.max(newCap * 2, outPos + extra);
    }
    const next = new Uint8Array(newCap);
    next.set(out.subarray(0, outPos));
    out = next;
    outCap = newCap;
  };

  const ensureBits = (n) => {
    while (bitCount < n) {
      if (bytePos >= inLen) {
        throw new Error('DEFLATE 資料意外截斷');
      }
      bitBuf |= input[bytePos++] << bitCount;
      bitCount += 8;
    }
  };

  const readBits = (n) => {
    if (n === 0) return 0;
    ensureBits(n);
    const val = bitBuf & ((1 << n) - 1);
    bitBuf >>>= n;
    bitCount -= n;
    return val;
  };

  const decodeSym = (huff) => {
    while (bitCount < huff.maxBits && bytePos < inLen) {
      bitBuf |= input[bytePos++] << bitCount;
      bitCount += 8;
    }
    const mask = (1 << huff.maxBits) - 1;
    const entry = huff.table[bitBuf & mask];
    if (entry === -1) {
      throw new Error('DEFLATE 出現無效的 Huffman 符號');
    }
    const len = entry & 0x0f;
    if (len > bitCount) {
      throw new Error('DEFLATE 位元串意外結束');
    }
    bitBuf >>>= len;
    bitCount -= len;
    return entry >>> 4;
  };

  let bfinal = 0;
  while (!bfinal) {
    bfinal = readBits(1);
    const btype = readBits(2);

    if (btype === 0) {
      // Uncompressed stored block
      bitBuf = 0;
      bitCount = 0;
      if (bytePos + 4 > inLen) {
        throw new Error('DEFLATE 未壓縮區塊標頭不完整');
      }
      const len = input[bytePos] | (input[bytePos + 1] << 8);
      const nlen = input[bytePos + 2] | (input[bytePos + 3] << 8);
      bytePos += 4;
      if ((len ^ 0xffff) !== nlen) {
        throw new Error('DEFLATE 未壓縮區塊長度校驗失敗');
      }
      if (bytePos + len > inLen) {
        throw new Error('DEFLATE 未壓縮區塊資料截斷');
      }
      ensureOut(len);
      out.set(input.subarray(bytePos, bytePos + len), outPos);
      outPos += len;
      bytePos += len;
    } else if (btype === 1 || btype === 2) {
      let litTable;
      let distTable;
      if (btype === 1) {
        litTable = FIXED_LIT_TABLE;
        distTable = FIXED_DIST_TABLE;
      } else {
        const hlit = readBits(5) + 257;
        const hdist = readBits(5) + 1;
        const hclen = readBits(4) + 4;
        if (hlit > 286 || hdist > 30) {
          throw new Error('DEFLATE 動態標頭參數超出範圍');
        }
        const clLengths = new Uint8Array(19);
        for (let i = 0; i < hclen; i++) {
          clLengths[CL_ORDER[i]] = readBits(3);
        }
        const clTable = buildHuffmanTable(clLengths, 19);
        const total = hlit + hdist;
        const lengths = new Uint8Array(total);
        let idx = 0;
        while (idx < total) {
          const sym = decodeSym(clTable);
          if (sym < 16) {
            lengths[idx++] = sym;
          } else if (sym === 16) {
            if (idx === 0) throw new Error('DEFLATE 重複碼無前值');
            const rep = readBits(2) + 3;
            const prev = lengths[idx - 1];
            if (idx + rep > total) throw new Error('DEFLATE 編碼長度溢位');
            lengths.fill(prev, idx, idx + rep);
            idx += rep;
          } else if (sym === 17) {
            const rep = readBits(3) + 3;
            if (idx + rep > total) throw new Error('DEFLATE 編碼長度溢位');
            idx += rep;
          } else if (sym === 18) {
            const rep = readBits(7) + 11;
            if (idx + rep > total) throw new Error('DEFLATE 編碼長度溢位');
            idx += rep;
          } else {
            throw new Error('DEFLATE 未知的長度編碼符號');
          }
        }
        litTable = buildHuffmanTable(lengths, hlit);
        distTable = buildHuffmanTable(lengths.subarray(hlit), hdist);
      }

      while (true) {
        const sym = decodeSym(litTable);
        if (sym < 256) {
          ensureOut(1);
          out[outPos++] = sym;
        } else if (sym === 256) {
          break;
        } else {
          const lenIdx = sym - 257;
          if (lenIdx >= 29) {
            throw new Error('DEFLATE 長度符號超出範圍');
          }
          const length = LEN_BASE[lenIdx] + readBits(LEN_EXTRA[lenIdx]);
          const distSym = decodeSym(distTable);
          if (distSym >= 30) {
            throw new Error('DEFLATE 距離符號超出範圍');
          }
          const dist = DIST_BASE[distSym] + readBits(DIST_EXTRA[distSym]);
          if (dist > outPos) {
            throw new Error('DEFLATE 回溯距離超過已解壓資料');
          }
          ensureOut(length);
          let src = outPos - dist;
          for (let i = 0; i < length; i++) {
            out[outPos++] = out[src++];
          }
        }
      }
    } else {
      throw new Error('DEFLATE 區塊類型無效');
    }
  }

  return out.subarray(0, outPos);
}

/**
 * Minimal OLE2 / Compound File Binary Format (MS-CFB) reader.
 * Supports CFBF v3 (512-byte sectors) and v4 (4096-byte sectors),
 * including DIFAT chains, FAT, MiniFAT, and MiniStream.
 */

const CFBF_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const ENDOFCHAIN = 0xfffffffe;
const FREESECT = 0xffffffff;
const MAXREGSECT = 0xfffffffa;

export function isCfbfHeader(bytes) {
  if (!bytes || bytes.length < 8) return false;
  for (let i = 0; i < 8; i++) {
    if (bytes[i] !== CFBF_SIGNATURE[i]) return false;
  }
  return true;
}

export function readCfbfStreams(bytes) {
  if (!isCfbfHeader(bytes) || bytes.length < 512) {
    throw new Error('非有效的 OLE2 複合檔案格式');
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const majorVersion = view.getUint16(26, true);
  const byteOrder = view.getUint16(28, true);
  if (byteOrder !== 0xfffe) {
    throw new Error('OLE2 位元組順序無效');
  }

  const sectorShift = view.getUint16(30, true);
  const miniSectorShift = view.getUint16(32, true);
  const sectorSize = 1 << sectorShift;
  const miniSectorSize = 1 << miniSectorShift;
  if ((sectorSize !== 512 && sectorSize !== 4096) || miniSectorSize !== 64) {
    throw new Error('不支援的 OLE2 磁區大小');
  }

  const totalFatSectors = view.getUint32(44, true);
  const firstDirSector = view.getUint32(48, true);
  const miniStreamCutoff = view.getUint32(56, true);
  const firstMiniFatSector = view.getUint32(60, true);
  const totalMiniFatSectors = view.getUint32(64, true);
  const firstDifatSector = view.getUint32(68, true);
  const totalDifatSectors = view.getUint32(72, true);

  const sectorOffset = (sector) => (sector + 1) * sectorSize;
  const maxSectors = Math.floor(bytes.length / sectorSize);

  const readSector = (sector) => {
    const start = sectorOffset(sector);
    if (start < 0 || start >= bytes.length) {
      throw new Error('OLE2 磁區超出檔案範圍（檔案可能損壞）');
    }
    const end = Math.min(start + sectorSize, bytes.length);
    if (end - start === sectorSize) {
      return bytes.subarray(start, end);
    }
    const padded = new Uint8Array(sectorSize);
    padded.set(bytes.subarray(start, end));
    return padded;
  };

  // 1. Collect FAT sector indices from header DIFAT (109 entries) + extra DIFAT sectors
  const fatSectors = [];
  for (let i = 0; i < 109 && fatSectors.length < totalFatSectors; i++) {
    const sect = view.getUint32(76 + i * 4, true);
    if (sect <= MAXREGSECT) {
      fatSectors.push(sect);
    }
  }

  let difatSect = firstDifatSector;
  let difatCount = 0;
  const difatEntriesPerSector = (sectorSize >>> 2) - 1;
  while (
    difatSect <= MAXREGSECT &&
    difatCount < totalDifatSectors &&
    fatSectors.length < totalFatSectors
  ) {
    const secBytes = readSector(difatSect);
    const secView = new DataView(secBytes.buffer, secBytes.byteOffset, secBytes.byteLength);
    for (let i = 0; i < difatEntriesPerSector && fatSectors.length < totalFatSectors; i++) {
      const sect = secView.getUint32(i * 4, true);
      if (sect <= MAXREGSECT) {
        fatSectors.push(sect);
      }
    }
    difatSect = secView.getUint32(difatEntriesPerSector * 4, true);
    difatCount++;
  }

  // 2. Build FAT table
  const entriesPerSector = sectorSize >>> 2;
  const fat = new Uint32Array(fatSectors.length * entriesPerSector);
  for (let f = 0; f < fatSectors.length; f++) {
    const secBytes = readSector(fatSectors[f]);
    const secView = new DataView(secBytes.buffer, secBytes.byteOffset, secBytes.byteLength);
    const base = f * entriesPerSector;
    for (let i = 0; i < entriesPerSector; i++) {
      fat[base + i] = secView.getUint32(i * 4, true);
    }
  }

  const readChain = (startSector, expectedSize = null) => {
    if (startSector === ENDOFCHAIN || startSector === FREESECT) {
      return new Uint8Array(0);
    }
    const sectors = [];
    const visited = new Set();
    let curr = startSector;
    while (curr !== ENDOFCHAIN && curr !== FREESECT) {
      if (curr > MAXREGSECT || curr >= fat.length || curr >= maxSectors) {
        throw new Error('OLE2 FAT 鏈結無效（檔案可能損壞）');
      }
      if (visited.has(curr)) {
        throw new Error('OLE2 FAT 偵測到循環鏈結');
      }
      visited.add(curr);
      sectors.push(curr);
      curr = fat[curr];
    }

    const totalLen = expectedSize !== null ? expectedSize : sectors.length * sectorSize;
    const out = new Uint8Array(totalLen);
    let offset = 0;
    for (const sect of sectors) {
      if (offset >= totalLen) break;
      const chunk = readSector(sect);
      const copyLen = Math.min(sectorSize, totalLen - offset);
      out.set(chunk.subarray(0, copyLen), offset);
      offset += copyLen;
    }
    return out;
  };

  // 3. Parse directory entries
  const dirBytes = readChain(firstDirSector);
  const dirView = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
  const entryCount = Math.floor(dirBytes.length / 128);
  const entries = [];

  for (let i = 0; i < entryCount; i++) {
    const base = i * 128;
    const nameLen = dirView.getUint16(base + 64, true);
    const objectType = dirBytes[base + 66];
    if (objectType === 0) continue; // unallocated

    let name = '';
    const charBytes = Math.max(0, Math.min(64, nameLen) - 2);
    for (let c = 0; c < charBytes; c += 2) {
      name += String.fromCharCode(dirView.getUint16(base + c, true));
    }

    const startSector = dirView.getUint32(base + 116, true);
    const sizeLo = dirView.getUint32(base + 120, true);
    const sizeHi = majorVersion >= 4 ? dirView.getUint32(base + 124, true) : 0;
    const streamSize = sizeHi * 0x100000000 + sizeLo;

    entries.push({ name, objectType, startSector, streamSize });
  }

  const rootEntry = entries.find((e) => e.objectType === 5);
  let miniFat = null;
  let miniStream = null;

  const ensureMiniStream = () => {
    if (miniStream !== null) return;
    if (!rootEntry || firstMiniFatSector === ENDOFCHAIN || totalMiniFatSectors === 0) {
      miniFat = new Uint32Array(0);
      miniStream = new Uint8Array(0);
      return;
    }
    const miniFatBytes = readChain(firstMiniFatSector);
    const mfView = new DataView(miniFatBytes.buffer, miniFatBytes.byteOffset, miniFatBytes.byteLength);
    miniFat = new Uint32Array(miniFatBytes.length >>> 2);
    for (let i = 0; i < miniFat.length; i++) {
      miniFat[i] = mfView.getUint32(i * 4, true);
    }
    miniStream = readChain(rootEntry.startSector, rootEntry.streamSize);
  };

  const readMiniChain = (startSector, expectedSize) => {
    ensureMiniStream();
    if (startSector === ENDOFCHAIN || startSector === FREESECT || expectedSize === 0) {
      return new Uint8Array(0);
    }
    const out = new Uint8Array(expectedSize);
    const visited = new Set();
    let curr = startSector;
    let offset = 0;
    while (curr !== ENDOFCHAIN && curr !== FREESECT && offset < expectedSize) {
      if (curr > MAXREGSECT || curr >= miniFat.length) {
        throw new Error('OLE2 MiniFAT 鏈結無效（檔案可能損壞）');
      }
      if (visited.has(curr)) {
        throw new Error('OLE2 MiniFAT 偵測到循環鏈結');
      }
      visited.add(curr);
      const start = curr * miniSectorSize;
      const copyLen = Math.min(miniSectorSize, expectedSize - offset, miniStream.length - start);
      if (copyLen <= 0) break;
      out.set(miniStream.subarray(start, start + copyLen), offset);
      offset += copyLen;
      curr = miniFat[curr];
    }
    return out;
  };

  const streams = new Map();
  for (const entry of entries) {
    if (entry.objectType !== 2) continue; // stream only
    const key = entry.name;
    streams.set(key, () => {
      if (entry.streamSize < miniStreamCutoff && rootEntry) {
        return readMiniChain(entry.startSector, entry.streamSize);
      }
      return readChain(entry.startSector, entry.streamSize);
    });
  }

  return {
    has(name) {
      return streams.has(name);
    },
    get(name) {
      const loader = streams.get(name);
      return loader ? loader() : null;
    },
    names() {
      return Array.from(streams.keys());
    },
  };
}

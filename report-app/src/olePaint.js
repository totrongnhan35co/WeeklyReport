'use strict';

/**
 * Tao file OLE2 Compound Document (.bin) cho Paint.Picture (PBrush)
 * de nhung vao .docx dang <w:object> (double-click trong Word se mo bang MS Paint).
 */

const SECTOR_SIZE = 512;
const MINI_SECTOR_SIZE = 64;
const MINI_CUTOFF = 4096;
const FREESECT = 0xFFFFFFFF;
const ENDOFCHAIN = 0xFFFFFFFE;
const FATSECT = 0xFFFFFFFD;

// CLSID cua Paint.Picture (PBrush): {0003000A-0000-0000-C000-000000000046}
const PBRUSH_CLSID = Buffer.from([
  0x0A, 0x00, 0x03, 0x00, 0x00, 0x00, 0x00, 0x00,
  0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
]);

function buildOleStream() {
  const b = Buffer.alloc(20, 0);
  b.writeUInt32LE(0x02000001, 0); // Version 2.0, OLE stream
  return b;
}

function ansiStr(s) {
  const buf = Buffer.from(s + '\0', 'ascii');
  const out = Buffer.alloc(4 + buf.length);
  out.writeUInt32LE(buf.length, 0);
  buf.copy(out, 4);
  return out;
}

function buildCompObjStream() {
  const hdr = Buffer.alloc(28, 0);
  hdr.writeUInt16LE(0x0001, 0);
  hdr.writeUInt16LE(0xFFFE, 2);
  hdr.writeUInt32LE(0x00000A03, 4); // Windows 3.1/NT
  hdr.writeUInt32LE(0xFFFFFFFF, 8);
  PBRUSH_CLSID.copy(hdr, 12);

  const userType = ansiStr('Bitmap Image');
  const clipFmt = Buffer.alloc(8);
  clipFmt.writeInt32LE(-1, 0); // standard clipboard format
  clipFmt.writeUInt32LE(8, 4); // CF_DIB
  const progId = ansiStr('Paint.Picture');

  const unicodeMarker = Buffer.from([0x71, 0xB2, 0x39, 0xF4, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
  return Buffer.concat([hdr, userType, clipFmt, progId, unicodeMarker]);
}

function padTo(buf, align) {
  const rem = buf.length % align;
  if (rem === 0) return buf;
  return Buffer.concat([buf, Buffer.alloc(align - rem, 0)]);
}

function writeDirEntry(buf, offset, opts) {
  const nameBuf = Buffer.from(opts.name, 'utf16le');
  nameBuf.copy(buf, offset, 0, Math.min(nameBuf.length, 62));
  buf.writeUInt16LE(opts.name === '' ? 0 : Math.min(nameBuf.length + 2, 64), offset + 64);
  buf.writeUInt8(opts.type, offset + 66); // 5=Root, 2=Stream
  buf.writeUInt8(1, offset + 67); // black
  buf.writeUInt32LE(opts.left ?? FREESECT, offset + 68);
  buf.writeUInt32LE(opts.right ?? FREESECT, offset + 72);
  buf.writeUInt32LE(opts.child ?? FREESECT, offset + 76);
  if (opts.clsid) opts.clsid.copy(buf, offset + 80);
  buf.writeUInt32LE(opts.startSector ?? ENDOFCHAIN, offset + 116);
  buf.writeUInt32LE(opts.size ?? 0, offset + 120);
}

/**
 * Dong goi du lieu BMP thanh OLE2 Compound Document cho Paint.Picture.
 * @param {Buffer} bmpBuffer
 * @returns {Buffer}
 */
function buildPaintOleBin(bmpBuffer) {
  const oleData = buildOleStream();
  const compObjData = buildCompObjStream();
  const contentsData = Buffer.isBuffer(bmpBuffer) ? bmpBuffer : Buffer.from(bmpBuffer);

  // Small streams (< 4096) go into MiniStream; CONTENTS (>= 4096 or padded) goes into regular sectors
  // Neu CONTENTS < 4096, van cho vao MiniStream cho dung chuan MS-CFB
  const streams = [
    { name: '\x01Ole', data: oleData },
    { name: '\x01CompObj', data: compObjData },
    { name: 'CONTENTS', data: contentsData },
  ];

  const miniChunks = [];
  const miniFat = [];
  const regularChunks = [];
  const fat = [];

  function allocRegular(buf) {
    if (!buf.length) return { start: ENDOFCHAIN, size: 0 };
    const padded = padTo(buf, SECTOR_SIZE);
    const count = padded.length / SECTOR_SIZE;
    const start = regularChunks.length;
    for (let i = 0; i < count; i++) {
      regularChunks.push(padded.subarray(i * SECTOR_SIZE, (i + 1) * SECTOR_SIZE));
      fat.push(i === count - 1 ? ENDOFCHAIN : start + i + 1);
    }
    return { start, size: buf.length };
  }

  function allocMini(buf) {
    if (!buf.length) return { start: ENDOFCHAIN, size: 0 };
    const padded = padTo(buf, MINI_SECTOR_SIZE);
    const count = padded.length / MINI_SECTOR_SIZE;
    const start = miniChunks.length;
    for (let i = 0; i < count; i++) {
      miniChunks.push(padded.subarray(i * MINI_SECTOR_SIZE, (i + 1) * MINI_SECTOR_SIZE));
      miniFat.push(i === count - 1 ? ENDOFCHAIN : start + i + 1);
    }
    return { start, size: buf.length };
  }

  for (const s of streams) {
    if (s.data.length < MINI_CUTOFF) {
      s.loc = allocMini(s.data);
    } else {
      s.loc = allocRegular(s.data);
    }
  }

  // MiniStream container & MiniFAT sectors
  const miniStreamBuf = miniChunks.length ? Buffer.concat(miniChunks) : Buffer.alloc(0);
  const miniStreamLoc = allocRegular(miniStreamBuf);

  let miniFatStart = ENDOFCHAIN;
  let miniFatSectorsCount = 0;
  if (miniFat.length) {
    const mfBuf = Buffer.alloc(Math.ceil((miniFat.length * 4) / SECTOR_SIZE) * SECTOR_SIZE, 0xFF);
    miniFat.forEach((v, idx) => mfBuf.writeUInt32LE(v >>> 0, idx * 4));
    const mfLoc = allocRegular(mfBuf);
    miniFatStart = mfLoc.start;
    miniFatSectorsCount = mfBuf.length / SECTOR_SIZE;
  }

  // Directory sector (1 sector = 4 entries: Root, \x01Ole, \x01CompObj, CONTENTS)
  const dirBuf = Buffer.alloc(SECTOR_SIZE, 0);
  // Tree order: Root -> child=1 (\x01CompObj), left=2 (\x01Ole)? Standard UTF-16 length/lex compare:
  // "\x01Ole" (len 4) < "\x01CompObj" (len 8) < "CONTENTS" (len 8, 'C' > 1)
  // Balanced BST: root child = 2 (\x01CompObj), left = 1 (\x01Ole), right = 3 (CONTENTS)
  writeDirEntry(dirBuf, 0, {
    name: 'Root Entry',
    type: 5,
    child: 2,
    clsid: PBRUSH_CLSID,
    startSector: miniStreamLoc.start,
    size: miniStreamLoc.size,
  });
  writeDirEntry(dirBuf, 128, {
    name: '\x01Ole',
    type: 2,
    startSector: streams[0].loc.start,
    size: streams[0].loc.size,
  });
  writeDirEntry(dirBuf, 256, {
    name: '\x01CompObj',
    type: 2,
    left: 1,
    right: 3,
    startSector: streams[1].loc.start,
    size: streams[1].loc.size,
  });
  writeDirEntry(dirBuf, 384, {
    name: 'CONTENTS',
    type: 2,
    startSector: streams[2].loc.start,
    size: streams[2].loc.size,
  });

  const dirStart = regularChunks.length;
  regularChunks.push(dirBuf);
  fat.push(ENDOFCHAIN);

  // Compute FAT sectors needed (128 entries per 512B sector)
  let fatSectorsCount = Math.ceil(fat.length / 128);
  while (Math.ceil((fat.length + fatSectorsCount) / 128) > fatSectorsCount) {
    fatSectorsCount++;
  }
  const fatStart = regularChunks.length;
  for (let i = 0; i < fatSectorsCount; i++) {
    fat.push(FATSECT);
  }
  const fatBuf = Buffer.alloc(fatSectorsCount * SECTOR_SIZE, 0xFF);
  fat.forEach((v, idx) => fatBuf.writeUInt32LE(v >>> 0, idx * 4));
  for (let i = 0; i < fatSectorsCount; i++) {
    regularChunks.push(fatBuf.subarray(i * SECTOR_SIZE, (i + 1) * SECTOR_SIZE));
  }

  // Header (512 bytes)
  const header = Buffer.alloc(SECTOR_SIZE, 0);
  Buffer.from([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]).copy(header, 0);
  header.writeUInt16LE(0x003E, 24);
  header.writeUInt16LE(0x0003, 26);
  header.writeUInt16LE(0xFFFE, 28);
  header.writeUInt16LE(9, 30); // sector shift 512
  header.writeUInt16LE(6, 32); // mini sector shift 64
  header.writeUInt32LE(fatSectorsCount, 44);
  header.writeUInt32LE(dirStart, 48);
  header.writeUInt32LE(MINI_CUTOFF, 56);
  header.writeUInt32LE(miniFatStart, 60);
  header.writeUInt32LE(miniFatSectorsCount, 64);
  header.writeUInt32LE(ENDOFCHAIN, 68); // no DIFAT
  header.writeUInt32LE(0, 72);
  for (let i = 0; i < 109; i++) {
    header.writeUInt32LE(i < fatSectorsCount ? (fatStart + i) : FREESECT, 76 + i * 4);
  }

  return Buffer.concat([header, ...regularChunks]);
}

module.exports = { buildPaintOleBin };

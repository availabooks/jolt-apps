// @ts-check

/**
 * A small .zip writer and reader, for the CSV export, and gzip for .sql.gz files. Installed JOLT apps
 * can't import libraries, and a zip is simple: each file's header and data, then a directory of them. Files are compressed with the
 * browser's own deflate (CompressionStream) where there is one, and stored as they are otherwise.
 * No Office calls.
 */

/** @type {Uint32Array | null} */
let crcTable = null;

/** The CRC-32 a zip records for each file. @param {Uint8Array} data */
export function crc32(data) {
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      crcTable[n] = c >>> 0;
    }
  }
  let crc = 0xffffffff;
  for (let i = 0; i < data.length; i++) crc = crcTable[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

/** Run bytes through a CompressionStream or DecompressionStream. @param {Uint8Array} data @param {TransformStream} stream */
async function through(data, stream) {
  return new Uint8Array(await new Response(new Blob([data]).stream().pipeThrough(stream)).arrayBuffer());
}

/** @param {Date} d */
function dosTime(d) {
  return {
    time: (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2),
    date: ((Math.max(1980, d.getFullYear()) - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate(),
  };
}

/**
 * A .zip of the files, as a Blob.
 * @param {{ name: string, data: Uint8Array | string }[]} files
 * @param {Date} [when]
 */
export async function makeZip(files, when = new Date()) {
  const enc = new TextEncoder();
  const { time, date } = dosTime(when);
  const canDeflate = typeof CompressionStream !== "undefined";
  /** @type {Uint8Array[]} */
  const parts = [];
  /** @type {Uint8Array[]} */
  const central = [];
  let offset = 0;
  for (const f of files) {
    const data = typeof f.data === "string" ? enc.encode(f.data) : f.data;
    const name = enc.encode(f.name);
    let method = 0;
    let body = data;
    if (canDeflate && data.length > 64) {
      try {
        const packed = await through(data, new CompressionStream("deflate-raw"));
        if (packed.length < data.length) {
          method = 8;
          body = packed;
        }
      } catch {
        // No raw deflate here: store it.
      }
    }
    const crc = crc32(data);
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true);
    local.setUint16(6, 0x0800, true); // UTF-8 names
    local.setUint16(8, method, true);
    local.setUint16(10, time, true);
    local.setUint16(12, date, true);
    local.setUint32(14, crc, true);
    local.setUint32(18, body.length, true);
    local.setUint32(22, data.length, true);
    local.setUint16(26, name.length, true);
    local.setUint16(28, 0, true);
    parts.push(new Uint8Array(local.buffer), name, body);
    const dir = new DataView(new ArrayBuffer(46));
    dir.setUint32(0, 0x02014b50, true);
    dir.setUint16(4, 20, true);
    dir.setUint16(6, 20, true);
    dir.setUint16(8, 0x0800, true);
    dir.setUint16(10, method, true);
    dir.setUint16(12, time, true);
    dir.setUint16(14, date, true);
    dir.setUint32(16, crc, true);
    dir.setUint32(20, body.length, true);
    dir.setUint32(24, data.length, true);
    dir.setUint16(28, name.length, true);
    dir.setUint32(42, offset, true);
    central.push(new Uint8Array(dir.buffer), name);
    offset += 30 + name.length + body.length;
  }
  const size = central.reduce((n, p) => n + p.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, files.length, true);
  end.setUint16(10, files.length, true);
  end.setUint32(12, size, true);
  end.setUint32(16, offset, true);
  return new Blob([...parts, ...central, new Uint8Array(end.buffer)], { type: "application/zip" });
}

/**
 * The files in a .zip, from its directory at the end. Folders are skipped. Throws an Error with a message
 * for the user if it isn't a zip, or uses compression this browser can't undo.
 * @param {ArrayBuffer} buffer
 * @returns {Promise<{ name: string, data: Uint8Array }[]>}
 */
export async function readZip(buffer) {
  const view = new DataView(buffer);
  const bytes = new Uint8Array(buffer);
  let end = -1;
  for (let i = buffer.byteLength - 22; i >= Math.max(0, buffer.byteLength - 22 - 65535); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      end = i;
      break;
    }
  }
  if (end < 0) throw new Error("That file isn't a .zip, or it's damaged.");
  const count = view.getUint16(end + 10, true);
  let at = view.getUint32(end + 16, true);
  const dec = new TextDecoder();
  const out = [];
  for (let n = 0; n < count; n++) {
    if (view.getUint32(at, true) !== 0x02014b50) throw new Error("The .zip's list of files is damaged.");
    const method = view.getUint16(at + 10, true);
    const size = view.getUint32(at + 20, true);
    const nameLength = view.getUint16(at + 28, true);
    const extraLength = view.getUint16(at + 30, true);
    const commentLength = view.getUint16(at + 32, true);
    const local = view.getUint32(at + 42, true);
    const name = dec.decode(bytes.subarray(at + 46, at + 46 + nameLength));
    at += 46 + nameLength + extraLength + commentLength;
    if (name.endsWith("/")) continue;
    const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
    const body = bytes.subarray(start, start + size);
    if (method === 0) out.push({ name, data: body });
    else if (method === 8) {
      if (typeof DecompressionStream === "undefined") throw new Error("This version of Excel can't unpack compressed .zip files. Unzip it, and choose the files inside instead.");
      out.push({ name, data: await through(body, new DecompressionStream("deflate-raw")) });
    } else throw new Error(`${name} in the .zip is compressed in a way that can't be read here. Unzip it, and choose the files inside instead.`);
  }
  return out;
}

/** Gzip compression, as .gz files use. Throws if this browser has no CompressionStream. @param {Uint8Array | string} data */
export async function gzip(data) {
  if (typeof CompressionStream === "undefined") throw new Error("This version of Excel can't compress files. Download the .sql file instead.");
  return through(typeof data === "string" ? new TextEncoder().encode(data) : data, new CompressionStream("gzip"));
}

/** Undo gzip compression. @param {Uint8Array} data */
export async function gunzip(data) {
  if (typeof DecompressionStream === "undefined") throw new Error("This version of Excel can't unpack .gz files. Unpack it first, and load the .sql file inside.");
  return through(data, new DecompressionStream("gzip"));
}

/** Does this start like a gzip file? @param {Uint8Array} data */
export const isGzip = (data) => data[0] === 0x1f && data[1] === 0x8b;

/** Does this start like a .zip file? @param {Uint8Array} data */
export const isZip = (data) => data[0] === 0x50 && data[1] === 0x4b && data[2] === 0x03 && data[3] === 0x04;

/** Is this a tar archive (like a database snapshot, once unzipped)? @param {Uint8Array} data */
export const isTar = (data) => new TextDecoder().decode(data.subarray(257, 262)) === "ustar";

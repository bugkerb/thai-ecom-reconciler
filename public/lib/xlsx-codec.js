/**
 * Zero-dependency pure-JS ZIP & OOXML (.xlsx) Reader + Multi-Sheet Writer.
 * Works identically in Node.js, modern browsers, and offline file:// HTML bundles.
 */

const textEncoder = new TextEncoder();
const textDecoder = new TextDecoder('utf-8');

// Precompute CRC32 table
const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[i] = c >>> 0;
  }
  return table;
})();

export function crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

// ============================================================================
// Pure-JS RFC 1951 Inflate (STORE + Fixed Huffman + Dynamic Huffman)
// ============================================================================

const LEN_BASE = [
  3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
  35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258
];
const LEN_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
  3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0
];
const DIST_BASE = [
  1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
  257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577
];
const DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
  7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13
];
const CL_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

function buildHuffmanTable(lengths) {
  const maxBits = Math.max(1, ...lengths);
  const blCount = new Int32Array(maxBits + 1);
  for (let i = 0; i < lengths.length; i++) {
    if (lengths[i] > 0) blCount[lengths[i]]++;
  }
  const nextCode = new Int32Array(maxBits + 1);
  let code = 0;
  for (let bits = 1; bits <= maxBits; bits++) {
    code = (code + blCount[bits - 1]) << 1;
    nextCode[bits] = code;
  }
  // Map (len << 16) | reversedCode -> symbol, or fast lookup by bit length
  const byLen = Array.from({ length: maxBits + 1 }, () => new Map());
  for (let sym = 0; sym < lengths.length; sym++) {
    const len = lengths[sym];
    if (len > 0) {
      const c = nextCode[len]++;
      byLen[len].set(c, sym);
    }
  }
  return { maxBits, byLen };
}

const FIXED_LIT_TABLE = (() => {
  const lens = new Array(288);
  for (let i = 0; i <= 143; i++) lens[i] = 8;
  for (let i = 144; i <= 255; i++) lens[i] = 9;
  for (let i = 256; i <= 279; i++) lens[i] = 7;
  for (let i = 280; i <= 287; i++) lens[i] = 8;
  return buildHuffmanTable(lens);
})();

const FIXED_DIST_TABLE = (() => {
  const lens = new Array(32).fill(5);
  return buildHuffmanTable(lens);
})();

export function inflateRaw(src) {
  let bytePos = 0;
  let bitBuf = 0;
  let bitLen = 0;
  const out = [];

  function needBits(n) {
    while (bitLen < n) {
      if (bytePos >= src.length) throw new Error('Unexpected end of deflate stream');
      bitBuf |= src[bytePos++] << bitLen;
      bitLen += 8;
    }
  }

  function readBits(n) {
    if (n === 0) return 0;
    needBits(n);
    const val = bitBuf & ((1 << n) - 1);
    bitBuf >>>= n;
    bitLen -= n;
    return val;
  }

  function alignToByte() {
    const skip = bitLen & 7;
    bitBuf >>>= skip;
    bitLen -= skip;
    // Rewind unread whole bytes in bitBuf
    const unreadBytes = bitLen >> 3;
    bytePos -= unreadBytes;
    bitBuf = 0;
    bitLen = 0;
  }

  function decodeSymbol(table) {
    let code = 0;
    for (let len = 1; len <= table.maxBits; len++) {
      code = (code << 1) | readBits(1);
      const sym = table.byLen[len].get(code);
      if (sym !== undefined) return sym;
    }
    throw new Error('Invalid Huffman code in deflate stream');
  }

  let bfinal = 0;
  do {
    bfinal = readBits(1);
    const btype = readBits(2);
    if (btype === 0) {
      alignToByte();
      const len = src[bytePos] | (src[bytePos + 1] << 8);
      const nlen = src[bytePos + 2] | (src[bytePos + 3] << 8);
      bytePos += 4;
      if ((len ^ 0xffff) !== nlen) throw new Error('Invalid stored block length');
      for (let i = 0; i < len; i++) {
        out.push(src[bytePos++]);
      }
    } else if (btype === 1 || btype === 2) {
      let litTable = FIXED_LIT_TABLE;
      let distTable = FIXED_DIST_TABLE;
      if (btype === 2) {
        const hlit = readBits(5) + 257;
        const hdist = readBits(5) + 1;
        const hclen = readBits(4) + 4;
        const clLens = new Array(19).fill(0);
        for (let i = 0; i < hclen; i++) {
          clLens[CL_ORDER[i]] = readBits(3);
        }
        const clTable = buildHuffmanTable(clLens);
        const total = hlit + hdist;
        const lengths = new Array(total).fill(0);
        let idx = 0;
        while (idx < total) {
          const sym = decodeSymbol(clTable);
          if (sym < 16) {
            lengths[idx++] = sym;
          } else if (sym === 16) {
            const rep = 3 + readBits(2);
            const prev = idx > 0 ? lengths[idx - 1] : 0;
            for (let r = 0; r < rep && idx < total; r++) lengths[idx++] = prev;
          } else if (sym === 17) {
            const rep = 3 + readBits(3);
            for (let r = 0; r < rep && idx < total; r++) lengths[idx++] = 0;
          } else if (sym === 18) {
            const rep = 11 + readBits(7);
            for (let r = 0; r < rep && idx < total; r++) lengths[idx++] = 0;
          }
        }
        litTable = buildHuffmanTable(lengths.slice(0, hlit));
        distTable = buildHuffmanTable(lengths.slice(hlit));
      }

      while (true) {
        const sym = decodeSymbol(litTable);
        if (sym < 256) {
          out.push(sym);
        } else if (sym === 256) {
          break;
        } else {
          const lenIdx = sym - 257;
          const length = LEN_BASE[lenIdx] + readBits(LEN_EXTRA[lenIdx]);
          const distSym = decodeSymbol(distTable);
          const dist = DIST_BASE[distSym] + readBits(DIST_EXTRA[distSym]);
          for (let i = 0; i < length; i++) {
            out.push(out[out.length - dist]);
          }
        }
      }
    } else {
      throw new Error(`Unsupported deflate block type: ${btype}`);
    }
  } while (!bfinal);

  return new Uint8Array(out);
}

// ============================================================================
// ZIP Reader & Writer (STORE)
// ============================================================================

function readU16LE(buf, off) {
  return buf[off] | (buf[off + 1] << 8);
}

function readU32LE(buf, off) {
  return (buf[off] | (buf[off + 1] << 8) | (buf[off + 2] << 16) | (buf[off + 3] << 24)) >>> 0;
}

function writeU16LE(arr, val) {
  arr.push(val & 0xff, (val >>> 8) & 0xff);
}

function writeU32LE(arr, val) {
  arr.push(val & 0xff, (val >>> 8) & 0xff, (val >>> 16) & 0xff, (val >>> 24) & 0xff);
}

export function unzipEntries(zipBytes) {
  const bytes = zipBytes instanceof Uint8Array ? zipBytes : new Uint8Array(zipBytes);
  // Find End of Central Directory (PK\x05\x06)
  let eocdOffset = -1;
  const minOffset = Math.max(0, bytes.length - 65557);
  for (let i = bytes.length - 22; i >= minOffset; i--) {
    if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset === -1) {
    throw new Error('Invalid ZIP/XLSX archive: EOCD not found');
  }

  const totalEntries = readU16LE(bytes, eocdOffset + 10);
  const cdOffset = readU32LE(bytes, eocdOffset + 16);
  const entries = new Map();

  let ptr = cdOffset;
  for (let i = 0; i < totalEntries; i++) {
    if (readU32LE(bytes, ptr) !== 0x02014b50) {
      throw new Error('Invalid Central Directory signature in ZIP');
    }
    const method = readU16LE(bytes, ptr + 10);
    const compressedSize = readU32LE(bytes, ptr + 20);
    const nameLen = readU16LE(bytes, ptr + 28);
    const extraLen = readU16LE(bytes, ptr + 30);
    const commentLen = readU16LE(bytes, ptr + 32);
    const localHeaderOffset = readU32LE(bytes, ptr + 42);
    const name = textDecoder.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
    ptr += 46 + nameLen + extraLen + commentLen;

    if (name.endsWith('/')) continue;

    if (readU32LE(bytes, localHeaderOffset) !== 0x04034b50) {
      throw new Error(`Invalid Local File Header for ${name}`);
    }
    const lhNameLen = readU16LE(bytes, localHeaderOffset + 26);
    const lhExtraLen = readU16LE(bytes, localHeaderOffset + 28);
    const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
    const raw = bytes.subarray(dataStart, dataStart + compressedSize);

    if (method === 0) {
      entries.set(name, new Uint8Array(raw));
    } else if (method === 8) {
      entries.set(name, inflateRaw(raw));
    } else {
      throw new Error(`Unsupported ZIP compression method ${method} for ${name}`);
    }
  }
  return entries;
}

export function createZip(files) {
  // files: Array<{ name: string, data: Uint8Array | string }>
  const localParts = [];
  const cdParts = [];
  let offset = 0;

  for (const file of files) {
    const nameBytes = textEncoder.encode(file.name);
    const dataBytes = typeof file.data === 'string' ? textEncoder.encode(file.data) : new Uint8Array(file.data);
    const crc = crc32(dataBytes);

    const lh = [];
    writeU32LE(lh, 0x04034b50); // signature
    writeU16LE(lh, 20);         // version needed
    writeU16LE(lh, 0x0800);     // UTF-8 filename flag
    writeU16LE(lh, 0);          // STORE
    writeU16LE(lh, 0);          // mod time
    writeU16LE(lh, 0x5421);     // mod date
    writeU32LE(lh, crc);
    writeU32LE(lh, dataBytes.length);
    writeU32LE(lh, dataBytes.length);
    writeU16LE(lh, nameBytes.length);
    writeU16LE(lh, 0);          // extra len

    const lhBytes = new Uint8Array(lh);
    localParts.push(lhBytes, nameBytes, dataBytes);

    const cd = [];
    writeU32LE(cd, 0x02014b50); // CD signature
    writeU16LE(cd, 20);         // version made by
    writeU16LE(cd, 20);         // version needed
    writeU16LE(cd, 0x0800);     // UTF-8 flag
    writeU16LE(cd, 0);          // STORE
    writeU16LE(cd, 0);          // mod time
    writeU16LE(cd, 0x5421);     // mod date
    writeU32LE(cd, crc);
    writeU32LE(cd, dataBytes.length);
    writeU32LE(cd, dataBytes.length);
    writeU16LE(cd, nameBytes.length);
    writeU16LE(cd, 0);          // extra len
    writeU16LE(cd, 0);          // comment len
    writeU16LE(cd, 0);          // disk start
    writeU16LE(cd, 0);          // int attrs
    writeU32LE(cd, 0);          // ext attrs
    writeU32LE(cd, offset);     // local header offset

    cdParts.push(new Uint8Array(cd), nameBytes);
    offset += lhBytes.length + nameBytes.length + dataBytes.length;
  }

  let cdSize = 0;
  for (const p of cdParts) cdSize += p.length;

  const eocd = [];
  writeU32LE(eocd, 0x06054b50);
  writeU16LE(eocd, 0);
  writeU16LE(eocd, 0);
  writeU16LE(eocd, files.length);
  writeU16LE(eocd, files.length);
  writeU32LE(eocd, cdSize);
  writeU32LE(eocd, offset);
  writeU16LE(eocd, 0);

  const allParts = [...localParts, ...cdParts, new Uint8Array(eocd)];
  const totalLen = allParts.reduce((acc, p) => acc + p.length, 0);
  const out = new Uint8Array(totalLen);
  let pos = 0;
  for (const p of allParts) {
    out.set(p, pos);
    pos += p.length;
  }
  return out;
}

// ============================================================================
// Minimal XML Helpers & OOXML (.xlsx) Reader + Writer
// ============================================================================

function decodeXmlEntities(str) {
  if (!str) return '';
  return str
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function escapeXml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function colLettersToIndex(letters) {
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function indexToColLetters(index) {
  let s = '';
  let n = index + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function parseSharedStrings(xmlText) {
  const strings = [];
  if (!xmlText) return strings;
  const siRegex = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = siRegex.exec(xmlText)) !== null) {
    const siContent = m[1];
    const tRegex = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let combined = '';
    let tm;
    while ((tm = tRegex.exec(siContent)) !== null) {
      combined += decodeXmlEntities(tm[1]);
    }
    strings.push(combined);
  }
  return strings;
}

function parseAttr(tagAttrs, name) {
  const re = new RegExp(`\\b${name}=["']([^"']*)["']`);
  const m = re.exec(tagAttrs);
  return m ? decodeXmlEntities(m[1]) : '';
}

function parseWorksheetRows(sheetXml, sharedStrings) {
  const rows = [];
  const rowRegex = /<row\b[^>]*>([\s\S]*?)<\/row>/g;
  let rm;
  while ((rm = rowRegex.exec(sheetXml)) !== null) {
    const rowContent = rm[1];
    const rowArr = [];
    const cellRegex = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let cm;
    let sequentialCol = 0;
    while ((cm = cellRegex.exec(rowContent)) !== null) {
      const attrs = cm[1] || '';
      const body = cm[2] || '';
      const ref = parseAttr(attrs, 'r');
      const colMatch = /^([A-Z]+)\d+$/i.exec(ref);
      const colIdx = colMatch ? colLettersToIndex(colMatch[1].toUpperCase()) : sequentialCol;
      sequentialCol = colIdx + 1;

      const cellType = parseAttr(attrs, 't');
      let value = '';
      if (cellType === 'inlineStr') {
        const tRegex = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
        let tm;
        while ((tm = tRegex.exec(body)) !== null) {
          value += decodeXmlEntities(tm[1]);
        }
      } else {
        const vMatch = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(body);
        const rawVal = vMatch ? decodeXmlEntities(vMatch[1]) : '';
        if (cellType === 's') {
          const idx = parseInt(rawVal, 10);
          value = Number.isFinite(idx) && sharedStrings[idx] !== undefined ? sharedStrings[idx] : '';
        } else if (cellType === 'b') {
          value = rawVal === '1' ? 'TRUE' : 'FALSE';
        } else {
          value = rawVal;
        }
      }

      while (rowArr.length <= colIdx) rowArr.push('');
      rowArr[colIdx] = value;
    }
    if (rowArr.some((cell) => String(cell).trim() !== '')) {
      rows.push(rowArr);
    }
  }
  return rows;
}

/**
 * Parse an .xlsx ArrayBuffer / Uint8Array into { sheets: Array<{ name, rows }> }.
 */
export function parseXlsxBuffer(buffer) {
  const entries = unzipEntries(buffer);
  const ssBytes = entries.get('xl/sharedStrings.xml');
  const sharedStrings = ssBytes ? parseSharedStrings(textDecoder.decode(ssBytes)) : [];

  const wbBytes = entries.get('xl/workbook.xml');
  const relsBytes = entries.get('xl/_rels/workbook.xml.rels');

  const sheetMeta = [];
  if (wbBytes && relsBytes) {
    const wbXml = textDecoder.decode(wbBytes);
    const relsXml = textDecoder.decode(relsBytes);
    const relMap = new Map();
    const relRe = /<Relationship\b([^>]*)\/?>/g;
    let rm;
    while ((rm = relRe.exec(relsXml)) !== null) {
      const id = parseAttr(rm[1], 'Id');
      const target = parseAttr(rm[1], 'Target');
      if (id && target) {
        const normalized = target.startsWith('/') ? target.slice(1) : (target.startsWith('xl/') ? target : `xl/${target}`);
        relMap.set(id, normalized);
      }
    }
    const sheetRe = /<sheet\b([^>]*)\/?>/g;
    let sm;
    while ((sm = sheetRe.exec(wbXml)) !== null) {
      const name = parseAttr(sm[1], 'name') || `Sheet${sheetMeta.length + 1}`;
      const rid = parseAttr(sm[1], 'r:id') || parseAttr(sm[1], 'id');
      const target = relMap.get(rid);
      if (target && entries.has(target)) {
        sheetMeta.push({ name, path: target });
      }
    }
  }

  if (sheetMeta.length === 0) {
    for (const key of Array.from(entries.keys()).sort()) {
      if (/^xl\/worksheets\/sheet\d+\.xml$/.test(key)) {
        sheetMeta.push({ name: key.split('/').pop().replace('.xml', ''), path: key });
      }
    }
  }

  const sheets = sheetMeta.map((meta) => {
    const xml = textDecoder.decode(entries.get(meta.path));
    return {
      name: meta.name,
      rows: parseWorksheetRows(xml, sharedStrings)
    };
  });

  return { sheets };
}

function sanitizeSheetName(name, fallbackIdx) {
  const cleaned = String(name || `Sheet${fallbackIdx}`)
    .replace(/[\\/?*[\]:]/g, ' ')
    .trim()
    .slice(0, 31);
  return cleaned || `Sheet${fallbackIdx}`;
}

function buildWorksheetXml(rows) {
  const rowXmls = [];
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    const rowNum = r + 1;
    const isHeader = r === 0;
    const cellXmls = [];
    for (let c = 0; c < row.length; c++) {
      const val = row[c];
      if (val === null || val === undefined || val === '') continue;
      const ref = `${indexToColLetters(c)}${rowNum}`;
      if (typeof val === 'number' && Number.isFinite(val)) {
        const styleAttr = isHeader ? ' s="1"' : ' s="2"';
        cellXmls.push(`<c r="${ref}"${styleAttr}><v>${val}</v></c>`);
      } else {
        const styleAttr = isHeader ? ' s="1"' : '';
        cellXmls.push(`<c r="${ref}" t="inlineStr"${styleAttr}><is><t xml:space="preserve">${escapeXml(val)}</t></is></c>`);
      }
    }
    rowXmls.push(`<row r="${rowNum}">${cellXmls.join('')}</row>`);
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
<sheetData>${rowXmls.join('')}</sheetData>
</worksheet>`;
}

/**
 * Create a multi-sheet .xlsx Uint8Array from Array<{ name: string, rows: Array<Array<string|number>> }>.
 */
export function buildXlsxBuffer(sheets) {
  const safeSheets = sheets.map((s, idx) => ({
    name: sanitizeSheetName(s.name, idx + 1),
    rows: s.rows || []
  }));

  const files = [];

  const sheetOverrides = safeSheets
    .map((_, idx) => `<Override PartName="/xl/worksheets/sheet${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)
    .join('');

  files.push({
    name: '[Content_Types].xml',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.workbook+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
${sheetOverrides}
</Types>`
  });

  files.push({
    name: '_rels/.rels',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  });

  const sheetDecls = safeSheets
    .map((s, idx) => `<sheet name="${escapeXml(s.name)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`)
    .join('');

  files.push({
    name: 'xl/workbook.xml',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>${sheetDecls}</sheets>
</workbook>`
  });

  const sheetRels = safeSheets
    .map((_, idx) => `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`)
    .join('');

  files.push({
    name: 'xl/_rels/workbook.xml.rels',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${sheetRels}
<Relationship Id="rId${safeSheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
  });

  files.push({
    name: 'xl/styles.xml',
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>
<fonts count="2">
<font><sz val="11"/><name val="Tahoma"/></font>
<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Tahoma"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF0F766E"/></patternFill></fill>
</fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="3">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
</cellXfs>
</styleSheet>`
  });

  safeSheets.forEach((s, idx) => {
    files.push({
      name: `xl/worksheets/sheet${idx + 1}.xml`,
      data: buildWorksheetXml(s.rows)
    });
  });

  return createZip(files);
}

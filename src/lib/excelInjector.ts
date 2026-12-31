import JSZip from 'jszip';
import type {
  InjectImagesResult,
  InjectOptions,
  SiteInfo,
  SlotImageReplacement,
  SupportedImageExt,
} from '../types/site';

interface CellUpdate {
  value: string | number | null;
  preserveFormula?: boolean;
}

interface WorkbookSheetEntry {
  name: string;
  index: number;
  rId: string;
  xmlPath: string;
  relsPath: string;
}

function escapeRegex(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function unescapeXml(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function escapeXmlText(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function getXmlAttr(attrs: string, name: string): string | undefined {
  const regex = new RegExp(`(?:^|\\s)${escapeRegex(name)}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  const match = attrs.match(regex);
  if (!match) return undefined;
  return unescapeXml(match[1] ?? match[2] ?? '');
}

function getDirName(filePath: string): string {
  const idx = filePath.lastIndexOf('/');
  return idx >= 0 ? filePath.slice(0, idx) : '';
}

function getRelsPath(filePath: string): string {
  const dir = getDirName(filePath);
  const name = filePath.slice(dir ? dir.length + 1 : 0);
  return dir ? `${dir}/_rels/${name}.rels` : `_rels/${name}.rels`;
}

function resolveZipPath(baseDir: string, target: string): string {
  const normalizedTarget = target.replace(/\\/g, '/').trim();
  const combined = normalizedTarget.startsWith('/')
    ? normalizedTarget.slice(1)
    : baseDir
      ? `${baseDir}/${normalizedTarget}`
      : normalizedTarget;

  const segments = combined.split('/');
  const resolved: string[] = [];
  for (const seg of segments) {
    if (!seg || seg === '.') continue;
    if (seg === '..') resolved.pop();
    else resolved.push(seg);
  }
  return resolved.join('/');
}

function sanitizeFileSlug(value: string): string {
  return value.replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 32) || 'img';
}

function getOwnerDirFromRelsPath(relsPath: string): string {
  if (relsPath === '_rels/.rels') return '';
  const match = relsPath.match(/^(.*)\/_rels\/[^/]+\.rels$/);
  return match ? match[1] : getDirName(relsPath);
}

function colToNumber(colLetters: string): number {
  let num = 0;
  const upper = colLetters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return num;
}

function parseCellRef(ref: string): { col: number; row: number } | undefined {
  const match = ref.match(/^([A-Za-z]+)(\d+)$/);
  if (!match) return undefined;
  return { col: colToNumber(match[1]), row: Number(match[2]) };
}

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc ^= bytes[i];
    for (let b = 0; b < 8; b++) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function adler32(bytes: Uint8Array): number {
  let a = 1;
  let b = 0;
  for (let i = 0; i < bytes.length; i++) {
    a = (a + bytes[i]) % 65521;
    b = (b + a) % 65521;
  }
  return (((b << 16) | a) >>> 0);
}

function pngChunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length, false);
  for (let i = 0; i < 4; i++) {
    out[4 + i] = type.charCodeAt(i);
  }
  out.set(data, 8);
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)), false);
  return out;
}

function concatBytes(chunks: Uint8Array[]): Uint8Array {
  const total = chunks.reduce((sum, c) => sum + c.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.length;
  }
  return out;
}

/**
 * Menghasilkan PNG kotak placeholder (latar krem-oranye, border tebal, tanda silang X)
 * murni di memori tanpa dependency Node, untuk menandai slot kosong/ragu agar foto lama tidak nyangkut.
 */
export function createPlaceholderPng(width = 80, height = 60): Uint8Array {
  const signature = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10]);

  const ihdr = new Uint8Array(13);
  const ihdrView = new DataView(ihdr.buffer);
  ihdrView.setUint32(0, width, false);
  ihdrView.setUint32(4, height, false);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 2; // RGB

  const stride = 1 + width * 3;
  const raw = new Uint8Array(stride * height);
  const bg: [number, number, number] = [254, 243, 199]; // amber-100
  const border: [number, number, number] = [217, 119, 6]; // amber-600
  const cross: [number, number, number] = [245, 158, 11]; // amber-500

  for (let y = 0; y < height; y++) {
    const rowStart = y * stride;
    raw[rowStart] = 0;
    const ny = y / (height - 1);
    for (let x = 0; x < width; x++) {
      const nx = x / (width - 1);
      const isBorder = x < 4 || x >= width - 4 || y < 4 || y >= height - 4;
      const isDiagonal = Math.abs(nx - ny) < 0.045 || Math.abs(nx - (1 - ny)) < 0.045;
      const color = isBorder ? border : isDiagonal ? cross : bg;
      const px = rowStart + 1 + x * 3;
      raw[px] = color[0];
      raw[px + 1] = color[1];
      raw[px + 2] = color[2];
    }
  }

  // Single uncompressed DEFLATE stored block wrapped in zlib stream (maks 65535 byte)
  const zlibData = new Uint8Array(2 + 5 + raw.length + 4);
  const zView = new DataView(zlibData.buffer);
  zlibData[0] = 0x78;
  zlibData[1] = 0x01;
  zlibData[2] = 0x01; // BFINAL=1, BTYPE=00
  zView.setUint16(3, raw.length, true);
  zView.setUint16(5, ~raw.length & 0xffff, true);
  zlibData.set(raw, 7);
  zView.setUint32(7 + raw.length, adler32(raw), false);

  return concatBytes([
    signature,
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', zlibData),
    pngChunk('IEND', new Uint8Array(0)),
  ]);
}

/**
 * Menetralkan rotasi (rot) dan flip bawaan template Excel pada shape/picture (<xdr:sp>/<xdr:pic>)
 * yang gambarnya sudah diganti dengan foto tegak. Untuk rotasi 90°/270°, cx/cy ditukar
 * dan x/y digeser agar titik tengah kotak tetap pas di dalam sel aslinya.
 */
function neutralizeShapeTransform(fullBlock: string, targetRid: string): string {
  const ridRegex = new RegExp(
    `\\br:(?:embed|link)\\s*=\\s*(?:"${escapeRegex(targetRid)}"|'${escapeRegex(targetRid)}')`
  );

  return fullBlock.replace(/<xdr:(sp|pic)\b[^>]*>[\s\S]*?<\/xdr:\1>/g, (elem) => {
    if (!ridRegex.test(elem)) return elem;

    return elem.replace(
      /<a:xfrm\b([^>]*)>([\s\S]*?)<\/a:xfrm>/,
      (xfrmFull, xfrmAttrs: string, xfrmInner: string) => {
        const rotStr = getXmlAttr(xfrmAttrs, 'rot');
        const flipH = getXmlAttr(xfrmAttrs, 'flipH');
        const flipV = getXmlAttr(xfrmAttrs, 'flipV');

        const rotRaw = rotStr !== undefined ? Number(rotStr) : 0;
        const hasNonZeroRot = Number.isFinite(rotRaw) && rotRaw !== 0;
        const hasFlip =
          flipH === '1' || flipH === 'true' || flipV === '1' || flipV === 'true';

        if (!hasNonZeroRot && !hasFlip) return xfrmFull;

        const normRot = ((rotRaw % 21600000) + 21600000) % 21600000;
        // 90° = 5400000, 270° = 16200000 (toleransi ±1° = 60000)
        const isQuarterTurn =
          Math.abs(normRot - 5400000) < 60000 ||
          Math.abs(normRot - 16200000) < 60000;

        const cleanedAttrs = xfrmAttrs
          .replace(/\s+\brot\s*=\s*(?:"[^"]*"|'[^']*')/g, '')
          .replace(/\s+\bflipH\s*=\s*(?:"[^"]*"|'[^']*')/g, '')
          .replace(/\s+\bflipV\s*=\s*(?:"[^"]*"|'[^']*')/g, '');

        let updatedInner = xfrmInner;
        if (isQuarterTurn) {
          const offMatch = xfrmInner.match(/<a:off\b([^>]*?)(?:\/>|><\/a:off>)/);
          const extMatch = xfrmInner.match(/<a:ext\b([^>]*?)(?:\/>|><\/a:ext>)/);

          if (offMatch && extMatch) {
            const xStr = getXmlAttr(offMatch[1], 'x');
            const yStr = getXmlAttr(offMatch[1], 'y');
            const cxStr = getXmlAttr(extMatch[1], 'cx');
            const cyStr = getXmlAttr(extMatch[1], 'cy');

            const x = xStr !== undefined ? Number(xStr) : NaN;
            const y = yStr !== undefined ? Number(yStr) : NaN;
            const cx = cxStr !== undefined ? Number(cxStr) : NaN;
            const cy = cyStr !== undefined ? Number(cyStr) : NaN;

            if (
              Number.isFinite(x) &&
              Number.isFinite(y) &&
              Number.isFinite(cx) &&
              Number.isFinite(cy)
            ) {
              const dx = Math.round((cx - cy) / 2);
              const newX = Math.max(0, x + dx);
              const newY = Math.max(0, y - dx);

              const newOffTag = offMatch[0]
                .replace(/\bx\s*=\s*(?:"[^"]*"|'[^']*')/, `x="${newX}"`)
                .replace(/\by\s*=\s*(?:"[^"]*"|'[^']*')/, `y="${newY}"`);
              const newExtTag = extMatch[0]
                .replace(/\bcx\s*=\s*(?:"[^"]*"|'[^']*')/, `cx="${cy}"`)
                .replace(/\bcy\s*=\s*(?:"[^"]*"|'[^']*')/, `cy="${cx}"`);

              updatedInner = updatedInner
                .replace(offMatch[0], () => newOffTag)
                .replace(extMatch[0], () => newExtTag);
            }
          }
        }

        return `<a:xfrm${cleanedAttrs}>${updatedInner}</a:xfrm>`;
      }
    );
  });
}

function buildCellXml(
  cellRef: string,
  styleAttr: string,
  value: string | number | null
): string {
  if (value === null || value === '') {
    return `<c r="${cellRef}"${styleAttr}/>`;
  }
  if (typeof value === 'number' && Number.isFinite(value)) {
    return `<c r="${cellRef}"${styleAttr}><v>${value}</v></c>`;
  }
  return `<c r="${cellRef}"${styleAttr} t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(String(value))}</t></is></c>`;
}

function updateWorksheetCells(
  sheetXml: string,
  updates: Map<string, CellUpdate>,
  clearPredicate?: (row: number, col: number, ref: string) => boolean
): string {
  const sheetDataMatch = sheetXml.match(/<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/);
  if (!sheetDataMatch) return sheetXml;

  const updatesByRow = new Map<number, Map<string, CellUpdate>>();
  for (const [ref, upd] of updates.entries()) {
    const parsed = parseCellRef(ref);
    if (!parsed) continue;
    const rowMap = updatesByRow.get(parsed.row) ?? new Map<string, CellUpdate>();
    rowMap.set(ref, upd);
    updatesByRow.set(parsed.row, rowMap);
  }

  const seenRows = new Set<number>();

  const transformCell = (
    cellRef: string,
    attrs: string,
    inner: string | undefined,
    upd: CellUpdate | undefined,
    shouldClear: boolean
  ): string => {
    const styleVal = getXmlAttr(attrs, 's');
    const styleAttr = styleVal !== undefined ? ` s="${styleVal}"` : '';
    const formulaMatch = inner?.match(/<f\b[^>]*(?:\/>|>[\s\S]*?<\/f>)/);

    if (upd) {
      if (formulaMatch && upd.preserveFormula !== false) {
        return `<c r="${cellRef}"${styleAttr}>${formulaMatch[0]}</c>`;
      }
      return buildCellXml(cellRef, styleAttr, upd.value);
    }

    if (shouldClear) {
      if (formulaMatch) {
        return `<c r="${cellRef}"${styleAttr}>${formulaMatch[0]}</c>`;
      }
      return `<c r="${cellRef}"${styleAttr}/>`;
    }

    return inner === undefined ? `<c${attrs}/>` : `<c${attrs}>${inner}</c>`;
  };

  let newSheetDataInner = sheetDataMatch[1].replace(
    /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g,
    (fullRow, rowAttrs: string, rowInner?: string) => {
      const rowNumStr = getXmlAttr(rowAttrs, 'r');
      const rowNum = rowNumStr ? Number(rowNumStr) : NaN;
      if (Number.isNaN(rowNum)) return fullRow;

      seenRows.add(rowNum);
      const rowUpdates = updatesByRow.get(rowNum);
      const handledRefs = new Set<string>();
      const cells: Array<{ col: number; raw: string }> = [];

      if (rowInner) {
        for (const cm of rowInner.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
          const cAttrs = cm[1];
          const cInner = cm[2];
          const ref = getXmlAttr(cAttrs, 'r') ?? '';
          const parsed = parseCellRef(ref);
          const col = parsed?.col ?? 0;

          const upd = rowUpdates?.get(ref);
          if (upd) handledRefs.add(ref);

          const shouldClear =
            !upd && Boolean(clearPredicate && parsed && clearPredicate(rowNum, parsed.col, ref));

          cells.push({
            col,
            raw: transformCell(ref, cAttrs, cInner, upd, shouldClear),
          });
        }
      }

      if (rowUpdates) {
        for (const [ref, upd] of rowUpdates.entries()) {
          if (handledRefs.has(ref)) continue;
          const parsed = parseCellRef(ref);
          if (!parsed) continue;
          cells.push({
            col: parsed.col,
            raw: buildCellXml(ref, '', upd.value),
          });
        }
      }

      if (cells.length === 0) {
        return rowInner === undefined ? `<row${rowAttrs}/>` : `<row${rowAttrs}></row>`;
      }

      cells.sort((a, b) => a.col - b.col);
      return `<row${rowAttrs}>${cells.map((c) => c.raw).join('')}</row>`;
    }
  );

  // Sisipkan baris baru jika ada target update pada baris yang belum ada di XML
  const missingRowNums = Array.from(updatesByRow.keys())
    .filter((r) => !seenRows.has(r))
    .sort((a, b) => a - b);

  if (missingRowNums.length > 0) {
    const builtRows = missingRowNums.map((r) => {
      const rowUpdates = updatesByRow.get(r)!;
      const cells = Array.from(rowUpdates.entries())
        .map(([ref, upd]) => ({
          col: parseCellRef(ref)?.col ?? 0,
          raw: buildCellXml(ref, '', upd.value),
        }))
        .sort((a, b) => a.col - b.col);
      return { row: r, raw: `<row r="${r}">${cells.map((c) => c.raw).join('')}</row>` };
    });

    const allRows: Array<{ row: number; raw: string }> = [];
    for (const rm of newSheetDataInner.matchAll(/<row\b([^>]*?)(?:\/>|>[\s\S]*?<\/row>)/g)) {
      const rn = Number(getXmlAttr(rm[1], 'r'));
      if (!Number.isNaN(rn)) allRows.push({ row: rn, raw: rm[0] });
    }
    allRows.push(...builtRows);
    allRows.sort((a, b) => a.row - b.row);
    newSheetDataInner = allRows.map((x) => x.raw).join('');
  }

  const openTagMatch = sheetDataMatch[0].match(/^<sheetData\b[^>]*>/);
  const openTag = openTagMatch ? openTagMatch[0] : '<sheetData>';
  return sheetXml.replace(sheetDataMatch[0], `${openTag}${newSheetDataInner}</sheetData>`);
}

function pickEtForSector(raw: string | undefined, idx: number): string | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  const parts = trimmed
    .split('/')
    .map((p) => p.trim())
    .filter(Boolean);
  // Jika diisi 3 nilai (mis. "2 / 4 / 2"), ambil sesuai sector; selain itu pakai sama untuk semua sector (mis. "RET")
  if (parts.length === 3) return parts[idx];
  return trimmed;
}

function buildTrackerUpdates(siteInfo?: SiteInfo): Map<string, CellUpdate> {
  const updates = new Map<string, CellUpdate>();
  if (!siteInfo) return updates;

  // Baris 3 = Sector 1, baris 5 = Sector 2 (sesuai rumus 'Tracker Audit'!K3 & K5 di sheet band), baris 6 = Sector 3
  const sectorRows: Array<{ row: number; idx: number }> = [
    { row: 3, idx: 0 },
    { row: 5, idx: 1 },
    { row: 6, idx: 2 },
  ];

  for (const { row, idx } of sectorRows) {
    if (siteInfo.siteId) updates.set(`B${row}`, { value: siteInfo.siteId });
    if (siteInfo.siteName) updates.set(`C${row}`, { value: siteInfo.siteName });
    updates.set(`F${row}`, { value: idx + 1 });
    if (siteInfo.long !== undefined) updates.set(`I${row}`, { value: siteInfo.long });
    if (siteInfo.lat !== undefined) updates.set(`J${row}`, { value: siteInfo.lat });
    if (siteInfo.antType) updates.set(`K${row}`, { value: siteInfo.antType });
    if (siteInfo.towerHeightM !== undefined) {
      updates.set(`L${row}`, { value: siteInfo.towerHeightM });
      updates.set(`Q${row}`, { value: siteInfo.towerHeightM });
    }
    if (siteInfo.antHeightM !== undefined) {
      updates.set(`M${row}`, { value: siteInfo.antHeightM });
      updates.set(`R${row}`, { value: siteInfo.antHeightM });
    }
    if (siteInfo.azmBefore?.[idx] !== undefined) {
      updates.set(`N${row}`, { value: siteInfo.azmBefore[idx] });
    }
    if (siteInfo.mt?.[idx] !== undefined) {
      updates.set(`O${row}`, { value: siteInfo.mt[idx] });
    }
    const etBefore = pickEtForSector(siteInfo.et, idx);
    if (etBefore !== undefined) {
      updates.set(`P${row}`, { value: etBefore });
    }
    if (siteInfo.azmAfter?.[idx] !== undefined) {
      updates.set(`S${row}`, { value: siteInfo.azmAfter[idx] });
    }
    if (siteInfo.mtAfter?.[idx] !== undefined) {
      updates.set(`T${row}`, { value: siteInfo.mtAfter[idx] });
    }
    const etAfter = pickEtForSector(siteInfo.etAfter, idx);
    if (etAfter !== undefined) {
      updates.set(`U${row}`, { value: etAfter });
    }
    if (siteInfo.visitDate) updates.set(`V${row}`, { value: siteInfo.visitDate });
    if (siteInfo.activity) updates.set(`X${row}`, { value: siteInfo.activity });
    if (siteInfo.riggerName) updates.set(`Z${row}`, { value: siteInfo.riggerName });
  }

  return updates;
}

function buildBandSummaryUpdates(siteInfo?: SiteInfo): Map<string, CellUpdate> {
  const updates = new Map<string, CellUpdate>();
  const cols = ['D', 'F', 'H'] as const;

  for (let i = 0; i < 3; i++) {
    const col = cols[i];
    updates.set(`${col}6`, { value: siteInfo?.azmBefore?.[i] ?? null });
    updates.set(`${col}7`, { value: siteInfo?.azmAfter?.[i] ?? null });
    updates.set(`${col}8`, { value: siteInfo?.mt?.[i] ?? null });
    updates.set(`${col}9`, { value: siteInfo?.mtAfter?.[i] ?? null });
    updates.set(`${col}10`, { value: pickEtForSector(siteInfo?.et, i) ?? null });
    updates.set(`${col}11`, { value: pickEtForSector(siteInfo?.etAfter, i) ?? null });
    // Pertahankan rumus 'Tracker Audit'!K3/K5/F12 bila ada; kosongkan nilai statis jika tidak ada siteInfo
    updates.set(`${col}12`, { value: siteInfo?.antType ?? null, preserveFormula: true });
  }

  updates.set('D13', { value: siteInfo?.antHeightM ?? null });
  updates.set('F13', { value: null, preserveFormula: true });
  updates.set('H13', { value: null, preserveFormula: true });
  updates.set('D14', { value: siteInfo?.towerHeightM ?? null });
  updates.set('F14', { value: null, preserveFormula: true });
  updates.set('H14', { value: null, preserveFormula: true });

  return updates;
}

function ensureContentTypes(
  contentTypesXml: string,
  extensions: Set<SupportedImageExt>,
  removedZipPaths: Set<string>
): string {
  let updated = contentTypesXml;

  if (removedZipPaths.size > 0) {
    updated = updated.replace(/<Override\b([^>]*?)(?:\/>|><\/Override>)/g, (full, attrs) => {
      const partName = getXmlAttr(attrs, 'PartName');
      if (!partName) return full;
      const normalized = partName.replace(/^\/+/, '').toLowerCase();
      return removedZipPaths.has(normalized) ? '' : full;
    });
  }

  for (const ext of extensions) {
    const contentType = ext === 'png' ? 'image/png' : 'image/jpeg';
    const existsRegex = new RegExp(
      `<Default\\b[^>]*\\bExtension\\s*=\\s*(?:"${ext}"|'${ext}')`,
      'i'
    );
    if (!existsRegex.test(updated)) {
      updated = updated.replace(
        /<\/Types>/i,
        `<Default Extension="${ext}" ContentType="${contentType}"/></Types>`
      );
    }
  }

  return updated;
}

function ensureFullCalcOnLoad(workbookXml: string): string {
  if (/<calcPr\b/i.test(workbookXml)) {
    return workbookXml.replace(/<calcPr\b([^>]*?)\/?>/i, (full, attrs: string) => {
      if (/\bfullCalcOnLoad\s*=/.test(attrs)) {
        return full.replace(/\bfullCalcOnLoad\s*=\s*(?:"[^"]*"|'[^']*')/, 'fullCalcOnLoad="1"');
      }
      return full.endsWith('/>')
        ? `<calcPr${attrs} fullCalcOnLoad="1"/>`
        : `<calcPr${attrs} fullCalcOnLoad="1">`;
    });
  }
  return workbookXml.replace(/<\/workbook>/i, '<calcPr fullCalcOnLoad="1"/></workbook>');
}

function remapDefinedNames(
  workbookXml: string,
  oldIndexToNewIndex: Map<number, number>,
  removedIndices: Set<number>,
  removedSheetNames: string[]
): string {
  const escapedNames = removedSheetNames.map(escapeRegex);
  const removedRefRegex =
    escapedNames.length > 0
      ? new RegExp(`(?:'(?:${escapedNames.join('|')})'|(?<![A-Za-z0-9_])(?:${escapedNames.join('|')}))!`, 'i')
      : undefined;

  return workbookXml.replace(
    /<definedNames>([\s\S]*?)<\/definedNames>/i,
    (_full, inner: string) => {
      const kept: string[] = [];
      for (const m of inner.matchAll(/<definedName\b([^>]*?)(?:\/>|>([\s\S]*?)<\/definedName>)/g)) {
        const rawTag = m[0];
        const attrs = m[1];
        const body = m[2] ?? '';

        const localIdStr = getXmlAttr(attrs, 'localSheetId');
        const oldLocalId = localIdStr !== undefined ? Number(localIdStr) : undefined;
        if (oldLocalId !== undefined && removedIndices.has(oldLocalId)) {
          continue;
        }
        if (removedRefRegex && removedRefRegex.test(body)) {
          continue;
        }

        if (oldLocalId !== undefined && oldIndexToNewIndex.has(oldLocalId)) {
          const newLocalId = oldIndexToNewIndex.get(oldLocalId)!;
          kept.push(
            rawTag.replace(
              /\blocalSheetId\s*=\s*(?:"[^"]*"|'[^']*')/,
              `localSheetId="${newLocalId}"`
            )
          );
        } else {
          kept.push(rawTag);
        }
      }

      return kept.length > 0 ? `<definedNames>${kept.join('')}</definedNames>` : '';
    }
  );
}

function parseRels(xml: string, baseDir: string): Array<{ id: string; type: string; target: string; targetMode?: string }> {
  const rels: Array<{ id: string; type: string; target: string; targetMode?: string }> = [];
  for (const match of xml.matchAll(/<Relationship\b([^>]*?)(?:\/>|><\/Relationship>)/g)) {
    const attrs = match[1];
    const id = getXmlAttr(attrs, 'Id');
    const type = getXmlAttr(attrs, 'Type') ?? '';
    const target = getXmlAttr(attrs, 'Target');
    const targetMode = getXmlAttr(attrs, 'TargetMode');
    if (id && target) {
      rels.push({ id, type, target: resolveZipPath(baseDir, target), targetMode });
    }
  }
  return rels;
}

export async function injectImagesIntoTemplate(
  templateData: ArrayBuffer,
  replacements: SlotImageReplacement[],
  options: InjectOptions = {}
): Promise<InjectImagesResult> {
  const warnings: string[] = [];
  const zip = await JSZip.loadAsync(templateData);
  const removedZipPaths = new Set<string>();
  const removedSheets: string[] = [];
  const updatedBandSummarySheets: string[] = [];
  let updatedTrackerSheet = false;
  let prunedRelsCount = 0;

  let workbookXml = await zip.file('xl/workbook.xml')?.async('string');
  let workbookRelsXml = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');

  if (!workbookXml || !workbookRelsXml) {
    warnings.push('Struktur workbook.xml atau workbook.xml.rels tidak lengkap.');
    return {
      buffer: new Uint8Array(templateData.slice(0)),
      replacedSlots: 0,
      uniqueMediaWritten: 0,
      removedSheets: [],
      prunedRelsCount: 0,
      prunedMediaCount: 0,
      updatedTrackerSheet: false,
      updatedBandSummarySheets: [],
      warnings,
    };
  }

  // 1. Baca daftar sheet beserta relasi XML-nya
  const wbRelMap = new Map<string, string>();
  for (const rel of parseRels(workbookRelsXml, 'xl')) {
    wbRelMap.set(rel.id, rel.target);
  }

  const allSheetEntries: WorkbookSheetEntry[] = [];
  let sheetIdx = 0;
  for (const m of workbookXml.matchAll(/<sheet\b([^>]*?)(?:\/>|><\/sheet>)/g)) {
    const name = getXmlAttr(m[1], 'name');
    const rId = getXmlAttr(m[1], 'r:id');
    if (!name || !rId) continue;
    const xmlPath = wbRelMap.get(rId) ?? '';
    allSheetEntries.push({
      name,
      index: sheetIdx,
      rId,
      xmlPath,
      relsPath: xmlPath ? getRelsPath(xmlPath) : '',
    });
    sheetIdx += 1;
  }

  // 2. Hapus sheet yang tidak aktif (jika diminta)
  const removeNameSet = new Set(
    (options.removeSheetNames ?? []).map((n) => n.trim().toLowerCase()).filter(Boolean)
  );
  const removedIndices = new Set<number>();
  const removedRids = new Set<string>();
  const keptEntries: WorkbookSheetEntry[] = [];
  const oldIndexToNewIndex = new Map<number, number>();

  for (const entry of allSheetEntries) {
    if (removeNameSet.has(entry.name.trim().toLowerCase())) {
      removedIndices.add(entry.index);
      removedRids.add(entry.rId);
      removedSheets.push(entry.name);
    } else {
      oldIndexToNewIndex.set(entry.index, keptEntries.length);
      keptEntries.push(entry);
    }
  }

  if (keptEntries.length === 0) {
    warnings.push('Penghapusan sheet dibatalkan karena tidak ada sheet yang tersisa.');
    removedIndices.clear();
    removedRids.clear();
    removedSheets.length = 0;
    keptEntries.push(...allSheetEntries);
    allSheetEntries.forEach((e) => oldIndexToNewIndex.set(e.index, e.index));
  }

  const needRecalc =
    removedSheets.length > 0 ||
    Boolean(options.resetTemplateData) ||
    Boolean(options.siteInfo);

  if (removedSheets.length > 0) {
    // Kumpulkan target resource yang masih dirujuk sheet yang dipertahankan
    const keptTargets = new Set<string>();
    for (const kept of keptEntries) {
      if (!kept.relsPath) continue;
      const relsXml = await zip.file(kept.relsPath)?.async('string');
      if (!relsXml) continue;
      for (const rel of parseRels(relsXml, getDirName(kept.xmlPath))) {
        if (rel.targetMode?.toLowerCase() !== 'external') {
          keptTargets.add(rel.target);
        }
      }
    }

    // Hapus file XML sheet beserta drawing/comment yang tidak dipakai sheet lain
    for (const entry of allSheetEntries) {
      if (!removedIndices.has(entry.index)) continue;

      if (entry.relsPath) {
        const relsXml = await zip.file(entry.relsPath)?.async('string');
        if (relsXml) {
          for (const rel of parseRels(relsXml, getDirName(entry.xmlPath))) {
            if (rel.targetMode?.toLowerCase() === 'external') continue;
            if (!keptTargets.has(rel.target) && zip.file(rel.target)) {
              zip.remove(rel.target);
              removedZipPaths.add(rel.target.toLowerCase());
              const subRels = getRelsPath(rel.target);
              if (zip.file(subRels)) {
                zip.remove(subRels);
                removedZipPaths.add(subRels.toLowerCase());
              }
            }
          }
        }
        zip.remove(entry.relsPath);
        removedZipPaths.add(entry.relsPath.toLowerCase());
      }

      if (entry.xmlPath && zip.file(entry.xmlPath)) {
        zip.remove(entry.xmlPath);
        removedZipPaths.add(entry.xmlPath.toLowerCase());
      }
    }

    // Hapus <sheet> dari workbook.xml
    workbookXml = workbookXml.replace(/<sheet\b([^>]*?)(?:\/>|><\/sheet>)/g, (full, attrs) => {
      const rId = getXmlAttr(attrs, 'r:id');
      return rId && removedRids.has(rId) ? '' : full;
    });

    // Re-index localSheetId & buang Print_Area/definedName milik sheet yang dihapus
    workbookXml = remapDefinedNames(
      workbookXml,
      oldIndexToNewIndex,
      removedIndices,
      removedSheets
    );

    // Amankan activeTab pada workbookView
    workbookXml = workbookXml.replace(/<workbookView\b([^>]*?)\/?>/g, (full, attrs: string) => {
      const activeStr = getXmlAttr(attrs, 'activeTab');
      if (activeStr === undefined) return full;
      const oldActive = Number(activeStr);
      const newActive = oldIndexToNewIndex.get(oldActive) ?? 0;
      return full.replace(/\bactiveTab\s*=\s*(?:"[^"]*"|'[^']*')/, `activeTab="${newActive}"`);
    });

    // Hapus Relationship sheet yang dibuang dari workbook.xml.rels
    workbookRelsXml = workbookRelsXml.replace(
      /<Relationship\b([^>]*?)(?:\/>|><\/Relationship>)/g,
      (full, attrs) => {
        const id = getXmlAttr(attrs, 'Id');
        return id && removedRids.has(id) ? '' : full;
      }
    );
  }

  // 3. Reset & isi ulang sel Tracker Audit dan ringkasan D6:H14 pada tab band yang dipertahankan
  if (options.resetTemplateData || options.siteInfo) {
    const trackerName = (options.trackerSheetName ?? 'Tracker Audit').trim().toLowerCase();
    const trackerEntry = keptEntries.find(
      (e) =>
        e.name.trim().toLowerCase() === trackerName ||
        e.name.trim().toLowerCase().includes('tracker')
    );

    if (trackerEntry && trackerEntry.xmlPath) {
      const trackerXml = await zip.file(trackerEntry.xmlPath)?.async('string');
      if (trackerXml) {
        const trackerUpdates = buildTrackerUpdates(options.siteInfo);
        // Bersihkan semua sel nilai non-rumus dari baris 3 ke bawah agar nol sisa IDM-1214 terbawa
        const updatedXml = updateWorksheetCells(
          trackerXml,
          trackerUpdates,
          (row, col) => row >= 3 && col >= 1
        );
        zip.file(trackerEntry.xmlPath, updatedXml);
        updatedTrackerSheet = true;
      }
    }

    const explicitBandSet = options.bandSheetNames
      ? new Set(options.bandSheetNames.map((n) => n.trim().toLowerCase()))
      : undefined;

    for (const entry of keptEntries) {
      const lower = entry.name.toLowerCase();
      const isBandSheet = explicitBandSet
        ? explicitBandSet.has(lower)
        : /(?:700|850|900|1800|2100|2300|2600)/.test(lower);

      if (!isBandSheet || !entry.xmlPath) continue;
      const sheetXml = await zip.file(entry.xmlPath)?.async('string');
      if (!sheetXml) continue;

      const bandUpdates = buildBandSummaryUpdates(options.siteInfo);
      zip.file(entry.xmlPath, updateWorksheetCells(sheetXml, bandUpdates));
      updatedBandSummarySheets.push(entry.name);
    }
  }

  // 4. Hapus calcChain & paksa recalc penuh saat file dibuka di Excel 2013
  if (needRecalc) {
    if (zip.file('xl/calcChain.xml')) {
      zip.remove('xl/calcChain.xml');
      removedZipPaths.add('xl/calcchain.xml');
    }
    workbookRelsXml = workbookRelsXml.replace(
      /<Relationship\b([^>]*?)(?:\/>|><\/Relationship>)/g,
      (full, attrs) => {
        const type = getXmlAttr(attrs, 'Type') ?? '';
        const target = getXmlAttr(attrs, 'Target') ?? '';
        if (type.endsWith('/calcChain') || /calcChain\.xml$/i.test(target)) {
          return '';
        }
        return full;
      }
    );
    workbookXml = ensureFullCalcOnLoad(workbookXml);
  }

  zip.file('xl/workbook.xml', workbookXml);
  zip.file('xl/_rels/workbook.xml.rels', workbookRelsXml);

  // 5. Ganti gambar & netralkan rotasi/flip bawaan pada drawing sheet yang dipertahankan
  const removedSheetSet = new Set(removedSheets);
  const activeReplacements = replacements.filter((item) => !removedSheetSet.has(item.slot.sheetName));

  const byDrawing = new Map<string, SlotImageReplacement[]>();
  for (const item of activeReplacements) {
    const list = byDrawing.get(item.slot.drawingPath) ?? [];
    list.push(item);
    byDrawing.set(item.slot.drawingPath, list);
  }

  const photoMediaMap = new Map<string, string>();
  const extensionsUsed = new Set<SupportedImageExt>();
  let mediaSeq = 0;

  const getOrCreateMediaPath = (item: SlotImageReplacement): string => {
    const existing = photoMediaMap.get(item.photoId);
    if (existing) return existing;

    const ext = item.extension.toLowerCase() as SupportedImageExt;
    extensionsUsed.add(ext);

    let candidate = '';
    do {
      mediaSeq += 1;
      candidate = `xl/media/sr_${mediaSeq}_${sanitizeFileSlug(item.photoId)}.${ext}`;
    } while (zip.file(candidate));

    zip.file(candidate, item.data);
    photoMediaMap.set(item.photoId, candidate);
    return candidate;
  };

  let replacedSlots = 0;

  for (const [drawingPath, items] of byDrawing.entries()) {
    const drawingXml = await zip.file(drawingPath)?.async('string');
    if (!drawingXml) {
      warnings.push(`File drawing tidak ditemukan: ${drawingPath}`);
      continue;
    }

    const drawingRelsPath = items[0].slot.drawingRelsPath || getRelsPath(drawingPath);
    const rawRelsXml = await zip.file(drawingRelsPath)?.async('string');
    let drawingRelsXml =
      rawRelsXml ??
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

    const drawingDir = getDirName(drawingPath);
    let maxRid = 0;
    const targetToRid = new Map<string, string>();

    for (const rel of parseRels(drawingRelsXml, drawingDir)) {
      const numMatch = rel.id.match(/^rId(\d+)$/i);
      if (numMatch) maxRid = Math.max(maxRid, Number(numMatch[1]));
      targetToRid.set(rel.target, rel.id);
    }

    const newRelTags: string[] = [];
    const anchorToNewRid = new Map<number, string>();

    for (const item of items) {
      const mediaPath = getOrCreateMediaPath(item);
      let rId = targetToRid.get(mediaPath);

      if (!rId) {
        maxRid += 1;
        rId = `rId${maxRid}`;
        const fileName = mediaPath.slice('xl/media/'.length);
        newRelTags.push(
          `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${fileName}"/>`
        );
        targetToRid.set(mediaPath, rId);
      }

      anchorToNewRid.set(item.slot.anchorIndex, rId);
    }

    if (newRelTags.length > 0) {
      if (/<\/Relationships>/i.test(drawingRelsXml)) {
        drawingRelsXml = drawingRelsXml.replace(
          /<\/Relationships>/i,
          `${newRelTags.join('')}</Relationships>`
        );
      } else {
        drawingRelsXml = drawingRelsXml.replace(
          /<Relationships\b([^>]*)\/>/i,
          `<Relationships$1>${newRelTags.join('')}</Relationships>`
        );
      }
    }

    const matchedIndices = new Set<number>();
    let currentIndex = 0;

    const updatedDrawingXml = drawingXml.replace(
      /<xdr:(twoCellAnchor|oneCellAnchor)\b[^>]*>[\s\S]*?<\/xdr:\1>/g,
      (fullBlock) => {
        currentIndex += 1;
        const newRid = anchorToNewRid.get(currentIndex);
        if (!newRid) return fullBlock;

        matchedIndices.add(currentIndex);
        let didReplace = false;

        let updatedBlock = fullBlock.replace(/<a:blip\b[\s\S]*?>/, (blipTag) => {
          if (/\br:(?:embed|link)\s*=/.test(blipTag)) {
            didReplace = true;
            return blipTag.replace(
              /\br:(?:embed|link)\s*=\s*(?:"[^"]*"|'[^']*')/,
              `r:embed="${newRid}"`
            );
          }
          return blipTag;
        });

        if (didReplace) {
          replacedSlots += 1;
          updatedBlock = neutralizeShapeTransform(updatedBlock, newRid);
        } else {
          warnings.push(
            `Tag <a:blip> tidak ditemukan pada anchor #${currentIndex} di ${drawingPath}.`
          );
        }
        return updatedBlock;
      }
    );

    for (const expectedIdx of anchorToNewRid.keys()) {
      if (!matchedIndices.has(expectedIdx)) {
        warnings.push(`Anchor #${expectedIdx} tidak ditemukan di ${drawingPath}.`);
      }
    }

    // Pangkas Relationship gambar lama di .rels yang tidak lagi dirujuk oleh <a:blip> mana pun
    const usedRidsInDrawing = new Set<string>();
    for (const rm of updatedDrawingXml.matchAll(/\br:(?:embed|link)\s*=\s*(?:"([^"]+)"|'([^']+)')/g)) {
      usedRidsInDrawing.add(rm[1] ?? rm[2] ?? '');
    }

    drawingRelsXml = drawingRelsXml.replace(
      /<Relationship\b([^>]*?)(?:\/>|><\/Relationship>)/g,
      (full, attrs) => {
        const id = getXmlAttr(attrs, 'Id');
        const type = getXmlAttr(attrs, 'Type') ?? '';
        const target = getXmlAttr(attrs, 'Target') ?? '';
        const targetMode = getXmlAttr(attrs, 'TargetMode');
        const isInternalImage =
          targetMode?.toLowerCase() !== 'external' &&
          (type.endsWith('/image') || /media\//i.test(target));

        if (isInternalImage && id && !usedRidsInDrawing.has(id)) {
          prunedRelsCount += 1;
          return '';
        }
        return full;
      }
    );

    zip.file(drawingPath, updatedDrawingXml);
    zip.file(drawingRelsPath, drawingRelsXml);
  }

  // 6. Sinkronkan [Content_Types].xml
  const contentTypesXml = await zip.file('[Content_Types].xml')?.async('string');
  if (contentTypesXml) {
    zip.file(
      '[Content_Types].xml',
      ensureContentTypes(contentTypesXml, extensionsUsed, removedZipPaths)
    );
  } else {
    warnings.push('[Content_Types].xml tidak ditemukan di arsip template.');
  }

  // 7. Hapus semua file xl/media/* yang sudah tidak dirujuk oleh .rels mana pun
  const referencedMedia = new Set<string>();
  const relsPaths = Object.keys(zip.files).filter((p) => p.endsWith('.rels'));

  for (const relsPath of relsPaths) {
    const xml = await zip.file(relsPath)?.async('string');
    if (!xml) continue;
    const ownerDir = getOwnerDirFromRelsPath(relsPath);

    for (const rel of parseRels(xml, ownerDir)) {
      if (rel.targetMode?.toLowerCase() === 'external') continue;
      if (rel.target.startsWith('xl/media/')) {
        referencedMedia.add(rel.target);
      }
    }
  }

  let prunedMediaCount = 0;
  for (const entryPath of Object.keys(zip.files)) {
    const entry = zip.files[entryPath];
    if (entry.dir || !entryPath.startsWith('xl/media/')) continue;
    if (!referencedMedia.has(entryPath)) {
      zip.remove(entryPath);
      prunedMediaCount += 1;
    }
  }

  const buffer = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  return {
    buffer,
    replacedSlots,
    uniqueMediaWritten: photoMediaMap.size,
    removedSheets,
    prunedRelsCount,
    prunedMediaCount,
    updatedTrackerSheet,
    updatedBandSummarySheets,
    warnings,
  };
}
import ExcelJS from 'exceljs';
import rulesConfig from '../config/rules.config.json';
import type {
  ExcelAuditSummary,
  SheetRole,
  SheetSummary,
} from '../types/site';

const VALID_BAND_SET = new Set(rulesConfig.validBands);
const BAND_PATTERN = rulesConfig.validBands.join('|');

const HEADER_KEYWORDS = [
  'site id',
  'siteid',
  'site name',
  'sector',
  'sec',
  'band',
  'freq',
  'cell',
  'azimuth',
  'azm',
  'tilt',
  'mt',
  'et',
  'lat',
  'long',
  'antenna',
  'ant',
  'type',
  'height',
  'rigger',
  'visit',
  'date',
  'pic',
  'activity',
];

function getCellText(value: ExcelJS.CellValue): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value.trim();
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);

  if (value instanceof Date) {
    const year = value.getUTCFullYear();
    const month = String(value.getUTCMonth() + 1).padStart(2, '0');
    const day = String(value.getUTCDate()).padStart(2, '0');
    return `${year}-${month}-${day}`;
  }

  if (typeof value === 'object') {
    if ('richText' in value && Array.isArray(value.richText)) {
      return value.richText.map((part) => part.text).join('').trim();
    }
    if ('result' in value && value.result !== undefined) {
      return getCellText(value.result as ExcelJS.CellValue);
    }
    if ('text' in value && value.text !== undefined) {
      return String(value.text).trim();
    }
    if ('error' in value) {
      return '';
    }
  }

  return '';
}

function extractBandsFromSheetName(sheetName: string): string[] {
  const cleaned = sheetName.replace(/[_\-/&,]+/g, ' ');
  const is5G = /\b(?:5g|nr)\b/i.test(cleaned);
  const regex = new RegExp(`\\b([ln]|nr|5g)?\\s*(${BAND_PATTERN})\\b`, 'gi');
  const found = new Set<string>();

  for (const match of cleaned.matchAll(regex)) {
    const num = Number(match[2]);
    if (!VALID_BAND_SET.has(num)) continue;

    const rawPrefix = match[1]?.toUpperCase();
    if (rawPrefix === 'NR' || rawPrefix === '5G') {
      found.add(`N${num}`);
    } else if (rawPrefix === 'L' || rawPrefix === 'N') {
      found.add(`${rawPrefix}${num}`);
    } else {
      found.add(is5G ? `N${num}` : `${num}`);
    }
  }

  return Array.from(found);
}

function extractBandsFromCell(
  text: string,
  isBandColumn: boolean,
  fallbackPrefix?: 'L' | 'N'
): string[] {
  const found = new Set<string>();
  const cleaned = text.replace(/[_\-/&,]+/g, ' ');

  const regex = isBandColumn
    ? new RegExp(`\\b([ln]|nr|5g|lte)?\\s*(${BAND_PATTERN})\\b`, 'gi')
    : new RegExp(`\\b(l|n|nr|5g|lte)\\s*(${BAND_PATTERN})\\b`, 'gi');

  for (const match of cleaned.matchAll(regex)) {
    const num = Number(match[2]);
    if (!VALID_BAND_SET.has(num)) continue;

    const rawPrefix = match[1]?.toUpperCase();
    if (rawPrefix === 'NR' || rawPrefix === '5G') {
      found.add(`N${num}`);
    } else if (rawPrefix === 'LTE' || rawPrefix === 'L') {
      found.add(`L${num}`);
    } else if (rawPrefix === 'N') {
      found.add(`N${num}`);
    } else {
      found.add(fallbackPrefix ? `${fallbackPrefix}${num}` : `${num}`);
    }
  }

  return Array.from(found);
}

function classifySheetRole(name: string, detectedBands: string[]): SheetRole {
  const lower = name.toLowerCase();
  if (lower.includes('tracker') || lower.includes('audit')) return 'TRACKER';
  if (lower.includes('pano')) return 'PANORAMA';
  if (lower.includes('ehs') || lower.includes('k3') || lower.includes('safety')) {
    return 'EHS';
  }
  if (detectedBands.length > 0) return 'BAND';
  return 'OTHER';
}

function extractSectors(text: string): number[] {
  const found = new Set<number>();
  for (const match of text.matchAll(/\b(?:sec(?:tor)?|sektor|s)?\s*([1-6])\b/gi)) {
    found.add(Number(match[1]));
  }
  return Array.from(found);
}

function getRowValues(row: ExcelJS.Row, maxCol: number): string[] {
  const values: string[] = [];
  for (let col = 1; col <= maxCol; col++) {
    values.push(getCellText(row.getCell(col).value));
  }
  return values;
}

function scoreHeaderRow(values: string[]): number {
  let score = 0;
  for (const cell of values) {
    const lower = cell.toLowerCase().trim();
    if (!lower || lower.length > 40) continue;
    if (HEADER_KEYWORDS.some((kw) => lower === kw || lower.includes(kw))) {
      score += 1;
    }
  }
  return score;
}

export async function readAuditExcel(
  data: ArrayBuffer
): Promise<ExcelAuditSummary> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(data);

  const warnings: string[] = [];
  const sheets: SheetSummary[] = [];
  const sheetBandSet = new Set<string>();
  const trackerBandSet = new Set<string>();
  const sectorSet = new Set<number>();

  let trackerSheet: ExcelJS.Worksheet | undefined;

  for (const ws of workbook.worksheets) {
    const detectedBands = extractBandsFromSheetName(ws.name);
    const role = classifySheetRole(ws.name, detectedBands);

    if (role === 'TRACKER' && !trackerSheet) {
      trackerSheet = ws;
    }

    for (const band of detectedBands) {
      sheetBandSet.add(band);
    }

    sheets.push({
      name: ws.name,
      role,
      rowCount: ws.rowCount,
      columnCount: ws.columnCount,
      imageCount: ws.getImages().length,
      detectedBands,
    });
  }

  const sheetNames = sheets.map((s) => s.name);

  if (!trackerSheet) {
    const sheetBands = Array.from(sheetBandSet).sort();
    warnings.push(
      'Sheet "Tracker Audit" tidak ditemukan otomatis. Daftar band diambil sementara dari nama tab.'
    );
    return {
      sheetNames,
      sheets,
      headers: [],
      activeBands: sheetBands,
      sheetBands,
      trackerBands: [],
      sectors: [],
      trackerRows: [],
      trackerPreview: [],
      warnings,
    };
  }

  const maxCol = Math.min(Math.max(trackerSheet.columnCount, 1), 50);
  const trackerPreview: Array<{ row: number; values: string[] }> = [];
  let headerRowNumber: number | undefined;
  let bestScore = 0;

  const scanLimit = Math.min(trackerSheet.rowCount, 40);
  for (let r = 1; r <= scanLimit; r++) {
    const values = getRowValues(trackerSheet.getRow(r), maxCol);
    const nonEmpty = values.filter(Boolean);
    if (nonEmpty.length === 0) continue;

    if (trackerPreview.length < 20) {
      let lastIdx = values.length - 1;
      while (lastIdx >= 0 && !values[lastIdx]) lastIdx--;
      trackerPreview.push({ row: r, values: values.slice(0, lastIdx + 1) });
    }

    const score = scoreHeaderRow(values);
    if (score >= 3 && score > bestScore) {
      bestScore = score;
      headerRowNumber = r;
    }
  }

  const headers: string[] = [];
  const trackerRows: Record<string, string>[] = [];

  if (headerRowNumber !== undefined) {
    const headerRow = trackerSheet.getRow(headerRowNumber);
    const parentRow =
      headerRowNumber > 1 ? trackerSheet.getRow(headerRowNumber - 1) : undefined;
    const rawHeaders = getRowValues(headerRow, maxCol);
    const parentHeaders = parentRow ? getRowValues(parentRow, maxCol) : [];

    const headerCounts = new Map<string, number>();
    for (let col = 0; col < rawHeaders.length; col++) {
      const base = rawHeaders[col];
      if (!base) {
        headers.push('');
        continue;
      }

      const parent = parentHeaders[col];
      const candidate =
        parent && parent.toLowerCase() !== base.toLowerCase()
          ? `${parent} - ${base}`
          : base;

      const count = (headerCounts.get(candidate) ?? 0) + 1;
      headerCounts.set(candidate, count);
      headers.push(count > 1 ? `${candidate} (${count})` : candidate);
    }

    while (headers.length > 0 && !headers[headers.length - 1]) {
      headers.pop();
    }

    const bandColIndices = new Set<number>();
    const sectorColIndices = new Set<number>();
    const techColIndices = new Set<number>();
    headers.forEach((h, idx) => {
      const lower = h.toLowerCase();
      if (/\b(?:band|freq|frekuensi|system|layer|tech)\b/.test(lower)) {
        bandColIndices.add(idx);
      }
      if (/\b(?:sector|sektor|sec)(?:\s*id)?\b/.test(lower)) {
        sectorColIndices.add(idx);
      }
      if (/\b(?:cell\s*name|tech|system|layer)\b/.test(lower)) {
        techColIndices.add(idx);
      }
    });

    for (let r = headerRowNumber + 1; r <= trackerSheet.rowCount; r++) {
      const values = getRowValues(trackerSheet.getRow(r), headers.length);
      if (values.every((v) => !v)) continue;

      const techText = Array.from(techColIndices)
        .map((idx) => values[idx])
        .join(' ');
      const rowTechPrefix: 'L' | 'N' | undefined = /5g|\bnr\b/i.test(techText)
        ? 'N'
        : /4g|\blte\b/i.test(techText)
          ? 'L'
          : undefined;

      const record: Record<string, string> = {};
      for (let c = 0; c < headers.length; c++) {
        const key = headers[c];
        const val = values[c];
        if (key && val) {
          record[key] = val;
        }
        if (val && bandColIndices.has(c)) {
          for (const band of extractBandsFromCell(val, true, rowTechPrefix)) {
            trackerBandSet.add(band);
          }
        }
        if (val && sectorColIndices.has(c)) {
          for (const sec of extractSectors(val)) {
            sectorSet.add(sec);
          }
        }
      }

      if (Object.keys(record).length > 0) {
        trackerRows.push(record);
      }
    }
  } else {
    warnings.push(
      `Baris header pada sheet "${trackerSheet.name}" belum terdeteksi otomatis. Cek trackerPreview untuk menyesuaikan.`
    );
  }

  const sheetBands = Array.from(sheetBandSet).sort();
  const trackerBands = Array.from(trackerBandSet).sort();

  return {
    sheetNames,
    sheets,
    trackerSheetName: trackerSheet.name,
    headerRowNumber,
    headers,
    activeBands: trackerBands.length > 0 ? trackerBands : sheetBands,
    sheetBands,
    trackerBands,
    sectors: Array.from(sectorSet).sort((a, b) => a - b),
    trackerRows,
    trackerPreview,
    warnings,
  };
}
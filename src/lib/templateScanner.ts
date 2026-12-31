import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import rulesConfig from '../config/rules.config.json';
import type {
  PhotoCategory,
  PhotoPhase,
  SheetRole,
  TemplateScanResult,
  TemplateSheetSlots,
  TemplateSlot,
  SlotKind,
} from '../types/site';

type KnownCategory = Exclude<PhotoCategory, 'UNKNOWN'>;
type ExplicitPhase = Exclude<PhotoPhase, 'GENERAL' | 'UNKNOWN'>;

const CATEGORY_ORDER = Object.keys(rulesConfig.categories) as KnownCategory[];
const PHASE_ORDER: ExplicitPhase[] = ['JUSTIFIKASI', 'AFTER', 'BEFORE'];
const VALID_BAND_SET = new Set(rulesConfig.validBands);
const BAND_PATTERN = rulesConfig.validBands.join('|');
const PANORAMIC_ANGLE_SET = new Set(rulesConfig.panoramicAngles);
const DEFAULT_BEFORE_SET = new Set(rulesConfig.defaultBeforeCategories);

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

function getXmlAttr(attrs: string, name: string): string | undefined {
  const regex = new RegExp(`(?:^|\\s)${escapeRegex(name)}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  const match = attrs.match(regex);
  if (!match) return undefined;
  return unescapeXml(match[1] ?? match[2] ?? '');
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

function getDirName(filePath: string): string {
  const idx = filePath.lastIndexOf('/');
  return idx >= 0 ? filePath.slice(0, idx) : '';
}

function getRelsPath(filePath: string): string {
  const dir = getDirName(filePath);
  const name = filePath.slice(dir ? dir.length + 1 : 0);
  return dir ? `${dir}/_rels/${name}.rels` : `_rels/${name}.rels`;
}

function colToLetter(zeroBasedCol: number): string {
  let n = zeroBasedCol + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function normalizeWords(rawText: string): string {
  return rawText
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function hasKeyword(normalizedText: string, keyword: string): boolean {
  if (!normalizedText) return false;
  const pattern = new RegExp(`(?:^|\\s)${escapeRegex(keyword.toLowerCase())}(?:\\s|$)`);
  return pattern.test(normalizedText);
}

function getCellText(value: ExcelJS.CellValue): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value.replace(/\s+/g, ' ').trim();
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);

  if (typeof value === 'object') {
    if ('richText' in value && Array.isArray(value.richText)) {
      return value.richText
        .map((part) => part.text)
        .join('')
        .replace(/\s+/g, ' ')
        .trim();
    }
    if ('result' in value && value.result !== undefined) {
      return getCellText(value.result as ExcelJS.CellValue);
    }
    if ('text' in value && value.text !== undefined) {
      return String(value.text).replace(/\s+/g, ' ').trim();
    }
    if ('error' in value) return '';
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

function detectCategoryFromLabel(label: string): PhotoCategory {
  const norm = normalizeWords(label);
  for (const cat of CATEGORY_ORDER) {
    if (rulesConfig.categories[cat].some((kw) => hasKeyword(norm, kw))) {
      return cat;
    }
  }
  return 'UNKNOWN';
}

function detectPhaseFromLabel(label: string, category: PhotoCategory): PhotoPhase {
  const norm = normalizeWords(label);
  for (const phase of PHASE_ORDER) {
    if (rulesConfig.phases[phase].some((kw) => hasKeyword(norm, kw))) {
      return phase;
    }
  }
  if (
    category === 'TOWER' ||
    category === 'PANORAMIC' ||
    category === 'EHS' ||
    category === 'RRU'
  ) {
    return 'GENERAL';
  }
  if (DEFAULT_BEFORE_SET.has(category)) {
    return 'BEFORE';
  }
  return 'UNKNOWN';
}

function parseRels(xml: string, baseDir: string): Array<{ id: string; type: string; target: string }> {
  const rels: Array<{ id: string; type: string; target: string }> = [];
  for (const match of xml.matchAll(/<Relationship\s([^>]*?)\/?>/g)) {
    const attrs = match[1];
    const id = getXmlAttr(attrs, 'Id');
    const type = getXmlAttr(attrs, 'Type') ?? '';
    const target = getXmlAttr(attrs, 'Target');
    if (id && target) {
      rels.push({ id, type, target: resolveZipPath(baseDir, target) });
    }
  }
  return rels;
}

function parseAngle(text: string): number | undefined {
  const trimmed = text.replace(/°/g, '').trim();
  if (!/^\d{1,3}$/.test(trimmed)) return undefined;
  const deg = Number(trimmed);
  return PANORAMIC_ANGLE_SET.has(deg) ? deg : undefined;
}

function parseSectorLine(text: string): { sector?: number; targetValue?: string } {
  const match = text.match(/\b(?:sec(?:tor)?|sektor|s)\s*([1-6])\b(?:\s*=\s*(.+))?/i);
  if (!match) return {};
  const sector = Number(match[1]);
  const targetValue = match[2]?.trim() || undefined;
  return { sector, targetValue };
}

interface RawAnchor {
  anchorIndex: number;
  fromCol: number;
  fromRow: number;
  toCol: number;
  toRow: number;
  kind: SlotKind;
  shapeName: string;
  rId: string;
}

function parseDrawingAnchors(drawingXml: string): {
  anchors: RawAnchor[];
  skippedShapeCount: number;
} {
  const anchors: RawAnchor[] = [];
  let skippedShapeCount = 0;

  const blockRegex = /<xdr:(twoCellAnchor|oneCellAnchor)\b[^>]*>([\s\S]*?)<\/xdr:\1>/g;
  let anchorIndex = 0;

  for (const match of drawingXml.matchAll(blockRegex)) {
    anchorIndex += 1;
    const body = match[2];

    const fromBlock = body.match(/<xdr:from>([\s\S]*?)<\/xdr:from>/)?.[1];
    if (!fromBlock) continue;

    const fromCol = Number(fromBlock.match(/<xdr:col>(\d+)<\/xdr:col>/)?.[1]);
    const fromRow = Number(fromBlock.match(/<xdr:row>(\d+)<\/xdr:row>/)?.[1]);
    if (Number.isNaN(fromCol) || Number.isNaN(fromRow)) continue;

    const toBlock = body.match(/<xdr:to>([\s\S]*?)<\/xdr:to>/)?.[1];
    const toCol = toBlock
      ? Number(toBlock.match(/<xdr:col>(\d+)<\/xdr:col>/)?.[1] ?? fromCol)
      : fromCol;
    const toRow = toBlock
      ? Number(toBlock.match(/<xdr:row>(\d+)<\/xdr:row>/)?.[1] ?? fromRow)
      : fromRow;

    const rIdMatch = body.match(/<a:blip\b[^>]*\br:(?:embed|link)\s*=\s*(?:"([^"]+)"|'([^']+)')/);
    const rId = rIdMatch ? (rIdMatch[1] ?? rIdMatch[2] ?? '') : '';

    if (!rId) {
      skippedShapeCount += 1;
      continue;
    }

    const kind: SlotKind = /<xdr:pic\b/.test(body) ? 'PIC' : 'SP';
    const nameMatch = body.match(/<xdr:cNvPr\b[^>]*\bname\s*=\s*(?:"([^"]*)"|'([^']*)')/);
    const shapeName = nameMatch ? unescapeXml(nameMatch[1] ?? nameMatch[2] ?? '') : '';

    anchors.push({
      anchorIndex,
      fromCol,
      fromRow,
      toCol,
      toRow,
      kind,
      shapeName,
      rId,
    });
  }

  return { anchors, skippedShapeCount };
}

function getWorksheetCellText(ws: ExcelJS.Worksheet, row1: number, col1: number): string {
  if (row1 < 1 || col1 < 1) return '';
  return getCellText(ws.getRow(row1).getCell(col1).value);
}

export async function scanTemplateSlots(
  data: ArrayBuffer
): Promise<TemplateScanResult> {
  const zip = await JSZip.loadAsync(data);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(data);

  const warnings: string[] = [];

  const workbookXml = await zip.file('xl/workbook.xml')?.async('string');
  const workbookRelsXml = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!workbookXml || !workbookRelsXml) {
    warnings.push('Struktur OpenXML workbook tidak lengkap (workbook.xml atau .rels hilang).');
    return { sheets: [], totalSlots: 0, sharedMediaFiles: 0, warnings };
  }

  const wbRelMap = new Map<string, string>();
  for (const rel of parseRels(workbookRelsXml, 'xl')) {
    wbRelMap.set(rel.id, rel.target);
  }

  const sheetResults: TemplateSheetSlots[] = [];
  const allSlots: TemplateSlot[] = [];

  for (const match of workbookXml.matchAll(/<sheet\s([^>]*?)\/?>/g)) {
    const attrs = match[1];
    const sheetName = getXmlAttr(attrs, 'name');
    const relId = getXmlAttr(attrs, 'r:id');
    if (!sheetName || !relId) continue;

    const sheetXmlPath = wbRelMap.get(relId);
    const detectedBands = extractBandsFromSheetName(sheetName);
    const role = classifySheetRole(sheetName, detectedBands);

    if (!sheetXmlPath) {
      sheetResults.push({
        sheetName,
        role,
        detectedBands,
        slotCount: 0,
        skippedShapeCount: 0,
        slots: [],
      });
      continue;
    }

    const sheetRelsPath = getRelsPath(sheetXmlPath);
    const sheetRelsXml = await zip.file(sheetRelsPath)?.async('string');
    if (!sheetRelsXml) {
      sheetResults.push({
        sheetName,
        role,
        detectedBands,
        slotCount: 0,
        skippedShapeCount: 0,
        slots: [],
      });
      continue;
    }

    const sheetRels = parseRels(sheetRelsXml, getDirName(sheetXmlPath));
    const drawingRel = sheetRels.find(
      (r) => r.type.endsWith('/drawing') || /\/drawing\d+\.xml$/i.test(r.target)
    );

    if (!drawingRel) {
      sheetResults.push({
        sheetName,
        role,
        detectedBands,
        slotCount: 0,
        skippedShapeCount: 0,
        slots: [],
      });
      continue;
    }

    const drawingPath = drawingRel.target;
    const drawingRelsPath = getRelsPath(drawingPath);
    const drawingXml = await zip.file(drawingPath)?.async('string');
    if (!drawingXml) {
      warnings.push(`File drawing tidak ditemukan untuk sheet "${sheetName}": ${drawingPath}`);
      continue;
    }

    const drawingRelsXml = await zip.file(drawingRelsPath)?.async('string');
    const mediaMap = new Map<string, string>();
    if (drawingRelsXml) {
      for (const rel of parseRels(drawingRelsXml, getDirName(drawingPath))) {
        mediaMap.set(rel.id, rel.target);
      }
    }

    const ws = workbook.getWorksheet(sheetName);
    const { anchors, skippedShapeCount } = parseDrawingAnchors(drawingXml);
    const sheetSlots: TemplateSlot[] = [];

    for (const anchor of anchors) {
      const mediaPath = mediaMap.get(anchor.rId) ?? '';
      if (!mediaPath) {
        warnings.push(
          `Relasi gambar "${anchor.rId}" tidak ditemukan di ${drawingRelsPath} (sheet "${sheetName}").`
        );
        continue;
      }

      const anchorRange = `${colToLetter(anchor.fromCol)}${anchor.fromRow + 1}:${colToLetter(anchor.toCol)}${anchor.toRow + 1}`;
      let category: PhotoCategory = 'UNKNOWN';
      let phase: PhotoPhase = 'UNKNOWN';
      let sector: number | undefined;
      let angleDeg: number | undefined;
      let targetValue: string | undefined;
      let sectionLabel: string | undefined;
      let sectorLabel: string | undefined;

      if (role === 'PANORAMA') {
        category = 'PANORAMIC';
        phase = 'GENERAL';
        angleDeg = parseAngle(anchor.shapeName);
        if (angleDeg === undefined && ws) {
          const belowText = getWorksheetCellText(ws, anchor.toRow + 2, anchor.fromCol + 1);
          angleDeg = parseAngle(belowText);
          sectionLabel = belowText || undefined;
        } else {
          sectionLabel = anchor.shapeName || undefined;
        }
      } else if (role === 'EHS') {
        category = 'EHS';
        phase = 'GENERAL';
      } else if (ws) {
        const directAbove = getWorksheetCellText(ws, anchor.fromRow, anchor.fromCol + 1);
        const parsedSec = parseSectorLine(directAbove);
        if (parsedSec.sector !== undefined) {
          sector = parsedSec.sector;
          targetValue = parsedSec.targetValue;
          sectorLabel = directAbove;
        }

        // Lewati baris "Sector X = ..." agar nilai seperti "RET" tidak memutus pencarian judul di atasnya
        const startOffset = parsedSec.sector !== undefined ? 1 : 0;
        const maxLookback = 3;
        for (let offset = startOffset; offset <= maxLookback; offset++) {
          const row1 = anchor.fromRow - offset;
          if (row1 < 1) break;

          const colText = getWorksheetCellText(ws, row1, anchor.fromCol + 1);
          const colAText = anchor.fromCol > 0 ? getWorksheetCellText(ws, row1, 1) : '';
          const candidates = [colText, colAText].filter(Boolean);

          for (const candidate of candidates) {
            const matchedCat = detectCategoryFromLabel(candidate);
            if (matchedCat !== 'UNKNOWN') {
              category = matchedCat;
              sectionLabel = candidate;
              break;
            }
          }

          if (category !== 'UNKNOWN') break;
        }

        // Fallback jika memang tidak ada judul section di atas baris "Sector X = ..."
        if (category === 'UNKNOWN' && sectorLabel) {
          const fallbackCat = detectCategoryFromLabel(sectorLabel);
          if (fallbackCat !== 'UNKNOWN') {
            category = fallbackCat;
            sectionLabel = sectorLabel;
          }
        }

        phase = sectionLabel ? detectPhaseFromLabel(sectionLabel, category) : 'UNKNOWN';
      }

      const slot: TemplateSlot = {
        id: `${sheetName}::${anchorRange}`,
        sheetName,
        sheetRole: role,
        sheetBands: detectedBands,
        drawingPath,
        drawingRelsPath,
        anchorIndex: anchor.anchorIndex,
        anchorRange,
        fromCol: anchor.fromCol,
        fromRow: anchor.fromRow,
        toCol: anchor.toCol,
        toRow: anchor.toRow,
        kind: anchor.kind,
        shapeName: anchor.shapeName,
        rId: anchor.rId,
        mediaPath,
        sharedMediaCount: 1,
        category,
        phase,
        ...(sector !== undefined ? { sector } : {}),
        ...(angleDeg !== undefined ? { angleDeg } : {}),
        ...(targetValue !== undefined ? { targetValue } : {}),
        ...(sectionLabel !== undefined ? { sectionLabel } : {}),
        ...(sectorLabel !== undefined ? { sectorLabel } : {}),
      };

      sheetSlots.push(slot);
      allSlots.push(slot);
    }

    sheetSlots.sort((a, b) => a.fromRow - b.fromRow || a.fromCol - b.fromCol);

    sheetResults.push({
      sheetName,
      role,
      detectedBands,
      drawingPath,
      slotCount: sheetSlots.length,
      skippedShapeCount,
      slots: sheetSlots,
    });
  }

  const mediaUsage = new Map<string, number>();
  for (const slot of allSlots) {
    mediaUsage.set(slot.mediaPath, (mediaUsage.get(slot.mediaPath) ?? 0) + 1);
  }

  let sharedMediaFiles = 0;
  for (const count of mediaUsage.values()) {
    if (count > 1) sharedMediaFiles += 1;
  }

  for (const slot of allSlots) {
    slot.sharedMediaCount = mediaUsage.get(slot.mediaPath) ?? 1;
  }

  if (sharedMediaFiles > 0) {
    warnings.push(
      `Ada ${sharedMediaFiles} file gambar di xl/media/ yang dipakai ulang oleh lebih dari 1 slot. Modul injector wajib membuat rId/file unik saat replace.`
    );
  }

  return {
    sheets: sheetResults,
    totalSlots: allSlots.length,
    sharedMediaFiles,
    warnings,
  };
}
import rulesConfig from '../config/rules.config.json';
import type {
  DeviceType,
  PhotoCategory,
  PhotoPhase,
  SitePhoto,
} from '../types/site';

type KnownCategory = Exclude<PhotoCategory, 'UNKNOWN'>;
type ExplicitPhase = Exclude<PhotoPhase, 'GENERAL' | 'UNKNOWN'>;

const CATEGORY_ORDER = Object.keys(rulesConfig.categories) as KnownCategory[];
const PHASE_ORDER: ExplicitPhase[] = ['JUSTIFIKASI', 'AFTER', 'BEFORE'];
const VALID_BAND_SET = new Set(rulesConfig.validBands);
const PANORAMIC_ANGLE_SET = new Set(rulesConfig.panoramicAngles);
const DEFAULT_BEFORE_SET = new Set(rulesConfig.defaultBeforeCategories);
const IGNORE_FOLDERS = rulesConfig.folderRoles.ignore;
const OPTIONAL_KEEP_FOLDERS = rulesConfig.folderRoles.optionalKeep;
const PRIORITY_KEYWORDS = rulesConfig.priorityKeywords;
const IGNORE_FILE_KEYWORDS = rulesConfig.ignoreFileKeywords;

const EXPLICIT_ANT_PHRASES = [
  'full antenna',
  'full antena',
  'full atnea',
  'full ant',
  'fullant',
  'bottom antenna',
  'bottom ant',
  'type antenna',
  'antenna type',
  'type antena',
  'tipe antena',
  'ant type',
  'anttype',
  'type ant',
  'tipe ant',
  'antenna height',
  'ant height',
  'antheight',
  'mechanical tilt',
  'mech tilt',
  'mechtilt',
  'electrical tilt',
  'elec tilt',
  'electilt',
];

function escapeRegex(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function splitPath(rawPath: string): { folderPath: string; fileName: string; baseName: string } {
  const unified = rawPath.replace(/\\/g, '/').trim();
  const lastSlash = unified.lastIndexOf('/');
  const folderPath = lastSlash >= 0 ? unified.slice(0, lastSlash) : '';
  const fileName = lastSlash >= 0 ? unified.slice(lastSlash + 1) : unified;
  const baseName = fileName.replace(/\.[^.]+$/, '');
  return { folderPath, fileName, baseName };
}

function extractCapturedAt(baseName: string): number | undefined {
  const compact = baseName.match(
    /(?:^|\D)(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])[_\-\s]?([01]\d|2[0-3])([0-5]\d)([0-5]\d)(?:\D|$)/
  );
  if (compact) {
    const [, y, mo, d, h, mi, s] = compact;
    return new Date(Number(y), Number(mo) - 1, Number(d), Number(h), Number(mi), Number(s)).getTime();
  }

  const dashed = baseName.match(
    /(?:^|\D)(20\d{2})[_\-](0[1-9]|1[0-2])[_\-](0[1-9]|[12]\d|3[01])[_\-\s]([01]\d|2[0-3])[_\-.:]([0-5]\d)(?:[_\-.:]([0-5]\d))?(?:\D|$)/
  );
  if (dashed) {
    const [, y, mo, d, h, mi, s = '0'] = dashed;
    return new Date(Number(y), Number(mo) - 1, Number(d), Number(h), Number(mi), Number(s)).getTime();
  }

  return undefined;
}

function stripNoise(rawText: string): string {
  return rawText
    .replace(/timephoto[_\-\s]*\d{8}[_\-\s]*\d{6}/gi, ' ')
    .replace(/\b\d{4}[_\-]\d{2}[_\-]\d{2}[_\-\s]\d{2}[_\-.:]\d{2}(?:[_\-.:]\d{2})?\b/g, ' ')
    .replace(/\bimg[_\-\s]*(?:\d{8}[_\-\s]*\d{6}|\d{8}[_\-\s]*wa\d+|\d+)\b/gi, ' ')
    .replace(/\b\d{8}[_\-\s]\d{6}\b/g, ' ')
    .replace(/\b(?:dsc|pxl|vid|mvimg|screenshot)[_\-\s]*\d+(?:[_\-\s]*\d+)?\b/gi, ' ')
    .replace(/\bwa[_\-\s]*\d+\b/gi, ' ')
    .replace(/\b\d{13,}\b/g, ' ');
}

function stripSiteIdPattern(folderPath: string): string {
  return folderPath.replace(/\b[A-Za-z]{2,4}-[A-Za-z]{2,4}-[A-Za-z]{2,4}-\d{3,5}\b/g, ' ');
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

function detectFolderFlags(folderPath: string): { isIgnored: boolean; isOptionalKeep: boolean; inRruFolder: boolean } {
  const segments = folderPath
    .split('/')
    .map((s) => normalizeWords(s))
    .filter(Boolean);

  const isIgnored = segments.some((seg) => IGNORE_FOLDERS.some((kw) => seg === kw || hasKeyword(seg, kw)));
  const isOptionalKeep = segments.some((seg) =>
    OPTIONAL_KEEP_FOLDERS.some((kw) => seg === kw || hasKeyword(seg, kw))
  );
  const inRruFolder = segments.some((seg) => hasKeyword(seg, 'rru') || hasKeyword(seg, 'rfu') || hasKeyword(seg, 'rrh'));

  return { isIgnored, isOptionalKeep, inRruFolder };
}

function detectPhase(folderNorm: string, fileNorm: string, isOptionalKeep: boolean): { phase: PhotoPhase; explicit: boolean } {
  for (const phase of PHASE_ORDER) {
    if (rulesConfig.phases[phase].some((kw) => hasKeyword(fileNorm, kw))) {
      return { phase, explicit: true };
    }
  }
  for (const phase of PHASE_ORDER) {
    if (rulesConfig.phases[phase].some((kw) => hasKeyword(folderNorm, kw))) {
      return { phase, explicit: true };
    }
  }
  if (isOptionalKeep) {
    return { phase: 'JUSTIFIKASI', explicit: true };
  }
  return { phase: 'UNKNOWN', explicit: false };
}

function detectCategory(folderNorm: string, fileNorm: string, inRruFolder: boolean): PhotoCategory {
  const fileHasExplicitAntPhrase = EXPLICIT_ANT_PHRASES.some((kw) => hasKeyword(fileNorm, kw));
  const fileHasRruToken = rulesConfig.categories.RRU.some((kw) => hasKeyword(fileNorm, kw));

  // Jika nama file eksplisit bertanda RRU (dan bukan frasa antena spesifik), prioritaskan RRU
  // agar "rru_s1_port" atau "rru_sn" tidak salah terbaca BOTTOM_ANT / ANT_TYPE.
  if (fileHasRruToken && !fileHasExplicitAntPhrase) {
    return 'RRU';
  }

  for (const cat of CATEGORY_ORDER) {
    if (rulesConfig.categories[cat].some((kw) => hasKeyword(fileNorm, kw))) {
      return cat;
    }
  }

  if (inRruFolder) {
    return 'RRU';
  }

  for (const cat of CATEGORY_ORDER) {
    if (rulesConfig.categories[cat].some((kw) => hasKeyword(folderNorm, kw))) {
      return cat;
    }
  }

  return 'UNKNOWN';
}

function extractSectors(rawSegment: string): number[] {
  const prepared = rawSegment
    .toLowerCase()
    .replace(/[\\/_.]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  const found = new Set<number>();

  // Multi-sector dengan penghubung eksplisit: "s2&3", "sec 1 & 2 & 3", "sec 2,3", "s2 dan 3"
  // ('-' sengaja dikecualikan agar "s1-2.jpg" tidak salah dianggap sector 1 & 2; "s1-s2" tetap tertangkap singleRegex)
  const compoundRegex =
    /\b(?:sec(?:tor)?|sektor|s|aau)\s*([1-3](?:\s*(?:&|,|dan|and)\s*(?:(?:sec(?:tor)?|sektor|s|aau)\s*)?[1-3])+)\b/gi;
  for (const match of prepared.matchAll(compoundRegex)) {
    for (const d of match[1].matchAll(/[1-3]/g)) {
      found.add(Number(d[0]));
    }
  }

  // Format rapat: "s1s2", "s1s2s3", "sec1sec2"
  const compactRegex = /\b((?:(?:sec(?:tor)?|sektor|s)[1-3]){2,3})\b/gi;
  for (const match of prepared.matchAll(compactRegex)) {
    for (const d of match[1].matchAll(/[1-3]/g)) {
      found.add(Number(d[0]));
    }
  }

  // Single sector: "s1", "sec 2", "sector 3", "AAU2", serta "s1-s2"
  const singleRegex = /\b(?:sec(?:tor)?|sektor|s|aau)\s*([1-3])\b/gi;
  for (const match of prepared.matchAll(singleRegex)) {
    found.add(Number(match[1]));
  }

  return Array.from(found).sort((a, b) => a - b);
}

function isValidOrZeroTypoBand(num: number): boolean {
  if (VALID_BAND_SET.has(num)) return true;
  if (num >= 1000 && num % 10 === 0 && VALID_BAND_SET.has(num / 10)) return true;
  return false;
}

function extractBands(rawText: string): { bands: string[]; unknownBands: string[]; typoFixed: boolean } {
  const bandAlternation = rulesConfig.validBands.join('|');
  const bandRegex = new RegExp(`\\b([ln])?\\s*(${bandAlternation})(0)?\\b`, 'gi');
  const cleaned = rawText.replace(/[\\/_,&\-]+/g, ' ');

  const found = new Set<string>();
  const unknown = new Set<string>();
  let typoFixed = false;
  let lastPrefix: string | undefined;
  let lastEnd = -1;

  for (const match of cleaned.matchAll(bandRegex)) {
    const start = match.index ?? 0;
    const rawPrefix = match[1]?.toUpperCase();
    const bandNum = Number(match[2]);
    const extraZero = match[3];

    if (!VALID_BAND_SET.has(bandNum)) continue;
    if (extraZero) typoFixed = true;

    const gap = lastEnd >= 0 ? cleaned.slice(lastEnd, start) : '';
    const isAdjacent = lastEnd >= 0 && /^[\s]*(?:dan|and)?[\s]*$/i.test(gap) && gap.length <= 6;

    let prefix = rawPrefix;
    if (!prefix && isAdjacent && lastPrefix) {
      prefix = lastPrefix;
    }

    found.add(prefix ? `${prefix}${bandNum}` : `${bandNum}`);
    lastPrefix = prefix ?? (isAdjacent ? lastPrefix : undefined);
    lastEnd = start + match[0].length;
  }

  // Deteksi band asing berawalan L/N (contoh: L350, N3500, L755)
  for (const m of cleaned.matchAll(/\b([ln])\s*(\d{3,5})\b/gi)) {
    const num = Number(m[2]);
    if (!isValidOrZeroTypoBand(num)) {
      unknown.add(`${m[1].toUpperCase()}${m[2]}`);
    }
  }

  // Deteksi band asing di belakang band valid dalam rangkaian (contoh: L850/350, L1800_2500)
  const validBandStartRe = new RegExp(`\\b(?:[ln]\\s*)?(?:${bandAlternation})0?\\b`, 'gi');
  for (const m of cleaned.matchAll(validBandStartRe)) {
    let cursor = (m.index ?? 0) + m[0].length;
    while (cursor < cleaned.length) {
      const rest = cleaned.slice(cursor);
      const nextToken = rest.match(/^\s+(?:dan\s+|and\s+)?([ln])?\s*(\d{3,5})\b/i);
      if (!nextToken) break;
      const num = Number(nextToken[2]);
      const looksLikeYear = !nextToken[1] && num >= 2000 && num <= 2039;
      if (!looksLikeYear && !isValidOrZeroTypoBand(num)) {
        unknown.add(nextToken[1] ? `${nextToken[1].toUpperCase()}${nextToken[2]}` : nextToken[2]);
      }
      cursor += nextToken[0].length;
    }
  }

  return {
    bands: Array.from(found),
    unknownBands: Array.from(unknown),
    typoFixed,
  };
}

function extractPanoramicAngle(cleanBaseName: string): number | undefined {
  const explicitMatch = cleanBaseName.match(/\b(\d{1,3})\s*(?:\u00b0|deg(?:ree)?s?|derajat|djt)\b/i);
  if (explicitMatch) {
    const deg = Number(explicitMatch[1]);
    if (deg >= 0 && deg <= 360) return deg;
  }

  const numMatches = cleanBaseName.matchAll(/\b(\d{1,3})\b/g);
  for (const match of numMatches) {
    const deg = Number(match[1]);
    if (PANORAMIC_ANGLE_SET.has(deg)) return deg;
  }

  return undefined;
}

function detectDevice(combinedNorm: string, category: PhotoCategory): DeviceType {
  if (/\baau\s*[1-3]?\b/i.test(combinedNorm)) return 'AAU';
  if (category === 'RRU' || /\b(?:rru|rfu|rrh)\b/i.test(combinedNorm)) return 'RRU';
  if (category === 'PANORAMIC') return 'PANORAMIC';
  if (category === 'TOWER') return 'TOWER';
  if (DEFAULT_BEFORE_SET.has(category)) return 'ANTENNA';
  return 'UNKNOWN';
}

export function tokenizePhotoPath(rawPath: string, id: string): SitePhoto {
  const { folderPath, fileName, baseName } = splitPath(rawPath);
  const capturedAt = extractCapturedAt(baseName);
  const cleanFileName = stripNoise(baseName);
  const cleanFolderForBands = stripSiteIdPattern(folderPath);
  const folderNorm = normalizeWords(folderPath);
  const fileNorm = normalizeWords(cleanFileName);
  const combinedNorm = `${folderNorm} ${fileNorm}`.trim();

  const flags: string[] = [];
  const { isIgnored, isOptionalKeep, inRruFolder } = detectFolderFlags(folderPath);

  if (isIgnored) {
    flags.push('IGNORED_NON_AUDIT');
  }
  if (IGNORE_FILE_KEYWORDS.some((kw) => hasKeyword(fileNorm, kw))) {
    flags.push('IGNORED_BY_LABEL');
  }
  if (PRIORITY_KEYWORDS.some((kw) => hasKeyword(fileNorm, kw))) {
    flags.push('PRIORITY_PICK');
  }
  if (isOptionalKeep) {
    flags.push('OPTIONAL_FOLDER');
  }

  // 1. Kategori & Device
  const category = detectCategory(folderNorm, fileNorm, inRruFolder);
  const device = detectDevice(combinedNorm, category);

  // 2. Phase
  let { phase, explicit: isPhaseExplicit } = detectPhase(folderNorm, fileNorm, isOptionalKeep);
  const isGeneralCat =
    category === 'TOWER' ||
    category === 'PANORAMIC' ||
    category === 'EHS' ||
    category === 'RRU';

  if (isGeneralCat && phase !== 'JUSTIFIKASI') {
    phase = 'GENERAL';
    isPhaseExplicit = false;
  } else if (phase === 'UNKNOWN') {
    if (DEFAULT_BEFORE_SET.has(category)) {
      phase = 'BEFORE';
      flags.push('PHASE_DEFAULTED_TO_BEFORE');
    } else if (device === 'AAU') {
      phase = 'GENERAL';
    }
  }

  // 3. Sectors (token di nama file mengalahkan folder induk)
  const folderSectors = extractSectors(folderPath);
  const fileSectors = extractSectors(cleanFileName);
  let sectors: number[] = [];

  if (fileSectors.length > 0 && folderSectors.length > 0) {
    sectors = fileSectors;
    if (fileSectors.join(',') !== folderSectors.join(',')) {
      flags.push('SECTOR_CONFLICT');
    }
  } else {
    sectors = fileSectors.length > 0 ? fileSectors : folderSectors;
  }

  // 4. Bands & deteksi band asing
  const { bands, unknownBands, typoFixed } = extractBands(`${cleanFolderForBands} ${cleanFileName}`);
  if (typoFixed) flags.push('TYPO_FIXED');
  if (unknownBands.length > 0) {
    flags.push('UNKNOWN_BAND');
    for (const ub of unknownBands) {
      flags.push(`UNKNOWN_BAND:${ub}`);
    }
  }
  if (/\bmimo\b/i.test(combinedNorm)) flags.push('MIMO_TAGGED');

  // 5. Sudut Panoramic
  let angleDeg: number | undefined;
  if (category === 'PANORAMIC') {
    angleDeg = extractPanoramicAngle(cleanFileName);
    if (angleDeg === undefined) {
      flags.push('NEEDS_TIMESTAMP_SORT');
    }
  }

  // 6. Hitung skor confidence
  let confidence = 0;

  if (flags.includes('IGNORED_NON_AUDIT') || flags.includes('IGNORED_BY_LABEL')) {
    confidence = 0;
  } else {
    if (category !== 'UNKNOWN') confidence += 0.45;
    if (isPhaseExplicit) {
      confidence += 0.25;
    } else if (phase === 'GENERAL') {
      confidence += category === 'TOWER' || category === 'EHS' || category === 'PANORAMIC' ? 0.25 : 0.2;
    } else if (phase === 'BEFORE') {
      confidence += 0.15;
    }

    if (category === 'TOWER' || category === 'EHS') {
      confidence += 0.3;
    } else if (category === 'PANORAMIC') {
      if (angleDeg !== undefined) confidence += 0.3;
      else confidence = Math.min(confidence, 0.65);
    } else if (device === 'ANTENNA' || device === 'RRU' || device === 'AAU') {
      if (sectors.length > 0) confidence += 0.25;
      if (device === 'RRU' && bands.length > 0) confidence += 0.05;
      if (device === 'RRU' && bands.length === 0) flags.push('BAND_MISSING');
    }

    if (category === 'UNKNOWN') confidence = Math.min(confidence, 0.4);
    if (flags.includes('TYPO_FIXED') || flags.includes('SECTOR_CONFLICT') || flags.includes('UNKNOWN_BAND')) {
      confidence = Math.min(confidence, 0.75);
    }

    confidence = Math.round(Math.min(confidence, 1) * 100) / 100;

    if (confidence < 0.8 && !flags.includes('NEEDS_REVIEW')) {
      flags.push('NEEDS_REVIEW');
    }
  }

  return {
    id,
    rawPath,
    fileName,
    phase,
    device,
    sectors,
    bands,
    category,
    ...(angleDeg !== undefined ? { angleDeg } : {}),
    ...(capturedAt !== undefined ? { capturedAt } : {}),
    confidence,
    flags,
  };
}
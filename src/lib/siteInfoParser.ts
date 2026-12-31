import type { SiteInfo, SiteInfoParseResult } from '../types/site';

function normalizeKey(rawKey: string): string {
  return rawKey.toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function parseMeters(rawValue: string): number | undefined {
  const match = rawValue.replace(',', '.').match(/-?\d+(?:\.\d+)?/);
  return match ? Number(match[0]) : undefined;
}

function parseNumberList(rawValue: string): number[] | undefined {
  const parts = rawValue
    .replace(/°/g, '')
    .split('/')
    .map((item) => item.trim())
    .filter(Boolean);

  if (parts.length === 0) return undefined;

  const numbers = parts.map((item) => Number(item.replace(',', '.')));
  if (numbers.some((n) => Number.isNaN(n))) return undefined;

  return numbers;
}

function parseCoordinates(
  rawValue: string,
  normalizedKey: string,
  warnings: string[]
): { lat?: number; long?: number } {
  const match = rawValue.match(/(-?\d+(?:\.\d+)?)\s*[,;\s]\s*(-?\d+(?:\.\d+)?)/);
  if (!match) {
    warnings.push(`Format koordinat tidak dikenali: "${rawValue}"`);
    return {};
  }

  const first = Number(match[1]);
  const second = Number(match[2]);

  const isLat = (n: number) => n >= -11.5 && n <= 6.5;
  const isLong = (n: number) => n >= 94.5 && n <= 141.5;

  if (isLat(first) && isLong(second)) {
    if (normalizedKey === 'LONGLAT') {
      warnings.push(
        `Urutan koordinat dikoreksi otomatis: label "LONGLAT" berisi Lat=${first}, Long=${second}`
      );
    }
    return { lat: first, long: second };
  }

  if (isLong(first) && isLat(second)) {
    if (normalizedKey === 'LATLONG') {
      warnings.push(
        `Urutan koordinat dikoreksi otomatis: label "LATLONG" berisi Long=${first}, Lat=${second}`
      );
    }
    return { lat: second, long: first };
  }

  warnings.push(
    `Koordinat di luar rentang wilayah Indonesia: "${rawValue}" — silakan cek manual.`
  );
  return {};
}

export function parseSiteInfo(rawText: string): SiteInfoParseResult {
  const data: SiteInfo = {};
  const warnings: string[] = [];
  const rawUnmatchedLines: string[] = [];

  const lines = rawText.split(/\r?\n/);

  for (const line of lines) {
    const trimmed = line.trim();

    // Lewati baris kosong dan garis pemisah (===, ---, ***)
    if (!trimmed || /^[=\-_*~]{3,}$/.test(trimmed)) {
      continue;
    }

    const kvMatch = trimmed.match(/^([A-Za-z0-9\s/_.-]+?)\s*[:=]\s*(.+)$/);
    if (!kvMatch) {
      rawUnmatchedLines.push(trimmed);
      continue;
    }

    const key = normalizeKey(kvMatch[1]);
    const value = kvMatch[2].trim();

    switch (key) {
      case 'SITEID':
        data.siteId = value.toUpperCase();
        break;

      case 'SITENAME':
        data.siteName = value;
        break;

      case 'RIGGERNAME':
      case 'RIGGER':
        data.riggerName = value;
        break;

      case 'VISITDATE':
      case 'DATE':
      case 'TANGGALVISIT':
        data.visitDate = value;
        break;

      case 'RNOPIC':
      case 'PICRNO':
      case 'PIC':
        data.rnoPic = value;
        break;

      case 'ACTIVITY':
      case 'AKTIVITAS':
        data.activity = value;
        break;

      case 'LONGLAT':
      case 'LATLONG':
      case 'KOORDINAT':
      case 'COORD': {
        const coords = parseCoordinates(value, key, warnings);
        if (coords.lat !== undefined) data.lat = coords.lat;
        if (coords.long !== undefined) data.long = coords.long;
        break;
      }

      case 'TYPEANT':
      case 'ANTTYPE':
      case 'TIPEANTENA':
        data.antType = value;
        break;

      case 'HTOWER':
      case 'TOWERH':
      case 'TOWERHEIGHT': {
        const meters = parseMeters(value);
        if (meters !== undefined) data.towerHeightM = meters;
        else warnings.push(`Format H TOWER tidak dikenali: "${value}"`);
        break;
      }

      case 'HANT':
      case 'ANTH':
      case 'ANTHEIGHT': {
        const meters = parseMeters(value);
        if (meters !== undefined) data.antHeightM = meters;
        else warnings.push(`Format H ANT tidak dikenali: "${value}"`);
        break;
      }

      case 'AZM':
      case 'AZIMUTH': {
        const arrowParts = value.split(/\s*(?:--+>|==+>|->|=>|→)\s*/);
        const before = parseNumberList(arrowParts[0]);

        if (before) {
          data.azmBefore = before;
          if (before.some((a) => a < 0 || a > 360)) {
            warnings.push(`Ada nilai AZM Before di luar 0–360°: "${arrowParts[0]}"`);
          }
        } else {
          warnings.push(`Format AZM Before tidak dikenali: "${arrowParts[0]}"`);
        }

        if (arrowParts.length >= 2) {
          const after = parseNumberList(arrowParts[1]);
          if (after) {
            data.azmAfter = after;
            if (after.some((a) => a < 0 || a > 360)) {
              warnings.push(`Ada nilai AZM After di luar 0–360°: "${arrowParts[1]}"`);
            }
            if (before && before.length !== after.length) {
              warnings.push(
                `Jumlah sector AZM Before (${before.length}) tidak sama dengan After (${after.length}).`
              );
            }
          } else {
            warnings.push(`Format AZM After tidak dikenali: "${arrowParts[1]}"`);
          }
        }
        break;
      }

      case 'MT':
      case 'MECHTILT':
      case 'MECHANICALTILT': {
        const mtValues = parseNumberList(value);
        if (mtValues) data.mt = mtValues;
        else warnings.push(`Format MT tidak dikenali: "${value}"`);
        break;
      }

      case 'ET':
      case 'ELECTILT':
      case 'ELECTRICALTILT':
        data.et = value;
        break;

      default:
        rawUnmatchedLines.push(trimmed);
        break;
    }
  }

  return { data, warnings, rawUnmatchedLines };
}
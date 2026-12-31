import type {
  MapPhotosOptions,
  MapPhotosResult,
  MatchReason,
  SiteInfo,
  SitePhoto,
  SlotAssignment,
  TemplateScanResult,
  TemplateSlot,
} from '../types/site';

export interface ExtendedMapPhotosOptions extends MapPhotosOptions {
  siteInfo?: SiteInfo;
  allowJustifikasiFallback?: boolean;
  shareUnprefixedRru?: boolean;
}

interface ParsedBand {
  tech?: 'L' | 'N';
  freq: string;
}

interface PlacedSlotMeta {
  sheetName: string;
  category: TemplateSlot['category'];
  phase: TemplateSlot['phase'];
  sector?: number;
  fromRow: number;
}

const REASON_PRIORITY: Record<MatchReason, number> = {
  EXACT: 0,
  UNPREFIXED_BAND: 1,
  MULTIBAND_SHARE: 2,
  AAU_SHEET_MATCH: 3,
  JUSTIFIKASI_FALLBACK: 4,
  BEFORE_REUSED_FOR_AFTER: 5,
};

function isIgnoredPhoto(photo: SitePhoto): boolean {
  return (
    photo.flags.includes('IGNORED_NON_AUDIT') ||
    photo.flags.includes('IGNORED_BY_LABEL')
  );
}

function parseBandToken(raw: string): ParsedBand | undefined {
  const match = raw.trim().toUpperCase().match(/^([LN])?(\d{3,4})$/);
  if (!match) return undefined;
  return {
    tech: match[1] as 'L' | 'N' | undefined,
    freq: match[2],
  };
}

function pickLessStrictReason(a: MatchReason, b: MatchReason): MatchReason {
  return REASON_PRIORITY[b] > REASON_PRIORITY[a] ? b : a;
}

function canReuseBeforeForSlot(slot: TemplateSlot, siteInfo?: SiteInfo): boolean {
  if (slot.phase !== 'AFTER') return false;
  if (!siteInfo) return true;

  const sectorIdx = slot.sector !== undefined ? slot.sector - 1 : -1;
  if (slot.category === 'AZIMUTH' || slot.category === 'VIEW') {
    const beforeVal = sectorIdx >= 0 ? siteInfo.azmBefore?.[sectorIdx] : undefined;
    const afterVal = sectorIdx >= 0 ? siteInfo.azmAfter?.[sectorIdx] : undefined;
    if (beforeVal !== undefined && afterVal !== undefined && beforeVal !== afterVal) {
      return false;
    }
  }

  return true;
}

function evaluateBandFit(
  photo: SitePhoto,
  slot: TemplateSlot,
  activeBandSheetCount: number,
  shareUnprefixedRru: boolean
): { ok: boolean; reason: MatchReason; scoreDelta: number } {
  if (slot.sheetRole !== 'BAND') {
    return { ok: true, reason: 'EXACT', scoreDelta: 30 };
  }

  const sheetBands = slot.sheetBands
    .map(parseBandToken)
    .filter((b): b is ParsedBand => b !== undefined);

  if (photo.bands.length === 0) {
    if (photo.device === 'AAU') {
      const hasNrBand = sheetBands.some((b) => b.tech === 'N');
      if (hasNrBand) return { ok: true, reason: 'AAU_SHEET_MATCH', scoreDelta: 22 };
      const hasHighBand = sheetBands.some((b) => b.freq === '2300' || b.freq === '2600');
      if (hasHighBand) return { ok: true, reason: 'AAU_SHEET_MATCH', scoreDelta: 15 };
      return { ok: false, reason: 'AAU_SHEET_MATCH', scoreDelta: 0 };
    }

    // RRU tanpa label band jangan diam-diam disebar ke semua tab band jika tab aktif > 1
    if (photo.category === 'RRU' && activeBandSheetCount > 1 && !shareUnprefixedRru) {
      return { ok: false, reason: 'MULTIBAND_SHARE', scoreDelta: 0 };
    }

    return { ok: true, reason: 'MULTIBAND_SHARE', scoreDelta: 12 };
  }

  const photoBands = photo.bands
    .map(parseBandToken)
    .filter((b): b is ParsedBand => b !== undefined);

  const exactMatch = photoBands.some((pb) =>
    sheetBands.some(
      (sb) => pb.tech !== undefined && sb.tech !== undefined && pb.tech === sb.tech && pb.freq === sb.freq
    )
  );
  if (exactMatch) {
    return { ok: true, reason: 'EXACT', scoreDelta: 30 };
  }

  const freqOnlyMatch = photoBands.some((pb) =>
    sheetBands.some((sb) => (pb.tech === undefined || sb.tech === undefined) && pb.freq === sb.freq)
  );
  if (freqOnlyMatch) {
    return { ok: true, reason: 'UNPREFIXED_BAND', scoreDelta: 24 };
  }

  return { ok: false, reason: 'EXACT', scoreDelta: 0 };
}

function evaluatePhaseFit(
  photo: SitePhoto,
  slot: TemplateSlot,
  reuseBeforeForAfter: boolean,
  allowJustifikasiFallback: boolean,
  siteInfo?: SiteInfo
): { ok: boolean; reason: MatchReason; scoreDelta: number } {
  if (slot.phase === 'GENERAL') {
    if (photo.phase === 'JUSTIFIKASI') {
      return allowJustifikasiFallback
        ? { ok: true, reason: 'JUSTIFIKASI_FALLBACK', scoreDelta: 10 }
        : { ok: false, reason: 'JUSTIFIKASI_FALLBACK', scoreDelta: 0 };
    }
    return { ok: true, reason: 'EXACT', scoreDelta: 20 };
  }

  if (photo.phase === slot.phase) {
    return { ok: true, reason: 'EXACT', scoreDelta: 20 };
  }

  if (allowJustifikasiFallback && slot.phase === 'AFTER' && photo.phase === 'JUSTIFIKASI') {
    return { ok: true, reason: 'JUSTIFIKASI_FALLBACK', scoreDelta: 10 };
  }

  if (
    reuseBeforeForAfter &&
    photo.phase === 'BEFORE' &&
    canReuseBeforeForSlot(slot, siteInfo)
  ) {
    return { ok: true, reason: 'BEFORE_REUSED_FOR_AFTER', scoreDelta: 5 };
  }

  return { ok: false, reason: 'EXACT', scoreDelta: 0 };
}

function violatesSameSheetDuplication(
  placedList: PlacedSlotMeta[],
  slot: TemplateSlot,
  reason: MatchReason
): boolean {
  for (const prev of placedList) {
    if (prev.sheetName !== slot.sheetName) continue;

    // Izinkan 1 foto RRU mengisi beberapa kolom sector berbeda di baris yang sama
    if (
      slot.category === 'RRU' &&
      prev.category === 'RRU' &&
      prev.phase === slot.phase &&
      prev.sector !== slot.sector &&
      Math.abs(prev.fromRow - slot.fromRow) <= 2
    ) {
      continue;
    }

    // Izinkan reuse BEFORE -> AFTER pada sector dan kategori yang sama bila diaktifkan
    if (
      reason === 'BEFORE_REUSED_FOR_AFTER' &&
      prev.category === slot.category &&
      prev.sector === slot.sector &&
      prev.phase === 'BEFORE' &&
      slot.phase === 'AFTER'
    ) {
      continue;
    }

    // Blokir foto dipakai di 2 baris/kategori berbeda di dalam tab yang sama
    return true;
  }
  return false;
}

function evaluateCandidate(
  photo: SitePhoto,
  slot: TemplateSlot,
  activeBandSheetCount: number,
  options: {
    reuseBeforeForAfter: boolean;
    allowJustifikasiFallback: boolean;
    shareUnprefixedRru: boolean;
    siteInfo?: SiteInfo;
  }
): { reason: MatchReason; score: number } | undefined {
  if (isIgnoredPhoto(photo)) return undefined;
  if (photo.category === 'UNKNOWN' || slot.category === 'UNKNOWN') return undefined;
  if (photo.category !== slot.category) return undefined;

  if (slot.category === 'PANORAMIC') {
    if (slot.angleDeg === undefined || photo.angleDeg !== slot.angleDeg) {
      return undefined;
    }
  } else if (slot.category !== 'TOWER' && slot.category !== 'EHS') {
    if (slot.sector === undefined || !photo.sectors.includes(slot.sector)) {
      return undefined;
    }
  }

  const bandFit = evaluateBandFit(photo, slot, activeBandSheetCount, options.shareUnprefixedRru);
  if (!bandFit.ok) return undefined;

  const phaseFit = evaluatePhaseFit(
    photo,
    slot,
    options.reuseBeforeForAfter,
    options.allowJustifikasiFallback,
    options.siteInfo
  );
  if (!phaseFit.ok) return undefined;

  let score = bandFit.scoreDelta + phaseFit.scoreDelta + Math.round(photo.confidence * 20);
  if (photo.flags.includes('PRIORITY_PICK')) score += 15;
  if (photo.flags.includes('SECTOR_CONFLICT')) score -= 5;
  if (photo.flags.includes('TYPO_FIXED')) score -= 3;
  if (photo.flags.includes('PHASE_DEFAULTED_TO_BEFORE')) score -= 2;
  if (photo.flags.includes('UNKNOWN_BAND')) score -= 8;

  return {
    reason: pickLessStrictReason(bandFit.reason, phaseFit.reason),
    score,
  };
}

function compareCandidates(
  a: { photo: SitePhoto; score: number },
  b: { photo: SitePhoto; score: number }
): number {
  if (b.score !== a.score) return b.score - a.score;

  const aPriority = a.photo.flags.includes('PRIORITY_PICK') ? 1 : 0;
  const bPriority = b.photo.flags.includes('PRIORITY_PICK') ? 1 : 0;
  if (bPriority !== aPriority) return bPriority - aPriority;

  const aTime = a.photo.capturedAt ?? -1;
  const bTime = b.photo.capturedAt ?? -1;
  if (bTime !== aTime) return bTime - aTime;

  return a.photo.id.localeCompare(b.photo.id, undefined, { numeric: true });
}

export function mapPhotosToSlots(
  template: TemplateScanResult,
  photos: SitePhoto[],
  options: ExtendedMapPhotosOptions = {}
): MapPhotosResult {
  const reuseBeforeForAfter = options.reuseBeforeForAfter ?? false;
  const allowJustifikasiFallback = options.allowJustifikasiFallback ?? false;
  const shareUnprefixedRru = options.shareUnprefixedRru ?? false;
  const targetSheetSet = options.targetSheetNames
    ? new Set(options.targetSheetNames)
    : undefined;

  const activeSheets = template.sheets.filter(
    (sheet) => !targetSheetSet || targetSheetSet.has(sheet.sheetName)
  );
  const activeBandSheetCount = activeSheets.filter((sheet) => sheet.role === 'BAND').length;
  const targetSlots = activeSheets.flatMap((sheet) => sheet.slots);

  const activePhotos = photos.filter((p) => !isIgnoredPhoto(p));
  const ignoredCount = photos.length - activePhotos.length;

  const assignments: SlotAssignment[] = [];
  const unfilledSlots: TemplateSlot[] = [];
  const usedPhotoIds = new Set<string>();
  const placedByPhoto = new Map<string, PlacedSlotMeta[]>();
  const warnings: string[] = [];

  for (const photo of activePhotos) {
    const unknownFlags = photo.flags
      .filter((f) => f.startsWith('UNKNOWN_BAND:'))
      .map((f) => f.slice('UNKNOWN_BAND:'.length));
    if (unknownFlags.length > 0) {
      warnings.push(
        `Foto "${photo.fileName}" punya band di luar daftar valid (${unknownFlags.join(', ')}) \u2014 cek manual sebelum export.`
      );
    }
  }

  for (const slot of targetSlots) {
    const candidates: Array<{ photo: SitePhoto; reason: MatchReason; score: number }> = [];

    for (const photo of activePhotos) {
      const match = evaluateCandidate(photo, slot, activeBandSheetCount, {
        reuseBeforeForAfter,
        allowJustifikasiFallback,
        shareUnprefixedRru,
        siteInfo: options.siteInfo,
      });
      if (!match) continue;

      const placedList = placedByPhoto.get(photo.id) ?? [];
      if (violatesSameSheetDuplication(placedList, slot, match.reason)) continue;

      candidates.push({ photo, reason: match.reason, score: match.score });
    }

    if (candidates.length === 0) {
      unfilledSlots.push(slot);
      continue;
    }

    candidates.sort(compareCandidates);
    const best = candidates[0];
    const alternativePhotoIds = candidates.slice(1).map((c) => c.photo.id);

    usedPhotoIds.add(best.photo.id);
    const list = placedByPhoto.get(best.photo.id) ?? [];
    list.push({
      sheetName: slot.sheetName,
      category: slot.category,
      phase: slot.phase,
      sector: slot.sector,
      fromRow: slot.fromRow,
    });
    placedByPhoto.set(best.photo.id, list);

    assignments.push({
      slotId: slot.id,
      slot,
      photoId: best.photo.id,
      photo: best.photo,
      reason: best.reason,
      score: best.score,
      alternativePhotoIds,
    });

    if (alternativePhotoIds.length > 0) {
      warnings.push(
        `Slot ${slot.id} punya ${candidates.length} kandidat foto \u2014 otomatis dipilih "${best.photo.fileName}" (cek jika perlu tukar).`
      );
    }
  }

  if (ignoredCount > 0) {
    warnings.push(`${ignoredCount} foto diabaikan otomatis (cico/skip/dup/reject).`);
  }

  const unmappedPhotos = activePhotos.filter((p) => !usedPhotoIds.has(p.id));
  const justifikasiCount = unmappedPhotos.filter((p) => p.phase === 'JUSTIFIKASI').length;
  const reviewableUnmapped = unmappedPhotos.length - justifikasiCount;

  if (justifikasiCount > 0) {
    warnings.push(
      `Ada ${justifikasiCount} foto folder tambahan/justifikasi dipisahkan agar tidak menimpa slot utama.`
    );
  }
  if (reviewableUnmapped > 0) {
    warnings.push(
      `Ada ${reviewableUnmapped} foto belum terpasang ke slot (cadangan atau perlu review label/band).`
    );
  }

  return {
    assignments,
    unfilledSlots,
    unmappedPhotos,
    warnings,
  };
}
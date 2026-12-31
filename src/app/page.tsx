'use client';

import React, { useEffect, useMemo, useRef, useState } from 'react';
import { parseSiteInfo } from '../lib/siteInfoParser';
import { tokenizePhotoPath } from '../lib/pathTokenizer';
import { mapPhotosToSlots } from '../lib/photoMapper';
import {
  createPlaceholderPng,
  injectImagesIntoTemplate,
} from '../lib/excelInjector';
import type {
  DeviceType,
  InjectImagesResult,
  PhotoCategory,
  PhotoPhase,
  SiteInfo,
  SitePhoto,
  SlotAssignment,
  SlotImageReplacement,
  SupportedImageExt,
  TemplateScanResult,
  TemplateSheetSlots,
  TemplateSlot,
} from '../types/site';

interface LoadedPhoto {
  id: string;
  file: File;
  extension: SupportedImageExt;
  previewUrl: string;
  basePhoto: SitePhoto;
}

interface PhotoOverride {
  categories?: PhotoCategory[];
  phase?: PhotoPhase;
  sectors?: number[];
  bands?: string[];
  rruSheetNames?: string[];
  angleDeg?: number;
}

interface LogicalPhoto {
  id: string;
  rawPath: string;
  fileName: string;
  capturedAt?: number;
  categories: PhotoCategory[];
  phase: PhotoPhase;
  sectors: number[];
  bands: string[];
  rruSheetNames: string[];
  angleDeg?: number;
  ignored: boolean;
  unknownBands: string[];
  baseDevice: DeviceType;
  baseFlags: string[];
}

interface SiteFormState {
  siteId: string;
  visitDate: string;
  siteName: string;
  riggerName: string;
  rnoPic: string;
  lat: string;
  long: string;
  antType: string;
  activity: string;
  towerHeightM: string;
  antHeightM: string;
  azmBefore: string;
  azmAfter: string;
  mt: string;
  mtAfter: string;
  et: string;
  etAfter: string;
}

interface LightboxState {
  photoId: string;
  title: string;
  subtitle?: string;
}

interface JpegHeaderInfo {
  orientation: number;
  width: number;
  height: number;
}

interface NormalizedImageResult {
  bytes: Uint8Array;
  blob: Blob;
  exifFixed: boolean;
  manuallyRotated: boolean;
}

interface ExportOrientationStats {
  exifFixedCount: number;
  manualRotCount: number;
}

type InputMode = 'wa' | 'manual';
type PreviewTab = 'rru' | 'unmapped' | 'mapped' | 'other';
type SelectableCategory = Exclude<PhotoCategory, 'UNKNOWN'>;

const CAT_SEP = '::cat::';

function makeVariantId(baseId: string, cat: PhotoCategory): string {
  return `${baseId}${CAT_SEP}${cat}`;
}

function getBasePhotoId(photoId: string): string {
  const idx = photoId.indexOf(CAT_SEP);
  return idx >= 0 ? photoId.slice(0, idx) : photoId;
}

function inspectJpegHeader(bytes: Uint8Array): JpegHeaderInfo {
  let orientation = 1;
  let width = 0;
  let height = 0;

  if (bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) {
    return { orientation, width, height };
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let offset = 2;

  while (offset + 2 <= view.byteLength) {
    const marker = view.getUint16(offset, false);
    offset += 2;

    if (marker === 0xffff) {
      offset -= 1;
      continue;
    }
    if (marker === 0xffda || marker === 0xffd9) break;
    if (
      (marker >= 0xffd0 && marker <= 0xffd7) ||
      marker === 0xff01 ||
      marker === 0x0000
    ) {
      continue;
    }

    if (offset + 2 > view.byteLength) break;
    const segLen = view.getUint16(offset, false);
    const segEnd = offset + segLen;
    if (segLen < 2 || segEnd > view.byteLength) break;

    // SOF0 / SOF1 / SOF2: dimensi pixel mentah file JPEG
    if (
      (marker === 0xffc0 || marker === 0xffc1 || marker === 0xffc2) &&
      segLen >= 7 &&
      width === 0
    ) {
      height = view.getUint16(offset + 3, false);
      width = view.getUint16(offset + 5, false);
    }

    // APP1 (EXIF Orientation tag 0x0112)
    if (marker === 0xffe1 && segLen >= 16) {
      const isExif =
        view.getUint8(offset + 2) === 0x45 && // E
        view.getUint8(offset + 3) === 0x78 && // x
        view.getUint8(offset + 4) === 0x69 && // i
        view.getUint8(offset + 5) === 0x66 && // f
        view.getUint8(offset + 6) === 0x00 &&
        view.getUint8(offset + 7) === 0x00;

      if (isExif) {
        const tiffStart = offset + 8;
        if (tiffStart + 8 <= segEnd) {
          const endian = view.getUint16(tiffStart, false);
          const little = endian === 0x4949;
          if (little || endian === 0x4d4d) {
            const ifdOffset = view.getUint32(tiffStart + 4, little);
            const ifdStart = tiffStart + ifdOffset;
            if (ifdStart + 2 <= segEnd) {
              const count = view.getUint16(ifdStart, little);
              for (let i = 0; i < count; i++) {
                const entry = ifdStart + 2 + i * 12;
                if (entry + 12 > segEnd) break;
                const tag = view.getUint16(entry, little);
                if (tag === 0x0112) {
                  const val = view.getUint16(entry + 8, little);
                  if (val >= 1 && val <= 8) orientation = val;
                  break;
                }
              }
            }
          }
        }
      }
    }

    offset = segEnd;
  }

  return { orientation, width, height };
}

function drawWithExifOrientation(
  source: CanvasImageSource,
  srcW: number,
  srcH: number,
  orientation: number
): HTMLCanvasElement {
  const canvas = document.createElement('canvas');
  const swapped = orientation >= 5 && orientation <= 8;
  canvas.width = swapped ? srcH : srcW;
  canvas.height = swapped ? srcW : srcH;

  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Gagal membuat canvas 2D untuk koreksi orientasi foto.');

  switch (orientation) {
    case 2:
      ctx.transform(-1, 0, 0, 1, srcW, 0);
      break;
    case 3:
      ctx.transform(-1, 0, 0, -1, srcW, srcH);
      break;
    case 4:
      ctx.transform(1, 0, 0, -1, 0, srcH);
      break;
    case 5:
      ctx.transform(0, 1, 1, 0, 0, 0);
      break;
    case 6:
      ctx.transform(0, 1, -1, 0, srcH, 0);
      break;
    case 7:
      ctx.transform(0, -1, -1, 0, srcH, srcW);
      break;
    case 8:
      ctx.transform(0, -1, 1, 0, 0, srcW);
      break;
    default:
      break;
  }

  ctx.drawImage(source, 0, 0, srcW, srcH);
  return canvas;
}

function rotateCanvasCw(
  source: CanvasImageSource,
  srcW: number,
  srcH: number,
  deg: 90 | 180 | 270
): HTMLCanvasElement {
  const canvas = document.createElement('canvas');
  canvas.width = deg === 180 ? srcW : srcH;
  canvas.height = deg === 180 ? srcH : srcW;

  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Gagal membuat canvas 2D untuk rotasi foto.');

  if (deg === 90) {
    ctx.transform(0, 1, -1, 0, srcH, 0);
  } else if (deg === 180) {
    ctx.transform(-1, 0, 0, -1, srcW, srcH);
  } else {
    ctx.transform(0, -1, 1, 0, 0, srcW);
  }

  ctx.drawImage(source, 0, 0, srcW, srcH);
  return canvas;
}

function canvasToBlob(
  canvas: HTMLCanvasElement,
  extension: SupportedImageExt
): Promise<Blob> {
  const mime = extension === 'png' ? 'image/png' : 'image/jpeg';
  const quality = extension === 'png' ? undefined : 0.92;
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (blob) resolve(blob);
        else reject(new Error('Gagal mengonversi gambar hasil rotasi.'));
      },
      mime,
      quality
    );
  });
}

async function normalizeImageOrientation(
  file: File,
  extension: SupportedImageExt,
  manualRotDeg: number
): Promise<NormalizedImageResult> {
  const rawBuffer = await file.arrayBuffer();
  const rawBytes = new Uint8Array(rawBuffer);
  const header =
    extension === 'png'
      ? { orientation: 1, width: 0, height: 0 }
      : inspectJpegHeader(rawBytes);

  const normalizedDeg = ((manualRotDeg % 360) + 360) % 360;
  const needsExifFix = header.orientation !== 1;
  const needsManualRot = normalizedDeg !== 0;

  if (!needsExifFix && !needsManualRot) {
    return {
      bytes: rawBytes,
      blob: file,
      exifFixed: false,
      manuallyRotated: false,
    };
  }

  let bitmap: ImageBitmap;
  let browserAlreadyAutoRotated = false;

  try {
    bitmap = await createImageBitmap(file, { imageOrientation: 'none' });
  } catch {
    bitmap = await createImageBitmap(file);
    browserAlreadyAutoRotated = true;
  }

  try {
    let effectiveOrient = browserAlreadyAutoRotated ? 1 : header.orientation;

    // Pengaman double-rotation: jika browser mengabaikan 'none' dan sudah menukar width/height
    if (
      effectiveOrient >= 5 &&
      effectiveOrient <= 8 &&
      header.width > 0 &&
      header.height > 0 &&
      bitmap.width === header.height &&
      bitmap.height === header.width
    ) {
      effectiveOrient = 1;
    }

    let currentCanvas: HTMLCanvasElement;
    if (effectiveOrient !== 1) {
      currentCanvas = drawWithExifOrientation(
        bitmap,
        bitmap.width,
        bitmap.height,
        effectiveOrient
      );
    } else if (needsManualRot) {
      currentCanvas = rotateCanvasCw(
        bitmap,
        bitmap.width,
        bitmap.height,
        normalizedDeg as 90 | 180 | 270
      );
    } else {
      // Browser sudah meluruskan pixel — tulis ulang tanpa EXIF tag
      currentCanvas = drawWithExifOrientation(bitmap, bitmap.width, bitmap.height, 1);
    }

    if (effectiveOrient !== 1 && needsManualRot) {
      currentCanvas = rotateCanvasCw(
        currentCanvas,
        currentCanvas.width,
        currentCanvas.height,
        normalizedDeg as 90 | 180 | 270
      );
    }

    const blob = await canvasToBlob(currentCanvas, extension);
    const bytes = new Uint8Array(await blob.arrayBuffer());

    return {
      bytes,
      blob,
      exifFixed: needsExifFix,
      manuallyRotated: needsManualRot,
    };
  } finally {
    bitmap.close();
  }
}

const EMPTY_FORM: SiteFormState = {
  siteId: '',
  visitDate: '',
  siteName: '',
  riggerName: '',
  rnoPic: '',
  lat: '',
  long: '',
  antType: '',
  activity: '',
  towerHeightM: '',
  antHeightM: '',
  azmBefore: '',
  azmAfter: '',
  mt: '',
  mtAfter: '',
  et: '',
  etAfter: '',
};

const WA_PLACEHOLDER = `RIGGERNAME : Dansu/bagas
VISIT DATE : 28/12/2026
SITE ID: JAW-JB-IDM-1261
SITE NAME : TULUNGAGUNG KERTASMAYA
LONGLAT : -6.5310,108.3496
============================
RNO PIC : ADUN
Activity : SITE AUDIT CICO EHS
=============================
TYPE ANT : AQU
H TOWER : 52M
H ANT : 46m
AZM : 30/110/310 --> 70/140/330
MT :0/0/0
ET : RET`;

const CATEGORY_OPTIONS: Array<{
  value: SelectableCategory;
  short: string;
  title: string;
}> = [
  { value: 'FULL_ANT', short: 'FULL_ANT', title: 'Panel Antena' },
  { value: 'AZIMUTH', short: 'AZIMUTH', title: 'Kompas' },
  { value: 'VIEW', short: 'VIEW', title: 'Arah Pancar' },
  { value: 'MTILT', short: 'MTILT', title: 'Mech Tilt' },
  { value: 'ETILT', short: 'ETILT', title: 'Elec Tilt / RET' },
  { value: 'BRACKET', short: 'BRACKET', title: 'Klem / Dudukan' },
  { value: 'ANT_TYPE', short: 'ANT_TYPE', title: 'Label / SN Antena' },
  { value: 'ANT_HEIGHT', short: 'ANT_HEIGHT', title: 'Meteran Tinggi' },
  { value: 'BOTTOM_ANT', short: 'BOTTOM_ANT', title: 'Port / Jumper Bawah' },
  { value: 'RRU', short: 'RRU', title: 'RRU / Radio Unit' },
  { value: 'TOWER', short: 'TOWER', title: 'Full Tower' },
  { value: 'PANORAMIC', short: 'PANORAMIC', title: 'Panorama 0°–330°' },
  { value: 'EHS', short: 'EHS', title: 'K3 / Safety / CICO' },
];

const ANTENNA_CATEGORIES = new Set<PhotoCategory>([
  'FULL_ANT',
  'AZIMUTH',
  'VIEW',
  'MTILT',
  'ETILT',
  'BRACKET',
  'ANT_TYPE',
  'ANT_HEIGHT',
  'BOTTOM_ANT',
]);

const GENERAL_CATEGORIES = new Set<PhotoCategory>([
  'RRU',
  'TOWER',
  'PANORAMIC',
  'EHS',
]);

const PANO_ANGLES = [0, 30, 60, 90, 120, 150, 180, 210, 240, 270, 300, 330];
const SUPPORTED_EXT_RE = /\.(jpe?g|png)$/i;
const OTHER_IMAGE_EXT_RE = /\.(webp|heic|heif|bmp|gif)$/i;
const CICO_OR_EHS_PATH_RE =
  /(?:^|\/)(?:cico|ehs|k3|safety)(?:\/|$)|(?:^|\/)(?:cico|ehs)(?:[_\-\s.]|$)/i;

function parseNum(raw: string): number | undefined {
  const cleaned = raw.trim().replace(',', '.');
  if (!cleaned) return undefined;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : undefined;
}

function parseNumList(raw: string): number[] | undefined {
  const parts = raw
    .replace(/°/g, '')
    .split(/[/,\s]+/)
    .map((p) => p.trim())
    .filter(Boolean);
  if (parts.length === 0) return undefined;
  const nums = parts.map((p) => Number(p.replace(',', '.')));
  return nums.some((n) => !Number.isFinite(n)) ? undefined : nums;
}

function formToSiteInfo(form: SiteFormState): SiteInfo {
  const info: SiteInfo = {};
  if (form.siteId.trim()) info.siteId = form.siteId.trim().toUpperCase();
  if (form.visitDate.trim()) info.visitDate = form.visitDate.trim();
  if (form.siteName.trim()) info.siteName = form.siteName.trim();
  if (form.riggerName.trim()) info.riggerName = form.riggerName.trim();
  if (form.rnoPic.trim()) info.rnoPic = form.rnoPic.trim();
  if (form.antType.trim()) info.antType = form.antType.trim();
  if (form.activity.trim()) info.activity = form.activity.trim();
  if (form.et.trim()) info.et = form.et.trim();
  if (form.etAfter.trim()) info.etAfter = form.etAfter.trim();

  const lat = parseNum(form.lat);
  const long = parseNum(form.long);
  const towerHeightM = parseNum(form.towerHeightM);
  const antHeightM = parseNum(form.antHeightM);
  const azmBefore = parseNumList(form.azmBefore);
  const azmAfter = parseNumList(form.azmAfter);
  const mt = parseNumList(form.mt);
  const mtAfter = parseNumList(form.mtAfter);

  if (lat !== undefined) info.lat = lat;
  if (long !== undefined) info.long = long;
  if (towerHeightM !== undefined) info.towerHeightM = towerHeightM;
  if (antHeightM !== undefined) info.antHeightM = antHeightM;
  if (azmBefore) info.azmBefore = azmBefore;
  if (azmAfter) info.azmAfter = azmAfter;
  if (mt) info.mt = mt;
  if (mtAfter) info.mtAfter = mtAfter;

  return info;
}

function siteInfoToForm(info: SiteInfo): SiteFormState {
  return {
    siteId: info.siteId ?? '',
    visitDate: info.visitDate ?? '',
    siteName: info.siteName ?? '',
    riggerName: info.riggerName ?? '',
    rnoPic: info.rnoPic ?? '',
    lat: info.lat !== undefined ? String(info.lat) : '',
    long: info.long !== undefined ? String(info.long) : '',
    antType: info.antType ?? '',
    activity: info.activity ?? '',
    towerHeightM: info.towerHeightM !== undefined ? String(info.towerHeightM) : '',
    antHeightM: info.antHeightM !== undefined ? String(info.antHeightM) : '',
    azmBefore: info.azmBefore ? info.azmBefore.join(' / ') : '',
    azmAfter: info.azmAfter ? info.azmAfter.join(' / ') : '',
    mt: info.mt ? info.mt.join(' / ') : '',
    mtAfter: info.mtAfter ? info.mtAfter.join(' / ') : '',
    et: info.et ?? '',
    etAfter: info.etAfter ?? '',
  };
}

function countFilledFields(form: SiteFormState): number {
  return Object.values(form).filter((v) => v.trim().length > 0).length;
}

function stripRootFolder(relativePath: string): string {
  const unified = relativePath.replace(/\\/g, '/').trim();
  const slashIdx = unified.indexOf('/');
  return slashIdx >= 0 ? unified.slice(slashIdx + 1) : unified;
}

function formatTime(ms?: number): string {
  if (!ms) return '-';
  const d = new Date(ms);
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

function formatSheetRoleLabel(role: TemplateSheetSlots['role']): string {
  switch (role) {
    case 'TRACKER':
      return 'TRACKER';
    case 'PANORAMA':
      return 'PANO';
    case 'BAND':
      return 'BAND';
    case 'EHS':
      return 'EHS';
    default:
      return 'OTHER';
  }
}

function formatSlotShort(sl: TemplateSlot): string {
  return `${sl.sheetName} • ${sl.category}${sl.sector ? ` S${sl.sector}` : ''}${
    sl.angleDeg !== undefined ? ` ${sl.angleDeg}°` : ''
  }`;
}

function isIgnored(photo: SitePhoto): boolean {
  return (
    photo.flags.includes('IGNORED_NON_AUDIT') ||
    photo.flags.includes('IGNORED_BY_LABEL')
  );
}

function isSheetBandSelected(
  photoBands: string[],
  sheet: TemplateSheetSlots
): boolean {
  if (sheet.detectedBands.length === 0) return false;
  const upperPhoto = new Set(photoBands.map((b) => b.toUpperCase()));
  return sheet.detectedBands.some((sb) => {
    const up = sb.toUpperCase();
    const freq = up.replace(/^[LN]/, '');
    return upperPhoto.has(up) || upperPhoto.has(freq);
  });
}

function toggleSheetBandTokens(
  photoBands: string[],
  sheet: TemplateSheetSlots
): string[] {
  const active = isSheetBandSelected(photoBands, sheet);
  const sheetUpper = new Set(sheet.detectedBands.map((b) => b.toUpperCase()));
  const sheetFreqs = new Set(
    sheet.detectedBands.map((b) => b.replace(/^[LN]/i, '').toUpperCase())
  );

  if (active) {
    return photoBands.filter((b) => {
      const up = b.toUpperCase();
      return !sheetUpper.has(up) && !sheetFreqs.has(up);
    });
  }

  return Array.from(new Set([...photoBands, ...sheet.detectedBands]));
}

function buildLogicalPhoto(base: SitePhoto, ov?: PhotoOverride): LogicalPhoto {
  const categories =
    ov?.categories !== undefined
      ? ov.categories
      : base.category !== 'UNKNOWN'
        ? [base.category]
        : [];

  let phase: PhotoPhase = ov?.phase ?? base.phase;
  if (
    ov?.phase === undefined &&
    base.phase !== 'JUSTIFIKASI' &&
    categories.length > 0 &&
    categories.every((c) => GENERAL_CATEGORIES.has(c))
  ) {
    phase = 'GENERAL';
  }

  const unknownBands =
    ov?.bands !== undefined
      ? []
      : base.flags
          .filter((f) => f.startsWith('UNKNOWN_BAND:'))
          .map((f) => f.slice('UNKNOWN_BAND:'.length));

  return {
    id: base.id,
    rawPath: base.rawPath,
    fileName: base.fileName,
    capturedAt: base.capturedAt,
    categories,
    phase,
    sectors: ov?.sectors ?? base.sectors,
    bands: ov?.bands ?? base.bands,
    rruSheetNames: ov?.rruSheetNames ?? [],
    angleDeg: ov?.angleDeg ?? base.angleDeg,
    ignored: isIgnored(base),
    unknownBands,
    baseDevice: base.device,
    baseFlags: base.flags,
  };
}

function expandLogicalPhotoForMapper(
  lp: LogicalPhoto,
  hasOverride: boolean
): SitePhoto[] {
  if (lp.ignored) {
    return [
      {
        id: lp.id,
        rawPath: lp.rawPath,
        fileName: lp.fileName,
        phase: lp.phase,
        device: lp.baseDevice,
        sectors: lp.sectors,
        bands: lp.bands,
        category: lp.categories[0] ?? 'UNKNOWN',
        ...(lp.angleDeg !== undefined ? { angleDeg: lp.angleDeg } : {}),
        ...(lp.capturedAt !== undefined ? { capturedAt: lp.capturedAt } : {}),
        confidence: 1,
        flags: lp.baseFlags,
      },
    ];
  }

  const nextFlags = hasOverride
    ? Array.from(
        new Set([
          ...lp.baseFlags.filter(
            (f) =>
              (lp.categories.length === 0 ? true : f !== 'NEEDS_REVIEW') &&
              (lp.unknownBands.length === 0
                ? !f.startsWith('UNKNOWN_BAND')
                : true)
          ),
          'MANUAL_OVERRIDE',
        ])
      )
    : lp.baseFlags;

  if (lp.categories.length === 0) {
    return [
      {
        id: lp.id,
        rawPath: lp.rawPath,
        fileName: lp.fileName,
        phase: lp.phase,
        device: lp.baseDevice,
        sectors: lp.sectors,
        bands: lp.bands,
        category: 'UNKNOWN',
        ...(lp.angleDeg !== undefined ? { angleDeg: lp.angleDeg } : {}),
        ...(lp.capturedAt !== undefined ? { capturedAt: lp.capturedAt } : {}),
        confidence: hasOverride ? 1 : 0.5,
        flags: nextFlags,
      },
    ];
  }

  return lp.categories.map((cat) => {
    let device: DeviceType = lp.baseDevice;
    let phase: PhotoPhase = lp.phase;

    if (cat === 'RRU') {
      device = 'RRU';
      if (phase !== 'JUSTIFIKASI') phase = 'GENERAL';
    } else if (cat === 'TOWER') {
      device = 'TOWER';
      if (phase !== 'JUSTIFIKASI') phase = 'GENERAL';
    } else if (cat === 'PANORAMIC') {
      device = 'PANORAMIC';
      if (phase !== 'JUSTIFIKASI') phase = 'GENERAL';
    } else if (cat === 'EHS') {
      if (phase !== 'JUSTIFIKASI') phase = 'GENERAL';
    } else if (ANTENNA_CATEGORIES.has(cat)) {
      device = lp.baseDevice === 'AAU' ? 'AAU' : 'ANTENNA';
      if (phase === 'UNKNOWN' || phase === 'GENERAL') phase = 'BEFORE';
    }

    const id = lp.categories.length === 1 ? lp.id : makeVariantId(lp.id, cat);

    return {
      id,
      rawPath: lp.rawPath,
      fileName: lp.fileName,
      phase,
      device,
      sectors: lp.sectors,
      bands: lp.bands,
      category: cat,
      ...(lp.angleDeg !== undefined ? { angleDeg: lp.angleDeg } : {}),
      ...(lp.capturedAt !== undefined ? { capturedAt: lp.capturedAt } : {}),
      confidence: hasOverride ? 1 : 0.9,
      flags: nextFlags,
    };
  });
}

function sanitizeFileName(raw: string): string {
  return raw.replace(/[^a-zA-Z0-9_-]/g, '_').replace(/_+/g, '_') || 'siterecap';
}

function evaluateTemplateCompatibility(
  candidate: TemplateScanResult,
  baseline: TemplateScanResult | null
): { fatalError: string | null; warnings: string[] } {
  const warnings: string[] = [];

  if (candidate.totalSlots === 0) {
    return {
      fatalError:
        'Template ditolak: tidak ada slot gambar yang terbaca di file Excel ini.',
      warnings,
    };
  }

  const candidateBands = candidate.sheets.filter((s) => s.role === 'BAND');
  if (candidateBands.length === 0) {
    return {
      fatalError:
        'Template ditolak: tidak ditemukan tab band frekuensi (contoh: L850_L900, L1800_L2100).',
      warnings,
    };
  }

  const allSlots = candidate.sheets.flatMap((s) => s.slots);
  const recognizedSlots = allSlots.filter((s) => s.category !== 'UNKNOWN').length;
  if (recognizedSlots / allSlots.length < 0.5) {
    return {
      fatalError: `Template ditolak: struktur terlalu berbeda dari standar (${recognizedSlots}/${allSlots.length} slot yang label kategorinya dikenali).`,
      warnings,
    };
  }

  if (!candidate.sheets.some((s) => s.role === 'TRACKER')) {
    warnings.push(
      'Tab Tracker Audit tidak ditemukan — info WA hanya mengisi ringkasan tab band.'
    );
  }
  if (!candidate.sheets.some((s) => s.role === 'PANORAMA')) {
    warnings.push('Tab PANORAMA tidak ditemukan pada template ini.');
  }

  if (baseline) {
    const baseByName = new Map(baseline.sheets.map((s) => [s.sheetName, s]));
    const candByName = new Map(candidate.sheets.map((s) => [s.sheetName, s]));

    const missingSheets = baseline.sheets
      .filter((s) => !candByName.has(s.sheetName))
      .map((s) => s.sheetName);
    const extraSheets = candidate.sheets
      .filter((s) => !baseByName.has(s.sheetName))
      .map((s) => s.sheetName);

    if (missingSheets.length > 0) {
      warnings.push(`Tab tidak ada dibanding default: ${missingSheets.join(', ')}.`);
    }
    if (extraSheets.length > 0) {
      warnings.push(`Tab tambahan dibanding default: ${extraSheets.join(', ')}.`);
    }

    for (const cs of candidate.sheets) {
      const bs = baseByName.get(cs.sheetName);
      if (bs && bs.slotCount !== cs.slotCount) {
        warnings.push(
          `Jumlah slot "${cs.sheetName}" berbeda (${cs.slotCount} vs default ${bs.slotCount}).`
        );
      }
    }
  }

  return { fatalError: null, warnings };
}

async function fetchAndScanDefaultTemplate(): Promise<{
  name: string;
  buffer: ArrayBuffer;
  scan: TemplateScanResult;
}> {
  const res = await fetch('/api/default-template', { cache: 'no-store' });
  if (!res.ok) {
    let message = 'Template default tidak ditemukan di proyek.';
    try {
      const errJson = (await res.json()) as { error?: string };
      if (errJson.error) message = errJson.error;
    } catch {
      // pakai pesan fallback
    }
    throw new Error(message);
  }

  const name = res.headers.get('X-Template-Name') || 'sample.xlsx';
  const buffer = await res.arrayBuffer();
  const file = new File([buffer], name, {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const fd = new FormData();
  fd.append('file', file);

  const scanRes = await fetch('/api/scan-template', {
    method: 'POST',
    body: fd,
  });
  const json = (await scanRes.json()) as {
    scan?: TemplateScanResult;
    error?: string;
  };
  if (!scanRes.ok || !json.scan) {
    throw new Error(json.error ?? 'Gagal memindai template default.');
  }

  return { name, buffer, scan: json.scan };
}

export default function HomePage() {
  const [inputMode, setInputMode] = useState<InputMode>('wa');
  const [waText, setWaText] = useState('');
  const [formOpen, setFormOpen] = useState(false);
  const [form, setForm] = useState<SiteFormState>(EMPTY_FORM);
  const [parseWarnings, setParseWarnings] = useState<string[]>([]);
  const [unmatchedLines, setUnmatchedLines] = useState<string[]>([]);
  const [autoParsedAt, setAutoParsedAt] = useState<string | null>(null);

  const [templateName, setTemplateName] = useState('');
  const [templateBuffer, setTemplateBuffer] = useState<ArrayBuffer | null>(null);
  const [templateScan, setTemplateScan] = useState<TemplateScanResult | null>(null);
  const [scanningTemplate, setScanningTemplate] = useState(false);
  const [templateError, setTemplateError] = useState<string | null>(null);
  const [activeSheetNames, setActiveSheetNames] = useState<string[]>([]);
  const [templateSource, setTemplateSource] = useState<'default' | 'custom' | null>(
    null
  );
  const [templateCompatWarnings, setTemplateCompatWarnings] = useState<string[]>([]);
  const defaultScanRef = useRef<TemplateScanResult | null>(null);
  const templateInputRef = useRef<HTMLInputElement | null>(null);

  const [folderName, setFolderName] = useState('');
  const [loadedPhotos, setLoadedPhotos] = useState<LoadedPhoto[]>([]);
  const [skippedOtherCount, setSkippedOtherCount] = useState(0);
  const [photoOverrides, setPhotoOverrides] = useState<Record<string, PhotoOverride>>(
    {}
  );
  const [manualRotations, setManualRotations] = useState<Record<string, number>>({});
  const [rotatedPreviews, setRotatedPreviews] = useState<Record<string, string>>({});
  const [rotatingIds, setRotatingIds] = useState<Record<string, boolean>>({});
  const [pinnedPhotoIds, setPinnedPhotoIds] = useState<string[]>([]);
  const [showAllInLabelTab, setShowAllInLabelTab] = useState(false);
  const [editingPhotoId, setEditingPhotoId] = useState<string | null>(null);

  const [reuseBeforeForAfter, setReuseBeforeForAfter] = useState(true);
  const [fillPlaceholder, setFillPlaceholder] = useState(true);
  const [shareUnprefixedRru, setShareUnprefixedRru] = useState(false);
  const [allowJustifikasiFallback, setAllowJustifikasiFallback] = useState(false);

  const [previewTab, setPreviewTab] = useState<PreviewTab>('rru');
  const [exporting, setExporting] = useState(false);
  const [exportError, setExportError] = useState<string | null>(null);
  const [exportResult, setExportResult] = useState<InjectImagesResult | null>(null);
  const [exportStats, setExportStats] = useState<ExportOrientationStats | null>(null);

  const [lightbox, setLightbox] = useState<LightboxState | null>(null);
  const [lightboxZoom, setLightboxZoom] = useState(1);

  const objectUrlsRef = useRef<string[]>([]);
  const rotatedUrlsRef = useRef<Record<string, string>>({});

  useEffect(() => {
    rotatedUrlsRef.current = rotatedPreviews;
  }, [rotatedPreviews]);

  useEffect(() => {
    return () => {
      for (const url of objectUrlsRef.current) {
        URL.revokeObjectURL(url);
      }
      objectUrlsRef.current = [];
      for (const url of Object.values(rotatedUrlsRef.current)) {
        URL.revokeObjectURL(url);
      }
    };
  }, []);

  useEffect(() => {
    let cancelled = false;
    setScanningTemplate(true);
    setTemplateError(null);

    fetchAndScanDefaultTemplate()
      .then(({ name, buffer, scan }) => {
        if (cancelled) return;
        defaultScanRef.current = scan;
        setTemplateName(name);
        setTemplateBuffer(buffer);
        setTemplateScan(scan);
        setTemplateSource('default');
        setTemplateCompatWarnings([]);
        setActiveSheetNames(scan.sheets.map((s) => s.sheetName));
      })
      .catch((err) => {
        if (cancelled) return;
        setTemplateError(
          err instanceof Error
            ? `${err.message} Silakan pilih file template .xlsx secara manual.`
            : String(err)
        );
      })
      .finally(() => {
        if (!cancelled) setScanningTemplate(false);
      });

    return () => {
      cancelled = true;
    };
  }, []);

  // Keyboard & kunci scroll saat Lightbox / Edit Modal terbuka
  useEffect(() => {
    if (!lightbox && !editingPhotoId) return;

    const prevOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';

    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (lightbox) {
          setLightbox(null);
        } else if (editingPhotoId) {
          setEditingPhotoId(null);
        }
      } else if (lightbox) {
        if (e.key === '+' || e.key === '=') {
          setLightboxZoom((z) => Math.min(4, Math.round((z + 0.5) * 10) / 10));
        } else if (e.key === '-') {
          setLightboxZoom((z) => Math.max(1, Math.round((z - 0.5) * 10) / 10));
        } else if (e.key === '0') {
          setLightboxZoom(1);
        }
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => {
      document.body.style.overflow = prevOverflow;
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [lightbox, editingPhotoId]);

  const siteInfo = useMemo(() => formToSiteInfo(form), [form]);
  const filledCount = useMemo(() => countFilledFields(form), [form]);

  const azmChanged = useMemo(() => {
    if (!siteInfo.azmBefore || !siteInfo.azmAfter) return false;
    const len = Math.max(siteInfo.azmBefore.length, siteInfo.azmAfter.length);
    for (let i = 0; i < len; i++) {
      const b = siteInfo.azmBefore[i];
      const a = siteInfo.azmAfter[i];
      if (b !== undefined && a !== undefined && b !== a) return true;
    }
    return false;
  }, [siteInfo.azmBefore, siteInfo.azmAfter]);

  const allSheets = useMemo(() => templateScan?.sheets ?? [], [templateScan]);

  const bandSheets = useMemo(
    () => allSheets.filter((s) => s.role === 'BAND'),
    [allSheets]
  );

  const activeBandSheets = useMemo(() => {
    const activeSet = new Set(activeSheetNames);
    return bandSheets.filter((s) => activeSet.has(s.sheetName));
  }, [bandSheets, activeSheetNames]);

  // Pilihan band/sheet untuk RRU: semua sheet aktif BAND + sheet aktif lain yang punya slot RRU
  const rruTargetSheets = useMemo(() => {
    const activeSet = new Set(activeSheetNames);
    return allSheets.filter((s) => {
      if (!activeSet.has(s.sheetName)) return false;
      if (s.role === 'BAND') return true;
      if (s.role === 'TRACKER' || s.role === 'PANORAMA' || s.role === 'EHS') {
        return false;
      }
      return s.slots.some((sl) => sl.category === 'RRU');
    });
  }, [allSheets, activeSheetNames]);

  const availableSectors = useMemo(() => {
    const secs = new Set<number>([1, 2, 3]);
    for (const sh of allSheets) {
      for (const sl of sh.slots) {
        if (sl.sector !== undefined && sl.sector >= 1 && sl.sector <= 6) {
          secs.add(sl.sector);
        }
      }
    }
    return Array.from(secs).sort((a, b) => a - b);
  }, [allSheets]);

  const removeSheetNames = useMemo(() => {
    const activeSet = new Set(activeSheetNames);
    return allSheets
      .filter((s) => !activeSet.has(s.sheetName))
      .map((s) => s.sheetName);
  }, [allSheets, activeSheetNames]);

  const trackerRemovedWhileBandActive = useMemo(() => {
    const activeSet = new Set(activeSheetNames);
    const hasActiveBand = bandSheets.some((s) => activeSet.has(s.sheetName));
    const removedTracker = allSheets.some(
      (s) => s.role === 'TRACKER' && !activeSet.has(s.sheetName)
    );
    return hasActiveBand && removedTracker;
  }, [allSheets, bandSheets, activeSheetNames]);

  const loadedPhotoMap = useMemo(() => {
    const m = new Map<string, LoadedPhoto>();
    for (const lp of loadedPhotos) m.set(lp.id, lp);
    return m;
  }, [loadedPhotos]);

  const logicalPhotos = useMemo<LogicalPhoto[]>(
    () => loadedPhotos.map((lp) => buildLogicalPhoto(lp.basePhoto, photoOverrides[lp.id])),
    [loadedPhotos, photoOverrides]
  );

  const logicalPhotoMap = useMemo(() => {
    const m = new Map<string, LogicalPhoto>();
    for (const lp of logicalPhotos) m.set(lp.id, lp);
    return m;
  }, [logicalPhotos]);

  const expandedPhotosForMapper = useMemo(
    () =>
      logicalPhotos.flatMap((lp) =>
        expandLogicalPhotoForMapper(lp, Boolean(photoOverrides[lp.id]))
      ),
    [logicalPhotos, photoOverrides]
  );

  const ignoredPhotos = useMemo(
    () => logicalPhotos.filter((p) => p.ignored),
    [logicalPhotos]
  );

  const justifikasiPhotos = useMemo(
    () => logicalPhotos.filter((p) => !p.ignored && p.phase === 'JUSTIFIKASI'),
    [logicalPhotos]
  );

  const mapped = useMemo(() => {
    if (!templateScan || expandedPhotosForMapper.length === 0) return null;

    const baseResult = mapPhotosToSlots(templateScan, expandedPhotosForMapper, {
      targetSheetNames: activeSheetNames,
      reuseBeforeForAfter,
      allowJustifikasiFallback,
      shareUnprefixedRru,
      siteInfo,
    });

    // Inject manual direct RRU mapping for non-BAND sheets (detectedBands === [])
    const activeSet = new Set(activeSheetNames);
    const assignedSlotIds = new Set(baseResult.assignments.map((a) => a.slotId));
    const extraAssignments: SlotAssignment[] = [];

    for (const lp of logicalPhotos) {
      if (lp.ignored || lp.phase === 'JUSTIFIKASI' || !lp.categories.includes('RRU')) {
        continue;
      }
      if (lp.rruSheetNames.length === 0) continue;

      const explicitSet = new Set(lp.rruSheetNames);
      const candidateSlots = templateScan.sheets
        .filter((s) => activeSet.has(s.sheetName) && explicitSet.has(s.sheetName))
        .flatMap((s) => s.slots)
        .filter((sl) => sl.category === 'RRU' && !assignedSlotIds.has(sl.id))
        .filter((sl) =>
          lp.sectors.length === 0 || sl.sector === undefined
            ? true
            : lp.sectors.includes(sl.sector)
        );

      for (const sl of candidateSlots) {
        const photoId = lp.categories.length > 1 ? makeVariantId(lp.id, 'RRU') : lp.id;
        const syntheticPhoto: SitePhoto = {
          id: photoId,
          rawPath: lp.rawPath,
          fileName: lp.fileName,
          phase: 'GENERAL',
          device: 'RRU',
          sectors: lp.sectors,
          bands: lp.bands,
          category: 'RRU',
          ...(lp.capturedAt !== undefined ? { capturedAt: lp.capturedAt } : {}),
          confidence: 1,
          flags: Array.from(new Set([...lp.baseFlags, 'MANUAL_OVERRIDE'])),
        };

        extraAssignments.push({
          slotId: sl.id,
          slot: sl,
          photoId,
          photo: syntheticPhoto,
          reason: 'EXACT',
          score: 100,
          alternativePhotoIds: [],
        });
        assignedSlotIds.add(sl.id);
      }
    }

    if (extraAssignments.length === 0) return baseResult;

    const filledByExtra = new Set(extraAssignments.map((a) => a.slotId));
    return {
      ...baseResult,
      assignments: [...baseResult.assignments, ...extraAssignments],
      unfilledSlots: baseResult.unfilledSlots.filter((s) => !filledByExtra.has(s.id)),
    };
  }, [
    templateScan,
    expandedPhotosForMapper,
    logicalPhotos,
    activeSheetNames,
    reuseBeforeForAfter,
    allowJustifikasiFallback,
    shareUnprefixedRru,
    siteInfo,
  ]);

  const resolvedAssignments = mapped?.assignments ?? [];

  const assignmentsByBaseId = useMemo(() => {
    const m = new Map<string, SlotAssignment[]>();
    for (const a of resolvedAssignments) {
      const baseId = getBasePhotoId(a.photoId);
      const list = m.get(baseId) ?? [];
      list.push(a);
      m.set(baseId, list);
    }
    return m;
  }, [resolvedAssignments]);

  const collidingPhotoIds = useMemo(() => {
    const set = new Set<string>();
    if (!mapped) return set;
    for (const a of mapped.assignments) {
      for (const altId of a.alternativePhotoIds) {
        set.add(getBasePhotoId(altId));
      }
    }
    return set;
  }, [mapped]);

  const rruPhotos = useMemo(
    () =>
      logicalPhotos
        .filter(
          (p) =>
            !p.ignored &&
            p.phase !== 'JUSTIFIKASI' &&
            (p.categories.includes('RRU') || p.baseDevice === 'RRU')
        )
        .sort(
          (a, b) =>
            (a.capturedAt ?? 0) - (b.capturedAt ?? 0) ||
            a.rawPath.localeCompare(b.rawPath)
        ),
    [logicalPhotos]
  );

  const labelTabPhotos = useMemo(() => {
    const pinnedSet = new Set(pinnedPhotoIds);
    return logicalPhotos
      .filter((lp) => {
        if (lp.ignored || lp.phase === 'JUSTIFIKASI') return false;
        if (showAllInLabelTab) return true;
        if (pinnedSet.has(lp.id)) return true;
        if (lp.categories.length === 0) return true;

        const assigned = assignmentsByBaseId.get(lp.id) ?? [];
        if (assigned.length === 0) {
          if (
            lp.categories.length === 1 &&
            lp.categories[0] === 'RRU' &&
            !collidingPhotoIds.has(lp.id)
          ) {
            return false;
          }
          return true;
        }

        const assignedCats = new Set(assigned.map((a) => a.slot.category));
        return lp.categories.some((c) => c !== 'RRU' && !assignedCats.has(c));
      })
      .sort(
        (a, b) =>
          (a.capturedAt ?? 0) - (b.capturedAt ?? 0) ||
          a.rawPath.localeCompare(b.rawPath)
      );
  }, [
    logicalPhotos,
    showAllInLabelTab,
    pinnedPhotoIds,
    assignmentsByBaseId,
    collidingPhotoIds,
  ]);

  const unknownBandWarnings = useMemo(
    () =>
      logicalPhotos
        .filter((p) => !p.ignored && p.unknownBands.length > 0)
        .map((p) => ({ fileName: p.fileName, bands: p.unknownBands })),
    [logicalPhotos]
  );

  const editingPhoto = editingPhotoId
    ? logicalPhotoMap.get(editingPhotoId) ?? null
    : null;

  function getDisplayUrl(photoId: string): string {
    return rotatedPreviews[photoId] ?? loadedPhotoMap.get(photoId)?.previewUrl ?? '';
  }

  function openLightbox(photo: LogicalPhoto) {
    setLightbox({
      photoId: photo.id,
      title: photo.rawPath,
      subtitle: `Jam foto: ${formatTime(photo.capturedAt)} • Kategori: ${
        photo.categories.length > 0 ? photo.categories.join(', ') : 'Belum dilabel'
      }${photo.sectors.length > 0 ? ` • S${photo.sectors.join('/S')}` : ''}`,
    });
    setLightboxZoom(1);
  }

  async function handleRotatePhoto(photoId: string) {
    const lp = loadedPhotoMap.get(photoId);
    if (!lp || rotatingIds[photoId]) return;

    const nextDeg = ((manualRotations[photoId] ?? 0) + 90) % 360;
    setRotatingIds((prev) => ({ ...prev, [photoId]: true }));
    setExportResult(null);
    setExportStats(null);

    try {
      if (nextDeg === 0) {
        setRotatedPreviews((prev) => {
          const oldUrl = prev[photoId];
          if (oldUrl) URL.revokeObjectURL(oldUrl);
          const next = { ...prev };
          delete next[photoId];
          return next;
        });
      } else {
        const res = await normalizeImageOrientation(lp.file, lp.extension, nextDeg);
        const nextUrl = URL.createObjectURL(res.blob);
        setRotatedPreviews((prev) => {
          const oldUrl = prev[photoId];
          if (oldUrl) URL.revokeObjectURL(oldUrl);
          return { ...prev, [photoId]: nextUrl };
        });
      }

      setManualRotations((prev) => {
        if (nextDeg === 0) {
          const next = { ...prev };
          delete next[photoId];
          return next;
        }
        return { ...prev, [photoId]: nextDeg };
      });
    } catch (err) {
      setExportError(
        `Gagal memutar foto "${lp.file.name}": ${err instanceof Error ? err.message : String(err)}`
      );
    } finally {
      setRotatingIds((prev) => {
        const next = { ...prev };
        delete next[photoId];
        return next;
      });
    }
  }

  function handleAutoParse() {
    if (!waText.trim()) return;
    const res = parseSiteInfo(waText);
    setForm(siteInfoToForm(res.data));
    setParseWarnings(res.warnings);
    setUnmatchedLines(res.rawUnmatchedLines);
    setAutoParsedAt(
      new Date().toLocaleTimeString('id-ID', {
        hour: '2-digit',
        minute: '2-digit',
      })
    );
    setExportResult(null);
  }

  function handleResetAll() {
    setWaText('');
    setForm(EMPTY_FORM);
    setParseWarnings([]);
    setUnmatchedLines([]);
    setAutoParsedAt(null);
    setPhotoOverrides({});
    setManualRotations({});
    for (const url of Object.values(rotatedUrlsRef.current)) {
      URL.revokeObjectURL(url);
    }
    setRotatedPreviews({});
    setPinnedPhotoIds([]);
    setShowAllInLabelTab(false);
    setEditingPhotoId(null);
    setExportResult(null);
    setExportStats(null);
    setExportError(null);
    setFormOpen(false);
    setInputMode('wa');
  }

  function updateFormField(key: keyof SiteFormState, value: string) {
    setForm((prev) => ({ ...prev, [key]: value }));
    setExportResult(null);
  }

  function updatePhotoOverride(photoId: string, patch: PhotoOverride) {
    setPhotoOverrides((prev) => ({
      ...prev,
      [photoId]: { ...prev[photoId], ...patch },
    }));
    setExportResult(null);
  }

  function pinPhoto(photoId: string) {
    setPinnedPhotoIds((prev) => (prev.includes(photoId) ? prev : [...prev, photoId]));
  }

  function unpinPhoto(photoId: string) {
    setPinnedPhotoIds((prev) => prev.filter((id) => id !== photoId));
  }

  function toggleCategoryChip(photo: LogicalPhoto, cat: SelectableCategory) {
    const has = photo.categories.includes(cat);
    const nextCats = has
      ? photo.categories.filter((c) => c !== cat)
      : [...photo.categories, cat];

    const patch: PhotoOverride = { categories: nextCats };
    if (
      !has &&
      ANTENNA_CATEGORIES.has(cat) &&
      (photo.phase === 'UNKNOWN' || photo.phase === 'GENERAL')
    ) {
      patch.phase = 'BEFORE';
    }
    if (
      nextCats.length > 0 &&
      nextCats.every((c) => GENERAL_CATEGORIES.has(c)) &&
      photo.phase === 'UNKNOWN'
    ) {
      patch.phase = 'GENERAL';
    }

    pinPhoto(photo.id);
    updatePhotoOverride(photo.id, patch);
  }

  function toggleSectorChip(photo: LogicalPhoto, sec: number) {
    const has = photo.sectors.includes(sec);
    const next = has
      ? photo.sectors.filter((s) => s !== sec)
      : [...photo.sectors, sec].sort((a, b) => a - b);
    pinPhoto(photo.id);
    updatePhotoOverride(photo.id, { sectors: next });
  }

  function isRruSheetSelected(
    photo: LogicalPhoto,
    sheet: TemplateSheetSlots
  ): boolean {
    if (sheet.detectedBands.length > 0) {
      return isSheetBandSelected(photo.bands, sheet);
    }
    return photo.rruSheetNames.includes(sheet.sheetName);
  }

  function toggleRruSheetChip(photo: LogicalPhoto, sheet: TemplateSheetSlots) {
    pinPhoto(photo.id);
    if (sheet.detectedBands.length > 0) {
      const next = toggleSheetBandTokens(photo.bands, sheet);
      updatePhotoOverride(photo.id, { bands: next });
    } else {
      const has = photo.rruSheetNames.includes(sheet.sheetName);
      const next = has
        ? photo.rruSheetNames.filter((n) => n !== sheet.sheetName)
        : [...photo.rruSheetNames, sheet.sheetName];
      updatePhotoOverride(photo.id, { rruSheetNames: next });
    }
  }

  function toggleActiveSheet(sheetName: string) {
    setActiveSheetNames((prev) => {
      if (prev.includes(sheetName)) {
        if (prev.length <= 1) return prev;
        return prev.filter((n) => n !== sheetName);
      }
      return [...prev, sheetName];
    });
    setExportResult(null);
  }

  async function handleUseDefaultTemplate() {
    setTemplateError(null);
    setTemplateCompatWarnings([]);
    setScanningTemplate(true);
    setExportResult(null);

    try {
      const { name, buffer, scan } = await fetchAndScanDefaultTemplate();
      defaultScanRef.current = scan;
      setTemplateName(name);
      setTemplateBuffer(buffer);
      setTemplateScan(scan);
      setTemplateSource('default');
      setActiveSheetNames(scan.sheets.map((s) => s.sheetName));
    } catch (err) {
      setTemplateError(err instanceof Error ? err.message : String(err));
    } finally {
      setScanningTemplate(false);
    }
  }

  async function handleTemplateChange(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;

    setTemplateError(null);
    setScanningTemplate(true);

    try {
      const buf = await file.arrayBuffer();
      const fd = new FormData();
      fd.append('file', file);

      const res = await fetch('/api/scan-template', {
        method: 'POST',
        body: fd,
      });
      const json = (await res.json()) as {
        scan?: TemplateScanResult;
        error?: string;
      };

      if (!res.ok || !json.scan) {
        throw new Error(json.error ?? 'Gagal membaca struktur template.');
      }

      const compat = evaluateTemplateCompatibility(
        json.scan,
        defaultScanRef.current
      );
      if (compat.fatalError) {
        setTemplateError(compat.fatalError);
        return;
      }

      setTemplateName(file.name);
      setTemplateBuffer(buf);
      setTemplateScan(json.scan);
      setTemplateSource('custom');
      setTemplateCompatWarnings(compat.warnings);
      setExportResult(null);
      setActiveSheetNames(json.scan.sheets.map((s) => s.sheetName));
    } catch (err) {
      setTemplateError(err instanceof Error ? err.message : String(err));
    } finally {
      setScanningTemplate(false);
      if (templateInputRef.current) templateInputRef.current.value = '';
    }
  }

  function handleFolderChange(e: React.ChangeEvent<HTMLInputElement>) {
    const fileList = e.target.files;
    if (!fileList || fileList.length === 0) return;

    for (const oldUrl of objectUrlsRef.current) {
      URL.revokeObjectURL(oldUrl);
    }
    for (const oldUrl of Object.values(rotatedUrlsRef.current)) {
      URL.revokeObjectURL(oldUrl);
    }
    const newUrls: string[] = [];

    const allFiles = Array.from(fileList).sort((a, b) =>
      (a.webkitRelativePath || a.name).localeCompare(b.webkitRelativePath || b.name)
    );

    const firstRel = allFiles[0].webkitRelativePath || '';
    const detectedRoot = firstRel.includes('/')
      ? firstRel.split('/')[0]
      : 'Folder Terpilih';

    const items: LoadedPhoto[] = [];
    let otherImgs = 0;

    allFiles.forEach((file, idx) => {
      if (SUPPORTED_EXT_RE.test(file.name)) {
        const rawRel = file.webkitRelativePath
          ? stripRootFolder(file.webkitRelativePath)
          : file.name;
        const id = `p${idx + 1}`;
        const extRaw = file.name.split('.').pop()?.toLowerCase() ?? 'jpg';
        const extension: SupportedImageExt =
          extRaw === 'png' ? 'png' : extRaw === 'jpeg' ? 'jpeg' : 'jpg';
        const previewUrl = URL.createObjectURL(file);
        newUrls.push(previewUrl);

        let basePhoto = tokenizePhotoPath(rawRel, id);

        // Perlakukan folder cico/ sebagai foto EHS (kecuali file diberi prefix skip_/dup_/reject_)
        if (
          CICO_OR_EHS_PATH_RE.test(rawRel) &&
          !basePhoto.flags.includes('IGNORED_BY_LABEL') &&
          (basePhoto.flags.includes('IGNORED_NON_AUDIT') ||
            basePhoto.category === 'UNKNOWN')
        ) {
          basePhoto = {
            ...basePhoto,
            category: 'EHS',
            phase: 'GENERAL',
            sectors: [],
            flags: basePhoto.flags.filter(
              (f) => f !== 'IGNORED_NON_AUDIT' && f !== 'NEEDS_REVIEW'
            ),
          };
        }

        items.push({
          id,
          file,
          extension,
          previewUrl,
          basePhoto,
        });
      } else if (OTHER_IMAGE_EXT_RE.test(file.name)) {
        otherImgs += 1;
      }
    });

    objectUrlsRef.current = newUrls;
    setFolderName(detectedRoot);
    setLoadedPhotos(items);
    setSkippedOtherCount(otherImgs);
    setPhotoOverrides({});
    setManualRotations({});
    setRotatedPreviews({});
    setPinnedPhotoIds([]);
    setShowAllInLabelTab(false);
    setEditingPhotoId(null);
    setExportResult(null);
    setExportStats(null);
    setExportError(null);

    const hasRru = items.some(
      (i) => i.basePhoto.category === 'RRU' && !isIgnored(i.basePhoto)
    );
    setPreviewTab(hasRru ? 'rru' : 'unmapped');
  }

  async function handleExport() {
    if (!templateBuffer || !templateScan || !mapped) return;

    setExporting(true);
    setExportError(null);
    setExportResult(null);
    setExportStats(null);

    try {
      const byteCache = new Map<string, Uint8Array>();
      const replacements: SlotImageReplacement[] = [];
      let exifFixedCount = 0;
      let manualRotCount = 0;

      for (const a of resolvedAssignments) {
        const baseId = getBasePhotoId(a.photoId);
        const lp = loadedPhotoMap.get(baseId);
        if (!lp) continue;

        let bytes = byteCache.get(baseId);
        if (!bytes) {
          const manualDeg = manualRotations[baseId] ?? 0;
          const normalized = await normalizeImageOrientation(
            lp.file,
            lp.extension,
            manualDeg
          );
          if (normalized.exifFixed) exifFixedCount += 1;
          if (normalized.manuallyRotated) manualRotCount += 1;
          bytes = normalized.bytes;
          byteCache.set(baseId, bytes);
        }

        replacements.push({
          slot: a.slot,
          photoId: baseId,
          data: bytes,
          extension: lp.extension,
        });
      }

      if (fillPlaceholder && mapped.unfilledSlots.length > 0) {
        const placeholderPng = createPlaceholderPng();
        for (const slot of mapped.unfilledSlots) {
          replacements.push({
            slot,
            photoId: '__PLACEHOLDER_UNFILLED__',
            data: placeholderPng,
            extension: 'png',
          });
        }
      }

      const injected = await injectImagesIntoTemplate(
        templateBuffer.slice(0),
        replacements,
        {
          removeSheetNames,
          resetTemplateData: true,
          bandSheetNames: activeBandSheets.map((s) => s.sheetName),
          siteInfo: filledCount > 0 ? siteInfo : undefined,
        }
      );

      setExportResult(injected);
      setExportStats({ exifFixedCount, manualRotCount });

      const safeBytes = new Uint8Array(injected.buffer.byteLength);
      safeBytes.set(injected.buffer);
      const blob = new Blob([safeBytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const downloadUrl = URL.createObjectURL(blob);
      const outName = `${sanitizeFileName(siteInfo.siteId || folderName || 'siterecap')}_output.xlsx`;

      const anchor = document.createElement('a');
      anchor.href = downloadUrl;
      anchor.download = outName;
      document.body.appendChild(anchor);
      anchor.click();
      anchor.remove();
      window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 4000);
    } catch (err) {
      setExportError(err instanceof Error ? err.message : String(err));
    } finally {
      setExporting(false);
    }
  }

  function renderPhotoMediaHeader(photo: LogicalPhoto) {
    const displayUrl = getDisplayUrl(photo.id);
    const rotDeg = manualRotations[photo.id] ?? 0;
    const isRotating = Boolean(rotatingIds[photo.id]);

    return (
      <>
        {displayUrl && (
          <button
            type="button"
            onClick={() => openLightbox(photo)}
            title="Klik foto untuk memperbesar"
            className="block w-full cursor-zoom-in overflow-hidden rounded-xl border-2 border-[#111111] bg-neutral-900"
          >
            {/* eslint-disable-next-line @next/next/no-img-element */}
            <img
              src={displayUrl}
              alt={photo.fileName}
              className="block h-auto max-h-[420px] w-full object-contain"
            />
          </button>
        )}

        <div className="flex flex-wrap items-center justify-between gap-2 text-[11px]">
          <span className="min-w-0 flex-1 truncate font-mono font-bold" title={photo.rawPath}>
            {photo.rawPath}
          </span>
          <div className="flex shrink-0 items-center gap-1.5">
            <span className="text-neutral-500">{formatTime(photo.capturedAt)}</span>
            <button
              type="button"
              disabled={isRotating}
              onClick={() => handleRotatePhoto(photo.id)}
              title="Putar foto 90° searah jarum jam"
              className={`rounded-md border border-[#111111] px-1.5 py-0.5 text-[10px] font-bold transition disabled:opacity-50 ${
                rotDeg > 0 ? 'bg-[#b4f700]' : 'bg-neutral-100 hover:bg-[#f0fecd]'
              }`}
            >
              {isRotating ? '...' : rotDeg > 0 ? `↻ ${rotDeg}°` : '↻ 90°'}
            </button>
            <button
              type="button"
              onClick={() => openLightbox(photo)}
              title="Perbesar foto"
              className="rounded-md border border-[#111111] bg-white px-1.5 py-0.5 text-[10px] font-bold hover:bg-[#b4f700]"
            >
              Zoom
            </button>
          </div>
        </div>
      </>
    );
  }

  function renderPhotoControls(photo: LogicalPhoto, compact: boolean) {
    const hasAntenna = photo.categories.some((c) => ANTENNA_CATEGORIES.has(c));
    const hasRru = photo.categories.includes('RRU');
    const hasPano = photo.categories.includes('PANORAMIC');
    const showSectorRow = hasAntenna || hasRru || photo.categories.length === 0;
    const showPhaseSelect = hasAntenna || photo.categories.length === 0;

    return (
      <div className={compact ? 'space-y-2' : 'space-y-3'}>
        <div>
          <p className="mb-1 text-[10px] font-black uppercase tracking-wide text-neutral-600">
            Kategori (bisa pilih lebih dari 1)
          </p>
          <div className="flex flex-wrap gap-1">
            {CATEGORY_OPTIONS.map((opt) => {
              const on = photo.categories.includes(opt.value);
              return (
                <button
                  key={opt.value}
                  type="button"
                  title={opt.title}
                  onClick={() => toggleCategoryChip(photo, opt.value)}
                  className={`rounded-md border border-[#111111] px-2 py-0.5 text-[10px] font-bold transition ${
                    on
                      ? 'bg-[#b4f700] text-[#111111] shadow-[1px_1px_0_#111]'
                      : 'bg-neutral-50 text-neutral-600 hover:bg-neutral-100'
                  }`}
                >
                  {on ? '✓ ' : ''}
                  {opt.short}
                </button>
              );
            })}
          </div>
        </div>

        {hasPano && (
          <select
            value={photo.angleDeg ?? ''}
            onChange={(e) => {
              pinPhoto(photo.id);
              updatePhotoOverride(photo.id, {
                angleDeg:
                  e.target.value === '' ? undefined : Number(e.target.value),
              });
            }}
            className="neo-input px-2 py-1.5 text-xs font-semibold"
          >
            <option value="">— Pilih sudut PANORAMIC (°) —</option>
            {PANO_ANGLES.map((deg) => (
              <option key={deg} value={deg}>
                {deg}&deg;
              </option>
            ))}
          </select>
        )}

        {(showSectorRow || showPhaseSelect) && (
          <div className="flex flex-wrap items-center justify-between gap-2">
            {showSectorRow && (
              <div className="flex flex-wrap items-center gap-1">
                <span className="mr-0.5 text-[10px] font-black text-neutral-600">
                  Sec:
                </span>
                {availableSectors.map((sec) => {
                  const on = photo.sectors.includes(sec);
                  return (
                    <button
                      key={sec}
                      type="button"
                      onClick={() => toggleSectorChip(photo, sec)}
                      className={`rounded-md border border-[#111111] px-2 py-0.5 text-[11px] font-bold ${
                        on ? 'bg-[#b4f700]' : 'bg-neutral-100 text-neutral-500'
                      }`}
                    >
                      S{sec}
                    </button>
                  );
                })}
              </div>
            )}

            {showPhaseSelect && (
              <select
                value={photo.phase}
                onChange={(e) => {
                  pinPhoto(photo.id);
                  updatePhotoOverride(photo.id, {
                    phase: e.target.value as PhotoPhase,
                  });
                }}
                className="rounded-md border border-[#111111] bg-white px-1.5 py-0.5 text-[11px] font-bold"
              >
                <option value="BEFORE">BEFORE</option>
                <option value="AFTER">AFTER</option>
                <option value="GENERAL">GENERAL</option>
                <option value="JUSTIFIKASI">JUSTIFIKASI</option>
              </select>
            )}
          </div>
        )}

        {hasRru && (
          <div className="rounded-lg border border-dashed border-[#111111]/60 bg-neutral-50 p-2">
            <p className="mb-1 text-[10px] font-black text-neutral-700">
              Band / Sheet untuk RRU ({rruTargetSheets.length} aktif):
            </p>
            {rruTargetSheets.length === 0 ? (
              <span className="text-[11px] text-neutral-500">
                Belum ada sheet band/RRU aktif.
              </span>
            ) : (
              <div className="flex flex-wrap gap-1">
                {rruTargetSheets.map((bs) => {
                  const on = isRruSheetSelected(photo, bs);
                  return (
                    <button
                      key={bs.sheetName}
                      type="button"
                      onClick={() => toggleRruSheetChip(photo, bs)}
                      className={`rounded-md border border-[#111111] px-2 py-0.5 text-[10px] font-bold ${
                        on ? 'bg-[#b4f700]' : 'bg-white text-neutral-600'
                      }`}
                    >
                      {on ? '✓ ' : ''}
                      {bs.sheetName}
                    </button>
                  );
                })}
              </div>
            )}
          </div>
        )}
      </div>
    );
  }

  const canExport = Boolean(templateBuffer && templateScan && mapped && !exporting);
  const detailsVisible = inputMode === 'manual' || formOpen;
  const totalSlotsActive = mapped
    ? mapped.assignments.length + mapped.unfilledSlots.length
    : 0;
  const lightboxUrl = lightbox ? getDisplayUrl(lightbox.photoId) : '';
  const lightboxRotDeg = lightbox ? manualRotations[lightbox.photoId] ?? 0 : 0;
  const lightboxRotating = lightbox ? Boolean(rotatingIds[lightbox.photoId]) : false;

  return (
    <main className="min-h-screen w-full px-4 py-6 md:py-10">
      <div className="mx-auto flex w-full max-w-5xl flex-col gap-5">
        {/* Main Neo-Brutalist Form Card */}
        <section className="neo-card p-5 md:p-7">
          {/* Header */}
          <div className="mb-5 flex items-start justify-between gap-4">
            <div>
              <div className="neo-badge inline-block -rotate-1 px-4 py-1.5">
                <h1 className="text-xl font-black tracking-tight md:text-2xl">
                  SiteRecap — Export Excel
                </h1>
              </div>
              <p className="mt-2.5 text-sm font-medium text-neutral-600">
                Folder acak &rarr; label multi-kategori / RRU &rarr; Excel utuh tanpa merusak rumus.
              </p>
            </div>
            <button
              type="button"
              onClick={handleResetAll}
              title="Reset form"
              className="neo-btn-outline flex h-10 w-10 shrink-0 items-center justify-center text-lg font-bold"
            >
              &times;
            </button>
          </div>

          {/* Toggle 2 Metode */}
          <div className="mb-5 grid grid-cols-2 rounded-2xl border-2 border-[#111111] bg-white p-1">
            <button
              type="button"
              onClick={() => setInputMode('wa')}
              className={`rounded-xl px-3 py-2.5 text-sm font-bold transition ${
                inputMode === 'wa'
                  ? 'border-2 border-[#111111] bg-[#b4f700] text-[#111111]'
                  : 'text-neutral-600 hover:text-[#111111]'
              }`}
            >
              Paste Info WA
            </button>
            <button
              type="button"
              onClick={() => {
                setInputMode('manual');
                setFormOpen(true);
              }}
              className={`rounded-xl px-3 py-2.5 text-sm font-bold transition ${
                inputMode === 'manual'
                  ? 'border-2 border-[#111111] bg-[#b4f700] text-[#111111]'
                  : 'text-neutral-600 hover:text-[#111111]'
              }`}
            >
              Input Manual
            </button>
          </div>

          {/* Mode Paste Info WA */}
          {inputMode === 'wa' && (
            <div className="neo-panel-lime mb-4 p-4">
              <div className="mb-2 flex items-center justify-between gap-2">
                <label
                  htmlFor="wa-textarea"
                  className="text-sm font-bold text-[#111111]"
                >
                  Paste pesan WA dari rigger
                </label>
                <span className="rounded-lg border border-[#111111] bg-white px-2.5 py-0.5 text-xs font-bold">
                  Auto-Parse
                </span>
              </div>
              <textarea
                id="wa-textarea"
                rows={7}
                value={waText}
                onChange={(e) => setWaText(e.target.value)}
                placeholder={WA_PLACEHOLDER}
                className="neo-input resize-y p-3 font-mono text-xs leading-relaxed md:text-sm"
              />
              <button
                type="button"
                onClick={handleAutoParse}
                disabled={!waText.trim()}
                className="neo-btn-lime mt-3 w-full py-2.5 text-sm"
              >
                Isi Otomatis ke Form
              </button>
            </div>
          )}

          {/* Tombol Panah Expand Cek / Edit */}
          {inputMode === 'wa' && (
            <button
              type="button"
              onClick={() => setFormOpen((v) => !v)}
              className="flex w-full items-center justify-between gap-3 rounded-xl border-2 border-[#111111] bg-neutral-50 px-4 py-2.5 text-left transition hover:bg-[#f0fecd]"
            >
              <div className="flex flex-wrap items-center gap-2 text-sm font-bold">
                <span>Status: {filledCount}/17 field terisi</span>
                {siteInfo.siteId && (
                  <span className="rounded-md border border-[#111111] bg-white px-2 py-0.5 font-mono text-xs">
                    {siteInfo.siteId}
                  </span>
                )}
                {azmChanged && (
                  <span className="rounded-md border border-amber-700 bg-amber-100 px-2 py-0.5 text-xs text-amber-900">
                    AZM berubah!
                  </span>
                )}
                {parseWarnings.length > 0 && (
                  <span className="rounded-md border border-amber-700 bg-amber-100 px-2 py-0.5 text-xs text-amber-900">
                    {parseWarnings.length} catatan parse
                  </span>
                )}
                {autoParsedAt && (
                  <span className="text-xs font-medium text-neutral-500">
                    ({autoParsedAt})
                  </span>
                )}
              </div>
              <span className="flex shrink-0 items-center gap-1 text-xs font-black">
                {formOpen ? 'Tutup' : 'Cek / Edit'}
                <svg
                  className={`h-4 w-4 transition-transform ${formOpen ? 'rotate-180' : ''}`}
                  viewBox="0 0 24 24"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth={2.5}
                >
                  <path
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    d="M6 9l6 6 6-6"
                  />
                </svg>
              </span>
            </button>
          )}

          {/* Form Detail Site Info */}
          {detailsVisible && (
            <div className="mt-4 grid grid-cols-1 gap-3.5 rounded-2xl border-2 border-[#111111] bg-white p-4 md:grid-cols-2">
              <FieldInput
                label="Site ID *"
                value={form.siteId}
                onChange={(v) => updateFormField('siteId', v)}
                placeholder="JAW-JB-IDM-1261"
              />
              <FieldInput
                label="Visit Date *"
                value={form.visitDate}
                onChange={(v) => updateFormField('visitDate', v)}
                placeholder="28/12/2026"
              />
              <div className="md:col-span-2">
                <FieldInput
                  label="Site Name *"
                  value={form.siteName}
                  onChange={(v) => updateFormField('siteName', v)}
                  placeholder="TULUNGAGUNG KERTASMAYA"
                />
              </div>
              <FieldInput
                label="Rigger Name"
                value={form.riggerName}
                onChange={(v) => updateFormField('riggerName', v)}
                placeholder="Dansu/bagas"
              />
              <FieldInput
                label="RNO PIC"
                value={form.rnoPic}
                onChange={(v) => updateFormField('rnoPic', v)}
                placeholder="ADUN"
              />
              <FieldInput
                label="Latitude"
                value={form.lat}
                onChange={(v) => updateFormField('lat', v)}
                placeholder="-6.5310"
              />
              <FieldInput
                label="Longitude"
                value={form.long}
                onChange={(v) => updateFormField('long', v)}
                placeholder="108.3496"
              />
              <FieldInput
                label="Type Ant"
                value={form.antType}
                onChange={(v) => updateFormField('antType', v)}
                placeholder="AQU"
              />
              <FieldInput
                label="Activity"
                value={form.activity}
                onChange={(v) => updateFormField('activity', v)}
                placeholder="SITE AUDIT CICO EHS"
              />
              <FieldInput
                label="H Tower (m)"
                value={form.towerHeightM}
                onChange={(v) => updateFormField('towerHeightM', v)}
                placeholder="52"
              />
              <FieldInput
                label="H Ant (m)"
                value={form.antHeightM}
                onChange={(v) => updateFormField('antHeightM', v)}
                placeholder="46"
              />
              <FieldInput
                label="Azimuth Before (S1 / S2 / S3)"
                value={form.azmBefore}
                onChange={(v) => updateFormField('azmBefore', v)}
                placeholder="30 / 110 / 310"
              />
              <FieldInput
                label="Azimuth After (S1 / S2 / S3)"
                value={form.azmAfter}
                onChange={(v) => updateFormField('azmAfter', v)}
                placeholder="70 / 140 / 330"
              />
              <FieldInput
                label="MT Before (S1 / S2 / S3)"
                value={form.mt}
                onChange={(v) => updateFormField('mt', v)}
                placeholder="0 / 0 / 0"
              />
              <FieldInput
                label="MT After (S1 / S2 / S3)"
                value={form.mtAfter}
                onChange={(v) => updateFormField('mtAfter', v)}
                placeholder="0 / 2 / 0"
              />
              <FieldInput
                label="ET Before"
                value={form.et}
                onChange={(v) => updateFormField('et', v)}
                placeholder="RET"
              />
              <FieldInput
                label="ET After"
                value={form.etAfter}
                onChange={(v) => updateFormField('etAfter', v)}
                placeholder="RET"
              />

              {(parseWarnings.length > 0 || unmatchedLines.length > 0) && (
                <div className="rounded-xl border-2 border-amber-600 bg-amber-50 p-3 text-xs text-amber-950 md:col-span-2">
                  {parseWarnings.length > 0 && (
                    <div className="mb-1">
                      <p className="font-bold">Catatan Auto-Parse:</p>
                      <ul className="list-disc pl-4">
                        {parseWarnings.map((w, i) => (
                          <li key={i}>{w}</li>
                        ))}
                      </ul>
                    </div>
                  )}
                  {unmatchedLines.length > 0 && (
                    <div>
                      <p className="font-bold">Baris tidak terbaca:</p>
                      <ul className="list-disc pl-4 font-mono">
                        {unmatchedLines.map((l, i) => (
                          <li key={i}>{l}</li>
                        ))}
                      </ul>
                    </div>
                  )}
                </div>
              )}
            </div>
          )}

          <hr className="my-5 border-t-2 border-dashed border-neutral-300" />

          {/* Input File Template & Folder Foto */}
          <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
            <div className="rounded-2xl border-2 border-[#111111] bg-neutral-50 p-4">
              <div className="mb-2 flex items-center justify-between gap-2">
                <p className="text-sm font-black">1. Template Excel (Opsional)</p>
                {templateSource && (
                  <span
                    className={`rounded-md border border-[#111111] px-2 py-0.5 text-[10px] font-bold ${
                      templateSource === 'default' ? 'bg-[#b4f700]' : 'bg-amber-100'
                    }`}
                  >
                    {templateSource === 'default' ? 'Default bawaan' : 'Custom'}
                  </span>
                )}
              </div>
              <div className="flex gap-2">
                <label className="neo-btn-outline flex flex-1 cursor-pointer items-center justify-center px-3 py-2.5 text-center text-sm">
                  <span className="truncate">
                    {scanningTemplate
                      ? 'Memuat template...'
                      : templateSource
                        ? `Ganti (${templateName})`
                        : 'Pilih file template (.xlsx)'}
                  </span>
                  <input
                    ref={templateInputRef}
                    type="file"
                    accept=".xlsx"
                    className="hidden"
                    onChange={handleTemplateChange}
                  />
                </label>
                {templateSource === 'custom' && (
                  <button
                    type="button"
                    onClick={handleUseDefaultTemplate}
                    disabled={scanningTemplate}
                    className="neo-btn-outline shrink-0 px-3 py-2.5 text-xs"
                  >
                    Default
                  </button>
                )}
              </div>
              {templateError && (
                <p className="mt-2 rounded-lg border border-red-700 bg-red-50 p-2 text-xs font-bold text-red-700">
                  {templateError}
                </p>
              )}
              {templateCompatWarnings.length > 0 && (
                <ul className="mt-2 list-disc rounded-lg border border-amber-700 bg-amber-50 py-1.5 pl-6 pr-2 text-xs text-amber-950">
                  {templateCompatWarnings.map((w, i) => (
                    <li key={i}>{w}</li>
                  ))}
                </ul>
              )}
              {templateScan && (
                <p className="mt-2 text-xs text-neutral-700">
                  <strong>{templateScan.sheets.length} tab</strong> &bull;{' '}
                  <strong>{templateScan.totalSlots} slot</strong> gambar &bull;{' '}
                  {templateScan.sharedMediaFiles} shared media.
                </p>
              )}
            </div>

            <div className="rounded-2xl border-2 border-[#111111] bg-neutral-50 p-4">
              <p className="mb-2 text-sm font-black">2. Folder Foto Audit</p>
              <label className="neo-btn-outline flex cursor-pointer items-center justify-center px-3 py-2.5 text-center text-sm">
                <span>{folderName || 'Pilih folder foto site...'}</span>
                <input
                  type="file"
                  multiple
                  className="hidden"
                  onChange={handleFolderChange}
                  {...({
                    webkitdirectory: '',
                    directory: '',
                  } as React.InputHTMLAttributes<HTMLInputElement>)}
                />
              </label>
              {loadedPhotos.length > 0 && (
                <p className="mt-2 text-xs text-neutral-700">
                  <strong>{loadedPhotos.length} foto</strong> terbaca (.jpg/.png)
                  {skippedOtherCount > 0
                    ? ` • ${skippedOtherCount} format lain dilewati`
                    : ''}
                  {ignoredPhotos.length > 0
                    ? ` • ${ignoredPhotos.length} diabaikan (skip/dup)`
                    : ''}
                </p>
              )}
            </div>
          </div>

          {/* Pilihan Semua Sheet Aktif / Hapus dari Excel */}
          {allSheets.length > 0 && (
            <div className="mt-4 rounded-2xl border-2 border-[#111111] bg-white p-4">
              <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
                <p className="text-sm font-black">
                  Sheet Aktif di Excel (klik untuk aktif / hapus saat export)
                </p>
                <span className="text-[11px] font-semibold text-neutral-500">
                  {activeSheetNames.length}/{allSheets.length} dipertahankan
                </span>
              </div>
              <div className="flex flex-wrap gap-2">
                {allSheets.map((s) => {
                  const active = activeSheetNames.includes(s.sheetName);
                  return (
                    <button
                      key={s.sheetName}
                      type="button"
                      onClick={() => toggleActiveSheet(s.sheetName)}
                      className={`flex items-center gap-1.5 rounded-xl border-2 border-[#111111] px-3 py-1.5 text-xs font-bold transition ${
                        active
                          ? 'bg-[#b4f700] text-[#111111] shadow-[2px_2px_0_#111]'
                          : 'bg-neutral-100 text-neutral-500 line-through'
                      }`}
                    >
                      <span>
                        {active ? '✓ ' : ''}
                        {s.sheetName}
                        {s.slotCount > 0 ? ` (${s.slotCount})` : ''}
                      </span>
                      <span className="rounded border border-[#111111]/40 bg-white/80 px-1 py-0 text-[9px] font-black uppercase no-underline">
                        {formatSheetRoleLabel(s.role)}
                      </span>
                    </button>
                  );
                })}
              </div>
              {removeSheetNames.length > 0 && (
                <p className="mt-2 text-xs text-neutral-600">
                  Akan dihapus saat export:{' '}
                  <strong className="text-red-700">
                    {removeSheetNames.join(', ')}
                  </strong>
                </p>
              )}
              {trackerRemovedWhileBandActive && (
                <p className="mt-2 rounded-lg border border-amber-700 bg-amber-50 p-2 text-xs font-semibold text-amber-950">
                  Perhatian: tab <strong>Tracker Audit</strong> ikut dihapus padahal
                  tab band masih aktif — rumus di tab band yang merujuk ke Tracker Audit
                  bisa berubah menjadi <code>#REF!</code> di Excel.
                </p>
              )}
            </div>
          )}

          {/* Opsi Aturan Mapping */}
          <div className="mt-4 grid grid-cols-1 gap-2 rounded-2xl border-2 border-[#111111] bg-neutral-50 p-4 text-xs font-semibold md:grid-cols-2">
            <label className="flex cursor-pointer items-center gap-2">
              <input
                type="checkbox"
                checked={reuseBeforeForAfter}
                onChange={(e) => setReuseBeforeForAfter(e.target.checked)}
                className="h-4 w-4 accent-[#111111]"
              />
              <span>
                Reuse Before&rarr;After hanya jika nilai sama (AZM berubah tidak disalin)
              </span>
            </label>
            <label className="flex cursor-pointer items-center gap-2">
              <input
                type="checkbox"
                checked={fillPlaceholder}
                onChange={(e) => setFillPlaceholder(e.target.checked)}
                className="h-4 w-4 accent-[#111111]"
              />
              <span>Tutup slot kosong dengan placeholder kotak X</span>
            </label>
            <label className="flex cursor-pointer items-center gap-2">
              <input
                type="checkbox"
                checked={shareUnprefixedRru}
                onChange={(e) => setShareUnprefixedRru(e.target.checked)}
                className="h-4 w-4 accent-[#111111]"
              />
              <span>Bagikan RRU tanpa band ke semua tab band aktif</span>
            </label>
            <label className="flex cursor-pointer items-center gap-2">
              <input
                type="checkbox"
                checked={allowJustifikasiFallback}
                onChange={(e) => setAllowJustifikasiFallback(e.target.checked)}
                className="h-4 w-4 accent-[#111111]"
              />
              <span>Izinkan foto folder justifikasi mengisi slot After kosong</span>
            </label>
          </div>

          {/* Tombol Export Utama */}
          <div className="mt-5">
            <button
              type="button"
              onClick={handleExport}
              disabled={!canExport}
              className="neo-btn-lime w-full py-3.5 text-base"
            >
              {exporting
                ? 'Meluruskan Foto & Export Excel...'
                : 'Generate & Download Excel (.xlsx)'}
            </button>
            {exportError && (
              <p className="mt-2 rounded-xl border-2 border-red-700 bg-red-50 p-3 text-xs font-bold text-red-800">
                {exportError}
              </p>
            )}
            {exportResult && (
              <div className="mt-3 rounded-xl border-2 border-[#111111] bg-[#f0fecd] p-3 text-xs">
                <p className="font-black text-[#111111]">
                  Berhasil export file Excel!
                </p>
                <p className="mt-1 text-neutral-800">
                  Slot diganti: <strong>{exportResult.replacedSlots}</strong> &bull;
                  Media unik: <strong>{exportResult.uniqueMediaWritten}</strong> &bull;
                  Tab dihapus:{' '}
                  <strong>{exportResult.removedSheets.join(', ') || '-'}</strong>{' '}
                  &bull; Foto lama dihapus:{' '}
                  <strong>{exportResult.prunedMediaCount}</strong> (rels:{' '}
                  {exportResult.prunedRelsCount})
                </p>
                {exportStats &&
                  (exportStats.exifFixedCount > 0 || exportStats.manualRotCount > 0) && (
                    <p className="mt-1 text-neutral-800">
                      Orientasi diluruskan otomatis (EXIF):{' '}
                      <strong>{exportStats.exifFixedCount}</strong> &bull; Putar
                      manual: <strong>{exportStats.manualRotCount}</strong>
                    </p>
                  )}
                {exportResult.warnings.length > 0 && (
                  <ul className="mt-1 list-disc pl-4 text-amber-900">
                    {exportResult.warnings.map((w, i) => (
                      <li key={i}>{w}</li>
                    ))}
                  </ul>
                )}
              </div>
            )}
          </div>
        </section>

        {/* Staging Board & Preview */}
        {(mapped || loadedPhotos.length > 0) && (
          <section className="neo-card p-5 md:p-6">
            <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
              <h2 className="text-lg font-black">Preview &amp; Staging Board</h2>
              {mapped && (
                <div className="flex flex-wrap gap-2 text-xs font-bold">
                  <span className="rounded-lg border-2 border-[#111111] bg-[#b4f700] px-2.5 py-1">
                    Terpasang: {resolvedAssignments.length}/{totalSlotsActive}
                  </span>
                  <span className="rounded-lg border-2 border-[#111111] bg-amber-100 px-2.5 py-1">
                    Placeholder X: {mapped.unfilledSlots.length}
                  </span>
                  <span className="rounded-lg border-2 border-[#111111] bg-white px-2.5 py-1">
                    Justifikasi: {justifikasiPhotos.length}
                  </span>
                  <span className="rounded-lg border-2 border-[#111111] bg-neutral-200 px-2.5 py-1">
                    Diabaikan: {ignoredPhotos.length}
                  </span>
                </div>
              )}
            </div>

            {unknownBandWarnings.length > 0 && (
              <div className="mb-4 rounded-xl border-2 border-amber-700 bg-amber-50 p-3 text-xs text-amber-950">
                <p className="font-black">
                  Peringatan band di luar daftar valid (UNKNOWN_BAND):
                </p>
                <ul className="mt-1 list-disc pl-4">
                  {unknownBandWarnings.map((w, i) => (
                    <li key={i}>
                      <span className="font-mono font-bold">{w.fileName}</span>{' '}
                      &rarr; {w.bands.join(', ')}
                    </li>
                  ))}
                </ul>
              </div>
            )}

            {/* Tabs */}
            <div className="mb-4 flex flex-wrap gap-2 border-b-2 border-[#111111] pb-3">
              <TabButton
                active={previewTab === 'rru'}
                onClick={() => setPreviewTab('rru')}
                label={`RRU Multi-Pilih (${rruPhotos.length})`}
              />
              <TabButton
                active={previewTab === 'unmapped'}
                onClick={() => setPreviewTab('unmapped')}
                label={`Perlu Label / Edit (${labelTabPhotos.length})`}
              />
              <TabButton
                active={previewTab === 'mapped'}
                onClick={() => setPreviewTab('mapped')}
                label={`Slot Terpasang (${resolvedAssignments.length})`}
              />
              <TabButton
                active={previewTab === 'other'}
                onClick={() => setPreviewTab('other')}
                label={`Justifikasi & Diabaikan (${justifikasiPhotos.length + ignoredPhotos.length})`}
              />
            </div>

            {/* Tab: RRU Multi-Pilih (2 kolom, rasio asli tanpa crop) */}
            {previewTab === 'rru' && (
              <div className="space-y-3">
                <div className="rounded-xl border border-[#111111] bg-neutral-50 px-3 py-2 text-xs">
                  <span className="font-black">
                    Pilihan band/sheet aktif ({rruTargetSheets.length}):
                  </span>{' '}
                  {rruTargetSheets.length > 0 ? (
                    <span className="font-mono">
                      {rruTargetSheets.map((s) => s.sheetName).join(', ')}
                    </span>
                  ) : (
                    <span className="text-red-700">
                      Tidak ada sheet band/RRU aktif.
                    </span>
                  )}
                </div>

                {rruPhotos.length === 0 ? (
                  <p className="py-6 text-center text-sm text-neutral-500">
                    Belum ada foto berlabel RRU atau di dalam folder <code>rru/</code>.
                    Centang chip <strong>RRU</strong> dari tab &ldquo;Perlu Label / Edit&rdquo; jika ada foto RRU di folder lain.
                  </p>
                ) : (
                  <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                    {rruPhotos.map((photo) => {
                      const rruAssigned = (assignmentsByBaseId.get(photo.id) ?? []).filter(
                        (a) => a.slot.category === 'RRU'
                      );
                      return (
                        <div
                          key={photo.id}
                          className="flex flex-col gap-2.5 rounded-2xl border-2 border-[#111111] bg-white p-3"
                        >
                          {renderPhotoMediaHeader(photo)}

                          {photo.unknownBands.length > 0 && (
                            <span className="inline-block w-fit rounded-md border border-amber-700 bg-amber-100 px-2 py-0.5 text-[11px] font-bold text-amber-900">
                              Band asing: {photo.unknownBands.join(', ')}
                            </span>
                          )}

                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="mr-0.5 text-[11px] font-black">Sector:</span>
                            {availableSectors.map((sec) => {
                              const on = photo.sectors.includes(sec);
                              return (
                                <button
                                  key={sec}
                                  type="button"
                                  onClick={() => toggleSectorChip(photo, sec)}
                                  className={`rounded-lg border-2 border-[#111111] px-2.5 py-0.5 text-xs font-bold ${
                                    on
                                      ? 'bg-[#b4f700]'
                                      : 'bg-neutral-100 text-neutral-500'
                                  }`}
                                >
                                  {on ? '✓ ' : ''}S{sec}
                                </button>
                              );
                            })}
                          </div>

                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className="mr-0.5 text-[11px] font-black">
                              Band / Sheet:
                            </span>
                            {rruTargetSheets.length === 0 ? (
                              <span className="text-xs text-neutral-500">
                                Tidak ada sheet band/RRU aktif saat ini.
                              </span>
                            ) : (
                              rruTargetSheets.map((bs) => {
                                const on = isRruSheetSelected(photo, bs);
                                return (
                                  <button
                                    key={bs.sheetName}
                                    type="button"
                                    onClick={() => toggleRruSheetChip(photo, bs)}
                                    className={`rounded-lg border-2 border-[#111111] px-2.5 py-0.5 text-xs font-bold ${
                                      on
                                        ? 'bg-[#b4f700]'
                                        : 'bg-neutral-100 text-neutral-500'
                                    }`}
                                  >
                                    {on ? '✓ ' : ''}
                                    {bs.sheetName}
                                  </button>
                                );
                              })
                            )}
                          </div>

                          <div className="text-[11px]">
                            {rruAssigned.length > 0 ? (
                              <p className="font-semibold text-green-800">
                                ✓ Terpasang ke {rruAssigned.length} slot:{' '}
                                <span className="font-mono">
                                  {rruAssigned
                                    .map((a) => formatSlotShort(a.slot))
                                    .join(' | ')}
                                </span>
                              </p>
                            ) : (
                              <p className="font-semibold text-neutral-500">
                                Belum terpasang ke slot RRU — pilih Sector &amp; Band/Sheet di atas.
                              </p>
                            )}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            )}

            {/* Tab: Perlu Label / Edit (2 kolom, rasio asli tanpa crop) */}
            {previewTab === 'unmapped' && (
              <div className="space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-[#111111] bg-neutral-50 px-3 py-2 text-xs">
                  <span className="text-neutral-700">
                    Centang <strong>lebih dari 1 kategori</strong> bila perlu (mis.{' '}
                    <code>ETILT</code> + <code>BOTTOM_ANT</code>). Foto tampil sesuai
                    rasio asli penuh tanpa terpotong.
                  </span>
                  <button
                    type="button"
                    onClick={() => setShowAllInLabelTab((v) => !v)}
                    className={`rounded-lg border-2 border-[#111111] px-2.5 py-1 text-[11px] font-bold ${
                      showAllInLabelTab ? 'bg-[#b4f700]' : 'bg-white'
                    }`}
                  >
                    {showAllInLabelTab
                      ? 'Menampilkan semua foto'
                      : 'Tampilkan semua foto'}
                  </button>
                </div>

                <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                  {labelTabPhotos.length === 0 ? (
                    <p className="col-span-full py-6 text-center text-sm text-neutral-500">
                      Semua foto aktif sudah terlabel &amp; terpasang ke slot! Klik{' '}
                      <strong>Tampilkan semua foto</strong> jika ingin menambah kategori ke foto yang sudah terpasang.
                    </p>
                  ) : (
                    labelTabPhotos.map((photo) => {
                      const assigned = assignmentsByBaseId.get(photo.id) ?? [];
                      const isPinned = pinnedPhotoIds.includes(photo.id);
                      const isColliding =
                        collidingPhotoIds.has(photo.id) && assigned.length === 0;

                      return (
                        <div
                          key={photo.id}
                          className={`flex flex-col gap-2.5 rounded-2xl border-2 border-[#111111] p-3 ${
                            assigned.length > 0 ? 'bg-[#f8feea]' : 'bg-white'
                          }`}
                        >
                          {renderPhotoMediaHeader(photo)}

                          {assigned.length > 0 && (
                            <div className="flex items-start justify-between gap-2 rounded-lg border border-green-700 bg-green-50 px-2 py-1 text-[10px] text-green-950">
                              <span className="font-semibold">
                                ✓ Terpasang ({assigned.length} slot):{' '}
                                {assigned
                                  .slice(0, 3)
                                  .map((a) => formatSlotShort(a.slot))
                                  .join(' | ')}
                                {assigned.length > 3
                                  ? ` +${assigned.length - 3} lainnya`
                                  : ''}
                              </span>
                              {isPinned && !showAllInLabelTab && (
                                <button
                                  type="button"
                                  onClick={() => unpinPhoto(photo.id)}
                                  className="shrink-0 rounded border border-green-800 bg-white px-1.5 py-0.5 text-[10px] font-black text-green-900 hover:bg-green-100"
                                >
                                  Selesai ✓
                                </button>
                              )}
                            </div>
                          )}

                          {isColliding && (
                            <p className="rounded-lg border border-amber-700 bg-amber-50 px-2 py-1 text-[10px] font-semibold text-amber-950">
                              Slot untuk label ini sudah diisi foto lain — ubah kategori / sector / fase jika perlu.
                            </p>
                          )}

                          {renderPhotoControls(photo, true)}
                        </div>
                      );
                    })
                  )}
                </div>
              </div>
            )}

            {/* Tab: Slot Terpasang */}
            {previewTab === 'mapped' && (
              <div className="max-h-96 overflow-auto rounded-xl border-2 border-[#111111]">
                <table className="w-full border-collapse text-left text-xs">
                  <thead className="sticky top-0 border-b-2 border-[#111111] bg-[#f0fecd] font-black">
                    <tr>
                      <th className="px-3 py-2">Sheet</th>
                      <th className="px-3 py-2">Range</th>
                      <th className="px-3 py-2">Kategori</th>
                      <th className="px-3 py-2">Fase / Sec</th>
                      <th className="px-3 py-2">File Foto</th>
                      <th className="px-3 py-2">Alasan</th>
                      <th className="px-3 py-2 text-right">Aksi</th>
                    </tr>
                  </thead>
                  <tbody>
                    {resolvedAssignments.map((a) => {
                      const baseId = getBasePhotoId(a.photoId);
                      return (
                        <tr
                          key={a.slotId}
                          className="border-b border-neutral-200 bg-white odd:bg-neutral-50"
                        >
                          <td className="px-3 py-1.5 font-bold">
                            {a.slot.sheetName}
                          </td>
                          <td className="px-3 py-1.5 font-mono">
                            {a.slot.anchorRange}
                          </td>
                          <td className="px-3 py-1.5">{a.slot.category}</td>
                          <td className="px-3 py-1.5">
                            {a.slot.phase}
                            {a.slot.sector ? ` S${a.slot.sector}` : ''}
                            {a.slot.angleDeg !== undefined
                              ? ` ${a.slot.angleDeg}°`
                              : ''}
                          </td>
                          <td className="max-w-[200px] truncate px-3 py-1.5 font-mono">
                            {a.photo.rawPath}
                          </td>
                          <td className="px-3 py-1.5 text-[11px] font-semibold">
                            {a.reason}
                          </td>
                          <td className="px-3 py-1.5 text-right">
                            <button
                              type="button"
                              onClick={() => setEditingPhotoId(baseId)}
                              className="rounded-md border border-[#111111] bg-white px-2 py-0.5 text-[10px] font-bold hover:bg-[#b4f700]"
                            >
                              Edit
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}

            {/* Tab: Justifikasi & Diabaikan */}
            {previewTab === 'other' && (
              <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
                <div className="rounded-xl border-2 border-[#111111] bg-white p-3">
                  <h3 className="mb-2 text-xs font-black">
                    Folder Tambahan / Justifikasi ({justifikasiPhotos.length})
                  </h3>
                  {justifikasiPhotos.length === 0 ? (
                    <p className="text-xs text-neutral-500">
                      Tidak ada folder opsional (aman, dilewati tanpa error).
                    </p>
                  ) : (
                    <ul className="space-y-1 font-mono text-[11px]">
                      {justifikasiPhotos.map((p) => (
                        <li
                          key={p.id}
                          className="flex items-center justify-between gap-2"
                        >
                          <span className="truncate">
                            &bull; {p.rawPath} (
                            {p.categories.length > 0
                              ? p.categories.join(', ')
                              : 'UNKNOWN'}
                            )
                          </span>
                          <button
                            type="button"
                            onClick={() => setEditingPhotoId(p.id)}
                            className="shrink-0 rounded border border-[#111111] px-1.5 py-0.5 font-sans text-[10px] font-bold hover:bg-[#b4f700]"
                          >
                            Edit
                          </button>
                        </li>
                      ))}
                    </ul>
                  )}
                </div>

                <div className="rounded-xl border-2 border-[#111111] bg-neutral-100 p-3">
                  <h3 className="mb-2 text-xs font-black">
                    Diabaikan Otomatis ({ignoredPhotos.length})
                  </h3>
                  {ignoredPhotos.length === 0 ? (
                    <p className="text-xs text-neutral-500">
                      Tidak ada foto skip/dup/reject. (Folder cico/ otomatis masuk ke EHS.)
                    </p>
                  ) : (
                    <ul className="space-y-1 font-mono text-[11px] text-neutral-700">
                      {ignoredPhotos.map((p) => (
                        <li key={p.id} className="truncate">
                          &bull; {p.rawPath}
                        </li>
                      ))}
                    </ul>
                  )}
                </div>
              </div>
            )}
          </section>
        )}
      </div>

      {/* Modal Edit Label Foto (dari Slot Terpasang / Justifikasi) */}
      {editingPhoto && (
        <div
          role="dialog"
          aria-modal="true"
          onClick={() => setEditingPhotoId(null)}
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/70 p-3 md:p-6"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-2xl border-2 border-[#111111] bg-white shadow-[6px_6px_0_#111]"
          >
            <div className="flex items-center justify-between gap-2 border-b-2 border-[#111111] bg-[#f0fecd] px-4 py-2.5">
              <div className="min-w-0 flex-1">
                <p className="text-xs font-black">Edit Label &amp; Multi-Kategori</p>
                <p className="truncate font-mono text-[11px] text-neutral-700">
                  {editingPhoto.rawPath}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditingPhotoId(null)}
                className="neo-btn-outline px-2.5 py-1 text-xs font-black"
              >
                &times; Tutup
              </button>
            </div>

            <div className="flex-1 space-y-3 overflow-auto p-4">
              {renderPhotoMediaHeader(editingPhoto)}
              {renderPhotoControls(editingPhoto, false)}

              <div className="rounded-xl border border-[#111111] bg-neutral-50 p-2.5 text-xs">
                <p className="font-black">Status slot saat ini:</p>
                {(assignmentsByBaseId.get(editingPhoto.id) ?? []).length > 0 ? (
                  <p className="mt-0.5 font-mono text-[11px] text-green-900">
                    {(assignmentsByBaseId.get(editingPhoto.id) ?? [])
                      .map((a) => formatSlotShort(a.slot))
                      .join(' | ')}
                  </p>
                ) : (
                  <p className="mt-0.5 text-[11px] text-neutral-600">
                    Belum cocok ke slot mana pun.
                  </p>
                )}
              </div>
            </div>

            <div className="flex justify-end border-t-2 border-[#111111] bg-neutral-50 px-4 py-2.5">
              <button
                type="button"
                onClick={() => setEditingPhotoId(null)}
                className="neo-btn-lime px-4 py-1.5 text-xs"
              >
                Selesai
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Lightbox Perbesar / Zoom Foto */}
      {lightbox && (
        <div
          role="dialog"
          aria-modal="true"
          onClick={() => setLightbox(null)}
          className="fixed inset-0 z-[60] flex items-center justify-center bg-black/80 p-3 md:p-6"
        >
          <div
            onClick={(e) => e.stopPropagation()}
            className="flex max-h-[92vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl border-2 border-[#111111] bg-white shadow-[6px_6px_0_#111]"
          >
            <div className="flex flex-wrap items-center justify-between gap-2 border-b-2 border-[#111111] bg-[#f0fecd] px-4 py-2.5">
              <div className="min-w-0 flex-1">
                <p className="truncate font-mono text-xs font-black text-[#111111] md:text-sm">
                  {lightbox.title}
                </p>
                {lightbox.subtitle && (
                  <p className="text-[11px] font-semibold text-neutral-700">
                    {lightbox.subtitle}
                  </p>
                )}
              </div>

              <div className="flex shrink-0 items-center gap-1.5">
                <button
                  type="button"
                  disabled={lightboxRotating}
                  onClick={() => handleRotatePhoto(lightbox.photoId)}
                  className={`neo-btn-outline px-2.5 py-1 text-xs disabled:opacity-50 ${
                    lightboxRotDeg > 0 ? '!bg-[#b4f700]' : ''
                  }`}
                  title="Putar foto 90°"
                >
                  {lightboxRotating
                    ? '...'
                    : lightboxRotDeg > 0
                      ? `↻ ${lightboxRotDeg}°`
                      : '↻ 90°'}
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setLightboxZoom((z) =>
                      Math.max(1, Math.round((z - 0.5) * 10) / 10)
                    )
                  }
                  disabled={lightboxZoom <= 1}
                  className="neo-btn-outline px-2.5 py-1 text-xs disabled:opacity-40"
                  title="Perkecil (-)"
                >
                  &minus;
                </button>
                <button
                  type="button"
                  onClick={() => setLightboxZoom(1)}
                  className="neo-btn-outline px-2.5 py-1 text-xs font-mono"
                  title="Reset ukuran (0)"
                >
                  {Math.round(lightboxZoom * 100)}%
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setLightboxZoom((z) =>
                      Math.min(4, Math.round((z + 0.5) * 10) / 10)
                    )
                  }
                  disabled={lightboxZoom >= 4}
                  className="neo-btn-outline px-2.5 py-1 text-xs disabled:opacity-40"
                  title="Perbesar (+)"
                >
                  +
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setLightboxZoom((z) => (z < 2 ? 2 : z < 3 ? 3 : 1))
                  }
                  className="neo-btn-lime hidden px-2.5 py-1 text-xs sm:inline-block"
                >
                  {lightboxZoom < 2 ? '2×' : lightboxZoom < 3 ? '3×' : 'Fit'}
                </button>
                <button
                  type="button"
                  onClick={() => setLightbox(null)}
                  className="neo-btn-outline ml-1 px-2.5 py-1 text-xs font-black"
                  title="Tutup (Esc)"
                >
                  &times; Tutup
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-auto bg-neutral-900 p-3">
              <div
                className={
                  lightboxZoom === 1
                    ? 'flex min-h-full items-center justify-center'
                    : 'min-w-fit'
                }
              >
                {/* eslint-disable-next-line @next/next/no-img-element */}
                <img
                  src={lightboxUrl}
                  alt={lightbox.title}
                  onDoubleClick={() => setLightboxZoom((z) => (z === 1 ? 2 : 1))}
                  title="Klik dua kali untuk zoom 2× / reset"
                  style={
                    lightboxZoom === 1
                      ? undefined
                      : { width: `${lightboxZoom * 100}%`, maxWidth: 'none' }
                  }
                  className={
                    lightboxZoom === 1
                      ? 'max-h-[74vh] w-auto cursor-zoom-in rounded-lg object-contain'
                      : 'block cursor-zoom-out rounded-lg'
                  }
                />
              </div>
            </div>

            <div className="border-t-2 border-[#111111] bg-neutral-50 px-4 py-1.5 text-center text-[11px] font-medium text-neutral-600">
              Klik 2× pada foto atau pakai tombol <strong>+ / &minus;</strong> untuk membaca label kecil &bull; <strong>Esc</strong> atau klik luar untuk menutup
            </div>
          </div>
        </div>
      )}
    </main>
  );
}

function FieldInput({
  label,
  value,
  onChange,
  placeholder,
}: {
  label: string;
  value: string;
  onChange: (value: string) => void;
  placeholder?: string;
}) {
  return (
    <label className="block">
      <span className="mb-1 block text-xs font-black text-[#111111]">{label}</span>
      <input
        type="text"
        value={value}
        onChange={(e) => onChange(e.target.value)}
        placeholder={placeholder}
        className="neo-input px-3 py-2 text-sm"
      />
    </label>
  );
}

function TabButton({
  active,
  onClick,
  label,
}: {
  active: boolean;
  onClick: () => void;
  label: string;
}) {
  return (
    <button
      type="button"
      onClick={onClick}
      className={`rounded-xl border-2 border-[#111111] px-3 py-1.5 text-xs font-bold transition ${
        active
          ? 'bg-[#b4f700] text-[#111111] shadow-[2px_2px_0_#111]'
          : 'bg-white text-neutral-700 hover:bg-neutral-100'
      }`}
    >
      {label}
    </button>
  );
}
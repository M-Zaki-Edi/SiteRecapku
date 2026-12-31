export interface SiteInfo {
  siteId?: string;
  siteName?: string;
  riggerName?: string;
  visitDate?: string;
  rnoPic?: string;
  activity?: string;
  lat?: number;
  long?: number;
  antType?: string;
  towerHeightM?: number;
  antHeightM?: number;
  azmBefore?: number[];
  azmAfter?: number[];
  mt?: number[];
  et?: string;
  mtAfter?: number[];
  etAfter?: string;
}

export interface SiteInfoParseResult {
  data: SiteInfo;
  warnings: string[];
  rawUnmatchedLines: string[];
}

// Modul 2 (pathTokenizer.ts)
export type PhotoPhase = 'BEFORE' | 'AFTER' | 'JUSTIFIKASI' | 'GENERAL' | 'UNKNOWN';
export type DeviceType = 'ANTENNA' | 'RRU' | 'AAU' | 'TOWER' | 'PANORAMIC' | 'UNKNOWN';
export type PhotoCategory =
  | 'TOWER'
  | 'PANORAMIC'
  | 'FULL_ANT'
  | 'AZIMUTH'
  | 'VIEW'
  | 'MTILT'
  | 'ETILT'
  | 'BRACKET'
  | 'ANT_TYPE'
  | 'ANT_HEIGHT'
  | 'BOTTOM_ANT'
  | 'RRU'
  | 'EHS'
  | 'UNKNOWN';

export interface SitePhoto {
  id: string;
  rawPath: string;
  fileName: string;
  phase: PhotoPhase;
  device: DeviceType;
  sectors: number[];
  bands: string[];
  category: PhotoCategory;
  angleDeg?: number;
  capturedAt?: number;
  confidence: number;
  flags: string[];
}

// Modul 3 (excelReader.ts)
export type SheetRole = 'TRACKER' | 'PANORAMA' | 'BAND' | 'EHS' | 'OTHER';

export interface SheetSummary {
  name: string;
  role: SheetRole;
  rowCount: number;
  columnCount: number;
  imageCount: number;
  detectedBands: string[];
}

export interface ExcelAuditSummary {
  sheetNames: string[];
  sheets: SheetSummary[];
  trackerSheetName?: string;
  headerRowNumber?: number;
  headers: string[];
  activeBands: string[];
  sheetBands: string[];
  trackerBands: string[];
  sectors: number[];
  trackerRows: Record<string, string>[];
  trackerPreview: Array<{ row: number; values: string[] }>;
  warnings: string[];
}

// Modul 4 (templateScanner.ts)
export type SlotKind = 'SP' | 'PIC';

export interface TemplateSlot {
  id: string;
  sheetName: string;
  sheetRole: SheetRole;
  sheetBands: string[];
  drawingPath: string;
  drawingRelsPath: string;
  anchorIndex: number;
  anchorRange: string;
  fromCol: number;
  fromRow: number;
  toCol: number;
  toRow: number;
  kind: SlotKind;
  shapeName: string;
  rId: string;
  mediaPath: string;
  sharedMediaCount: number;
  category: PhotoCategory;
  phase: PhotoPhase;
  sector?: number;
  angleDeg?: number;
  targetValue?: string;
  sectionLabel?: string;
  sectorLabel?: string;
}

export interface TemplateSheetSlots {
  sheetName: string;
  role: SheetRole;
  detectedBands: string[];
  drawingPath?: string;
  slotCount: number;
  skippedShapeCount: number;
  slots: TemplateSlot[];
}

export interface TemplateScanResult {
  sheets: TemplateSheetSlots[];
  totalSlots: number;
  sharedMediaFiles: number;
  warnings: string[];
}

// Modul 5 (photoMapper.ts & excelInjector.ts)
export type MatchReason =
  | 'EXACT'
  | 'UNPREFIXED_BAND'
  | 'MULTIBAND_SHARE'
  | 'AAU_SHEET_MATCH'
  | 'JUSTIFIKASI_FALLBACK'
  | 'BEFORE_REUSED_FOR_AFTER';

export interface SlotAssignment {
  slotId: string;
  slot: TemplateSlot;
  photoId: string;
  photo: SitePhoto;
  reason: MatchReason;
  score: number;
  alternativePhotoIds: string[];
}

export interface MapPhotosOptions {
  targetSheetNames?: string[];
  reuseBeforeForAfter?: boolean;
}

export interface MapPhotosResult {
  assignments: SlotAssignment[];
  unfilledSlots: TemplateSlot[];
  unmappedPhotos: SitePhoto[];
  warnings: string[];
}

export type SupportedImageExt = 'jpg' | 'jpeg' | 'png';

export interface SlotImageReplacement {
  slot: TemplateSlot;
  photoId: string;
  data: Uint8Array;
  extension: SupportedImageExt;
}

export interface InjectOptions {
  removeSheetNames?: string[];
  resetTemplateData?: boolean;
  trackerSheetName?: string;
  bandSheetNames?: string[];
  siteInfo?: SiteInfo;
}

export interface InjectImagesResult {
  buffer: Uint8Array;
  replacedSlots: number;
  uniqueMediaWritten: number;
  removedSheets: string[];
  prunedRelsCount: number;
  prunedMediaCount: number;
  updatedTrackerSheet: boolean;
  updatedBandSummarySheets: string[];
  warnings: string[];
}
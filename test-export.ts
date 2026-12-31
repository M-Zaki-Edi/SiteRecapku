import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';
import { tokenizePhotoPath } from './src/lib/pathTokenizer';
import { scanTemplateSlots } from './src/lib/templateScanner';
import { mapPhotosToSlots } from './src/lib/photoMapper';
import { injectImagesIntoTemplate } from './src/lib/excelInjector';
import type { SlotImageReplacement } from './src/types/site';

function crc32(buf: Buffer): number {
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    crc ^= buf[i];
    for (let b = 0; b < 8; b++) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function pngChunk(type: string, data: Buffer): Buffer {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, 'ascii');
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function createSolidPng(r: number, g: number, b: number, width = 160, height = 120): Uint8Array {
  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 2; // RGB
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const stride = 1 + width * 3;
  const raw = Buffer.alloc(stride * height);
  for (let y = 0; y < height; y++) {
    const rowStart = y * stride;
    raw[rowStart] = 0;
    for (let x = 0; x < width; x++) {
      const isBorder = x < 8 || x >= width - 8 || y < 8 || y >= height - 8;
      const px = rowStart + 1 + x * 3;
      raw[px] = isBorder ? 255 : r;
      raw[px + 1] = isBorder ? 255 : g;
      raw[px + 2] = isBorder ? 255 : b;
    }
  }

  const idat = zlib.deflateSync(raw);
  const png = Buffer.concat([
    signature,
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', idat),
    pngChunk('IEND', Buffer.alloc(0)),
  ]);
  return new Uint8Array(png);
}

async function main() {
  const inputPath = path.resolve(process.cwd(), 'sample.xlsx');
  const outputPath = path.resolve(process.cwd(), 'output-test.xlsx');
  const rawBuf = fs.readFileSync(inputPath);
  const arrayBuffer = Uint8Array.from(rawBuf).buffer;

  // 1. Scan slot template
  const template = await scanTemplateSlots(arrayBuffer);

  // 2. Simulasi foto masuk
  const simulatedPaths = [
    'day1/panoramic/pano 0 derajat.jpg',
    'day1/panoramic/pano 30 derajat.jpg',
    'day1/panoramic/IMG_20261228_090015.jpg',
    'day1/tower/full tower.jpg',
    'day1/before/s1/full atnea.jpg',
    'day1/before/s1/azimuth.jpg',
    'day1/after/s1/electrical tilt.jpg',
    'day1/before/s1/bottom ant.jpg',
    'day1/before/s1/L850_rru.jpg',
    'day1/rru/sec2 sec 3 L1800_21000.jpg',
    'day1/justifikasi/s1/full antena.jpg',
  ];

  const photos = simulatedPaths.map((p, i) => tokenizePhotoPath(p, `p${i + 1}`));

  // 3. Mapping foto ke slot
  const mapped = mapPhotosToSlots(template, photos);
  console.log('=== HASIL MAPPING ===');
  console.log('Matched slots:', mapped.assignments.length);
  console.log('Unfilled slots:', mapped.unfilledSlots.length);
  console.log('Unmapped photos:', mapped.unmappedPhotos.map((p) => p.rawPath));
  console.log('Warnings:', mapped.warnings);

  for (const a of mapped.assignments) {
    console.log(
      `  ${a.slotId.padEnd(28)} <- ${a.photo.fileName.padEnd(28)} [${a.reason}, score=${a.score}]`
    );
  }

  // 4. Siapkan gambar warna unik per foto & suntikkan ke template
  const palette: Array<[number, number, number]> = [
    [239, 68, 68],   // merah
    [34, 197, 94],   // hijau
    [59, 130, 246],  // biru
    [245, 158, 11],  // oranye
    [168, 85, 247],  // ungu
    [6, 182, 212],   // cyan
    [236, 72, 153],  // pink
    [132, 204, 22],  // lime
    [249, 115, 22],  // amber
  ];

  const colorMap = new Map<string, Uint8Array>();
  const replacements: SlotImageReplacement[] = mapped.assignments.map((a) => {
    let img = colorMap.get(a.photoId);
    if (!img) {
      const [r, g, b] = palette[colorMap.size % palette.length];
      img = createSolidPng(r, g, b);
      colorMap.set(a.photoId, img);
    }
    return {
      slot: a.slot,
      photoId: a.photoId,
      data: img,
      extension: 'png',
    };
  });

  const injected = await injectImagesIntoTemplate(arrayBuffer, replacements);
  fs.writeFileSync(outputPath, injected.buffer);

  console.log('\n=== HASIL INJECT ===');
  console.log('Output file:', outputPath);
  console.log('Replaced slots:', injected.replacedSlots);
  console.log('Unique media written:', injected.uniqueMediaWritten);
  console.log('Pruned old media:', injected.prunedMediaCount);
  console.log('Warnings:', injected.warnings);

  // 5. Verifikasi ulang output-test.xlsx (cek slot shared tidak ikut tertimpa)
  const outArrayBuffer = Uint8Array.from(injected.buffer).buffer;
  const rescanned = await scanTemplateSlots(outArrayBuffer);
  const sheet850 = rescanned.sheets.find((s) => s.sheetName === 'L850_L900');

  console.log('\n=== VERIFIKASI ULANG ===');
  console.log('Total slots after inject (harus 196):', rescanned.totalSlots);
  for (const range of ['A124:C133', 'A136:C145', 'A199:C208']) {
    const slot = sheet850?.slots.find((s) => s.anchorRange === range);
    console.log(
      `  L850_L900::${range} (${slot?.category} ${slot?.phase}) -> ${slot?.mediaPath}`
    );
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
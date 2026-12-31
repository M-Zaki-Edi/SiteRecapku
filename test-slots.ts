import fs from 'node:fs';
import path from 'node:path';
import { scanTemplateSlots } from './src/lib/templateScanner';

async function main() {
  const inputPath = process.argv[2] ?? 'sample.xlsx';
  const filePath = path.resolve(process.cwd(), inputPath);
  const buffer = fs.readFileSync(filePath);
  const arrayBuffer = Uint8Array.from(buffer).buffer;

  const result = await scanTemplateSlots(arrayBuffer);

  console.log('=== RINGKASAN ===');
  console.log('Total slots:', result.totalSlots);
  console.log('Shared media files:', result.sharedMediaFiles);
  console.log('Warnings:', result.warnings);

  for (const sheet of result.sheets) {
    console.log(
      `\n=== ${sheet.sheetName} (${sheet.role}) | slots=${sheet.slotCount} | skippedShapes=${sheet.skippedShapeCount} ===`
    );
    const unknowns = sheet.slots.filter((s) => s.category === 'UNKNOWN');
    console.log(`UNKNOWN category: ${unknowns.length}`);

    for (const s of sheet.slots) {
      const tag =
        s.angleDeg !== undefined
          ? `${s.angleDeg}°`
          : s.sector !== undefined
            ? `S${s.sector}${s.targetValue ? `=${s.targetValue}` : ''}`
            : '-';
      const shared = s.sharedMediaCount > 1 ? ` [shared:${s.sharedMediaCount}x]` : '';
      console.log(
        `  ${s.anchorRange.padEnd(9)} ${s.kind} | ${s.category.padEnd(11)} ${s.phase.padEnd(8)} ${tag.padEnd(7)} | ${s.mediaPath.replace('xl/media/', '')}${shared} | label="${s.sectionLabel ?? '-'}"`
      );
    }
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});

import fs from 'node:fs';
import path from 'node:path';
import { readAuditExcel } from './src/lib/excelReader';

async function main() {
  // Ganti dengan nama/path file .xlsx asli kamu
  const filePath = path.resolve(process.cwd(), 'sample.xlsx');

  if (!fs.existsSync(filePath)) {
    console.error(`File tidak ditemukan: ${filePath}`);
    console.error('Letakkan 1 file .xlsx di root siterecap dengan nama sample.xlsx, atau ubah path di test-excel.ts.');
    process.exit(1);
  }

  const fileBuffer = fs.readFileSync(filePath);
  const arrayBuffer = Uint8Array.from(fileBuffer).buffer;

  const summary = await readAuditExcel(arrayBuffer);
  console.log(JSON.stringify(summary, null, 2));
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
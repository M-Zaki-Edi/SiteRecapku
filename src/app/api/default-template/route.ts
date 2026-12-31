import fs from 'node:fs';
import path from 'node:path';
import { NextResponse } from 'next/server';

export const runtime = 'nodejs';

const CANDIDATE_PATHS = [
  path.join(process.cwd(), 'templates', 'default.xlsx'),
  path.join(process.cwd(), 'sample.xlsx'),
];

export async function GET() {
  try {
    const foundPath = CANDIDATE_PATHS.find((p) => fs.existsSync(p));
    if (!foundPath) {
      return NextResponse.json(
        {
          error:
            'Template default (sample.xlsx atau templates/default.xlsx) tidak ditemukan di folder proyek.',
        },
        { status: 404 }
      );
    }

    const fileBuf = fs.readFileSync(foundPath);
    const bytes = new Uint8Array(fileBuf.byteLength);
    bytes.set(fileBuf);

    return new NextResponse(bytes, {
      status: 200,
      headers: {
        'Content-Type':
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'X-Template-Name': path.basename(foundPath),
        'Cache-Control': 'no-store',
      },
    });
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return NextResponse.json(
      { error: `Gagal memuat template default: ${message}` },
      { status: 500 }
    );
  }
}
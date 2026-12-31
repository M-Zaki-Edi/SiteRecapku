import { NextResponse } from 'next/server';
import { scanTemplateSlots } from '../../../lib/templateScanner';

export const runtime = 'nodejs';

export async function POST(request: Request) {
  try {
    const formData = await request.formData();
    const file = formData.get('file');

    if (!(file instanceof File)) {
      return NextResponse.json(
        { error: 'File template .xlsx tidak ditemukan pada request.' },
        { status: 400 }
      );
    }

    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      return NextResponse.json(
        { error: 'Format file harus .xlsx.' },
        { status: 400 }
      );
    }

    const arrayBuffer = await file.arrayBuffer();
    if (arrayBuffer.byteLength === 0) {
      return NextResponse.json(
        { error: 'File template kosong.' },
        { status: 400 }
      );
    }

    const scan = await scanTemplateSlots(arrayBuffer);
    return NextResponse.json({ scan });
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return NextResponse.json(
      { error: `Gagal memindai template Excel: ${message}` },
      { status: 500 }
    );
  }
}
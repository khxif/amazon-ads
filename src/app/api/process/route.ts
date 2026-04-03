import { NextRequest, NextResponse } from 'next/server';
import * as XLSX from 'xlsx';

type Row = Record<string, string | number | null | undefined>;

const MIN_RATIO = 0.2;
const MAX_RATIO = 1.5;

export async function POST(req: NextRequest) {
  try {
    const formData = await req.formData();
    const file = formData.get('file') as File;
    const configRaw = formData.get('config') as string;

    if (!file || !configRaw) {
      return NextResponse.json({ error: 'Missing file or config' }, { status: 400 });
    }

    const { catchAllAcos } = JSON.parse(configRaw);
    const targetAcos = Number(catchAllAcos);

    const buffer = Buffer.from(await file.arrayBuffer());
    const workbook = XLSX.read(buffer, { type: 'buffer' });

    for (const sheetName of workbook.SheetNames) {
      if (!sheetName.toLowerCase().includes('campaign')) continue;

      const sheet = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json<Row>(sheet);
      if (!rows.length) continue;

      const headers = Object.keys(rows[0]);

      // 🔍 Find column indexes dynamically
      const acosIndex = headers.findIndex(h => h.toLowerCase().includes('acos'));
      const convIndex = headers.findIndex(h => h.toLowerCase().includes('conver'));
      const roasIndex = headers.findIndex(h => h.toLowerCase().includes('roas'));

      const updated = rows.map(row => {
        const spend = Number(row['Spend'] ?? row['Cost'] ?? 0);
        const sales = Number(row['Sales'] ?? 0);
        const bid = Number(row['Bid'] ?? 0);

        if (!bid || (spend === 0 && sales === 0)) return row;

        // 🚨 zero sales
        if (sales === 0) {
          if (spend > 5) {
            return { ...row, Bid: +(bid * 0.7).toFixed(2) };
          }
          return row;
        }

        // ✅ ACoS (RAW, matches your Excel)
        const actualAcos = spend / sales;

        const action = actualAcos < targetAcos ? 'INCREASE' : 'DECREASE';
        console.log(action);

        const ratio = targetAcos / actualAcos;
        const finalRatio = Math.min(Math.max(ratio, MIN_RATIO), MAX_RATIO);

        const newBid = bid * finalRatio;
        if (!isFinite(newBid) || newBid <= 0) return row;

        return {
          ...row,
          Bid: +newBid.toFixed(2),
        };
      });

      const newSheet = XLSX.utils.json_to_sheet(updated, {
        header: headers,
      });

      // 🎯 APPLY % FORMATTING
      const range = XLSX.utils.decode_range(newSheet['!ref'] || '');

      for (let r = range.s.r + 1; r <= range.e.r; r++) {
        if (acosIndex !== -1) {
          const cell = XLSX.utils.encode_cell({ r, c: acosIndex });
          if (newSheet[cell]) newSheet[cell].z = '0.00%';
        }

        if (convIndex !== -1) {
          const cell = XLSX.utils.encode_cell({ r, c: convIndex });
          if (newSheet[cell]) newSheet[cell].z = '0.00%';
        }

        if (roasIndex !== -1) {
          const cell = XLSX.utils.encode_cell({ r, c: roasIndex });
          if (newSheet[cell]) newSheet[cell].z = '0.00%';
        }
      }

      workbook.Sheets[sheetName] = newSheet;
    }

    const output = XLSX.write(workbook, {
      type: 'buffer',
      bookType: 'xlsx',
    });

    return new NextResponse(output, {
      headers: {
        'Content-Disposition': 'attachment; filename=processed.xlsx',
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      },
    });
  } catch (err) {
    console.error(err);
    return NextResponse.json({ error: 'Processing failed' }, { status: 500 });
  }
}

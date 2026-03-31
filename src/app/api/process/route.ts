import { NextRequest, NextResponse } from "next/server";
import * as XLSX from "xlsx";

type SpreadsheetRow = Record<string, string | number | null | undefined>;

export async function POST(req: NextRequest) {
  try {
    const formData = await req.formData();
    const file = formData.get("file") as File;

    if (!file) {
      return NextResponse.json({ error: "No file uploaded" }, { status: 400 });
    }

    // convert file to buffer
    const bytes = await file.arrayBuffer();
    const buffer = Buffer.from(bytes);

    // read workbook
    const workbook = XLSX.read(buffer, { type: "buffer" });

    const sheetNames = workbook.SheetNames;
    console.log(sheetNames)

    sheetNames.forEach((sheetName) => {
      if (!sheetName.endsWith("Campaigns")) return;

      const sheet = workbook.Sheets[sheetName];
      const data = XLSX.utils.sheet_to_json<SpreadsheetRow>(sheet);

      const processed = data.map((row) => {
        const spend = Number(row["Spend"] || 0);
        const sales = Number(row["Sales"] || 0);
        const bid = Number(row["Bid"] || 0);

        if (!sales || sales === 0) return row;

        const acos = spend / sales;
        const TARGET = 0.25;

        if (acos > TARGET) {
          return {
            ...row,
            Bid: Number((bid * 0.9).toFixed(2)),
          };
        }

        return row;
      });

      // replace sheet
      workbook.Sheets[sheetName] =
        XLSX.utils.json_to_sheet(processed);
    });

    // write output
    const output = XLSX.write(workbook, {
      type: "buffer",
      bookType: "xlsx",
    });

    return new NextResponse(output, {
      headers: {
        "Content-Disposition": "attachment; filename=processed.xlsx",
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      },
    });
  } catch (err) {
    console.error(err);
    return NextResponse.json({ error: "Processing failed" }, { status: 500 });
  }
}

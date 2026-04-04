import { HyperFormula } from "hyperformula";
import * as XLSX from "xlsx";

export const runtime = "nodejs";

type PrimitiveCell = string | number | boolean | null | undefined;

type ProcessingConfig = {
  catchAllAcos: number;
  targetType: "portfolio" | "sku";
  targets: Record<string, number>;
  blacklist: string[];
};

type CanonicalField =
  | "spend"
  | "sales"
  | "bid"
  | "state"
  | "campaignName"
  | "portfolioId";

type HeaderMap = Partial<Record<CanonicalField, number>>;

type TargetContext = {
  accountAcos: number;
  mode: "portfolio" | "sku";
  portfolioTargetsMap: Map<string, number>;
  skuTargetsMap: Map<string, number>;
  blacklistSet: Set<string>;
  skuMatcher: RegExp | null;
};

type RowContext = {
  campaignName: string;
  portfolioId: string;
};

type PreparedRow = {
  originalRow: PrimitiveCell[];
  originalBid: PrimitiveCell;
  originalState: string;
  bidNumber: number | null;
  targetAcos: number;
};

type ComputedRow = {
  bid: number | "";
  state: string;
};

const IGNORED_SHEET_EXACT = "acos target and formula";
const RESULTS_SHEET_NAME = "Results";
const HELPER_COLUMNS = {
  spend: "__NUM_SPEND",
  sales: "__NUM_SALES",
  bid: "__NUM_BID",
  target: "__TARGET_ACOS",
  currentAcos: "__CURRENT_ACOS",
  newBid: "__NEW_BID",
} as const;

export async function POST(request: Request) {
  try {
    const formData = await request.formData();
    const file = formData.get("file");
    const configValue = formData.get("config");

    if (!(file instanceof File)) {
      return Response.json({ error: "Missing file upload." }, { status: 400 });
    }

    if (typeof configValue !== "string") {
      return Response.json({ error: "Missing config payload." }, { status: 400 });
    }

    const parsedConfig = parseConfig(configValue);
    if (!parsedConfig) {
      return Response.json({ error: "Invalid config payload." }, { status: 400 });
    }

    const targetContext = buildTargetContext(parsedConfig);
    const inputBuffer = Buffer.from(await file.arrayBuffer());
    const workbook = XLSX.read(inputBuffer, {
      type: "buffer",
      dense: true,
      cellDates: false,
    });

    const resultsHeaders: string[] = [];
    const resultsHeaderSet = new Set<string>();
    const resultsRows: Record<string, PrimitiveCell>[] = [];

    for (const sheetName of workbook.SheetNames) {
      if (!shouldProcessSheet(sheetName)) {
        continue;
      }

      const worksheet = workbook.Sheets[sheetName];
      if (!worksheet) {
        continue;
      }

      const sheetRows = processCampaignSheet(
        sheetName,
        worksheet,
        targetContext,
        resultsHeaders,
        resultsHeaderSet
      );

      resultsRows.push(...sheetRows);
    }

    const outputWorkbook = XLSX.utils.book_new();
    const outputData =
      resultsHeaders.length > 0
        ? [
            resultsHeaders,
            ...resultsRows.map((row) => resultsHeaders.map((header) => row[header] ?? "")),
          ]
        : [[]];

    const resultsSheet = XLSX.utils.aoa_to_sheet(outputData);
    XLSX.utils.book_append_sheet(outputWorkbook, resultsSheet, RESULTS_SHEET_NAME);

    const outputBuffer = XLSX.write(outputWorkbook, {
      type: "buffer",
      bookType: "xlsx",
    });

    return new Response(outputBuffer, {
      status: 200,
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": 'attachment; filename="processed.xlsx"',
        "Cache-Control": "no-store",
      },
    });
  } catch (error) {
    console.error("Failed to process bulk workbook", error);
    return Response.json(
      { error: "Failed to process workbook." },
      { status: 500 }
    );
  }
}

function parseConfig(configValue: string): ProcessingConfig | null {
  try {
    const parsed = JSON.parse(configValue) as Partial<ProcessingConfig>;
    if (
      typeof parsed.catchAllAcos !== "number" ||
      (parsed.targetType !== "portfolio" && parsed.targetType !== "sku") ||
      typeof parsed.targets !== "object" ||
      parsed.targets === null ||
      !Array.isArray(parsed.blacklist)
    ) {
      return null;
    }

    return {
      catchAllAcos: parsed.catchAllAcos,
      targetType: parsed.targetType,
      targets: parsed.targets,
      blacklist: parsed.blacklist.filter((value): value is string => typeof value === "string"),
    };
  } catch {
    return null;
  }
}

function buildTargetContext(config: ProcessingConfig): TargetContext {
  const accountAcos = normalizeAcos(config.catchAllAcos);
  const blacklistSet = new Set(
    config.blacklist
      .map((value) => normalizeKey(value))
      .filter((value) => value.length > 0)
  );

  const portfolioTargetsMap = new Map<string, number>();
  const skuTargetsMap = new Map<string, number>();

  for (const [rawKey, rawAcos] of Object.entries(config.targets)) {
    const key = normalizeKey(rawKey);
    const acos = normalizeAcos(rawAcos);

    if (!key || acos === null) {
      continue;
    }

    if (config.targetType === "portfolio") {
      portfolioTargetsMap.set(key, acos);
    } else {
      skuTargetsMap.set(key, acos);
    }
  }

  const sortedSkuKeys = [...skuTargetsMap.keys()].sort(
    (left, right) => right.length - left.length
  );

  return {
    accountAcos: accountAcos ?? 0,
    mode: config.targetType,
    portfolioTargetsMap,
    skuTargetsMap,
    blacklistSet,
    skuMatcher:
      config.targetType === "sku" && sortedSkuKeys.length > 0
        ? new RegExp(sortedSkuKeys.map(escapeRegex).join("|"), "i")
        : null,
  };
}

function shouldProcessSheet(sheetName: string): boolean {
  const lowered = sheetName.trim().toLowerCase();

  if (lowered === IGNORED_SHEET_EXACT) {
    return false;
  }

  if (lowered.includes("computation") || lowered.includes("result")) {
    return false;
  }

  return lowered.endsWith("campaigns");
}

function processCampaignSheet(
  sheetName: string,
  worksheet: XLSX.WorkSheet,
  targetContext: TargetContext,
  resultsHeaders: string[],
  resultsHeaderSet: Set<string>
): Record<string, PrimitiveCell>[] {
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    raw: true,
    defval: "",
  }) as PrimitiveCell[][];

  if (rows.length === 0) {
    return [];
  }

  const originalHeaders = rows[0].map((value, index) => {
    const header = stringifyCell(value).trim();
    return header || `Column ${index + 1}`;
  });

  const headerMap = buildHeaderMap(originalHeaders);

  if (
    headerMap.spend === undefined ||
    headerMap.sales === undefined ||
    headerMap.bid === undefined
  ) {
    return [];
  }

  for (const header of originalHeaders) {
    if (!resultsHeaderSet.has(header)) {
      resultsHeaderSet.add(header);
      resultsHeaders.push(header);
    }
  }

  const preparedRows: PreparedRow[] = [];
  const hyperFormulaData: (PrimitiveCell | string)[][] = [
    [
      ...originalHeaders,
      HELPER_COLUMNS.spend,
      HELPER_COLUMNS.sales,
      HELPER_COLUMNS.bid,
      HELPER_COLUMNS.target,
      HELPER_COLUMNS.currentAcos,
      HELPER_COLUMNS.newBid,
    ],
  ];

  const spendColumn = originalHeaders.length;
  const salesColumn = spendColumn + 1;
  const bidColumn = spendColumn + 2;
  const targetColumn = spendColumn + 3;
  const currentAcosColumn = spendColumn + 4;
  const newBidColumn = spendColumn + 5;

  for (let rowIndex = 1; rowIndex < rows.length; rowIndex += 1) {
    const paddedRow = padRow(rows[rowIndex] ?? [], originalHeaders.length);
    const spendNumber = parseNumber(paddedRow[headerMap.spend]);
    const salesNumber = parseNumber(paddedRow[headerMap.sales]);
    const bidNumber = parseNumber(paddedRow[headerMap.bid]);
    const rowContext = getRowContext(paddedRow, headerMap);
    const targetAcos = getTargetAcos(rowContext, targetContext);

    preparedRows.push({
      originalRow: paddedRow,
      originalBid: paddedRow[headerMap.bid],
      originalState:
        headerMap.state === undefined ? "" : stringifyCell(paddedRow[headerMap.state]).trim(),
      bidNumber,
      targetAcos,
    });

    const formulaRowNumber = rowIndex + 1;
    const spendRef = toCellReference(spendColumn, formulaRowNumber);
    const salesRef = toCellReference(salesColumn, formulaRowNumber);
    const bidRef = toCellReference(bidColumn, formulaRowNumber);
    const targetRef = toCellReference(targetColumn, formulaRowNumber);
    const currentAcosRef = toCellReference(currentAcosColumn, formulaRowNumber);

    hyperFormulaData.push([
      ...paddedRow,
      spendNumber ?? "",
      salesNumber ?? "",
      bidNumber ?? "",
      targetAcos,
      `=IF(OR(${spendRef}="",${salesRef}="",${salesRef}=0),"",${spendRef}/${salesRef})`,
      `=IF(OR(${bidRef}="",${currentAcosRef}="",${targetRef}=""),"",IF(${currentAcosRef}>${targetRef},ROUND(MAX(${bidRef}*0.2,MIN(${bidRef}*1.5,${bidRef}*(${targetRef}/${currentAcosRef}))),2),${bidRef}))`,
    ]);
  }

  const hf = HyperFormula.buildFromArray(hyperFormulaData, {
    licenseKey: "gpl-v3",
    useColumnIndex: true,
  });

  try {
    const values = hf.getSheetValues(0);
    const changedRows: Record<string, PrimitiveCell>[] = [];
    const isSponsoredBrandsSheet = isSponsoredBrands(sheetName);

    for (let rowIndex = 0; rowIndex < preparedRows.length; rowIndex += 1) {
      const preparedRow = preparedRows[rowIndex];
      const valueRow = values[rowIndex + 1] ?? [];
      const currentAcos = asNumber(valueRow[currentAcosColumn]);
      const evaluatedBid = asNumber(valueRow[newBidColumn]);

      if (
        preparedRow.bidNumber === null ||
        currentAcos === null ||
        evaluatedBid === null
      ) {
        continue;
      }

      const computedRow = computeNewBid({
        currentBid: preparedRow.bidNumber,
        currentAcos,
        targetAcos: preparedRow.targetAcos,
        evaluatedBid,
        originalState: preparedRow.originalState,
        sponsoredBrandsSheet: isSponsoredBrandsSheet,
      });

      if (
        !isRowChanged({
          originalBid: preparedRow.originalBid,
          originalBidNumber: preparedRow.bidNumber,
          originalState: preparedRow.originalState,
          updatedBid: computedRow.bid,
          updatedState: computedRow.state,
        })
      ) {
        continue;
      }

      const outputRow = createOutputRow(originalHeaders, preparedRow.originalRow);
      outputRow[originalHeaders[headerMap.bid]] = computedRow.bid;

      if (headerMap.state !== undefined) {
        outputRow[originalHeaders[headerMap.state]] = computedRow.state;
      }

      changedRows.push(outputRow);
    }

    return changedRows;
  } finally {
    hf.destroy();
  }
}

function buildHeaderMap(headers: string[]): HeaderMap {
  const headerMap: HeaderMap = {};

  headers.forEach((header, index) => {
    const normalized = normalizeHeader(header);

    if (normalized === "spend" && headerMap.spend === undefined) {
      headerMap.spend = index;
    } else if (normalized === "sales" && headerMap.sales === undefined) {
      headerMap.sales = index;
    } else if (normalized === "bid" && headerMap.bid === undefined) {
      headerMap.bid = index;
    } else if (normalized === "state" && headerMap.state === undefined) {
      headerMap.state = index;
    } else if (
      normalized === "campaignname" &&
      headerMap.campaignName === undefined
    ) {
      headerMap.campaignName = index;
    } else if (
      (normalized === "portfolioid" || normalized === "portfolio") &&
      headerMap.portfolioId === undefined
    ) {
      headerMap.portfolioId = index;
    }
  });

  return headerMap;
}

function getRowContext(row: PrimitiveCell[], headerMap: HeaderMap): RowContext {
  return {
    campaignName:
      headerMap.campaignName === undefined
        ? ""
        : stringifyCell(row[headerMap.campaignName]).trim(),
    portfolioId:
      headerMap.portfolioId === undefined
        ? ""
        : stringifyCell(row[headerMap.portfolioId]).trim(),
  };
}

function getTargetAcos(row: RowContext, context: TargetContext): number {
  if (context.mode === "portfolio") {
    const portfolioKey = normalizeKey(row.portfolioId);

    if (
      portfolioKey &&
      !context.blacklistSet.has(portfolioKey) &&
      context.portfolioTargetsMap.has(portfolioKey)
    ) {
      return context.portfolioTargetsMap.get(portfolioKey) ?? context.accountAcos;
    }

    return context.accountAcos;
  }

  const matchedSku = extractSkuMatch(row.campaignName, context);
  if (
    matchedSku &&
    !context.blacklistSet.has(matchedSku) &&
    context.skuTargetsMap.has(matchedSku)
  ) {
    return context.skuTargetsMap.get(matchedSku) ?? context.accountAcos;
  }

  return context.accountAcos;
}

function extractSkuMatch(campaignName: string, context: TargetContext): string | null {
  if (!campaignName || !context.skuMatcher) {
    return null;
  }

  const match = campaignName.match(context.skuMatcher);
  if (!match?.[0]) {
    return null;
  }

  return normalizeKey(match[0]);
}

function computeNewBid({
  currentBid,
  currentAcos,
  targetAcos,
  evaluatedBid,
  originalState,
  sponsoredBrandsSheet,
}: {
  currentBid: number;
  currentAcos: number;
  targetAcos: number;
  evaluatedBid: number;
  originalState: string;
  sponsoredBrandsSheet: boolean;
}): ComputedRow {
  if (currentAcos <= targetAcos) {
    return {
      bid: roundToTwoDecimals(currentBid),
      state: originalState,
    };
  }

  const roundedBid = roundToTwoDecimals(evaluatedBid);
  if (sponsoredBrandsSheet && roundedBid <= 0.32) {
    return {
      bid: "",
      state: "paused",
    };
  }

  return {
    bid: roundedBid,
    state: originalState,
  };
}

function isRowChanged({
  originalBid,
  originalBidNumber,
  originalState,
  updatedBid,
  updatedState,
}: {
  originalBid: PrimitiveCell;
  originalBidNumber: number | null;
  originalState: string;
  updatedBid: number | "";
  updatedState: string;
}): boolean {
  const bidChanged =
    updatedBid === ""
      ? stringifyCell(originalBid).trim() !== ""
      : originalBidNumber === null || roundToTwoDecimals(originalBidNumber) !== updatedBid;

  return bidChanged || originalState !== updatedState;
}

function createOutputRow(
  headers: string[],
  row: PrimitiveCell[]
): Record<string, PrimitiveCell> {
  return headers.reduce<Record<string, PrimitiveCell>>((record, header, index) => {
    record[header] = row[index] ?? "";
    return record;
  }, {});
}

function padRow(row: PrimitiveCell[], length: number): PrimitiveCell[] {
  if (row.length >= length) {
    return row.slice(0, length);
  }

  return [...row, ...Array.from({ length: length - row.length }, () => "")];
}

function normalizeHeader(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]/g, "");
}

function normalizeKey(value: string): string {
  return value.trim().toUpperCase();
}

function normalizeAcos(value: number): number | null {
  if (!Number.isFinite(value) || value < 0) {
    return null;
  }

  return value > 1 ? value / 100 : value;
}

function parseNumber(value: PrimitiveCell): number | null {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : null;
  }

  if (typeof value !== "string") {
    return null;
  }

  const sanitized = value.replace(/,/g, "").trim();
  if (!sanitized) {
    return null;
  }

  const numericValue = Number(sanitized);
  return Number.isFinite(numericValue) ? numericValue : null;
}

function stringifyCell(value: PrimitiveCell): string {
  if (value === null || value === undefined) {
    return "";
  }

  return String(value);
}

function asNumber(value: unknown): number | null {
  return typeof value === "number" && Number.isFinite(value) ? value : null;
}

function roundToTwoDecimals(value: number): number {
  return Math.round((value + Number.EPSILON) * 100) / 100;
}

function isSponsoredBrands(sheetName: string): boolean {
  const lowered = sheetName.toLowerCase();
  return lowered.includes("sponsored brands") || lowered.includes("sb");
}

function toCellReference(columnIndex: number, rowNumber: number): string {
  return `${toColumnLabel(columnIndex)}${rowNumber}`;
}

function toColumnLabel(columnIndex: number): string {
  let currentIndex = columnIndex;
  let label = "";

  while (currentIndex >= 0) {
    label = String.fromCharCode((currentIndex % 26) + 65) + label;
    currentIndex = Math.floor(currentIndex / 26) - 1;
  }

  return label;
}

function escapeRegex(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

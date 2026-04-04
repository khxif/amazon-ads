import { NextResponse } from 'next/server';
import { HyperFormula } from 'hyperformula';
import * as XLSX from 'xlsx';

export const runtime = 'nodejs';

type CellValue = string | number | boolean | Date | null | undefined;
type RowRecord = Record<string, CellValue>;
type OptionalBidValue = number | '';
type SubAcosType = 'portfolio' | 'sku';

type RequestConfig = {
  accountAcos: number;
  subAcosType: SubAcosType;
  subAcosTargets: Record<string, number>;
  blacklist: string[];
};

type ParsedSheet = {
  sheetName: string;
  headers: string[];
  rows: RowRecord[];
  columns: DetectedColumns;
  isSponsoredBrand: boolean;
};

type DetectedColumns = {
  campaignId: string | null;
  campaignName: string | null;
  keywordId: string | null;
  portfolioId: string | null;
  portfolioName: string | null;
  spend: string | null;
  sales: string | null;
  clicks: string | null;
  acos: string | null;
  bid: string | null;
  state: string | null;
};

type TargetResolver = {
  accountAcos: number;
  subAcosType: SubAcosType;
  portfolioTargets: Map<string, number>;
  portfolioBlacklist: Set<string>;
  skuTargets: Array<{ key: string; acos: number }>;
  skuBlacklist: string[];
};

type AppliedRowChange = {
  row: RowRecord;
  oldBid: number;
  newBid: OptionalBidValue;
  oldAcos: number;
  newAcos: number;
  targetAcos: number;
};

type NormalizedRow = {
  campaignId: string;
  keywordId: string;
  spend: number;
  sales: number;
  clicks: number;
  currentBid: number;
  currentAcos: number;
  targetAcos: number;
  originalState: string;
};

type RowValidation = {
  campaignId: string;
  keywordId: string;
  oldBid: number | null;
  rawNewBid: number | null;
  acpc: number | null;
  threshold: number | null;
  acos: number | null;
  targetAcos: number | null;
  projectedAcos: number | null;
  decision: 'MODIFY' | 'KEEP';
};

type FormulaEvaluation = {
  acpc: number | null;
  threshold: number | null;
  rawNewBid: number | null;
  projectedAcos: number | null;
};

type BidFormulaEngine = ReturnType<typeof createBidFormulaEngine>;

type ColumnMatcher = keyof DetectedColumns;

const RESULT_SHEET_NAME = 'Results';
const MIN_POSITIVE_BID = 0.02;
const IGNORED_EXACT_SHEETS = new Set(['acos target and formula']);
const RESULT_HEADERS = [
  'Old Bid',
  'New Bid',
  'Old ACoS',
  'New ACoS',
  'Target ACoS',
  'Source Sheet',
] as const;

const HEADER_ALIASES: Record<ColumnMatcher, string[]> = {
  campaignId: ['campaignid'],
  campaignName: ['campaignname', 'campaign'],
  keywordId: ['keywordid'],
  portfolioId: ['portfolioid'],
  portfolioName: ['portfolioname'],
  spend: ['spend', 'cost'],
  sales: ['sales', 'attributedsales', 'attributedsales14d', 'totalsales'],
  clicks: ['clicks', 'click'],
  acos: ['acos', 'advertisingcostofsales'],
  bid: ['bid', 'defaultbid'],
  state: ['state', 'status'],
};

export async function POST(request: Request) {
  try {
    const formData = await request.formData();
    const file = formData.get('file');
    const configValue = formData.get('config');

    if (!(file instanceof File) || typeof configValue !== 'string') {
      return NextResponse.json(
        { error: 'Missing or invalid file/config payload.' },
        { status: 400 },
      );
    }

    const config = parseConfig(configValue);

    if (!config) {
      return NextResponse.json({ error: 'Invalid config payload.' }, { status: 400 });
    }

    const workbook = parseWorkbook(Buffer.from(await file.arrayBuffer()));
    const resolver = createTargetResolver(config);
    const changes = collectChanges(workbook, resolver);
    const output = buildResultWorkbook(changes);

    return new NextResponse(new Uint8Array(output), {
      headers: {
        'Content-Disposition': `attachment; filename="${buildOutputFileName(file.name)}"`,
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      },
    });
  } catch {
    return NextResponse.json({ error: 'Processing failed.' }, { status: 500 });
  }
}

function parseWorkbook(buffer: Buffer): ParsedSheet[] {
  const workbook = XLSX.read(buffer, {
    type: 'buffer',
    dense: true,
    raw: true,
  });
  return workbook.SheetNames.flatMap(sheetName => {
    if (!shouldProcessSheet(sheetName)) {
      return [];
    }

    const sheet = workbook.Sheets[sheetName];

    if (!sheet) {
      return [];
    }

    const values = XLSX.utils.sheet_to_json<CellValue[]>(sheet, {
      header: 1,
      raw: true,
      defval: null,
      blankrows: false,
    });
    const headerRow = values[0];

    if (!headerRow) {
      return [];
    }

    const headers = headerRow.map(value => stringifyCell(value).trim());
    const columns = detectColumns(headers);

    if (!hasRequiredColumns(columns)) {
      return [];
    }

    const rows = values.slice(1).map(rowValues => toRowRecord(headers, rowValues));

    return [
      {
        sheetName,
        headers,
        rows,
        columns,
        isSponsoredBrand: sheetName.toLowerCase().includes('sponsored brand'),
      },
    ];
  });
}

function detectColumns(headers: string[]): DetectedColumns {
  const detected: DetectedColumns = {
    campaignId: null,
    campaignName: null,
    keywordId: null,
    portfolioId: null,
    portfolioName: null,
    spend: null,
    sales: null,
    clicks: null,
    acos: null,
    bid: null,
    state: null,
  };

  for (const [key, aliases] of Object.entries(HEADER_ALIASES) as Array<[ColumnMatcher, string[]]>) {
    detected[key] = findHeader(headers, aliases);
  }

  return detected;
}

function resolveTargetAcos(
  row: RowRecord,
  columns: DetectedColumns,
  resolver: TargetResolver,
): number {
  if (resolver.subAcosType === 'portfolio') {
    const portfolioId = normalizeKey(rowValue(row, columns.portfolioId));

    if (
      portfolioId &&
      !resolver.portfolioBlacklist.has(portfolioId) &&
      resolver.portfolioTargets.has(portfolioId)
    ) {
      return resolver.portfolioTargets.get(portfolioId) ?? resolver.accountAcos;
    }

    return resolver.accountAcos;
  }

  const campaignName = normalizeKey(rowValue(row, columns.campaignName));

  if (!campaignName) {
    return resolver.accountAcos;
  }

  for (const blacklistEntry of resolver.skuBlacklist) {
    if (campaignName.includes(blacklistEntry)) {
      return resolver.accountAcos;
    }
  }

  for (const entry of resolver.skuTargets) {
    if (campaignName.includes(entry.key)) {
      return entry.acos;
    }
  }

  return resolver.accountAcos;
}

function applyRowLogic(
  row: RowRecord,
  sheet: ParsedSheet,
  validation: RowValidation,
): AppliedRowChange | null {
  if (validation.decision !== 'MODIFY') {
    return null;
  }

  if (
    validation.oldBid === null ||
    validation.acos === null ||
    validation.targetAcos === null ||
    validation.rawNewBid === null
  ) {
    return null;
  }

  const originalState = stringifyCell(rowValue(row, sheet.columns.state)).trim();
  const oldAcos = validation.acos;

  let nextBid: OptionalBidValue = roundToCurrency(
    validation.rawNewBid <= 0 ? MIN_POSITIVE_BID : validation.rawNewBid,
  );
  let nextState = originalState;

  if (sheet.isSponsoredBrand && typeof nextBid === 'number' && nextBid <= 0.32) {
    nextBid = '';
    nextState = 'paused';
  }

  const bidChanged =
    nextBid === '' ? true : roundToCurrency(nextBid) !== roundToCurrency(validation.oldBid);
  const stateChanged = normalizeKey(nextState) !== normalizeKey(originalState);

  if (!bidChanged && !stateChanged) {
    return null;
  }

  const newAcos = typeof nextBid === 'number' ? (validation.projectedAcos ?? oldAcos) : oldAcos;

  const updatedRow: RowRecord = { ...row };

  if (sheet.columns.bid) {
    updatedRow[sheet.columns.bid] = nextBid;
  }

  if (sheet.columns.state) {
    updatedRow[sheet.columns.state] = nextState;
  }

  return {
    row: updatedRow,
    oldBid: roundToCurrency(validation.oldBid),
    newBid: nextBid,
    oldAcos,
    newAcos,
    targetAcos: validation.targetAcos,
  };
}

function collectChanges(sheets: ParsedSheet[], resolver: TargetResolver): RowRecord[] {
  const changes: RowRecord[] = [];
  const debugRows: RowValidation[] = [];
  const formulaEngine = createBidFormulaEngine();

  try {
    for (const sheet of sheets) {
      for (const row of sheet.rows) {
        const validation = validateRowForModification(row, sheet, resolver, formulaEngine);
        debugRows.push(validation);

        const applied = applyRowLogic(row, sheet, validation);

        if (!applied) {
          continue;
        }

        const resultRow: RowRecord = {};

        for (const header of sheet.headers) {
          resultRow[header] = applied.row[header] ?? null;
        }

        resultRow['Old Bid'] = applied.oldBid;
        resultRow['New Bid'] = applied.newBid;
        resultRow['Old ACoS'] = percentToFraction(applied.oldAcos);
        resultRow['New ACoS'] = percentToFraction(applied.newAcos);
        resultRow['Target ACoS'] = percentToFraction(applied.targetAcos);
        resultRow['Source Sheet'] = sheet.sheetName;

        changes.push(resultRow);
      }
    }
  } finally {
    formulaEngine.destroy();
  }

  return changes;
}

function validateRowForModification(
  row: RowRecord,
  sheet: ParsedSheet,
  resolver: TargetResolver,
  formulaEngine: BidFormulaEngine,
): RowValidation {
  const normalized = normalizeRow(row, sheet, resolver);

  if (!normalized) {
    return {
      campaignId: stringifyCell(rowValue(row, sheet.columns.campaignId)).trim(),
      keywordId: stringifyCell(rowValue(row, sheet.columns.keywordId)).trim(),
      oldBid: parseNumber(rowValue(row, sheet.columns.bid)),
      rawNewBid: null,
      acpc: null,
      threshold: null,
      acos: null,
      targetAcos: null,
      projectedAcos: null,
      decision: 'KEEP',
    };
  }

  const formulaEvaluation = evaluateBidFormulas(formulaEngine, normalized);
  const { acpc, threshold, rawNewBid } = formulaEvaluation;
  const decision = decideRow(normalized, formulaEvaluation);

  return {
    campaignId: normalized.campaignId,
    keywordId: normalized.keywordId,
    oldBid: normalized.currentBid,
    rawNewBid,
    acpc,
    threshold,
    acos: normalized.currentAcos,
    targetAcos: normalized.targetAcos,
    projectedAcos: formulaEvaluation.projectedAcos,
    decision,
  };
}

function buildResultWorkbook(changes: RowRecord[]): Buffer {
  const workbook = XLSX.utils.book_new();
  const baseHeaders =
    changes.length > 0
      ? Object.keys(changes[0]).filter(header => !RESULT_HEADERS.includes(header as never))
      : [];
  const headers = [...baseHeaders, ...RESULT_HEADERS];
  const worksheet = XLSX.utils.json_to_sheet(changes, {
    header: headers,
    skipHeader: false,
  });

  formatPercentageColumns(worksheet, headers);
  XLSX.utils.book_append_sheet(workbook, worksheet, RESULT_SHEET_NAME);

  return XLSX.write(workbook, {
    type: 'buffer',
    bookType: 'xlsx',
    compression: true,
  });
}

function parseConfig(rawConfig: string): RequestConfig | null {
  try {
    const parsed = JSON.parse(rawConfig) as Partial<RequestConfig> & {
      catchAllAcos?: unknown;
      targetType?: unknown;
      targets?: unknown;
    };

    const accountAcos = toFiniteNumber(parsed.accountAcos ?? parsed.catchAllAcos);
    const subAcosType = getSubAcosType(parsed.subAcosType ?? parsed.targetType);
    const rawTargets = getTargetsRecord(parsed.subAcosTargets ?? parsed.targets);
    const blacklist = Array.isArray(parsed.blacklist)
      ? parsed.blacklist.map(value => String(value).trim()).filter(Boolean)
      : [];

    if (accountAcos === null || accountAcos <= 0 || !subAcosType || !rawTargets) {
      return null;
    }

    const subAcosTargets: Record<string, number> = {};

    for (const [key, value] of Object.entries(rawTargets)) {
      const acos = toFiniteNumber(value);

      if (!key.trim() || acos === null || acos <= 0) {
        continue;
      }

      subAcosTargets[key.trim()] = acos;
    }

    return {
      accountAcos,
      subAcosType,
      subAcosTargets,
      blacklist,
    };
  } catch {
    return null;
  }
}

function createTargetResolver(config: RequestConfig): TargetResolver {
  const portfolioTargets = new Map<string, number>();
  const skuTargets: Array<{ key: string; acos: number }> = [];

  for (const [key, value] of Object.entries(config.subAcosTargets)) {
    const normalizedKey = normalizeKey(key);

    if (!normalizedKey) {
      continue;
    }

    if (config.subAcosType === 'portfolio') {
      portfolioTargets.set(normalizedKey, value);
    } else {
      skuTargets.push({ key: normalizedKey, acos: value });
    }
  }

  skuTargets.sort((left, right) => right.key.length - left.key.length);

  return {
    accountAcos: config.accountAcos,
    subAcosType: config.subAcosType,
    portfolioTargets,
    portfolioBlacklist: new Set(config.blacklist.map(normalizeKey).filter(Boolean)),
    skuTargets,
    skuBlacklist: config.blacklist.map(normalizeKey).filter(Boolean),
  };
}

function shouldProcessSheet(sheetName: string): boolean {
  const lowerName = sheetName.toLowerCase();

  if (IGNORED_EXACT_SHEETS.has(lowerName)) {
    return false;
  }

  if (lowerName.includes('computation') || lowerName.includes('result')) {
    return false;
  }

  return lowerName.endsWith('campaigns');
}

function findHeader(headers: string[], aliases: string[]): string | null {
  const normalizedHeaders = headers.map(header => ({
    original: header,
    normalized: normalizeHeader(header),
  }));

  for (const alias of aliases) {
    const exact = normalizedHeaders.find(header => header.normalized === alias);

    if (exact) {
      return exact.original;
    }
  }

  for (const alias of aliases) {
    const partial = normalizedHeaders.find(header => header.normalized.includes(alias));

    if (partial) {
      return partial.original;
    }
  }

  return null;
}

function hasRequiredColumns(columns: DetectedColumns): boolean {
  return Boolean(
    columns.campaignName &&
    columns.spend &&
    columns.sales &&
    columns.clicks &&
    columns.bid &&
    columns.state,
  );
}

function toRowRecord(headers: string[], values: CellValue[] = []): RowRecord {
  const row: RowRecord = {};

  for (let index = 0; index < headers.length; index += 1) {
    row[headers[index]] = values[index] ?? null;
  }

  return row;
}

function rowValue(row: RowRecord, key: string | null): CellValue {
  return key ? row[key] : null;
}

function parseNumber(value: CellValue): number | null {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : null;
  }

  if (typeof value !== 'string') {
    return null;
  }

  const normalized = value.replace(/[$,%\s,]/g, '').trim();

  if (!normalized) {
    return null;
  }

  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : null;
}

function parseAcosPercent(value: CellValue): number | null {
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) {
      return null;
    }

    return value <= 1 ? value * 100 : value;
  }

  if (typeof value !== 'string') {
    return null;
  }

  const trimmed = value.trim();

  if (!trimmed) {
    return null;
  }

  if (trimmed.endsWith('%')) {
    const parsedPercent = Number(trimmed.slice(0, -1).replace(/,/g, '').trim());
    return Number.isFinite(parsedPercent) ? parsedPercent : null;
  }

  const parsed = Number(trimmed.replace(/,/g, ''));

  if (!Number.isFinite(parsed)) {
    return null;
  }

  return parsed <= 1 ? parsed * 100 : parsed;
}

function getSubAcosType(value: unknown): SubAcosType | null {
  return value === 'portfolio' || value === 'sku' ? value : null;
}

function getTargetsRecord(value: unknown): Record<string, unknown> | null {
  return isRecord(value) ? value : null;
}

function normalizeRow(
  row: RowRecord,
  sheet: ParsedSheet,
  resolver: TargetResolver,
): NormalizedRow | null {
  const spend = parseNumber(rowValue(row, sheet.columns.spend));
  const sales = parseNumber(rowValue(row, sheet.columns.sales));
  const clicks = parseNumber(rowValue(row, sheet.columns.clicks));
  const currentBid = parseNumber(rowValue(row, sheet.columns.bid));
  const currentAcos =
    parseAcosPercent(rowValue(row, sheet.columns.acos)) ??
    (spend !== null && sales !== null ? computeAcosFallback(spend, sales) : null);
  const targetAcos = resolveTargetAcos(row, sheet.columns, resolver);

  if (
    spend === null ||
    sales === null ||
    clicks === null ||
    currentBid === null ||
    currentAcos === null ||
    !Number.isFinite(targetAcos) ||
    spend < 0 ||
    sales < 0 ||
    clicks <= 0 ||
    currentBid <= 0 ||
    currentAcos <= 0 ||
    targetAcos <= 0
  ) {
    return null;
  }

  return {
    campaignId: stringifyCell(rowValue(row, sheet.columns.campaignId)).trim(),
    keywordId: stringifyCell(rowValue(row, sheet.columns.keywordId)).trim(),
    spend,
    sales,
    clicks,
    currentBid,
    currentAcos,
    targetAcos,
    originalState: stringifyCell(rowValue(row, sheet.columns.state)).trim(),
  };
}

function createBidFormulaEngine() {
  const hf = HyperFormula.buildFromArray(
    [
      [
        'Spend',
        'Clicks',
        'ACoSDecimal',
        'TargetDecimal',
        'Bid',
        'ACPC',
        'Threshold',
        'NewBid',
        'ProjectedAcos',
      ],
      [0, 0, 0, 0, 0, '=A2/B2', '=F2*0.9', '=(1-(C2-D2))*E2', '=IF(E2=0,C2,H2/E2*C2)'],
    ],
    { licenseKey: 'gpl-v3' },
  );

  return {
    evaluate(normalized: NormalizedRow): FormulaEvaluation {
      hf.setCellContents({ sheet: 0, row: 1, col: 0 }, [
        [
          normalized.spend,
          normalized.clicks,
          normalized.currentAcos / 100,
          normalized.targetAcos / 100,
          normalized.currentBid,
        ],
      ]);

      return {
        acpc: normalizeFormulaNumber(hf.getCellValue({ sheet: 0, row: 1, col: 5 })),
        threshold: normalizeFormulaNumber(hf.getCellValue({ sheet: 0, row: 1, col: 6 })),
        rawNewBid: normalizeFormulaNumber(hf.getCellValue({ sheet: 0, row: 1, col: 7 })),
        projectedAcos: normalizePercentFormulaNumber(hf.getCellValue({ sheet: 0, row: 1, col: 8 })),
      };
    },
    destroy() {
      hf.destroy();
    },
  };
}

function evaluateBidFormulas(
  formulaEngine: BidFormulaEngine,
  normalized: NormalizedRow,
): FormulaEvaluation {
  return formulaEngine.evaluate(normalized);
}

function decideRow(
  normalized: NormalizedRow,
  evaluation: FormulaEvaluation,
): RowValidation['decision'] {
  if (evaluation.acpc === null || evaluation.threshold === null || evaluation.rawNewBid === null) {
    return 'KEEP';
  }

  return normalized.currentAcos > normalized.targetAcos &&
    normalized.currentBid > evaluation.acpc &&
    evaluation.rawNewBid > 0 &&
    evaluation.rawNewBid <= evaluation.threshold
    ? 'MODIFY'
    : 'KEEP';
}

function computeAcosFallback(spend: number, sales: number): number | null {
  const ratio = safeDivide(spend, sales);
  return ratio === null ? null : roundToPercent(ratio * 100);
}

function formatPercentageColumns(worksheet: XLSX.WorkSheet, headers: string[]) {
  const ref = worksheet['!ref'];

  if (!ref) {
    return;
  }

  const range = XLSX.utils.decode_range(ref);

  for (let columnIndex = 0; columnIndex < headers.length; columnIndex += 1) {
    if (!normalizeHeader(headers[columnIndex]).includes('acos')) {
      continue;
    }

    for (let rowIndex = 1; rowIndex <= range.e.r; rowIndex += 1) {
      const cellAddress = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
      const cell = worksheet[cellAddress];

      if (!cell || typeof cell.v !== 'number') {
        continue;
      }

      cell.t = 'n';
      cell.z = '0.00%';
    }
  }
}

function buildOutputFileName(fileName: string): string {
  const baseName = fileName.toLowerCase().endsWith('.xlsx') ? fileName.slice(0, -5) : fileName;

  return `${baseName}-results.xlsx`;
}

function stringifyCell(value: CellValue): string {
  if (value === null || value === undefined) {
    return '';
  }

  if (value instanceof Date) {
    return value.toISOString();
  }

  return String(value);
}

function normalizeHeader(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]/g, '');
}

function normalizeKey(value: CellValue | string): string {
  return String(value ?? '')
    .toLowerCase()
    .trim()
    .replace(/\s+/g, ' ');
}

function roundToCurrency(value: number): number {
  return Math.round(value * 100) / 100;
}

function roundToPercent(value: number): number {
  return Math.round(value * 100) / 100;
}

function percentToFraction(value: number): number {
  return value / 100;
}

function normalizeFormulaNumber(value: unknown): number | null {
  return typeof value === 'number' && Number.isFinite(value) ? value : null;
}

function normalizePercentFormulaNumber(value: unknown): number | null {
  const normalized = normalizeFormulaNumber(value);
  return normalized === null ? null : roundToPercent(normalized * 100);
}

function safeDivide(numerator: number, denominator: number): number | null {
  if (!Number.isFinite(numerator) || !Number.isFinite(denominator) || denominator <= 0) {
    return null;
  }

  const result = numerator / denominator;
  return Number.isFinite(result) ? result : null;
}

function toFiniteNumber(value: unknown): number | null {
  const parsed = typeof value === 'number' ? value : Number(value);
  return Number.isFinite(parsed) ? parsed : null;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

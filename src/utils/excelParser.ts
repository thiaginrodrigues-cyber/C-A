import * as XLSX from 'xlsx';
import type {
  CriteriaConfig,
  CustomExplorerConfig,
  GlobalFilterState,
  IgnoredPositionSummary,
  ParsedCell,
  ParsedSheetData,
  ParsedWorkbookData,
  PickingFamily,
  SheetC1HistoryIndex,
  SheetC1IlpnEntry,
  SheetColumnInfo,
  TransientExtractionResult,
  TransientFamily,
  TransientRecord,
} from '../types/warehouse';

export function colIndexToLetter(index: number): string {
  let result = '';
  let n = index;
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

export function colLetterToIndex(letter: string): number {
  const clean = letter.trim().toUpperCase().replace(/[^A-Z]/g, '');
  if (!clean) return 0;
  let index = 0;
  for (let i = 0; i < clean.length; i++) {
    index = index * 26 + (clean.charCodeAt(i) - 64);
  }
  return index - 1;
}

function decodeDelimitedBuffer(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  if (bytes.length >= 2) {
    // UTF-16 LE BOM
    if (bytes[0] === 0xff && bytes[1] === 0xfe) {
      return new TextDecoder('utf-16le', { fatal: false })
        .decode(bytes.subarray(2))
        .replace(/\u0000/g, '');
    }
    // UTF-16 BE BOM
    if (bytes[0] === 0xfe && bytes[1] === 0xff) {
      return new TextDecoder('utf-16be', { fatal: false })
        .decode(bytes.subarray(2))
        .replace(/\u0000/g, '');
    }
  }
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    const utf8 = new TextDecoder('utf-8', { fatal: false }).decode(bytes.subarray(3));
    if (!utf8.includes('\uFFFD')) return utf8;
  }

  // Heuristic UTF-16 without BOM: check null-byte cadence in first 512 bytes
  const sampleLen = Math.min(bytes.length, 512);
  if (sampleLen >= 8) {
    let oddNulls = 0;
    let evenNulls = 0;
    for (let i = 0; i < sampleLen; i++) {
      if (bytes[i] === 0) {
        if (i % 2 === 1) oddNulls++;
        else evenNulls++;
      }
    }
    const pairs = sampleLen / 2;
    if (oddNulls > pairs * 0.35 && evenNulls < pairs * 0.1) {
      return new TextDecoder('utf-16le', { fatal: false })
        .decode(bytes)
        .replace(/\u0000/g, '');
    }
    if (evenNulls > pairs * 0.35 && oddNulls < pairs * 0.1) {
      return new TextDecoder('utf-16be', { fatal: false })
        .decode(bytes)
        .replace(/\u0000/g, '');
    }
  }

  const utf8 = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
  // If replacement char appears, Brazilian Excel/ERP CSVs commonly use Windows-1252 / ISO-8859-1
  if (utf8.includes('\uFFFD')) {
    try {
      return new TextDecoder('windows-1252').decode(bytes).replace(/^\uFEFF/, '');
    } catch {
      return utf8.replace(/^\uFEFF/, '');
    }
  }
  return utf8.replace(/^\uFEFF/, '');
}

function splitCsvLineSample(line: string, delimiter: string): number {
  let count = 1;
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (!inQuotes && ch === delimiter) {
      count++;
    }
  }
  return count;
}

function detectCsvDelimiterFromText(text: string): { delimiter: string; skipFirstLine: boolean } {
  // Check for Excel's "sep=;" directive on the very first non-empty line
  const firstNl = text.indexOf('\n');
  const firstRawLine = (firstNl >= 0 ? text.slice(0, firstNl) : text).replace(/\r$/, '').trim();
  const sepDirective = firstRawLine.match(/^sep=(.)$/i);
  if (sepDirective && sepDirective[1]) {
    return { delimiter: sepDirective[1], skipFirstLine: true };
  }

  // Inspect up to the first 30 lines (without splitting the entire 90MB string)
  const sampleLines: string[] = [];
  let cursor = 0;
  while (cursor < text.length && sampleLines.length < 30) {
    const nextNl = text.indexOf('\n', cursor);
    const end = nextNl >= 0 ? nextNl : text.length;
    const line = text.slice(cursor, end).replace(/\r$/, '');
    if (line.trim() !== '') sampleLines.push(line);
    cursor = end + 1;
  }

  const candidates = [';', '\t', ',', '|'];
  let bestDelim = ';';
  let bestScore = -1;

  for (const delim of candidates) {
    const counts = sampleLines.map((l) => splitCsvLineSample(l, delim));
    const maxCols = Math.max(0, ...counts);
    if (maxCols <= 1) continue;
    const multiColLines = counts.filter((c) => c >= 3).length;
    const reachesColS = counts.filter((c) => c >= 19).length;
    const score = reachesColS * 1000 + multiColLines * 20 + maxCols;
    if (score > bestScore) {
      bestScore = score;
      bestDelim = delim;
    }
  }

  return { delimiter: bestScore > 0 ? bestDelim : ',', skipFirstLine: false };
}

function rawStringToParsedCell(val: string): ParsedCell {
  const trimmed = val.trim();
  if (trimmed === '') return EMPTY_CELL;
  if (/^-?\d+(?:[.,]\d+)?$/.test(trimmed)) {
    const num = parseFlexibleNumber(trimmed, false);
    if (!Number.isNaN(num)) {
      return { raw: num, formatted: trimmed, type: 'n' };
    }
  }
  return { raw: trimmed, formatted: trimmed, type: 's' };
}

export interface ParseSpreadsheetOptions {
  keepAllRows?: boolean;
  emptyColCOnly?: boolean;
  recebimentoOnly?: boolean;
  maxRows?: number;
}

interface RecebimentoStreamBucket {
  code: string;
  dateKey: string;
  dateText: string;
  onHand: number;
  allocated: number;
  allocatable: number;
}

function buildRecebimentoSummarySheet(
  sheetName: string,
  buckets: Map<string, RecebimentoStreamBucket>,
  maxCalendarDateIso: string | null
): ParsedSheetData {
  const colCount = 19;
  const headerRow: ParsedCell[] = new Array(colCount).fill(EMPTY_CELL);
  headerRow[0] = { raw: 'ID_REGISTRO', formatted: 'ID_REGISTRO', type: 's' };
  headerRow[2] = { raw: 'POSICAO', formatted: 'POSICAO', type: 's' };
  headerRow[11] = { raw: 'ON HAND', formatted: 'ON HAND', type: 's' };
  headerRow[12] = { raw: 'ALLOCATED', formatted: 'ALLOCATED', type: 's' };
  headerRow[13] = { raw: 'QTY ALOCAVEL', formatted: 'QTY ALOCAVEL', type: 's' };
  headerRow[18] = { raw: 'DATA_SALDO', formatted: 'DATA_SALDO', type: 's' };

  const rows: ParsedCell[][] = [headerRow];
  for (const b of buckets.values()) {
    const row: ParsedCell[] = new Array(colCount).fill(EMPTY_CELL);
    row[2] = { raw: b.code, formatted: b.code, type: 's' };
    row[11] = { raw: b.onHand, formatted: String(b.onHand), type: 'n' };
    row[12] = { raw: b.allocated, formatted: String(b.allocated), type: 'n' };
    row[13] = { raw: b.allocatable, formatted: String(b.allocatable), type: 'n' };
    if (b.dateText) {
      row[18] = { raw: b.dateText, formatted: b.dateText, type: 's' };
    }
    rows.push(row);
  }

  return {
    name: sheetName,
    rowCount: rows.length,
    colCount,
    rows,
    hasDetectedHeader: true,
    isInventoryCompact: true,
    detectedMaxCalendarDate: maxCalendarDateIso,
  };
}

function parseDelimitedTextToSheet(
  buffer: ArrayBuffer,
  ext: string,
  sheetName: string,
  options?: ParseSpreadsheetOptions
): ParsedSheetData {
  const keepAllRows = Boolean(options?.keepAllRows);
  const emptyColCOnly = Boolean(options?.emptyColCOnly);
  const recebimentoOnly = Boolean(options?.recebimentoOnly);
  const maxRowsLimit = options?.maxRows ?? 80000;
  const text = decodeDelimitedBuffer(buffer);
  const detected =
    ext === 'tsv'
      ? { delimiter: '\t', skipFirstLine: false }
      : detectCsvDelimiterFromText(text);
  const delim = detected.delimiter;
  const delimCode = delim.charCodeAt(0);

  let pos = 0;
  if (detected.skipFirstLine) {
    const firstNl = text.indexOf('\n');
    pos = firstNl >= 0 ? firstNl + 1 : text.length;
  }

  const maxAllowedIso = getMaxAllowedCalendarIso();
  const previewRows: ParsedCell[][] = [];
  const transientRows: ParsedCell[][] = [];
  const allRows: ParsedCell[][] = [];
  const recBuckets = recebimentoOnly ? new Map<string, RecebimentoStreamBucket>() : null;
  const c1ByPlt: Record<string, string> = {};
  const c1ByIlpn: Record<string, SheetC1IlpnEntry> = {};
  let c1IlpnIdx = 4;
  let c1PltIdx = 15;
  let c1UserIdx = -1;
  let c1HeaderChecked = false;
  let maxCalendarDateIso: string | null = null;
  let actualColCount = 1;
  let totalParsedRows = 0;

  const len = text.length;
  while (pos < len) {
    if (keepAllRows && allRows.length >= maxRowsLimit) {
      break;
    }

    // Fast RFC 4180 record parser using text.slice() on unquoted fields (5-10x faster, low GC)
    const rawFields: string[] = [];
    while (pos < len) {
      const code = text.charCodeAt(pos);
      if (code === 34) {
        // Quoted field
        pos++;
        let field = '';
        let chunkStart = pos;
        while (pos < len) {
          const c = text.charCodeAt(pos);
          if (c === 34) {
            if (pos + 1 < len && text.charCodeAt(pos + 1) === 34) {
              field += text.slice(chunkStart, pos + 1);
              pos += 2;
              chunkStart = pos;
            } else {
              field += text.slice(chunkStart, pos);
              pos++;
              break;
            }
          } else {
            pos++;
          }
        }
        rawFields.push(field);
        if (pos < len) {
          const next = text.charCodeAt(pos);
          if (next === delimCode) {
            pos++;
            if (pos >= len) rawFields.push('');
            continue;
          }
          if (next === 13) {
            pos += pos + 1 < len && text.charCodeAt(pos + 1) === 10 ? 2 : 1;
            break;
          }
          if (next === 10) {
            pos++;
            break;
          }
        }
        break;
      } else {
        // Unquoted field — scan straight to delimiter or newline and slice once
        const fieldStart = pos;
        while (pos < len) {
          const c = text.charCodeAt(pos);
          if (c === delimCode || c === 10 || c === 13) break;
          pos++;
        }
        rawFields.push(text.slice(fieldStart, pos));
        if (pos >= len) break;
        const sep = text.charCodeAt(pos);
        if (sep === delimCode) {
          pos++;
          if (pos >= len) rawFields.push('');
          continue;
        }
        if (sep === 13) {
          pos += pos + 1 < len && text.charCodeAt(pos + 1) === 10 ? 2 : 1;
          break;
        }
        if (sep === 10) {
          pos++;
          break;
        }
      }
    }

    // Skip completely blank lines
    if (rawFields.length === 1 && (rawFields[0] ?? '').trim() === '') {
      continue;
    }

    totalParsedRows++;

    // Track real last Column S (index 18) date on EVERY row
    const rawS = rawFields[18];
    let parsedDateCache: ReturnType<typeof parseFlexibleDate> | null = null;
    if (rawS !== undefined && rawS.trim() !== '') {
      const sCell = rawStringToParsedCell(rawS);
      parsedDateCache = parseFlexibleDate(sCell);
      if (
        parsedDateCache.isCalendarDate &&
        parsedDateCache.key >= '2015-01-01' &&
        parsedDateCache.key <= maxAllowedIso &&
        (!maxCalendarDateIso || parsedDateCache.key > maxCalendarDateIso)
      ) {
        maxCalendarDateIso = parsedDateCache.key;
      }
    }

    // Ultra-lightweight streaming aggregation for RECEBIMENTO (0 raw rows kept in RAM, 0 C1- overhead)
    if (recebimentoOnly && recBuckets) {
      const cText = (rawFields[2] ?? '').trim();
      if (!cText) continue;
      const cls = classifyRecebimentoPosition(cText);
      if (!cls) continue;

      const onHand = parseFlexibleNumber(rawFields[11] ?? 0, true);
      const allocated = parseFlexibleNumber(rawFields[12] ?? 0, true);
      const rawN = (rawFields[13] ?? '').trim();
      const allocatable =
        rawN !== '' ? parseFlexibleNumber(rawN, true) : Math.max(0, onHand - allocated);

      const dateInfo =
        parsedDateCache ??
        (rawS && rawS.trim() !== '' ? parseFlexibleDate(rawStringToParsedCell(rawS)) : null);
      const dateKey = dateInfo ? dateInfo.key : 'SEM_DATA';
      const dateText = dateInfo && dateInfo.key !== 'SEM_DATA' ? dateInfo.label : '';
      const bKey = `${cls.normalizedCode}__${dateKey}`;
      const existing = recBuckets.get(bKey);
      if (existing) {
        existing.onHand += onHand;
        existing.allocated += allocated;
        existing.allocatable += allocatable;
      } else {
        recBuckets.set(bKey, {
          code: cls.normalizedCode,
          dateKey,
          dateText,
          onHand,
          allocated,
          allocatable,
        });
      }
      continue;
    }

    const minRowWidth = keepAllRows ? 1 : 19;
    const maxRowWidth = 45;
    const colCountForRow = Math.min(Math.max(rawFields.length, minRowWidth), maxRowWidth);

    const buildCellsFull = (): ParsedCell[] => {
      const cells: ParsedCell[] = new Array(colCountForRow);
      for (let c = 0; c < colCountForRow; c++) {
        const rawVal = rawFields[c];
        cells[c] = rawVal !== undefined && rawVal !== '' ? rawStringToParsedCell(rawVal) : EMPTY_CELL;
      }
      for (let c = cells.length - 1; c >= 0; c--) {
        if ((cells[c]?.formatted || '') !== '') {
          if (c + 1 > actualColCount) actualColCount = c + 1;
          break;
        }
      }
      return cells;
    };

    const buildCompactPickingCells = (): ParsedCell[] => {
      const width = Math.max(19, c1IlpnIdx + 1, c1PltIdx + 1, c1UserIdx >= 0 ? c1UserIdx + 1 : 0);
      const cells: ParsedCell[] = new Array(width).fill(EMPTY_CELL);
      // Colunas preservadas: C(2)=Posição, G(6)=Commodities, K(10)=Departamento, L(11)=Qtd, S(18)=Data, E=ILPN, P=PLT, Usuário
      const colIndices = [2, 6, 10, 11, 18, c1IlpnIdx, c1PltIdx];
      if (c1UserIdx >= 0) colIndices.push(c1UserIdx);
      for (let i = 0; i < colIndices.length; i++) {
        const idx = colIndices[i]!;
        const rawVal = rawFields[idx];
        if (rawVal !== undefined && rawVal !== '') {
          cells[idx] = rawStringToParsedCell(rawVal);
        }
      }
      if (width > actualColCount) actualColCount = width;
      return cells;
    };

    if (keepAllRows) {
      allRows.push(buildCellsFull());
      continue;
    }

    if (previewRows.length < 2) {
      const cells = buildCellsFull();
      previewRows.push(cells);
      if (!c1HeaderChecked && previewRows.length === 1 && !emptyColCOnly) {
        c1HeaderChecked = true;
        const detectedCols = detectIlpnAndPltColumnsFromHeaderRow(previewRows[0]);
        c1IlpnIdx = detectedCols.ilpnIdx;
        c1PltIdx = detectedCols.pltIdx;
        c1UserIdx = detectUserColumnFromHeaderRow(previewRows[0]);
      }
      const cText = (rawFields[2] ?? '').trim();
      if (emptyColCOnly) {
        if (cText === '' && cells.some((cell) => (cell?.formatted ?? '').trim() !== '')) {
          transientRows.push(cells);
        }
      } else if (isC1Position(cText)) {
        recordC1RowIntoIndex(
          c1ByPlt,
          c1ByIlpn,
          cText,
          normalizeCodeText(rawFields[c1IlpnIdx]),
          normalizeCodeText(rawFields[c1PltIdx])
        );
      } else if (cText && classifyTransientPosition(cText)) {
        transientRows.push(cells);
      }
      continue;
    }

    const cText = (rawFields[2] ?? '').trim();
    if (emptyColCOnly) {
      if (cText !== '') continue;
      const cells = buildCellsFull();
      if (cells.some((cell) => (cell?.formatted ?? '').trim() !== '')) {
        transientRows.push(cells);
      }
      continue;
    }

    if (isC1Position(cText)) {
      recordC1RowIntoIndex(
        c1ByPlt,
        c1ByIlpn,
        cText,
        normalizeCodeText(rawFields[c1IlpnIdx]),
        normalizeCodeText(rawFields[c1PltIdx])
      );
      continue;
    }

    if (!cText || !classifyTransientPosition(cText)) {
      continue;
    }

    transientRows.push(buildCompactPickingCells());
  }

  if (recebimentoOnly && recBuckets) {
    return buildRecebimentoSummarySheet(sheetName, recBuckets, maxCalendarDateIso);
  }

  if (keepAllRows) {
    const hasHeader = detectHeaderRow(allRows);
    const keepAllSheet: ParsedSheetData = {
      name: sheetName,
      rowCount: allRows.length,
      colCount: Math.max(actualColCount, 1),
      rows: allRows,
      hasDetectedHeader: hasHeader,
      isInventoryCompact: false,
      detectedMaxCalendarDate: maxCalendarDateIso,
    };
    const c1Idx = extractC1HistoryIndexFromSheet(keepAllSheet);
    if (c1Idx) {
      keepAllSheet.c1HistoryIndex = c1Idx;
    }
    return keepAllSheet;
  }

  const hasHeader = detectHeaderRow(previewRows);
  const finalRows: ParsedCell[][] = [];
  if (hasHeader && previewRows[0]) {
    finalRows.push(previewRows[0]);
    for (const tr of transientRows) {
      if (tr !== previewRows[0]) finalRows.push(tr);
    }
  } else {
    finalRows.push(...transientRows);
  }

  const c1HistoryIndex =
    Object.keys(c1ByPlt).length > 0 || Object.keys(c1ByIlpn).length > 0
      ? { byPlt: c1ByPlt, byIlpn: c1ByIlpn }
      : undefined;

  return {
    name: sheetName,
    rowCount: finalRows.length,
    colCount: Math.max(actualColCount, 1),
    rows: finalRows,
    hasDetectedHeader: hasHeader,
    isInventoryCompact: totalParsedRows > 1500,
    detectedMaxCalendarDate: maxCalendarDateIso,
    c1HistoryIndex,
  };
}

function detectHeaderRow(rows: ParsedCell[][]): boolean {
  if (rows.length < 2) return false;
  const firstRow = rows[0];
  if (!firstRow) return false;
  // Check column L (index 11) or any non-empty cells in row 0
  const colL = firstRow[11];
  const colC = firstRow[2];
  const colS = firstRow[18];

  const cText = (colC?.formatted || String(colC?.raw || '')).trim().toUpperCase();
  const lText = (colL?.formatted || String(colL?.raw || '')).trim().toUpperCase();
  const sText = (colS?.formatted || String(colS?.raw || '')).trim().toUpperCase();

  // If row 0 already contains PICSHORT/SUBIDA/RUA, it's data, not header
  if (classifyTransientPosition(cText)) return false;

  // If row 0 has numeric Quantity (Col L) AND a valid Calendar Date (Col S), it's data without header
  if (
    lText &&
    !Number.isNaN(parseFlexibleNumber(colL?.raw ?? lText, false)) &&
    parseFlexibleDate(colS).isCalendarDate
  ) {
    return false;
  }

  // If col L in row 0 is text like QTD, QUANTIDADE, SALDO, etc., row 0 is header
  if (lText && Number.isNaN(parseFlexibleNumber(colL?.raw ?? lText, false))) {
    return true;
  }

  // If any of C, L, S look like header labels
  const headerKeywords = ['POS', 'ENDERECO', 'LOCAL', 'QTD', 'QUANT', 'SALDO', 'DIA', 'DATA', 'DATE', 'STATUS'];
  if (headerKeywords.some((kw) => cText.includes(kw) || lText.includes(kw) || sText.includes(kw))) {
    return true;
  }

  // General heuristic: row 0 mostly strings while row 1 has numbers
  const row0Nums = firstRow.filter((c) => c.type === 'n').length;
  const row1Nums = rows[1]?.filter((c) => c.type === 'n').length ?? 0;
  if (row0Nums === 0 && row1Nums > 0) return true;

  return true;
}

const EMPTY_CELL: ParsedCell = Object.freeze({
  raw: null,
  formatted: '',
  type: 'z',
}) as ParsedCell;

function getMaxAllowedCalendarIso(): string {
  const limit = new Date(Date.now() + 2 * 86400000);
  const y = limit.getFullYear();
  const m = String(limit.getMonth() + 1).padStart(2, '0');
  const d = String(limit.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function rawCellToParsedCell(cell: XLSX.CellObject | undefined): ParsedCell {
  if (!cell || (cell.v === undefined && cell.w === undefined)) {
    return EMPTY_CELL;
  }

  let formatted = '';
  if (cell.w !== undefined) {
    formatted = String(cell.w);
  } else if (cell.v !== undefined && cell.v !== null) {
    if (
      cell.t === 'n' &&
      cell.z &&
      (XLSX.SSF.is_date(String(cell.z)) || /(?:dd|mm|yy)/i.test(String(cell.z)))
    ) {
      try {
        formatted = XLSX.utils.format_cell(cell);
      } catch {
        formatted = String(cell.v);
      }
    } else {
      formatted = String(cell.v);
    }
  }

  if (formatted.trim() === '' && (cell.v === undefined || cell.v === null)) {
    return EMPTY_CELL;
  }

  return {
    raw: (cell.v as ParsedCell['raw']) ?? null,
    formatted,
    type: (cell.t as ParsedCell['type']) || 's',
    numFmt: cell.z ? String(cell.z) : undefined,
  };
}

export function compactSheetForInventory(
  sheet: ParsedSheetData,
  dateColLetter = 'S',
  posColLetter = 'C',
  positionMatchMode: 'transient' | 'recebimento' | 'empty_col_c' | 'all_positions' = 'transient'
): ParsedSheetData {
  if (sheet.isCloudCompact || sheet.isInventoryCompact) {
    return sheet;
  }
  if (sheet.rows.length <= 1500) {
    if (!sheet.c1HistoryIndex && sheet.rows.length > 0) {
      const c1Idx = extractC1HistoryIndexFromSheet(sheet);
      if (c1Idx) {
        return { ...sheet, c1HistoryIndex: c1Idx };
      }
    }
    return sheet;
  }

  const dateIdx = colLetterToIndex(dateColLetter);
  const posIdx = colLetterToIndex(posColLetter);
  const startRow = sheet.hasDetectedHeader ? 1 : 0;
  const maxAllowedIso = getMaxAllowedCalendarIso();
  const { ilpnIdx, pltIdx } = detectIlpnAndPltColumns(sheet);

  const c1ByPlt: Record<string, string> = {};
  const c1ByIlpn: Record<string, SheetC1IlpnEntry> = {};
  if (sheet.c1HistoryIndex?.byPlt) {
    for (const [k, v] of Object.entries(sheet.c1HistoryIndex.byPlt)) {
      const nk = k.trim().toUpperCase();
      const nv = (v || '').trim();
      if (nk && nv && !c1ByPlt[nk]) c1ByPlt[nk] = nv;
    }
  }
  if (sheet.c1HistoryIndex?.byIlpn) {
    for (const [k, v] of Object.entries(sheet.c1HistoryIndex.byIlpn)) {
      const nk = k.trim().toUpperCase();
      const np = (v?.p || '').trim();
      const nplt = v?.plt ? v.plt.trim().toUpperCase() : undefined;
      if (nk && np && !c1ByIlpn[nk]) {
        c1ByIlpn[nk] = nplt ? { p: np, plt: nplt } : { p: np };
      }
    }
  }

  let maxCalendarDate = sheet.detectedMaxCalendarDate ?? null;
  const keptRows: ParsedCell[][] = [];
  if (sheet.hasDetectedHeader && sheet.rows[0]) {
    keptRows.push(sheet.rows[0]);
  }

  for (let r = startRow; r < sheet.rows.length; r++) {
    const row = sheet.rows[r];
    if (!row) continue;

    const dateCell = row[dateIdx];
    if (dateCell && (dateCell.raw !== null || dateCell.formatted.trim() !== '')) {
      const parsedDate = parseFlexibleDate(dateCell);
      if (
        parsedDate.isCalendarDate &&
        parsedDate.key >= '2015-01-01' &&
        parsedDate.key <= maxAllowedIso &&
        (!maxCalendarDate || parsedDate.key > maxCalendarDate)
      ) {
        maxCalendarDate = parsedDate.key;
      }
    }

    const posCell = row[posIdx];
    const posText = (posCell?.formatted || String(posCell?.raw ?? '')).trim();
    const colCText =
      posIdx === 2
        ? posText
        : (row[2]?.formatted || String(row[2]?.raw ?? '')).trim();
    if (isC1Position(colCText)) {
      recordC1RowIntoIndex(
        c1ByPlt,
        c1ByIlpn,
        colCText,
        normalizeIlpnCode(row[ilpnIdx]),
        normalizePltCode(row[pltIdx])
      );
    }

    if (positionMatchMode === 'empty_col_c') {
      if (posText === '' && row.some((c) => (c?.formatted ?? '').trim() !== '')) {
        keptRows.push(row);
      }
    } else if (positionMatchMode === 'all_positions') {
      if (posText !== '') {
        keptRows.push(row);
      }
    } else if (positionMatchMode === 'recebimento') {
      if (posText && classifyRecebimentoPosition(posText)) {
        keptRows.push(row);
      }
    } else if (posText && classifyTransientPosition(posText)) {
      keptRows.push(row);
    }
  }

  const c1HistoryIndex =
    Object.keys(c1ByPlt).length > 0 || Object.keys(c1ByIlpn).length > 0
      ? { byPlt: c1ByPlt, byIlpn: c1ByIlpn }
      : sheet.c1HistoryIndex;

  return {
    ...sheet,
    rowCount: keptRows.length,
    rows: keptRows,
    isInventoryCompact: true,
    detectedMaxCalendarDate: maxCalendarDate,
    c1HistoryIndex,
  };
}

export async function parseSpreadsheetFile(
  file: File,
  options?: ParseSpreadsheetOptions
): Promise<ParsedWorkbookData> {
  const keepAllRows = Boolean(options?.keepAllRows);
  const emptyColCOnly = Boolean(options?.emptyColCOnly);
  const recebimentoOnly = Boolean(options?.recebimentoOnly);
  const maxRowsLimit = options?.maxRows ?? 80000;
  const buffer = await file.arrayBuffer();
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  const textExtensions = new Set(['csv', 'tsv', 'txt']);

  const headBytes = new Uint8Array(buffer, 0, Math.min(buffer.byteLength, 256));
  const isZipBytes = headBytes.length >= 2 && headBytes[0] === 0x50 && headBytes[1] === 0x4b;
  const headAscii = isZipBytes ? '' : decodeDelimitedBuffer(buffer.slice(0, 256)).trimStart().toLowerCase();
  const isMarkupText =
    headAscii.startsWith('<html') ||
    headAscii.startsWith('<table') ||
    headAscii.startsWith('<?xml') ||
    headAscii.startsWith('<workbook') ||
    headAscii.startsWith('<!doctype');

  if (textExtensions.has(ext) && !isZipBytes && !isMarkupText) {
    const sheet = parseDelimitedTextToSheet(buffer, ext, 'Sheet1', options);
    return {
      fileName: file.name,
      fileSize: file.size,
      extension: ext || 'csv',
      loadedAt: new Date().toISOString(),
      sheets: [sheet],
    };
  }

  // dense: true cuts SheetJS peak RAM by 50-70% and runs 2-3x faster by avoiding millions of "A1" string keys
  const workbook: XLSX.WorkBook = XLSX.read(buffer, {
    type: 'array',
    dense: true,
    cellDates: false,
    cellNF: true,
    cellText: false,
    cellStyles: false,
    cellHTML: false,
    cellFormula: false,
  });

  const maxAllowedIso = getMaxAllowedCalendarIso();
  const colCap = 45;
  const minColFloor = keepAllRows ? 0 : 18;
  const sheets: ParsedSheetData[] = workbook.SheetNames.map((sheetName) => {
    const sheet = workbook.Sheets[sheetName];
    const ref = sheet?.['!ref'];
    if (!sheet || !ref) {
      return {
        name: sheetName,
        rowCount: 0,
        colCount: 0,
        rows: [],
        hasDetectedHeader: false,
        detectedMaxCalendarDate: null,
      };
    }

    const denseRows = sheet as unknown as Record<
      number,
      (XLSX.CellObject | undefined)[] | undefined
    >;
    const range = XLSX.utils.decode_range(ref);
    let maxRow = range.e.r;
    let maxCol = Math.min(Math.max(range.e.c, minColFloor), colCap);

    // Find true populated bounds quickly without allocating string cell addresses
    if (range.e.r - range.s.r > 20000 || range.e.c > colCap) {
      let realMaxR = range.s.r;
      let realMaxC = minColFloor;
      for (let r = range.e.r; r >= range.s.r; r--) {
        const rowArr = denseRows[r];
        if (!rowArr || rowArr.length === 0) continue;
        let rowHasData = false;
        const limitC = Math.min(rowArr.length - 1, colCap);
        for (let c = limitC; c >= 0; c--) {
          const cell = rowArr[c];
          if (cell && (cell.v !== undefined || cell.w !== undefined)) {
            rowHasData = true;
            if (c > realMaxC) realMaxC = c;
            break;
          }
        }
        if (rowHasData) {
          realMaxR = r;
          break;
        }
      }
      maxRow = Math.min(maxRow, realMaxR);
      maxCol = Math.min(Math.max(realMaxC, minColFloor), colCap);
    }

    if (keepAllRows && maxRow - range.s.r + 1 > maxRowsLimit) {
      maxRow = range.s.r + maxRowsLimit - 1;
    }

    const estimatedRows = maxRow - range.s.r + 1;
    const compactMode = !keepAllRows && (recebimentoOnly || estimatedRows > 1500);

    const buildRowCellsFromDense = (
      rowArr: (XLSX.CellObject | undefined)[] | undefined
    ): { cells: ParsedCell[]; hasContent: boolean } => {
      if (!rowArr || rowArr.length === 0) {
        return { cells: [], hasContent: false };
      }
      const rowWidth = Math.min(Math.max(rowArr.length, minColFloor + 1), maxCol + 1);
      const cells: ParsedCell[] = new Array(rowWidth);
      let hasContent = false;
      for (let c = 0; c < rowWidth; c++) {
        const parsedCell = rawCellToParsedCell(rowArr[c]);
        cells[c] = parsedCell;
        if (!hasContent && parsedCell !== EMPTY_CELL && parsedCell.formatted.trim() !== '') {
          hasContent = true;
        }
      }
      return { cells, hasContent };
    };

    const previewRows: ParsedCell[][] = [];
    const transientRows: ParsedCell[][] = [];
    const allRows: ParsedCell[][] = [];
    const recBuckets = recebimentoOnly ? new Map<string, RecebimentoStreamBucket>() : null;
    const c1ByPlt: Record<string, string> = {};
    const c1ByIlpn: Record<string, SheetC1IlpnEntry> = {};
    let c1IlpnIdx = 4;
    let c1PltIdx = 15;
    let c1UserIdx = -1;
    let c1HeaderChecked = false;
    let maxCalendarDateIso: string | null = null;
    let actualColCount = 1;
    let hasSeenHeaderOrContent = false;

    for (let r = range.s.r; r <= maxRow; r++) {
      const rowArr = denseRows[r];
      // Immediately release SheetJS dense row reference so V8 can GC while scanning
      if (rowArr !== undefined) {
        denseRows[r] = undefined;
      }
      if (!rowArr || rowArr.length === 0) continue;

      // Check Column S (index 18) on EVERY row in-place to detect true cutoff date
      const rawSObj = rowArr[18];
      let parsedDateCache: ReturnType<typeof parseFlexibleDate> | null = null;
      if (rawSObj && (rawSObj.v !== undefined || rawSObj.w !== undefined)) {
        const sParsed = rawCellToParsedCell(rawSObj);
        if (sParsed !== EMPTY_CELL) {
          parsedDateCache = parseFlexibleDate(sParsed);
          if (
            parsedDateCache.isCalendarDate &&
            parsedDateCache.key >= '2015-01-01' &&
            parsedDateCache.key <= maxAllowedIso &&
            (!maxCalendarDateIso || parsedDateCache.key > maxCalendarDateIso)
          ) {
            maxCalendarDateIso = parsedDateCache.key;
          }
        }
      }

      // Ultra-lightweight streaming aggregation for RECEBIMENTO (0 raw rows kept, 0 C1- overhead)
      if (recebimentoOnly && recBuckets) {
        const rawC = rowArr[2];
        if (!rawC || (rawC.v === undefined && rawC.w === undefined)) continue;
        const cText = (rawC.w !== undefined ? String(rawC.w) : String(rawC.v ?? '')).trim();
        if (!cText) continue;
        const cls = classifyRecebimentoPosition(cText);
        if (!cls) continue;

        const rawL = rowArr[11];
        const rawM = rowArr[12];
        const rawN = rowArr[13];
        const onHand = parseFlexibleNumber(
          rawL ? (rawL.v !== undefined ? rawL.v : rawL.w ?? 0) : 0,
          true
        );
        const allocated = parseFlexibleNumber(
          rawM ? (rawM.v !== undefined ? rawM.v : rawM.w ?? 0) : 0,
          true
        );
        const hasN = Boolean(
          rawN &&
            ((rawN.v !== undefined && rawN.v !== null && String(rawN.v).trim() !== '') ||
              (rawN.w !== undefined && String(rawN.w).trim() !== ''))
        );
        const allocatable = hasN
          ? parseFlexibleNumber(rawN!.v !== undefined ? rawN!.v : rawN!.w ?? 0, true)
          : Math.max(0, onHand - allocated);

        const dateKey = parsedDateCache ? parsedDateCache.key : 'SEM_DATA';
        const dateText =
          parsedDateCache && parsedDateCache.key !== 'SEM_DATA' ? parsedDateCache.label : '';
        const bKey = `${cls.normalizedCode}__${dateKey}`;
        const existing = recBuckets.get(bKey);
        if (existing) {
          existing.onHand += onHand;
          existing.allocated += allocated;
          existing.allocatable += allocatable;
        } else {
          recBuckets.set(bKey, {
            code: cls.normalizedCode,
            dateKey,
            dateText,
            onHand,
            allocated,
            allocatable,
          });
        }
        continue;
      }

      if (!compactMode) {
        const { cells, hasContent } = buildRowCellsFromDense(rowArr);
        if (hasContent || hasSeenHeaderOrContent) {
          hasSeenHeaderOrContent = true;
          allRows.push(cells);
          for (let c = cells.length - 1; c >= 0; c--) {
            if ((cells[c]?.formatted || '').trim() !== '') {
              if (c + 1 > actualColCount) actualColCount = c + 1;
              break;
            }
          }
        }
        continue;
      }

      // Compact streaming mode for large workbooks (>1500 rows):
      // Only materialize header/sample rows and rows matching PICKING (PICSHORT/SUBIDA/RUA) or SORTER (empty Col C),
      // while indexing all C1- rows (Col E = ILPN, Col P = Parent LPN ID) in a lightweight map before discarding them.
      if (previewRows.length < 2) {
        const { cells, hasContent } = buildRowCellsFromDense(rowArr);
        if (hasContent) {
          hasSeenHeaderOrContent = true;
          previewRows.push(cells);
          if (!c1HeaderChecked && previewRows.length === 1 && !emptyColCOnly) {
            c1HeaderChecked = true;
            const detectedCols = detectIlpnAndPltColumnsFromHeaderRow(previewRows[0]);
            c1IlpnIdx = detectedCols.ilpnIdx;
            c1PltIdx = detectedCols.pltIdx;
            c1UserIdx = detectUserColumnFromHeaderRow(previewRows[0]);
          }
          for (let c = cells.length - 1; c >= 0; c--) {
            if ((cells[c]?.formatted || '').trim() !== '') {
              if (c + 1 > actualColCount) actualColCount = c + 1;
              break;
            }
          }
          const cVal = (cells[2]?.formatted || String(cells[2]?.raw ?? '')).trim();
          if (emptyColCOnly) {
            if (cVal === '') {
              transientRows.push(cells);
            }
          } else if (isC1Position(cVal)) {
            recordC1RowIntoIndex(
              c1ByPlt,
              c1ByIlpn,
              cVal,
              normalizeIlpnCode(cells[c1IlpnIdx]),
              normalizePltCode(cells[c1PltIdx])
            );
          } else if (classifyTransientPosition(cVal)) {
            transientRows.push(cells);
          }
        }
        continue;
      }

      const rawC = rowArr[2];
      const cText =
        !rawC || (rawC.v === undefined && rawC.w === undefined)
          ? ''
          : (rawC.w !== undefined ? String(rawC.w) : String(rawC.v ?? '')).trim();

      if (emptyColCOnly) {
        if (cText !== '') continue;
        const { cells, hasContent } = buildRowCellsFromDense(rowArr);
        if (!hasContent) continue;
        transientRows.push(cells);
        for (let c = cells.length - 1; c >= 0; c--) {
          if ((cells[c]?.formatted || '').trim() !== '') {
            if (c + 1 > actualColCount) actualColCount = c + 1;
            break;
          }
        }
        continue;
      }

      if (isC1Position(cText)) {
        const rawIlpnCell = rowArr[c1IlpnIdx];
        const rawPltCell = rowArr[c1PltIdx];
        const ilpnText =
          !rawIlpnCell || (rawIlpnCell.v === undefined && rawIlpnCell.w === undefined)
            ? null
            : normalizeCodeText(
                rawIlpnCell.w !== undefined ? String(rawIlpnCell.w) : String(rawIlpnCell.v ?? '')
              );
        const pltText =
          !rawPltCell || (rawPltCell.v === undefined && rawPltCell.w === undefined)
            ? null
            : normalizeCodeText(
                rawPltCell.w !== undefined ? String(rawPltCell.w) : String(rawPltCell.v ?? '')
              );
        recordC1RowIntoIndex(c1ByPlt, c1ByIlpn, cText, ilpnText, pltText);
        continue;
      }

      if (!cText || !classifyTransientPosition(cText)) {
        continue;
      }

      // Sparse-column materialization for PICKING: allocate only needed columns (C, E, G, K, L, P, S, Usuário)
      const width = Math.max(19, c1IlpnIdx + 1, c1PltIdx + 1, c1UserIdx >= 0 ? c1UserIdx + 1 : 0);
      const cells: ParsedCell[] = new Array(width).fill(EMPTY_CELL);
      cells[2] = rawCellToParsedCell(rowArr[2]);
      if (rowArr[6]) cells[6] = rawCellToParsedCell(rowArr[6]);   // Coluna G = Commodities
      if (rowArr[10]) cells[10] = rawCellToParsedCell(rowArr[10]); // Coluna K = Departamento
      cells[11] = rawCellToParsedCell(rowArr[11]);
      cells[18] = rawCellToParsedCell(rowArr[18]);
      if (rowArr[c1IlpnIdx]) cells[c1IlpnIdx] = rawCellToParsedCell(rowArr[c1IlpnIdx]);
      if (rowArr[c1PltIdx]) cells[c1PltIdx] = rawCellToParsedCell(rowArr[c1PltIdx]);
      if (c1UserIdx >= 0 && rowArr[c1UserIdx]) {
        cells[c1UserIdx] = rawCellToParsedCell(rowArr[c1UserIdx]);
      }
      transientRows.push(cells);
      if (width > actualColCount) actualColCount = width;
    }

    // Free parsed SheetJS cells right away to keep memory minimal during multi-sheet / multi-file uploads
    delete workbook.Sheets[sheetName];

    if (recebimentoOnly && recBuckets) {
      return buildRecebimentoSummarySheet(sheetName, recBuckets, maxCalendarDateIso);
    }

    if (!compactMode) {
      while (
        allRows.length > 0 &&
        allRows[allRows.length - 1]?.every((c) => (c?.formatted ?? '').trim() === '')
      ) {
        allRows.pop();
      }
      const fullSheet: ParsedSheetData = {
        name: sheetName,
        rowCount: allRows.length,
        colCount: Math.max(actualColCount, 1),
        rows: allRows,
        hasDetectedHeader: detectHeaderRow(allRows),
        detectedMaxCalendarDate: maxCalendarDateIso,
      };
      const c1Idx = extractC1HistoryIndexFromSheet(fullSheet);
      if (c1Idx) {
        fullSheet.c1HistoryIndex = c1Idx;
      }
      return fullSheet;
    }

    const hasHeader = detectHeaderRow(previewRows);
    const finalRows: ParsedCell[][] = [];
    if (hasHeader && previewRows[0]) {
      finalRows.push(previewRows[0]);
      for (const tr of transientRows) {
        if (tr !== previewRows[0]) finalRows.push(tr);
      }
    } else {
      finalRows.push(...transientRows);
    }

    const c1HistoryIndex =
      Object.keys(c1ByPlt).length > 0 || Object.keys(c1ByIlpn).length > 0
        ? { byPlt: c1ByPlt, byIlpn: c1ByIlpn }
        : undefined;

    return {
      name: sheetName,
      rowCount: finalRows.length,
      colCount: Math.max(actualColCount, 1),
      rows: finalRows,
      hasDetectedHeader: hasHeader,
      isInventoryCompact: true,
      detectedMaxCalendarDate: maxCalendarDateIso,
      c1HistoryIndex,
    };
  });

  return {
    fileName: file.name,
    fileSize: file.size,
    extension: ext || 'xlsx',
    loadedAt: new Date().toISOString(),
    sheets,
  };
}

export function getSheetColumns(
  sheet: ParsedSheetData,
  hasHeaderRow: boolean,
  minCols = 19
): SheetColumnInfo[] {
  const colCount = Math.max(sheet.colCount, minCols);
  const dataStartRow = hasHeaderRow ? 1 : 0;
  const cols: SheetColumnInfo[] = [];

  for (let c = 0; c < colCount; c++) {
    const letter = colIndexToLetter(c);
    const headerCellText = hasHeaderRow ? sheet.rows[0]?.[c]?.formatted?.trim() : undefined;
    const headerCell = headerCellText ?? '';
    const samples: string[] = [];
    for (let r = dataStartRow; r < Math.min(sheet.rows.length, dataStartRow + 40); r++) {
      const val = sheet.rows[r]?.[c]?.formatted?.trim();
      if (val && !samples.includes(val)) {
        samples.push(val);
        if (samples.length >= 3) break;
      }
    }
    cols.push({
      index: c,
      letter,
      header: headerCell || `Coluna ${letter}`,
      sampleValues: samples,
    });
  }
  return cols;
}

export function classifyTransientPosition(
  rawValue: unknown
): { family: PickingFamily; normalizedCode: string; variation: string } | null {
  const text = String(rawValue ?? '').trim();
  if (!text) return null;

  const upper = text
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim();

  // 1. PICSHORT (somente quando a posição INICIAR com PICSHORT / PICKSHORT — ex: PICSHORT, PICSHORT01, PICSHORTE01)
  if (/^(?:PIC|PICK)[\s\-_]*SHORT(?:[\s\-_]*(.*))?$/.test(upper)) {
    return {
      family: 'PICSHORT',
      normalizedCode: 'PICSHORT',
      variation: 'Única',
    };
  }

  // 2. SUBIDA (somente quando a posição INICIAR com SUBIDA — ex: SUBIDA, SUBIDA01, SUBIDA04, SUBIDAA)
  if (/^SUBIDA(?:[\s\-_]*(.*))?$/.test(upper)) {
    return {
      family: 'SUBIDA',
      normalizedCode: 'SUBIDA',
      variation: 'Única',
    };
  }

  // 3. RUA (somente quando a posição INICIAR com RUA — ex: RUA, RUAA, RUA01; exclui BACKLOG RUA e similares)
  if (/^RUA(?:[\s\-_]*(.*))?$/.test(upper)) {
    return {
      family: 'RUA',
      normalizedCode: 'RUA',
      variation: 'Única',
    };
  }

  return null;
}

export const RECEBIMENTO_CANONICAL_POSITIONS = [
  'NUMEROS',
  'AJUSTEREC',
  'AJUSTESTR',
  'CQ',
  'DEVO',
  'HIGHTIMEPICK',
  'HIGHTIMEREIT',
  'IMPAJUSTE',
  'IMPORTED',
  'IMPPREARM',
  'MESAPROC',
  'PREARM',
  'STRC',
] as const;

const RECEBIMENTO_PREFIX_RULES: { code: string; pattern: RegExp }[] = [
  { code: 'AJUSTEREC', pattern: /^AJUSTE[\s\-_]*REC/ },
  { code: 'AJUSTESTR', pattern: /^AJUSTE[\s\-_]*STR/ },
  { code: 'CQ', pattern: /^CQ/ },
  { code: 'DEVO', pattern: /^DEVO/ },
  { code: 'HIGHTIMEPICK', pattern: /^HIGH[\s\-_]*TIME[\s\-_]*PICK/ },
  { code: 'HIGHTIMEREIT', pattern: /^HIGH[\s\-_]*TIME[\s\-_]*REIT/ },
  { code: 'IMPAJUSTE', pattern: /^IMP[\s\-_]*AJUSTE/ },
  { code: 'IMPORTED', pattern: /^IMPORTED/ },
  { code: 'IMPPREARM', pattern: /^IMP[\s\-_]*PRE[\s\-_]*ARM/ },
  { code: 'MESAPROC', pattern: /^MESA[\s\-_]*PROC/ },
  { code: 'PREARM', pattern: /^PRE[\s\-_]*ARM/ },
  { code: 'STRC', pattern: /^STRC/ },
];

export function classifyRecebimentoPosition(
  rawValue: unknown
): { family: TransientFamily; normalizedCode: string; variation: string } | null {
  const text = String(rawValue ?? '').trim();
  if (!text) return null;

  const upper = text
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim();

  if (!upper) return null;

  // Permite reidratação de snapshots compactados salvos já normalizados como NUMEROS
  if (upper === 'NUMEROS') {
    return {
      family: 'SORTER',
      normalizedCode: 'NUMEROS',
      variation: 'Única',
    };
  }

  // 1. NUMEROS: qualquer posição que INICIE com número de 1 a 1000 (somente iniciando com número; ignora datas DD/MM/AAAA)
  if (!/^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$/.test(upper)) {
    if (/^1[.,]000(?:\D|$)/.test(upper)) {
      return {
        family: 'SORTER',
        normalizedCode: 'NUMEROS',
        variation: 'Única',
      };
    }
    const numMatch = upper.match(/^(\d+)/);
    if (numMatch) {
      const leadingNum = parseInt(numMatch[1], 10);
      if (leadingNum >= 1 && leadingNum <= 1000) {
        return {
          family: 'SORTER',
          normalizedCode: 'NUMEROS',
          variation: 'Única',
        };
      }
      return null;
    }
  }

  // 2. Posições específicas de RECEBIMENTO (match pelo início, unificando variações)
  for (const rule of RECEBIMENTO_PREFIX_RULES) {
    if (rule.pattern.test(upper)) {
      return {
        family: 'SORTER',
        normalizedCode: rule.code,
        variation: 'Única',
      };
    }
  }

  return null;
}

export function parseFlexibleNumber(val: unknown, fallbackZero = true): number {
  if (typeof val === 'number') {
    return Number.isFinite(val) ? val : fallbackZero ? 0 : NaN;
  }
  let str = String(val ?? '')
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .trim();
  if (!str) return fallbackZero ? 0 : NaN;

  // Strip leading Excel text apostrophe
  str = str.replace(/^'+/, '').trim();
  if (!str) return fallbackZero ? 0 : NaN;

  // Handle accounting parentheses e.g. (123,45) or trailing minus e.g. 123,45-
  let isNegative = false;
  if (/^\(.*\)$/.test(str)) {
    isNegative = true;
    str = str.slice(1, -1).trim();
  }

  // Strip currency codes/symbols (R$, RS, BRL, US$, USD, EUR, $, €) and whitespace
  let cleaned = str
    .replace(/(?:R\$|US\$|BRL|USD|EUR|\bRS\b|[$€])/gi, '')
    .replace(/[\s\u00A0*]+/g, '');

  if (cleaned.endsWith('-')) {
    isNegative = true;
    cleaned = cleaned.slice(0, -1);
  }
  if (cleaned.startsWith('-')) {
    isNegative = !isNegative;
    cleaned = cleaned.slice(1);
  } else if (cleaned.startsWith('+')) {
    cleaned = cleaned.slice(1);
  }

  if (!cleaned || cleaned === '-' || cleaned === '.') {
    return fallbackZero ? 0 : NaN;
  }

  // Handle Brazilian number formatting: 1.234,56 or 1.234 or 123,45
  const hasComma = cleaned.includes(',');
  const hasDot = cleaned.includes('.');

  if (hasComma && hasDot) {
    // Whichever appears last is decimal separator
    if (cleaned.lastIndexOf(',') > cleaned.lastIndexOf('.')) {
      cleaned = cleaned.replace(/\./g, '').replace(',', '.');
    } else {
      cleaned = cleaned.replace(/,/g, '');
    }
  } else if (hasComma) {
    // Only comma: if multiple commas like 1,234,567 -> US thousands; single comma -> BR decimal
    const commaCount = (cleaned.match(/,/g) || []).length;
    if (commaCount > 1) {
      cleaned = cleaned.replace(/,/g, '');
    } else {
      cleaned = cleaned.replace(',', '.');
    }
  } else if (hasDot) {
    // If matches thousand grouping like 1.200 or 12.500.000
    if (/^\d{1,3}(\.\d{3})+$/.test(cleaned)) {
      cleaned = cleaned.replace(/\./g, '');
    }
  }

  const parsed = Number(cleaned);
  if (Number.isFinite(parsed)) {
    const signed = isNegative ? -parsed : parsed;
    return Object.is(signed, -0) ? 0 : signed;
  }
  return fallbackZero ? 0 : NaN;
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

export function parseFlexibleDate(cell: ParsedCell | undefined): {
  key: string;
  label: string;
  sortValue: number;
  isCalendarDate: boolean;
} {
  if (!cell || (cell.raw === null && cell.formatted.trim() === '')) {
    return { key: 'SEM_DATA', label: 'Sem data', sortValue: Number.MAX_SAFE_INTEGER, isCalendarDate: false };
  }

  const formatted = cell.formatted.replace(/\u00A0/g, ' ').replace(/^'+/, '').trim();

  // 1. Excel serial date number
  if (typeof cell.raw === 'number' && Number.isFinite(cell.raw)) {
    const looksLikeDateFmt = cell.numFmt
      ? XLSX.SSF.is_date(cell.numFmt) || /(?:dd|mm|yy)/i.test(cell.numFmt)
      : false;
    const looksLikeDateText = /^\d{1,4}[/.-]\d{1,2}(?:[/.-]\d{1,4})?/.test(formatted);
    const plausibleExcelSerial = cell.raw > 25000 && cell.raw < 80000;
    const isModernUnformattedSerial =
      cell.raw >= 40000 &&
      cell.raw <= 55000 &&
      (!cell.numFmt || /^general$/i.test(cell.numFmt.trim()));

    if (looksLikeDateFmt || (plausibleExcelSerial && looksLikeDateText) || isModernUnformattedSerial) {
      const parsed = XLSX.SSF.parse_date_code(cell.raw);
      if (parsed && parsed.y && parsed.m && parsed.d) {
        const key = `${parsed.y}-${pad2(parsed.m)}-${pad2(parsed.d)}`;
        const label = `${pad2(parsed.d)}/${pad2(parsed.m)}/${parsed.y}`;
        const sortValue = new Date(parsed.y, parsed.m - 1, parsed.d).getTime();
        return { key, label, sortValue, isCalendarDate: true };
      }
    }
  }

  // 2. Date object
  if (cell.raw instanceof Date && !Number.isNaN(cell.raw.getTime())) {
    const y = cell.raw.getFullYear();
    const m = cell.raw.getMonth() + 1;
    const d = cell.raw.getDate();
    return {
      key: `${y}-${pad2(m)}-${pad2(d)}`,
      label: `${pad2(d)}/${pad2(m)}/${y}`,
      sortValue: new Date(y, m - 1, d).getTime(),
      isCalendarDate: true,
    };
  }

  // 3. String date formats
  const str = (formatted || String(cell.raw ?? '').replace(/\u00A0/g, ' '))
    .replace(/^'+/, '')
    .trim();

  // ISO YYYY-MM-DD (optional time with space or T)
  const isoMatch = str.match(/^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})(?:[\sT].*)?$/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return {
        key: `${y}-${pad2(m)}-${pad2(d)}`,
        label: `${pad2(d)}/${pad2(m)}/${y}`,
        sortValue: new Date(y, m - 1, d).getTime(),
        isCalendarDate: true,
      };
    }
  }

  // BR DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY, DD/MM/YY (optional time)
  const brMatch = str.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})(?:[\sT].*)?$/);
  if (brMatch) {
    let p1 = Number(brMatch[1]);
    let p2 = Number(brMatch[2]);
    let y = Number(brMatch[3]);
    if (y < 100) y += 2000;

    // If p2 > 12, it was MM/DD/YYYY from US CSV
    if (p2 > 12 && p1 <= 12) {
      const tmp = p1;
      p1 = p2;
      p2 = tmp;
    }

    if (p2 >= 1 && p2 <= 12 && p1 >= 1 && p1 <= 31) {
      return {
        key: `${y}-${pad2(p2)}-${pad2(p1)}`,
        label: `${pad2(p1)}/${pad2(p2)}/${y}`,
        sortValue: new Date(y, p2 - 1, p1).getTime(),
        isCalendarDate: true,
      };
    }
  }

  // Month name dates like 20/nov/2026, 20-nov-26, 20 nov 2026
  const monthNameMatch = str.match(
    /^(\d{1,2})[/.\s-]+([a-zA-ZçÇ]{3,10})(?:[/.\s-]+(\d{2,4}))?(?:[\sT].*)?$/
  );
  if (monthNameMatch && monthNameMatch[2]) {
    const monthToken = monthNameMatch[2]
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .slice(0, 3);
    const monthMap: Record<string, number> = {
      jan: 1,
      fev: 2,
      feb: 2,
      mar: 3,
      abr: 4,
      apr: 4,
      mai: 5,
      may: 5,
      jun: 6,
      jul: 7,
      ago: 8,
      aug: 8,
      set: 9,
      sep: 9,
      out: 10,
      oct: 10,
      nov: 11,
      dez: 12,
      dec: 12,
    };
    const m = monthMap[monthToken];
    const d = Number(monthNameMatch[1]);
    let y = monthNameMatch[3] ? Number(monthNameMatch[3]) : new Date().getFullYear();
    if (y < 100) y += 2000;
    if (m && d >= 1 && d <= 31) {
      return {
        key: `${y}-${pad2(m)}-${pad2(d)}`,
        label: `${pad2(d)}/${pad2(m)}/${y}`,
        sortValue: new Date(y, m - 1, d).getTime(),
        isCalendarDate: true,
      };
    }
  }

  // Short DD/MM or DD.MM
  const shortBrMatch = str.match(/^(\d{1,2})[\/.\-](\d{1,2})$/);
  if (shortBrMatch) {
    const d = Number(shortBrMatch[1]);
    const m = Number(shortBrMatch[2]);
    const y = new Date().getFullYear();
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return {
        key: `${y}-${pad2(m)}-${pad2(d)}`,
        label: `${pad2(d)}/${pad2(m)}/${y}`,
        sortValue: new Date(y, m - 1, d).getTime(),
        isCalendarDate: true,
      };
    }
  }

  // Plain integer YYYYMMDD (e.g. 20261123)
  if (/^\d{8}$/.test(str)) {
    const y = Number(str.slice(0, 4));
    const m = Number(str.slice(4, 6));
    const d = Number(str.slice(6, 8));
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return {
        key: `${y}-${pad2(m)}-${pad2(d)}`,
        label: `${pad2(d)}/${pad2(m)}/${y}`,
        sortValue: new Date(y, m - 1, d).getTime(),
        isCalendarDate: true,
      };
    }
  }

  // Fallback text day/label
  const numExtract = str.match(/\d+/);
  const sortNum = numExtract ? Number(numExtract[0]) : 0;
  return {
    key: str.toUpperCase(),
    label: str,
    sortValue: sortNum,
    isCalendarDate: false,
  };
}

export function isC1Position(rawPos: string | undefined | null): boolean {
  if (!rawPos) return false;
  const normUpper = rawPos
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim();
  return normUpper.startsWith('C1-') || /^C1\s*-/.test(normUpper);
}

function normalizeCodeText(raw: string | undefined | null): string | null {
  if (!raw) return null;
  const cleaned = raw.replace(/[\u00A0\u200B\uFEFF]/g, ' ').trim();
  if (!cleaned) return null;
  const upper = cleaned.toUpperCase();
  if (
    cleaned === '-' ||
    cleaned === '—' ||
    cleaned === '–' ||
    upper === 'N/A' ||
    upper === 'NA' ||
    upper === 'NULL' ||
    upper === 'UNDEFINED'
  ) {
    return null;
  }
  return cleaned;
}

function recordC1RowIntoIndex(
  byPlt: Record<string, string>,
  byIlpn: Record<string, SheetC1IlpnEntry>,
  rawPos: string,
  ilpnCode: string | null,
  pltCode: string | null
): void {
  const cleanPos = rawPos.replace(/[\u00A0\u200B\uFEFF]/g, ' ').trim();
  if (!cleanPos) return;
  const cleanPlt = pltCode ? pltCode.trim().toUpperCase() : null;
  const cleanIlpn = ilpnCode ? ilpnCode.trim().toUpperCase() : null;

  if (cleanPlt) {
    if (!byPlt[cleanPlt]) {
      byPlt[cleanPlt] = cleanPos;
    }
  }
  if (cleanIlpn) {
    const existing = byIlpn[cleanIlpn];
    if (!existing) {
      byIlpn[cleanIlpn] = cleanPlt ? { p: cleanPos, plt: cleanPlt } : { p: cleanPos };
    } else if (!existing.plt && cleanPlt) {
      existing.plt = cleanPlt;
    }
  }
}

export function normalizeIlpnCode(cell: ParsedCell | undefined): string | null {
  if (!cell) return null;
  return normalizeCodeText(cell.formatted || String(cell.raw ?? ''));
}

export function normalizePltCode(cell: ParsedCell | undefined): string | null {
  return normalizeIlpnCode(cell);
}

export function detectIlpnAndPltColumnsFromHeaderRow(headerRow: ParsedCell[] | undefined): {
  ilpnIdx: number;
  pltIdx: number;
} {
  let ilpnIdx = 4; // Column E (ILPN ID)
  let pltIdx = 15; // Column P (Parent LPN ID)

  if (headerRow && headerRow.length > 0) {
    let exactParentLpnIdx = -1;
    let broadParentLpnIdx = -1;
    let exactPltIdx = -1;
    let exactIlpnIdx = -1;
    let broadIlpnIdx = -1;

    const nonIdSuffixPattern = /\b(?:STATUS|TIPO|TYPE|QTD|QTY|QUANT|DATA|DATE|TIME|LOCK|OBS|DESC|SIZE|WEIGHT|PESO|VOL|COUNT|FACILITY)\b/;

    for (let c = 0; c < headerRow.length; c++) {
      const hText = (headerRow[c]?.formatted || String(headerRow[c]?.raw ?? ''))
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .toUpperCase()
        .replace(/\s+/g, ' ')
        .trim();
      if (!hText) continue;

      // Priority 1 for PLT: exact Parent LPN ID header (Column P in WMS reports)
      if (/^PARENT[\s\-_]*LPN(?:[\s\-_]*ID)?$/.test(hText)) {
        if (exactParentLpnIdx < 0) exactParentLpnIdx = c;
        continue;
      }
      if (/PARENT[\s\-_]*LPN/.test(hText) && !nonIdSuffixPattern.test(hText)) {
        if (broadParentLpnIdx < 0) broadParentLpnIdx = c;
        continue;
      }

      // Priority 2 for PLT: explicit PLT header (avoid hijacking from generic ID_PALETE on Col A)
      if (/^PLT(?:[\s\-_]*ID)?$/.test(hText) || (/\bPLT\b/.test(hText) && !nonIdSuffixPattern.test(hText))) {
        if (exactPltIdx < 0) exactPltIdx = c;
      }

      // Priority 1 for ILPN: exact ILPN / LPN ID header (Column E, never Parent LPN, never Status/Type)
      if (/^(?:ID[\s\-_]*)?I?LPN(?:[\s\-_]*ID)?$/.test(hText)) {
        if (exactIlpnIdx < 0) exactIlpnIdx = c;
        continue;
      }
      if (
        (/\bILPN\b|ID[\s\-_]*ILPN/.test(hText) || (/\bLPN\b/.test(hText) && !/PARENT/.test(hText))) &&
        !nonIdSuffixPattern.test(hText)
      ) {
        if (broadIlpnIdx < 0) broadIlpnIdx = c;
      }
    }

    if (exactParentLpnIdx >= 0) {
      pltIdx = exactParentLpnIdx;
    } else if (broadParentLpnIdx >= 0) {
      pltIdx = broadParentLpnIdx;
    } else if (exactPltIdx >= 0) {
      pltIdx = exactPltIdx;
    }

    if (exactIlpnIdx >= 0) {
      ilpnIdx = exactIlpnIdx;
    } else if (broadIlpnIdx >= 0) {
      ilpnIdx = broadIlpnIdx;
    }
  }

  return { ilpnIdx, pltIdx };
}

export function detectIlpnAndPltColumns(sheet: ParsedSheetData): {
  ilpnIdx: number;
  pltIdx: number;
} {
  if (sheet.hasDetectedHeader && sheet.rows[0]) {
    return detectIlpnAndPltColumnsFromHeaderRow(sheet.rows[0]);
  }
  return { ilpnIdx: 4, pltIdx: 15 };
}

export function normalizeUserCode(cell: ParsedCell | undefined): string | null {
  if (!cell) return null;
  const raw = (cell.formatted || String(cell.raw ?? '')).replace(/\s+/g, ' ').trim();
  if (!raw) return null;
  const upper = raw.toUpperCase();
  if (
    upper === '-' ||
    upper === '—' ||
    upper === 'N/A' ||
    upper === 'NA' ||
    upper === 'NULL' ||
    upper === 'UNDEFINED' ||
    upper === '0'
  ) {
    return null;
  }
  return raw;
}

export function detectUserColumnFromHeaderRow(headerRow: ParsedCell[] | undefined): number {
  if (!headerRow || headerRow.length === 0) return -1;

  let priority1Idx = -1; // Last updated / mod / modified / updated user
  let priority2Idx = -1; // Explicit user / usuario / operador / login / created user

  const excludePattern =
    /\b(?:DATE|DATA|DTTM|DATETIME|TIME|HORA|STATUS|TYPE|TIPO|QTY|QTD|QUANT|DESC|LOCK|LPN|ILPN|OLPN|PLT|LOCN|POSICAO|POSITION|SKU|ITEM|COMMODIT|DEPART|FACILITY|WAVE|ONDA|ORDER|ORDEM|TOTAL|PESO|WEIGHT|VOL)\b/;

  for (let c = 0; c < headerRow.length; c++) {
    const hText = (headerRow[c]?.formatted || String(headerRow[c]?.raw ?? ''))
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .replace(/[_\-.]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    if (!hText) continue;
    if (excludePattern.test(hText)) continue;

    // Priority 1: Last updated / modified / mod user (quem movimentou / adicionou a ILPN na posição)
    if (
      /LAST\s+UPDATED\s+(?:USER|BY)/.test(hText) ||
      /LAST\s+MOD\s*(?:USER|BY)/.test(hText) ||
      /^MOD\s*USER(?:\s*ID)?$/.test(hText) ||
      /\bMODIFIED\s+(?:BY|USER)\b/.test(hText) ||
      /\bUPDATED\s+(?:BY|USER)\b/.test(hText) ||
      /\bUSER\s+MOD\b/.test(hText) ||
      /\bULTIMO\s+USUARIO\b/.test(hText) ||
      /\bUSUARIO\s+(?:ALTERACAO|ATUALIZACAO|MODIFICACAO|MOVIMENTACAO|ULTIMA)\b/.test(hText) ||
      /\b(?:ADICIONADO|MOVIMENTADO|ALTERADO|ATUALIZADO)\s+POR\b/.test(hText)
    ) {
      if (priority1Idx < 0) priority1Idx = c;
      continue;
    }

    // Priority 2: General user / operator / login / created user
    if (
      /^(?:ID\s+)?(?:USER|USUARIO)(?:\s+ID)?$/.test(hText) ||
      /\b(?:USER\s*ID|USERID|USERNAME|USER\s+NAME|NOME\s+USUARIO|COD\s+USUARIO|CODIGO\s+USUARIO)\b/.test(hText) ||
      /\b(?:USUARIO|OPERADOR|OPERATOR|CONFERENTE|SEPARADOR|COLABORADOR|RESPONSAVEL|LOGIN|MATRICULA)\b/.test(hText) ||
      /\b(?:CREATED|CREATE)\s+(?:BY|USER)\b/.test(hText) ||
      /\b(?:LAST|AUDIT)\s+USER\b/.test(hText) ||
      /\bUSER\b/.test(hText)
    ) {
      if (priority2Idx < 0) priority2Idx = c;
    }
  }

  return priority1Idx >= 0 ? priority1Idx : priority2Idx;
}

export function detectUserColumn(sheet: ParsedSheetData): number {
  if (sheet.hasDetectedHeader && sheet.rows[0]) {
    return detectUserColumnFromHeaderRow(sheet.rows[0]);
  }
  return -1;
}

export function extractC1HistoryIndexFromSheet(
  sheet: ParsedSheetData | undefined
): SheetC1HistoryIndex | undefined {
  if (!sheet) return undefined;

  const byPlt: Record<string, string> = {};
  const byIlpn: Record<string, SheetC1IlpnEntry> = {};

  if (sheet.c1HistoryIndex?.byPlt) {
    for (const [pltKey, pos] of Object.entries(sheet.c1HistoryIndex.byPlt)) {
      const cleanPlt = pltKey.trim().toUpperCase();
      const cleanPos = (pos || '').trim();
      if (cleanPlt && cleanPos && !byPlt[cleanPlt]) {
        byPlt[cleanPlt] = cleanPos;
      }
    }
  }
  if (sheet.c1HistoryIndex?.byIlpn) {
    for (const [ilpnKey, entry] of Object.entries(sheet.c1HistoryIndex.byIlpn)) {
      const cleanIlpn = ilpnKey.trim().toUpperCase();
      const cleanPos = (entry?.p || '').trim();
      const cleanPlt = entry?.plt ? entry.plt.trim().toUpperCase() : undefined;
      if (cleanIlpn && cleanPos && !byIlpn[cleanIlpn]) {
        byIlpn[cleanIlpn] = cleanPlt ? { p: cleanPos, plt: cleanPlt } : { p: cleanPos };
      }
    }
  }

  if (sheet.rows && sheet.rows.length > 0) {
    const startRow = sheet.hasDetectedHeader ? 1 : 0;
    const { ilpnIdx, pltIdx } = detectIlpnAndPltColumns(sheet);

    for (let r = startRow; r < sheet.rows.length; r++) {
      const row = sheet.rows[r];
      if (!row) continue;
      const rawPos = (row[2]?.formatted || String(row[2]?.raw ?? '')).trim();
      if (!isC1Position(rawPos)) continue;
      recordC1RowIntoIndex(
        byPlt,
        byIlpn,
        rawPos,
        normalizeIlpnCode(row[ilpnIdx]),
        normalizePltCode(row[pltIdx])
      );
    }
  }

  if (Object.keys(byPlt).length === 0 && Object.keys(byIlpn).length === 0) {
    return undefined;
  }
  return { byPlt, byIlpn };
}

export function extractTransientData(
  sheet: ParsedSheetData,
  criteria: CriteriaConfig
): TransientExtractionResult {
  const posIdx = colLetterToIndex(criteria.positionColLetter);
  const qtyIdx = colLetterToIndex(criteria.quantityColLetter);
  const dateIdx = colLetterToIndex(criteria.dateColLetter);

  const startRow = criteria.hasHeaderRow ? 1 : 0;
  const records: TransientRecord[] = [];
  const daysMap = new Map<string, { key: string; label: string; sortValue: number; isCalendarDate: boolean }>();
  const ignoredMap = new Map<string, { count: number; totalQty: number }>();

  let totalRowsEvaluated = 0;
  let ignoredRowCount = 0;
  let emptyPositionRowCount = 0;

  const { ilpnIdx, pltIdx } = detectIlpnAndPltColumns(sheet);
  const userIdx = detectUserColumn(sheet);
  const commodityIdx = colLetterToIndex('G');  // Coluna G = Commodities
  const departmentIdx = colLetterToIndex('K'); // Coluna K = Departamento

  const minQtyVal = criteria.minQty.trim() !== '' ? parseFlexibleNumber(criteria.minQty, false) : NaN;
  const maxQtyVal = criteria.maxQty.trim() !== '' ? parseFlexibleNumber(criteria.maxQty, false) : NaN;
  const textSearch = criteria.textFilter.trim().toUpperCase();

  for (let r = startRow; r < sheet.rows.length; r++) {
    const row = sheet.rows[r];
    if (!row || row.every((c) => (c?.formatted ?? '').trim() === '')) continue;

    totalRowsEvaluated++;
    const posCell = row[posIdx];
    const qtyCell = row[qtyIdx];
    const dateCell = row[dateIdx];
    const ilpnCell = row[ilpnIdx];
    const pltCell = row[pltIdx];

    const rawPos = (posCell?.formatted || String(posCell?.raw ?? '')).trim();
    const qty = parseFlexibleNumber(qtyCell?.raw ?? qtyCell?.formatted ?? 0, true);
    let ilpn =
      normalizeIlpnCode(ilpnCell) ??
      (ilpnIdx !== 4 ? normalizeIlpnCode(row[4]) : null) ??
      '';
    const finalPlt = normalizePltCode(pltCell) ?? undefined;
    const commodity = normalizeIlpnCode(row[commodityIdx]) ?? undefined;
    const department = normalizeIlpnCode(row[departmentIdx]) ?? undefined;
    const user = userIdx >= 0 ? normalizeUserCode(row[userIdx]) ?? undefined : undefined;

    if (!ilpn) {
      for (let c = 0; c < row.length; c++) {
        if (c === pltIdx) continue;
        const val = (row[c]?.formatted || String(row[c]?.raw ?? '')).trim();
        if (/^i?LPN/i.test(val)) {
          ilpn = val;
          break;
        }
      }
    }

    if (qty < 0) continue;

    if (criteria.positionMatchMode === 'empty_col_c') {
      if (rawPos !== '') {
        ignoredRowCount++;
        const key = rawPos.toUpperCase();
        const prev = ignoredMap.get(key) || { count: 0, totalQty: 0 };
        ignoredMap.set(key, { count: prev.count + 1, totalQty: prev.totalQty + qty });
        continue;
      }

      const qtyDisplay = (qtyCell?.formatted || String(qtyCell?.raw ?? '')).trim();
      const dateDisplay = (dateCell?.formatted || String(dateCell?.raw ?? '')).trim();
      if (!qtyDisplay && !dateDisplay) {
        emptyPositionRowCount++;
        continue;
      }

      if (criteria.excludeZeroQty && qty === 0) continue;
      if (!Number.isNaN(minQtyVal) && qty < minQtyVal) continue;
      if (!Number.isNaN(maxQtyVal) && qty > maxQtyVal) continue;

      const normalizedCode = 'COLUNA C VAZIA';
      if (textSearch && !normalizedCode.includes(textSearch)) {
        continue;
      }

      const dateInfo = parseFlexibleDate(dateCell);
      if (!daysMap.has(dateInfo.key)) {
        daysMap.set(dateInfo.key, dateInfo);
      }

      records.push({
        rowNumber: r + 1,
        rawPosition: 'Vazia',
        normalizedCode,
        family: 'SORTER',
        variation: 'Vazia',
        quantity: qty,
        dateKey: dateInfo.key,
        dateLabel: dateInfo.label,
        dateSortValue: dateInfo.sortValue,
        isCalendarDate: dateInfo.isCalendarDate,
        ilpn: ilpn || undefined,
        plt: finalPlt,
        commodity,
        department,
        user,
        rawRow: row,
      });
      continue;
    }

    if (!rawPos) {
      emptyPositionRowCount++;
      continue;
    }

    if (criteria.positionMatchMode === 'all_positions') {
      const normalizedCode = rawPos
        .toUpperCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/\s+/g, ' ')
        .trim()
        .slice(0, 48);
      if (
        !normalizedCode ||
        normalizedCode === 'TOTAL' ||
        normalizedCode === 'TOTAL GERAL' ||
        normalizedCode === 'SUBTOTAL'
      ) {
        ignoredRowCount++;
        continue;
      }

      if (criteria.excludeZeroQty && qty === 0) continue;
      if (!Number.isNaN(minQtyVal) && qty < minQtyVal) continue;
      if (!Number.isNaN(maxQtyVal) && qty > maxQtyVal) continue;
      if (
        textSearch &&
        !normalizedCode.includes(textSearch) &&
        !rawPos.toUpperCase().includes(textSearch)
      ) {
        continue;
      }

      const dateInfo = parseFlexibleDate(dateCell);
      if (!daysMap.has(dateInfo.key)) {
        daysMap.set(dateInfo.key, dateInfo);
      }

      records.push({
        rowNumber: r + 1,
        rawPosition: rawPos,
        normalizedCode,
        family: 'SORTER',
        variation: rawPos,
        quantity: qty,
        dateKey: dateInfo.key,
        dateLabel: dateInfo.label,
        dateSortValue: dateInfo.sortValue,
        isCalendarDate: dateInfo.isCalendarDate,
        ilpn: ilpn || undefined,
        plt: finalPlt,
        commodity,
        department,
        user,
        rawRow: row,
      });
      continue;
    }

    if (criteria.positionMatchMode === 'recebimento') {
      const classification = classifyRecebimentoPosition(rawPos);
      if (!classification) {
        ignoredRowCount++;
        const key = rawPos.toUpperCase();
        const prev = ignoredMap.get(key) || { count: 0, totalQty: 0 };
        ignoredMap.set(key, { count: prev.count + 1, totalQty: prev.totalQty + qty });
        continue;
      }

      if (criteria.excludeZeroQty && qty === 0) continue;
      if (!Number.isNaN(minQtyVal) && qty < minQtyVal) continue;
      if (!Number.isNaN(maxQtyVal) && qty > maxQtyVal) continue;
      if (
        textSearch &&
        !classification.normalizedCode.includes(textSearch) &&
        !rawPos.toUpperCase().includes(textSearch)
      ) {
        continue;
      }

      const dateInfo = parseFlexibleDate(dateCell);
      if (!daysMap.has(dateInfo.key)) {
        daysMap.set(dateInfo.key, dateInfo);
      }

      const allocatedCell = row[12];
      const allocatableCell = row[13];
      const allocatedQty = parseFlexibleNumber(
        allocatedCell?.raw ?? allocatedCell?.formatted ?? 0,
        true
      );
      const hasAllocatableCell = Boolean(
        allocatableCell &&
          (allocatableCell.raw !== null || allocatableCell.formatted.trim() !== '')
      );
      const allocatableQty = hasAllocatableCell
        ? parseFlexibleNumber(allocatableCell?.raw ?? allocatableCell?.formatted ?? 0, true)
        : Math.max(0, qty - allocatedQty);

      records.push({
        rowNumber: r + 1,
        rawPosition: rawPos,
        normalizedCode: classification.normalizedCode,
        family: classification.family,
        variation: classification.variation,
        quantity: qty,
        allocatedQty,
        allocatableQty,
        dateKey: dateInfo.key,
        dateLabel: dateInfo.label,
        dateSortValue: dateInfo.sortValue,
        isCalendarDate: dateInfo.isCalendarDate,
        ilpn: ilpn || undefined,
        plt: finalPlt,
        commodity,
        department,
        user,
        rawRow: row,
      });
      continue;
    }

    const classification = classifyTransientPosition(rawPos);

    if (!classification) {
      ignoredRowCount++;
      const key = rawPos.toUpperCase();
      const prev = ignoredMap.get(key) || { count: 0, totalQty: 0 };
      ignoredMap.set(key, { count: prev.count + 1, totalQty: prev.totalQty + qty });
      continue;
    }

    if (!criteria.enabledFamilies[classification.family]) {
      continue;
    }

    if (criteria.excludeZeroQty && qty === 0) continue;
    if (!Number.isNaN(minQtyVal) && qty < minQtyVal) continue;
    if (!Number.isNaN(maxQtyVal) && qty > maxQtyVal) continue;
    if (
      textSearch &&
      !classification.normalizedCode.includes(textSearch) &&
      !rawPos.toUpperCase().includes(textSearch)
    ) {
      continue;
    }

    const dateInfo = parseFlexibleDate(dateCell);
    if (!daysMap.has(dateInfo.key)) {
      daysMap.set(dateInfo.key, dateInfo);
    }

    records.push({
      rowNumber: r + 1,
      rawPosition: rawPos,
      normalizedCode: classification.normalizedCode,
      family: classification.family,
      variation: classification.variation,
      quantity: qty,
      dateKey: dateInfo.key,
      dateLabel: dateInfo.label,
      dateSortValue: dateInfo.sortValue,
      isCalendarDate: dateInfo.isCalendarDate,
      ilpn: ilpn || undefined,
      plt: finalPlt,
      commodity,
      department,
      user,
      rawRow: row,
    });
  }

  records.sort((a, b) => {
    if (a.dateSortValue !== b.dateSortValue) return a.dateSortValue - b.dateSortValue;
    const lblCmp = a.dateLabel.localeCompare(b.dateLabel, 'pt-BR');
    if (lblCmp !== 0) return lblCmp;
    return a.rowNumber - b.rowNumber;
  });

  const days = Array.from(daysMap.values()).sort((a, b) => {
    if (a.sortValue !== b.sortValue) return a.sortValue - b.sortValue;
    return a.label.localeCompare(b.label, 'pt-BR');
  });

  const ignoredPositions: IgnoredPositionSummary[] = Array.from(ignoredMap.entries())
    .map(([value, stats]) => ({ value, count: stats.count, totalQty: stats.totalQty }))
    .sort((a, b) => b.count - a.count);

  return {
    records,
    days,
    totalRowsEvaluated,
    ignoredPositions,
    ignoredRowCount,
    emptyPositionRowCount,
  };
}

export function extractDateParts(dateKey: string, dateLabel: string): {
  year: string | null;
  month: string | null;
  day: string | null;
} {
  const iso = dateKey.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (iso) {
    return { year: iso[1] ?? null, month: iso[2] ?? null, day: iso[3] ?? null };
  }
  const br = dateLabel.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (br) {
    return { year: br[3] ?? null, month: br[2] ?? null, day: br[1] ?? null };
  }
  return { year: null, month: null, day: null };
}

export function matchesGlobalDateFilter(
  dateKey: string,
  _dateLabel: string,
  filter: GlobalFilterState
): boolean {
  if (!filter.selectedDateKeys || filter.selectedDateKeys.length === 0) {
    return true;
  }
  return filter.selectedDateKeys.includes(dateKey);
}

export function matchesGlobalPositionFilter(
  rec: Pick<TransientRecord, 'family' | 'normalizedCode'>,
  positionFilter: string
): boolean {
  if (positionFilter === 'ALL') return true;
  if (positionFilter.startsWith('FAMILY:')) {
    return rec.family === positionFilter.slice(7);
  }
  if (positionFilter.startsWith('CODE:')) {
    return rec.normalizedCode === positionFilter.slice(5);
  }
  return true;
}

export function filterExtractionResult(
  ext: TransientExtractionResult,
  filter: GlobalFilterState
): TransientExtractionResult {
  const hasDateFilter = filter.selectedDateKeys && filter.selectedDateKeys.length > 0;
  const hasPosFilter = filter.position !== 'ALL';

  if (!hasDateFilter && !hasPosFilter) {
    return ext;
  }

  const records = ext.records.filter(
    (rec) =>
      matchesGlobalDateFilter(rec.dateKey, rec.dateLabel, filter) &&
      matchesGlobalPositionFilter(rec, filter.position)
  );

  // Days matching date filter (and containing matching records when position filter is active, or all matching dates)
  const dayKeySet = new Set(records.map((r) => r.dateKey));
  const days = ext.days.filter((d) => {
    if (!matchesGlobalDateFilter(d.key, d.label, filter)) return false;
    if (hasPosFilter) return dayKeySet.has(d.key);
    return true;
  });

  return {
    ...ext,
    records,
    days,
  };
}

export interface CustomExplorerGroupRow {
  groupKey: string;
  count: number;
  value: number;
  byCompareKey: Record<string, number>;
}

export function runCustomExplorerQuery(
  sheet: ParsedSheetData,
  hasHeaderRow: boolean,
  config: CustomExplorerConfig
): {
  groups: CustomExplorerGroupRow[];
  compareKeys: string[];
  totalValue: number;
  matchedRowCount: number;
} {
  const startRow = hasHeaderRow ? 1 : 0;
  const groupIdx = colLetterToIndex(config.groupByCol);
  const valIdx = colLetterToIndex(config.valueCol);
  const cmpIdx = config.compareCol ? colLetterToIndex(config.compareCol) : -1;

  const groupMap = new Map<
    string,
    { sum: number; count: number; min: number; max: number; byCompare: Record<string, { sum: number; count: number; min: number; max: number }> }
  >();
  const compareKeySet = new Set<string>();
  let matchedRowCount = 0;

  for (let r = startRow; r < sheet.rows.length; r++) {
    const row = sheet.rows[r];
    if (!row || row.every((c) => (c?.formatted ?? '').trim() === '')) continue;

    // Evaluate custom filter rules
    let passes = true;
    for (const rule of config.filters) {
      if (!rule.value.trim()) continue;
      const cIdx = colLetterToIndex(rule.colLetter);
      const cell = row[cIdx];
      const cellText = (cell?.formatted || String(cell?.raw ?? '')).trim();
      const targetText = rule.value.trim();

      if (rule.operator === 'contains') {
        if (!cellText.toUpperCase().includes(targetText.toUpperCase())) passes = false;
      } else if (rule.operator === 'equals') {
        if (cellText.toUpperCase() !== targetText.toUpperCase()) passes = false;
      } else if (rule.operator === 'not_equals') {
        if (cellText.toUpperCase() === targetText.toUpperCase()) passes = false;
      } else {
        const cellNum = parseFlexibleNumber(cell?.raw ?? cellText, false);
        const targetNum = parseFlexibleNumber(targetText, false);
        if (Number.isNaN(cellNum) || Number.isNaN(targetNum)) {
          passes = false;
        } else if (rule.operator === 'gt' && !(cellNum > targetNum)) passes = false;
        else if (rule.operator === 'gte' && !(cellNum >= targetNum)) passes = false;
        else if (rule.operator === 'lt' && !(cellNum < targetNum)) passes = false;
        else if (rule.operator === 'lte' && !(cellNum <= targetNum)) passes = false;
      }
      if (!passes) break;
    }

    if (!passes) continue;
    matchedRowCount++;

    const groupKey = (row[groupIdx]?.formatted || String(row[groupIdx]?.raw ?? '')).trim() || '(Vazio)';
    const numVal = parseFlexibleNumber(row[valIdx]?.raw ?? row[valIdx]?.formatted ?? 0, true);
    const cmpVal =
      cmpIdx >= 0
        ? (row[cmpIdx]?.formatted || String(row[cmpIdx]?.raw ?? '')).trim() || '(Vazio)'
        : '';

    if (cmpIdx >= 0 && cmpVal) compareKeySet.add(cmpVal);

    let bucket = groupMap.get(groupKey);
    if (!bucket) {
      bucket = { sum: 0, count: 0, min: numVal, max: numVal, byCompare: {} };
      groupMap.set(groupKey, bucket);
    }
    bucket.sum += numVal;
    bucket.count += 1;
    bucket.min = Math.min(bucket.min, numVal);
    bucket.max = Math.max(bucket.max, numVal);

    if (cmpIdx >= 0 && cmpVal) {
      const cmpBucket = bucket.byCompare[cmpVal] || { sum: 0, count: 0, min: numVal, max: numVal };
      cmpBucket.sum += numVal;
      cmpBucket.count += 1;
      cmpBucket.min = Math.min(cmpBucket.min, numVal);
      cmpBucket.max = Math.max(cmpBucket.max, numVal);
      bucket.byCompare[cmpVal] = cmpBucket;
    }
  }

  const pickAgg = (b: { sum: number; count: number; min: number; max: number }) => {
    if (config.aggregation === 'count') return b.count;
    if (config.aggregation === 'avg') return b.count > 0 ? b.sum / b.count : 0;
    if (config.aggregation === 'min') return b.min;
    if (config.aggregation === 'max') return b.max;
    return b.sum;
  };

  const compareKeys = Array.from(compareKeySet).sort((a, b) => a.localeCompare(b, 'pt-BR'));
  let totalValue = 0;

  const groups: CustomExplorerGroupRow[] = Array.from(groupMap.entries())
    .map(([groupKey, b]) => {
      const value = pickAgg(b);
      totalValue += value;
      const byCompareKey: Record<string, number> = {};
      for (const ck of compareKeys) {
        if (b.byCompare[ck]) {
          byCompareKey[ck] = pickAgg(b.byCompare[ck]);
        }
      }
      return { groupKey, count: b.count, value, byCompareKey };
    })
    .sort((a, b) => b.value - a.value);

  return { groups, compareKeys, totalValue, matchedRowCount };
}

export function formatPtBrNumber(value: number, decimals = 0): string {
  return new Intl.NumberFormat('pt-BR', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  }).format(value);
}

export function findBestInventorySheetIndex(
  sheets: ParsedSheetData[],
  criteria: CriteriaConfig
): number {
  if (sheets.length === 0) return 0;
  let bestIdx = -1;
  let bestRecordCount = 0;

  for (let i = 0; i < sheets.length; i++) {
    const s = sheets[i];
    if (!s || s.rowCount === 0) continue;
    const sheetCriteria: CriteriaConfig = {
      ...criteria,
      hasHeaderRow: s.hasDetectedHeader,
    };
    const ext = extractTransientData(s, sheetCriteria);
    if (ext.records.length > bestRecordCount) {
      bestRecordCount = ext.records.length;
      bestIdx = i;
    }
  }

  if (bestIdx >= 0) return bestIdx;
  const firstNonEmpty = sheets.findIndex((s) => s.rowCount > 0);
  return Math.max(0, firstNonEmpty);
}

export function findBestSorterSheetIndex(
  sheets: ParsedSheetData[],
  criteria: CriteriaConfig
): number {
  if (sheets.length === 0) return 0;
  let bestIdx = -1;
  let bestRecordCount = 0;

  for (let i = 0; i < sheets.length; i++) {
    const s = sheets[i];
    if (!s || s.rowCount === 0) continue;
    const sheetCriteria: CriteriaConfig = {
      ...criteria,
      positionMatchMode: 'empty_col_c',
      hasHeaderRow: s.hasDetectedHeader,
    };
    const ext = extractTransientData(s, sheetCriteria);
    if (ext.records.length > bestRecordCount) {
      bestRecordCount = ext.records.length;
      bestIdx = i;
    }
  }

  if (bestIdx >= 0) return bestIdx;
  const firstNonEmpty = sheets.findIndex((s) => s.rowCount > 0);
  return Math.max(0, firstNonEmpty);
}

export function detectDefaultSectorCriteria(
  sheet: ParsedSheetData | undefined,
  baseCriteria: CriteriaConfig
): CriteriaConfig {
  if (!sheet || sheet.rows.length === 0) {
    return {
      ...baseCriteria,
      positionMatchMode: 'all_positions',
      hasHeaderRow: true,
    };
  }

  const hasHeader = sheet.hasDetectedHeader;
  const cols = getSheetColumns(sheet, hasHeader, 1);

  const normalizeHdr = (h: string) =>
    h
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .trim();

  let posCol = '';
  let qtyCol = '';
  let dateCol = '';

  if (hasHeader) {
    for (const c of cols) {
      const h = normalizeHdr(c.header);
      if (!posCol && /(posi|enderec|local|setor|doca|box|status|etapa|tipo|fase|categoria|grupo|deposito)/.test(h)) {
        posCol = c.letter;
      }
      if (!qtyCol && /(qtd|quant|qty|peca|on.?hand|saldo|vol|unid|caixa|cx|itens|total)/.test(h)) {
        qtyCol = c.letter;
      }
      if (!dateCol && /(data|dt_|dt\b|date|dia|receb|exped|emiss|agend|previs)/.test(h)) {
        dateCol = c.letter;
      }
    }
  }

  const dataStart = hasHeader ? 1 : 0;
  const sampleLimit = Math.min(sheet.rows.length, dataStart + 25);

  if (!dateCol) {
    for (const c of cols) {
      let calCount = 0;
      for (let r = dataStart; r < sampleLimit; r++) {
        const cell = sheet.rows[r]?.[c.index];
        if (cell && parseFlexibleDate(cell).isCalendarDate) calCount++;
      }
      if (calCount >= 2 || (sampleLimit - dataStart === 1 && calCount === 1)) {
        dateCol = c.letter;
        break;
      }
    }
  }

  if (!qtyCol) {
    for (const c of cols) {
      if (c.letter === dateCol) continue;
      let numCount = 0;
      for (let r = dataStart; r < sampleLimit; r++) {
        const cell = sheet.rows[r]?.[c.index];
        if (!cell) continue;
        const parsed = parseFlexibleNumber(cell.raw ?? cell.formatted, false);
        if (!Number.isNaN(parsed)) numCount++;
      }
      if (numCount >= 2 || (sampleLimit - dataStart === 1 && numCount === 1)) {
        qtyCol = c.letter;
        break;
      }
    }
  }

  if (!posCol) {
    for (const c of cols) {
      if (c.letter === qtyCol || c.letter === dateCol) continue;
      let txtCount = 0;
      for (let r = dataStart; r < sampleLimit; r++) {
        const txt = (sheet.rows[r]?.[c.index]?.formatted || '').trim();
        if (txt && Number.isNaN(parseFlexibleNumber(txt, false))) txtCount++;
      }
      if (txtCount >= 1) {
        posCol = c.letter;
        break;
      }
    }
  }

  return {
    ...baseCriteria,
    positionColLetter: posCol || (cols[2]?.letter ?? cols[0]?.letter ?? 'C'),
    quantityColLetter: qtyCol || (cols[11]?.letter ?? cols[cols.length - 1]?.letter ?? 'L'),
    dateColLetter: dateCol || (cols[18]?.letter ?? cols[0]?.letter ?? 'S'),
    hasHeaderRow: hasHeader,
    positionMatchMode: 'all_positions',
  };
}

export function findBestSectorSheetIndex(
  sheets: ParsedSheetData[],
  baseCriteria: CriteriaConfig
): number {
  if (sheets.length === 0) return 0;
  let bestIdx = -1;
  let bestCount = 0;

  for (let i = 0; i < sheets.length; i++) {
    const s = sheets[i];
    if (!s || s.rowCount === 0) continue;
    const crit = detectDefaultSectorCriteria(s, baseCriteria);
    const ext = extractTransientData(s, crit);
    if (ext.records.length > bestCount) {
      bestCount = ext.records.length;
      bestIdx = i;
    }
  }

  if (bestIdx >= 0) return bestIdx;
  const firstNonEmpty = sheets.findIndex((s) => s.rowCount > 0);
  return Math.max(0, firstNonEmpty);
}

export function exportRowsToXlsx(filename: string, sheetName: string, rows: (string | number)[][]): void {
  void import('./executiveExcelEngine')
    .then(({ exportExecutiveMatrixToXlsx }) =>
      exportExecutiveMatrixToXlsx({
        filename,
        sheetName,
        rows,
      })
    )
    .catch((err) => {
      console.error('Erro ao exportar Excel executivo:', err);
      const ws = XLSX.utils.aoa_to_sheet(rows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
      XLSX.writeFile(wb, filename);
    });
}

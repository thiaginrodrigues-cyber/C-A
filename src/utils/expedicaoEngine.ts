import * as XLSX from 'xlsx';
import type {
  ExpedicaoCloudSummary,
  ExpedicaoCompactRow,
  ExpedicaoGroupTotals,
  ParsedCell,
  ParsedSheetData,
  SavedSnapshot,
} from '../types/warehouse';
import { colIndexToLetter, parseFlexibleDate, parseFlexibleNumber } from './excelParser';
import { formatIsoDatePtBr, getTodayIsoDate } from './snapshotStorage';

// Fixed EXPEDIÇÃO column mapping (0-based indices):
// Coluna B (1)  = OLPN
// Coluna C (2)  = SKU
// Coluna D (3)  = PLT (Pallet)
// Coluna G (6)  = Número da Onda
// Coluna J (9)  = Peças / Quantidade
// Coluna K (10) = Tipo da Ordem
// Data          = Detectada automaticamente na planilha
const COL_OLPN_IDX = 1;
const COL_SKU_IDX = 2;
const COL_PLT_IDX = 3;
const COL_ONDA_IDX = 6;
const COL_QTY_IDX = 9;
const COL_TIPO_ORDEM_IDX = 10;

const RESERVED_NON_DATE_COLS = new Set<number>([
  COL_OLPN_IDX,
  COL_SKU_IDX,
  COL_PLT_IDX,
  COL_ONDA_IDX,
  COL_QTY_IDX,
  COL_TIPO_ORDEM_IDX,
]);

export const EXPEDICAO_PENDING_DAYS_THRESHOLD = 5;

export const UNASSIGNED_PLT_LABEL = '(Sem PLT)';
export const UNASSIGNED_OLPN_LABEL = '(Sem OLPN)';
export const UNASSIGNED_SKU_LABEL = '(Sem SKU)';

export type ExpedicaoOrderGroup = 'cabide' | 'b2b_transferencia' | 'outros';

export function getExpedicaoOrderGroupLabel(group: ExpedicaoOrderGroup): string {
  if (group === 'cabide') return 'Cabide';
  if (group === 'b2b_transferencia') return 'B2B Transferência';
  return 'Outros';
}

function encodeGroupCode(group: ExpedicaoOrderGroup): string {
  if (group === 'cabide') return 'C';
  if (group === 'b2b_transferencia') return 'B';
  return 'O';
}

function decodeGroupCode(code: string | undefined): ExpedicaoOrderGroup {
  if (code === 'C') return 'cabide';
  if (code === 'B') return 'b2b_transferencia';
  return 'outros';
}

export function classifyExpedicaoOrderType(
  tipoOrdem: string | undefined | null
): ExpedicaoOrderGroup {
  if (!tipoOrdem) return 'outros';
  const norm = tipoOrdem
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, ' ')
    .trim();
  if (!norm) return 'outros';
  if (norm.includes('CABIDE') || norm.includes('GOH') || /\bCAB\b/.test(norm)) {
    return 'cabide';
  }
  if (norm.includes('B2B') || norm.includes('TRANSF')) {
    return 'b2b_transferencia';
  }
  return 'outros';
}

export function classifyExpedicaoOrderTypes(tiposOrdem: string[]): ExpedicaoOrderGroup {
  if (!tiposOrdem || tiposOrdem.length === 0) return 'outros';
  let hasCabide = false;
  let hasB2b = false;
  for (const t of tiposOrdem) {
    const g = classifyExpedicaoOrderType(t);
    if (g === 'cabide') hasCabide = true;
    else if (g === 'b2b_transferencia') hasB2b = true;
  }
  if (hasCabide && !hasB2b) return 'cabide';
  if (hasB2b && !hasCabide) return 'b2b_transferencia';
  if (hasCabide) return 'cabide';
  return 'outros';
}

function parseIsoUtcMs(iso: string | undefined | null): number | null {
  if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return null;
  const [y, m, d] = iso.split('-').map(Number);
  if (!y || !m || !d) return null;
  return Date.UTC(y, m - 1, d);
}

export function computeDaysDiff(refIso: string, dateIso: string): number | null {
  const refMs = parseIsoUtcMs(refIso);
  const dateMs = parseIsoUtcMs(dateIso);
  if (refMs === null || dateMs === null) return null;
  const diff = Math.floor((refMs - dateMs) / 86_400_000);
  return diff >= 0 ? diff : 0;
}

export interface ExpedicaoSkuNode {
  sku: string;
  isUnassigned: boolean;
  qty: number;
  rowCount: number;
  shareInOlpn: number;
}

export interface ExpedicaoOlpnNode {
  olpn: string;
  isUnassigned: boolean;
  totalPecas: number;
  uniqueSkus: number;
  rowCount: number;
  shareInPlt: number;
  skus: ExpedicaoSkuNode[];
}

export interface ExpedicaoPltNode {
  /** Unique key combining group + PLT (e.g. "cabide::PLT6792081") */
  nodeKey: string;
  plt: string;
  isUnassigned: boolean;
  ondas: string[];
  tiposOrdem: string[];
  dates: string[];
  oldestDateIso: string | null;
  dateLabel: string;
  daysOld: number | null;
  isPending: boolean;
  ondaLabel: string;
  tipoOrdemLabel: string;
  orderGroup: ExpedicaoOrderGroup;
  totalPecas: number;
  uniqueOlpns: number;
  uniqueSkus: number;
  rowCount: number;
  sharePecas: number;
  olpns: ExpedicaoOlpnNode[];
}

export interface ExpedicaoOlpnSummaryItem {
  /** Unique key combining group + OLPN */
  nodeKey: string;
  olpn: string;
  isUnassigned: boolean;
  plts: string[];
  ondas: string[];
  tiposOrdem: string[];
  dates: string[];
  oldestDateIso: string | null;
  dateLabel: string;
  daysOld: number | null;
  isPending: boolean;
  orderGroup: ExpedicaoOrderGroup;
  uniqueSkus: number;
  totalPecas: number;
  rowCount: number;
  sharePecas: number;
  skus: { sku: string; isUnassigned: boolean; qty: number; rowCount: number }[];
}

export interface ExpedicaoSkuSummaryItem {
  sku: string;
  isUnassigned: boolean;
  uniquePlts: number;
  uniqueOlpns: number;
  totalPecas: number;
  cabidePecas: number;
  b2bPecas: number;
  rowCount: number;
  sharePecas: number;
  plts: string[];
  olpns: string[];
}

export interface ExpedicaoPendingSummary {
  totalPecas: number;
  uniquePlts: number;
  uniqueOlpns: number;
  uniqueSkus: number;
  cabidePecas: number;
  cabidePlts: number;
  b2bPecas: number;
  b2bPlts: number;
  outrosPecas: number;
  outrosPlts: number;
}

export interface ExpedicaoAnalytics {
  totals: {
    totalPecas: number;
    uniqueOlpns: number;
    uniqueSkus: number;
    uniquePlts: number;
    totalRows: number;
  };
  groupTotals: {
    cabide: ExpedicaoGroupTotals;
    b2bTransferencia: ExpedicaoGroupTotals;
    outros: ExpedicaoGroupTotals;
  };
  pending: ExpedicaoPendingSummary;
  referenceDateIso: string;
  referenceDateLabel: string;
  dateColLetter?: string;
  headers: {
    olpn: string;
    sku: string;
    plt: string;
    qty: string;
    onda: string;
    tipoOrdem: string;
    date: string;
  };
  plts: ExpedicaoPltNode[];
  olpnList: ExpedicaoOlpnSummaryItem[];
  skuList: ExpedicaoSkuSummaryItem[];
  availableOndas: string[];
  availableTiposOrdem: string[];
  availableDates: { iso: string; label: string; daysOld: number | null; isPending: boolean }[];
  hasPltMeta: boolean;
  hasRowGroupSplit: boolean;
  hasDateData: boolean;
  rows: ExpedicaoCompactRow[];
  isDetailTruncated: boolean;
}

function getCellText(cell: ParsedCell | undefined): string {
  if (!cell) return '';
  if (typeof cell.formatted === 'string' && cell.formatted.trim() !== '') {
    return cell.formatted.trim();
  }
  if (cell.raw === null || cell.raw === undefined) return '';
  return String(cell.raw).trim();
}

function cleanExpedicaoCode(cell: ParsedCell | undefined): string {
  const raw = getCellText(cell)
    .replace(/[\t\r\n]+/g, ' ')
    .trim();
  if (!raw) return '';
  const upper = raw.toUpperCase();
  if (
    raw === '-' ||
    raw === '—' ||
    raw === '–' ||
    upper === 'N/A' ||
    upper === 'NA' ||
    upper === 'NULL' ||
    upper === 'UNDEFINED'
  ) {
    return '';
  }
  return raw;
}

function sanitizeTokenForPack(val: string): string {
  const clean = val.replace(/[\t\r\n]+/g, ' ').trim();
  if (clean === '=') return '=_';
  return clean;
}

function sanitizeMetaValue(val: string): string {
  return val.replace(/[\t\r\n|]+/g, ' ').trim();
}

function parseExpedicaoQty(cell: ParsedCell | undefined): number {
  if (!cell) return 0;
  if (typeof cell.raw === 'number' && Number.isFinite(cell.raw)) {
    return cell.raw;
  }
  const text = getCellText(cell);
  if (!text) return 0;
  const parsed = parseFlexibleNumber(cell.raw ?? text, false);
  return Number.isFinite(parsed) ? parsed : 0;
}

function isLikelyExpedicaoDateCell(
  cell: ParsedCell | undefined,
  allowUnformattedSerial = false
): string | null {
  if (!cell) return null;
  const txt = getCellText(cell);
  if (!txt) return null;
  if (typeof cell.raw === 'number' && !cell.numFmt && !/[/.-]/.test(txt)) {
    const isModernSerial = allowUnformattedSerial && cell.raw >= 40000 && cell.raw <= 55000;
    if (!isModernSerial) return null;
  }
  const parsed = parseFlexibleDate(cell);
  if (!parsed.isCalendarDate) return null;
  if (parsed.key < '2015-01-01' || parsed.key > '2035-12-31') return null;
  return parsed.key;
}

function detectExpedicaoHeaderRow(row: ParsedCell[] | undefined): boolean {
  if (!row || row.length === 0) return false;
  const b = getCellText(row[COL_OLPN_IDX]).toUpperCase();
  const c = getCellText(row[COL_SKU_IDX]).toUpperCase();
  const d = getCellText(row[COL_PLT_IDX]).toUpperCase();
  const g = getCellText(row[COL_ONDA_IDX]).toUpperCase();
  const j = getCellText(row[COL_QTY_IDX]).toUpperCase();
  const k = getCellText(row[COL_TIPO_ORDEM_IDX]).toUpperCase();

  const headerKeyword =
    /\b(OLPN|LPN|ILPN|SKU|ITEM|PRODUTO|MATERIAL|PLT|PALLET|PALETE|ONDA|WAVE|ORDEM|ORDER|TIPO|QTD|QTY|QUANT|PECA|PEÇA|UNID|VOLUME|SALDO|EXPED)\b/i;

  if (
    headerKeyword.test(b) ||
    headerKeyword.test(c) ||
    headerKeyword.test(d) ||
    headerKeyword.test(g) ||
    headerKeyword.test(j) ||
    headerKeyword.test(k)
  ) {
    return true;
  }

  if (j && Number.isNaN(parseFlexibleNumber(row[COL_QTY_IDX]?.raw ?? j, false))) {
    return true;
  }

  return false;
}

function detectExpedicaoDateColIndex(
  sheet: ParsedSheetData,
  hasHeader: boolean
): number | null {
  const rows = sheet.rows || [];
  const startIdx = hasHeader ? 1 : 0;
  const sampleEnd = Math.min(rows.length, startIdx + 300);
  if (sampleEnd <= startIdx) return null;

  const headerRow = hasHeader ? rows[0] : undefined;
  let maxCols = sheet.colCount || 0;
  for (let r = 0; r < Math.min(rows.length, 20); r++) {
    if (rows[r] && rows[r]!.length > maxCols) maxCols = rows[r]!.length;
  }

  let bestIdx: number | null = null;
  let bestScore = -1;

  for (let c = 0; c < maxCols; c++) {
    if (RESERVED_NON_DATE_COLS.has(c)) continue;

    const rawHeader = getCellText(headerRow?.[c]);
    const normHeader = rawHeader
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase();

    const headerIndicatesDate =
      /(DATA|DATE|\bDT\b|DT_|DTTM|CRIA|CREAT|EMISS|ATUALIZ|MODIF|HORA|PACK|EXPED|WAVE|ONDA)/.test(
        normHeader
      );

    let nonEmpty = 0;
    let validDates = 0;
    for (let r = startIdx; r < sampleEnd && nonEmpty < 100; r++) {
      const cell = rows[r]?.[c];
      if (!getCellText(cell)) continue;
      nonEmpty++;
      if (isLikelyExpedicaoDateCell(cell, headerIndicatesDate || c === 18)) {
        validDates++;
      }
    }

    if (nonEmpty === 0 || validDates === 0) continue;
    const ratio = validDates / nonEmpty;
    if (ratio < 0.35) continue;

    let score = ratio * 100;
    if (headerIndicatesDate) score += 40;
    if (/(CRIA|CREAT|EMISS|GERA|ORIG)/.test(normHeader)) score += 16;
    else if (/(DATA|DATE|DTTM|\bDT\b)/.test(normHeader)) score += 10;
    if (c === 18) score += 6; // Coluna S tie-breaker (padrão WMS)

    if (score > bestScore) {
      bestScore = score;
      bestIdx = c;
    }
  }

  return bestIdx;
}

export function packExpedicaoRows(rows: ExpedicaoCompactRow[], v2Grouped = true): string {
  if (rows.length === 0) return '';

  if (!v2Grouped) {
    const sorted = [...rows].sort((a, b) => {
      if (a.plt !== b.plt) return a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true });
      if (a.olpn !== b.olpn) return a.olpn.localeCompare(b.olpn, 'pt-BR', { numeric: true });
      return a.sku.localeCompare(b.sku, 'pt-BR', { numeric: true });
    });

    const lines: string[] = [];
    let prevPlt: string | null = null;
    let prevOlpn: string | null = null;

    for (const r of sorted) {
      const pltTok = sanitizeTokenForPack(r.plt);
      const olpnTok = sanitizeTokenForPack(r.olpn);
      const skuTok = sanitizeTokenForPack(r.sku);

      const outPlt = prevPlt !== null && pltTok === prevPlt ? '=' : pltTok;
      const outOlpn =
        prevPlt !== null && pltTok === prevPlt && prevOlpn !== null && olpnTok === prevOlpn
          ? '='
          : olpnTok;

      prevPlt = pltTok;
      prevOlpn = olpnTok;

      const qtyRounded = Number.isFinite(r.qty) ? Number(r.qty.toFixed(4)) : 0;
      const cnt = r.rowCount > 1 ? `\t${r.rowCount}` : '';
      lines.push(`${outPlt}\t${outOlpn}\t${skuTok}\t${qtyRounded}${cnt}`);
    }
    return lines.join('\n');
  }

  // v2_grouped: GROUP\tPLT\tOLPN\tSKU\tQTY[\tROWS]
  const sorted = [...rows].sort((a, b) => {
    const ga = encodeGroupCode(a.orderGroup || 'outros');
    const gb = encodeGroupCode(b.orderGroup || 'outros');
    if (ga !== gb) return ga.localeCompare(gb);
    if (a.plt !== b.plt) return a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true });
    if (a.olpn !== b.olpn) return a.olpn.localeCompare(b.olpn, 'pt-BR', { numeric: true });
    return a.sku.localeCompare(b.sku, 'pt-BR', { numeric: true });
  });

  const lines: string[] = [];
  let prevGroup: string | null = null;
  let prevPlt: string | null = null;
  let prevOlpn: string | null = null;

  for (const r of sorted) {
    const grpTok = encodeGroupCode(r.orderGroup || 'outros');
    const pltTok = sanitizeTokenForPack(r.plt);
    const olpnTok = sanitizeTokenForPack(r.olpn);
    const skuTok = sanitizeTokenForPack(r.sku);

    const sameGroup = prevGroup !== null && grpTok === prevGroup;
    const samePlt = sameGroup && prevPlt !== null && pltTok === prevPlt;
    const sameOlpn = samePlt && prevOlpn !== null && olpnTok === prevOlpn;

    const outGrp = sameGroup ? '=' : grpTok;
    const outPlt = samePlt ? '=' : pltTok;
    const outOlpn = sameOlpn ? '=' : olpnTok;

    prevGroup = grpTok;
    prevPlt = pltTok;
    prevOlpn = olpnTok;

    const qtyRounded = Number.isFinite(r.qty) ? Number(r.qty.toFixed(4)) : 0;
    const cnt = r.rowCount > 1 ? `\t${r.rowCount}` : '';
    lines.push(`${outGrp}\t${outPlt}\t${outOlpn}\t${skuTok}\t${qtyRounded}${cnt}`);
  }

  return lines.join('\n');
}

export function unpackExpedicaoRows(
  packedRows: string | undefined,
  rowFormat?: 'v2_grouped'
): ExpedicaoCompactRow[] {
  if (!packedRows || typeof packedRows !== 'string') return [];
  const rows: ExpedicaoCompactRow[] = [];
  const lines = packedRows.split('\n');

  if (rowFormat === 'v2_grouped') {
    let prevGrp = 'O';
    let prevPlt = '';
    let prevOlpn = '';

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (!line) continue;
      const parts = line.split('\t');
      if (parts.length < 5) continue;
      const rawGrp = parts[0] ?? 'O';
      const rawPlt = parts[1] ?? '';
      const rawOlpn = parts[2] ?? '';
      const sku = parts[3] ?? '';
      const qty = Number(parts[4]);
      const rowCount = parts.length >= 6 ? Number(parts[5]) : 1;

      const grp = rawGrp === '=' ? prevGrp : rawGrp;
      const plt = rawPlt === '=' ? prevPlt : rawPlt;
      const olpn = rawOlpn === '=' ? prevOlpn : rawOlpn;
      prevGrp = grp;
      prevPlt = plt;
      prevOlpn = olpn;

      rows.push({
        orderGroup: decodeGroupCode(grp),
        plt,
        olpn,
        sku,
        qty: Number.isFinite(qty) ? qty : 0,
        rowCount: Number.isFinite(rowCount) && rowCount > 0 ? rowCount : 1,
      });
    }
    return rows;
  }

  let prevPlt = '';
  let prevOlpn = '';
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!line) continue;
    const parts = line.split('\t');
    if (parts.length < 4) continue;
    const rawPlt = parts[0] ?? '';
    const rawOlpn = parts[1] ?? '';
    const sku = parts[2] ?? '';
    const qty = Number(parts[3]);
    const rowCount = parts.length >= 5 ? Number(parts[4]) : 1;

    const plt = rawPlt === '=' ? prevPlt : rawPlt;
    const olpn = rawOlpn === '=' ? prevOlpn : rawOlpn;
    prevPlt = plt;
    prevOlpn = olpn;

    rows.push({
      plt,
      olpn,
      sku,
      qty: Number.isFinite(qty) ? qty : 0,
      rowCount: Number.isFinite(rowCount) && rowCount > 0 ? rowCount : 1,
    });
  }

  return rows;
}

function makeGroupPltKey(group: ExpedicaoOrderGroup, plt: string): string {
  return `${group}\u0000${plt}`;
}

interface PltMetaPackedEntry {
  group: ExpedicaoOrderGroup;
  plt: string;
  ondas: Set<string>;
  tiposOrdem: Set<string>;
  dates: Set<string>;
}

function packPltMetaMapV2(metaMap: Map<string, PltMetaPackedEntry>): string {
  const entries = Array.from(metaMap.values()).sort((a, b) => {
    const ga = encodeGroupCode(a.group);
    const gb = encodeGroupCode(b.group);
    if (ga !== gb) return ga.localeCompare(gb);
    return a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true });
  });
  const lines: string[] = [];
  for (const item of entries) {
    const ondas = Array.from(item.ondas)
      .map(sanitizeMetaValue)
      .filter(Boolean)
      .sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true }));
    const tipos = Array.from(item.tiposOrdem)
      .map(sanitizeMetaValue)
      .filter(Boolean)
      .sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true }));
    const dates = Array.from(item.dates)
      .map(sanitizeMetaValue)
      .filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d))
      .sort();
    if (ondas.length === 0 && tipos.length === 0 && dates.length === 0) continue;
    const datePart = dates.length > 0 ? `\t${dates.join('|')}` : '';
    lines.push(
      `${encodeGroupCode(item.group)}\t${sanitizeTokenForPack(item.plt)}\t${ondas.join('|')}\t${tipos.join('|')}${datePart}`
    );
  }
  return lines.join('\n');
}

function unpackPltMetaMap(
  pltMetaPacked: string | undefined,
  rowFormat?: 'v2_grouped'
): Map<string, { ondas: string[]; tiposOrdem: string[]; dates: string[] }> {
  const map = new Map<string, { ondas: string[]; tiposOrdem: string[]; dates: string[] }>();
  if (!pltMetaPacked || typeof pltMetaPacked !== 'string') return map;
  const lines = pltMetaPacked.split('\n');

  if (rowFormat === 'v2_grouped') {
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (!line) continue;
      const parts = line.split('\t');
      if (parts.length < 4) continue;
      const group = decodeGroupCode(parts[0]);
      const plt = parts[1] ?? '';
      const ondas = (parts[2] || '')
        .split('|')
        .map((v) => v.trim())
        .filter(Boolean);
      const tiposOrdem = (parts[3] || '')
        .split('|')
        .map((v) => v.trim())
        .filter(Boolean);
      const dates = (parts[4] || '')
        .split('|')
        .map((v) => v.trim())
        .filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d))
        .sort();
      map.set(makeGroupPltKey(group, plt), { ondas, tiposOrdem, dates });
    }
    return map;
  }

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!line) continue;
    const parts = line.split('\t');
    const plt = parts[0] ?? '';
    const ondas = (parts[1] || '')
      .split('|')
      .map((v) => v.trim())
      .filter(Boolean);
    const tiposOrdem = (parts[2] || '')
      .split('|')
      .map((v) => v.trim())
      .filter(Boolean);
    const dates = (parts[3] || '')
      .split('|')
      .map((v) => v.trim())
      .filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d))
      .sort();
    map.set(plt, { ondas, tiposOrdem, dates });
  }
  return map;
}

export function extractExpedicaoFromSheet(sheet: ParsedSheetData): ExpedicaoCloudSummary {
  const rows = sheet?.rows || [];
  const firstRow = rows[0];
  const hasHeader = sheet.hasDetectedHeader || detectExpedicaoHeaderRow(firstRow);
  const startIdx = hasHeader ? 1 : 0;

  const dateColIdx = detectExpedicaoDateColIndex(sheet, hasHeader);
  const dateColLetter = dateColIdx !== null ? colIndexToLetter(dateColIdx) : undefined;

  const headers = {
    olpn: (hasHeader && getCellText(firstRow?.[COL_OLPN_IDX])) || 'OLPN',
    sku: (hasHeader && getCellText(firstRow?.[COL_SKU_IDX])) || 'SKU',
    plt: (hasHeader && getCellText(firstRow?.[COL_PLT_IDX])) || 'PLT',
    qty: (hasHeader && getCellText(firstRow?.[COL_QTY_IDX])) || 'Peças',
    onda: (hasHeader && getCellText(firstRow?.[COL_ONDA_IDX])) || 'Onda',
    tipoOrdem: (hasHeader && getCellText(firstRow?.[COL_TIPO_ORDEM_IDX])) || 'Tipo da Ordem',
    date:
      (dateColIdx !== null && hasHeader && getCellText(firstRow?.[dateColIdx])) ||
      (dateColLetter ? `Data (Col. ${dateColLetter})` : 'Data'),
  };

  const olpnSet = new Set<string>();
  const skuSet = new Set<string>();
  const pltSet = new Set<string>();
  const aggMap = new Map<string, ExpedicaoCompactRow>();
  const pltMetaMap = new Map<string, PltMetaPackedEntry>();

  const createGroupAcc = () => ({
    totalPecas: 0,
    totalRows: 0,
    olpnSet: new Set<string>(),
    skuSet: new Set<string>(),
    pltSet: new Set<string>(),
  });
  const groupAccs: Record<ExpedicaoOrderGroup, ReturnType<typeof createGroupAcc>> = {
    cabide: createGroupAcc(),
    b2b_transferencia: createGroupAcc(),
    outros: createGroupAcc(),
  };

  let totalPecas = 0;
  let totalRows = 0;
  let maxDateIso: string | null = null;

  for (let i = startIdx; i < rows.length; i++) {
    const row = rows[i];
    if (!row || row.length === 0) continue;

    const olpn = cleanExpedicaoCode(row[COL_OLPN_IDX]);
    const sku = cleanExpedicaoCode(row[COL_SKU_IDX]);
    const plt = cleanExpedicaoCode(row[COL_PLT_IDX]);
    const onda = cleanExpedicaoCode(row[COL_ONDA_IDX]);
    const tipoOrdem = cleanExpedicaoCode(row[COL_TIPO_ORDEM_IDX]);
    const qtyCell = row[COL_QTY_IDX];
    const qtyText = getCellText(qtyCell);
    const qty = parseExpedicaoQty(qtyCell);
    const dateIso =
      dateColIdx !== null ? isLikelyExpedicaoDateCell(row[dateColIdx], true) : null;

    if (!olpn && !sku && !plt && !qtyText) continue;

    totalRows += 1;
    totalPecas += qty;

    if (olpn) olpnSet.add(olpn);
    if (sku) skuSet.add(sku);
    if (plt) pltSet.add(plt);

    if (dateIso && (maxDateIso === null || dateIso > maxDateIso)) {
      maxDateIso = dateIso;
    }

    const rowGroup = classifyExpedicaoOrderType(tipoOrdem);
    const gAcc = groupAccs[rowGroup];
    gAcc.totalRows += 1;
    gAcc.totalPecas += qty;
    if (olpn) gAcc.olpnSet.add(olpn);
    if (sku) gAcc.skuSet.add(sku);
    if (plt) gAcc.pltSet.add(plt);

    if (onda || tipoOrdem || dateIso) {
      const metaKey = makeGroupPltKey(rowGroup, plt);
      let meta = pltMetaMap.get(metaKey);
      if (!meta) {
        meta = {
          group: rowGroup,
          plt,
          ondas: new Set(),
          tiposOrdem: new Set(),
          dates: new Set(),
        };
        pltMetaMap.set(metaKey, meta);
      }
      if (onda) meta.ondas.add(onda);
      if (tipoOrdem) meta.tiposOrdem.add(tipoOrdem);
      if (dateIso) meta.dates.add(dateIso);
    }

    const key = `${rowGroup}\u0000${plt}\u0000${olpn}\u0000${sku}`;
    const existing = aggMap.get(key);
    if (existing) {
      existing.qty += qty;
      existing.rowCount += 1;
    } else {
      aggMap.set(key, {
        orderGroup: rowGroup,
        plt,
        olpn,
        sku,
        qty,
        rowCount: 1,
      });
    }
  }

  const toGroupTotals = (acc: ReturnType<typeof createGroupAcc>): ExpedicaoGroupTotals => ({
    totalPecas: Number(acc.totalPecas.toFixed(4)),
    uniqueOlpns: acc.olpnSet.size,
    uniqueSkus: acc.skuSet.size,
    uniquePlts: acc.pltSet.size,
    totalRows: acc.totalRows,
  });

  const outrosTotals = toGroupTotals(groupAccs.outros);

  return {
    totalPecas: Number(totalPecas.toFixed(4)),
    uniqueOlpns: olpnSet.size,
    uniqueSkus: skuSet.size,
    uniquePlts: pltSet.size,
    totalRows,
    rowFormat: 'v2_grouped',
    packedRows: packExpedicaoRows(Array.from(aggMap.values()), true),
    pltMetaPacked: packPltMetaMapV2(pltMetaMap),
    ...(maxDateIso ? { maxDateIso } : {}),
    ...(dateColLetter ? { dateColLetter } : {}),
    byOrderGroup: {
      cabide: toGroupTotals(groupAccs.cabide),
      b2bTransferencia: toGroupTotals(groupAccs.b2b_transferencia),
      ...(outrosTotals.totalRows > 0 ? { outros: outrosTotals } : {}),
    },
    headers,
  };
}

export function findBestExpedicaoSheetIndex(sheets: ParsedSheetData[]): number {
  let bestIdx = 0;
  let bestScore = -1;

  for (let i = 0; i < sheets.length; i++) {
    const sheet = sheets[i];
    if (!sheet || !sheet.rows || sheet.rows.length === 0) continue;

    let sampleScore = 0;
    const limit = Math.min(sheet.rows.length, 60);
    const startIdx = sheet.hasDetectedHeader || detectExpedicaoHeaderRow(sheet.rows[0]) ? 1 : 0;

    for (let r = startIdx; r < limit; r++) {
      const row = sheet.rows[r];
      if (!row) continue;
      if (cleanExpedicaoCode(row[COL_OLPN_IDX])) sampleScore += 2;
      if (cleanExpedicaoCode(row[COL_SKU_IDX])) sampleScore += 2;
      if (cleanExpedicaoCode(row[COL_PLT_IDX])) sampleScore += 2;
      if (parseExpedicaoQty(row[COL_QTY_IDX]) > 0) sampleScore += 3;
    }

    const totalScore = sampleScore * 100 + Math.min(sheet.rowCount, 50000);
    if (totalScore > bestScore) {
      bestScore = totalScore;
      bestIdx = i;
    }
  }

  return bestIdx;
}

export function trimExpedicaoSummaryToCharLimit(
  summary: ExpedicaoCloudSummary,
  maxPackedChars: number
): ExpedicaoCloudSummary {
  if (!summary.packedRows || summary.packedRows.length <= maxPackedChars) {
    return summary;
  }
  if (maxPackedChars <= 0) {
    return { ...summary, packedRows: '' };
  }

  const isV2 = summary.rowFormat === 'v2_grouped';
  const rows = unpackExpedicaoRows(summary.packedRows, summary.rowFormat);

  const sliceTotals = new Map<string, number>();
  const bySlice = new Map<string, ExpedicaoCompactRow[]>();
  for (const r of rows) {
    const sliceKey = isV2 ? makeGroupPltKey(r.orderGroup || 'outros', r.plt) : r.plt;
    sliceTotals.set(sliceKey, (sliceTotals.get(sliceKey) || 0) + r.qty);
    let arr = bySlice.get(sliceKey);
    if (!arr) {
      arr = [];
      bySlice.set(sliceKey, arr);
    }
    arr.push(r);
  }

  const orderedSlices = Array.from(bySlice.keys()).sort(
    (a, b) => (sliceTotals.get(b) || 0) - (sliceTotals.get(a) || 0)
  );

  const kept: ExpedicaoCompactRow[] = [];
  const keptSliceKeys = new Set<string>();
  let approxChars = 0;
  for (const sliceKey of orderedSlices) {
    const group = bySlice.get(sliceKey) || [];
    const groupEst = group.reduce(
      (acc, r) => acc + r.sku.length + r.olpn.length + 16,
      sliceKey.length + 6
    );
    if (approxChars + groupEst > maxPackedChars && kept.length > 0) {
      continue;
    }
    kept.push(...group);
    keptSliceKeys.add(sliceKey);
    approxChars += groupEst;
    if (approxChars >= maxPackedChars) break;
  }

  let packed = packExpedicaoRows(kept, isV2);
  if (packed.length > maxPackedChars) {
    const cut = packed.lastIndexOf('\n', maxPackedChars);
    packed = cut > 0 ? packed.slice(0, cut) : '';
  }

  let nextPltMetaPacked = summary.pltMetaPacked;
  if (typeof summary.pltMetaPacked === 'string' && summary.pltMetaPacked.length > 0) {
    const metaMap = unpackPltMetaMap(summary.pltMetaPacked, summary.rowFormat);
    if (isV2) {
      const filteredMeta = new Map<string, PltMetaPackedEntry>();
      for (const sliceKey of keptSliceKeys) {
        const m = metaMap.get(sliceKey);
        if (m) {
          const sepIdx = sliceKey.indexOf('\u0000');
          const grp = (sepIdx >= 0 ? sliceKey.slice(0, sepIdx) : 'outros') as ExpedicaoOrderGroup;
          const plt = sepIdx >= 0 ? sliceKey.slice(sepIdx + 1) : sliceKey;
          filteredMeta.set(sliceKey, {
            group: grp,
            plt,
            ondas: new Set(m.ondas),
            tiposOrdem: new Set(m.tiposOrdem),
            dates: new Set(m.dates),
          });
        }
      }
      nextPltMetaPacked = packPltMetaMapV2(filteredMeta);
    } else {
      const keptLines: string[] = [];
      for (const line of summary.pltMetaPacked.split('\n')) {
        if (!line) continue;
        const plt = line.split('\t')[0] ?? '';
        if (keptSliceKeys.has(plt)) keptLines.push(line);
      }
      nextPltMetaPacked = keptLines.join('\n');
    }
  }

  return {
    ...summary,
    packedRows: packed,
    ...(nextPltMetaPacked !== undefined ? { pltMetaPacked: nextPltMetaPacked } : {}),
  };
}

export function getExpedicaoSummaryFromSnapshot(
  snapshot: SavedSnapshot | null | undefined
): ExpedicaoCloudSummary | null {
  if (!snapshot) return null;
  if (
    snapshot.expedicaoData?.rowFormat === 'v2_grouped' &&
    snapshot.expedicaoData.maxDateIso
  ) {
    return snapshot.expedicaoData;
  }
  const sheet =
    snapshot.workbook?.sheets?.[snapshot.selectedSheetIndex] ||
    snapshot.workbook?.sheets?.[0];
  if (sheet && !sheet.isCloudCompact && sheet.rows && sheet.rows.length > 0 && sheet.colCount >= 10) {
    const extracted = extractExpedicaoFromSheet(sheet);
    if (extracted.totalRows > 0) return extracted;
  }
  if (snapshot.expedicaoData) return snapshot.expedicaoData;
  return null;
}

function formatDateRangeLabel(dates: string[]): string {
  if (dates.length === 0) return '';
  if (dates.length === 1) return formatIsoDatePtBr(dates[0]!);
  return `${formatIsoDatePtBr(dates[0]!)} — ${formatIsoDatePtBr(dates[dates.length - 1]!)}`;
}

export function buildExpedicaoAnalytics(
  summary: ExpedicaoCloudSummary,
  reportDateIso?: string
): ExpedicaoAnalytics {
  const isV2 = summary.rowFormat === 'v2_grouped';
  const rows = unpackExpedicaoRows(summary.packedRows, summary.rowFormat);
  const pltMetaMap = unpackPltMetaMap(summary.pltMetaPacked, summary.rowFormat);
  const hasPltMeta = summary.pltMetaPacked !== undefined;

  const allOndasSet = new Set<string>();
  const allTiposSet = new Set<string>();
  const allDatesSet = new Set<string>();
  let detectedMaxDateIso: string | null = summary.maxDateIso || null;

  for (const m of pltMetaMap.values()) {
    for (const o of m.ondas) allOndasSet.add(o);
    for (const t of m.tiposOrdem) allTiposSet.add(t);
    for (const d of m.dates) {
      allDatesSet.add(d);
      if (detectedMaxDateIso === null || d > detectedMaxDateIso) {
        detectedMaxDateIso = d;
      }
    }
  }

  const hasDateData = allDatesSet.size > 0 || Boolean(summary.maxDateIso);

  // Reference date: use max(reportDateIso, detectedMaxDateIso) or today
  const validReportIso =
    reportDateIso && /^\d{4}-\d{2}-\d{2}$/.test(reportDateIso) ? reportDateIso : null;
  let referenceDateIso = validReportIso || detectedMaxDateIso || getTodayIsoDate();
  if (validReportIso && detectedMaxDateIso && detectedMaxDateIso > validReportIso) {
    referenceDateIso = detectedMaxDateIso;
  }
  const referenceDateLabel = formatIsoDatePtBr(referenceDateIso);

  interface AccSku {
    sku: string;
    isUnassigned: boolean;
    qty: number;
    rowCount: number;
  }
  interface AccOlpn {
    olpn: string;
    isUnassigned: boolean;
    totalPecas: number;
    rowCount: number;
    skuSet: Set<string>;
    skuMap: Map<string, AccSku>;
  }
  interface AccPlt {
    nodeKey: string;
    orderGroup: ExpedicaoOrderGroup;
    plt: string;
    rawPltKey: string;
    isUnassigned: boolean;
    totalPecas: number;
    rowCount: number;
    olpnSet: Set<string>;
    skuSet: Set<string>;
    olpnMap: Map<string, AccOlpn>;
  }

  const pltMap = new Map<string, AccPlt>();

  const flatOlpnMap = new Map<
    string,
    {
      nodeKey: string;
      orderGroup: ExpedicaoOrderGroup;
      olpn: string;
      isUnassigned: boolean;
      pltSet: Set<string>;
      rawPltKeys: Set<string>;
      skuSet: Set<string>;
      totalPecas: number;
      rowCount: number;
      skuMap: Map<string, { sku: string; isUnassigned: boolean; qty: number; rowCount: number }>;
    }
  >();

  const flatSkuMap = new Map<
    string,
    {
      sku: string;
      isUnassigned: boolean;
      pltSet: Set<string>;
      olpnSet: Set<string>;
      totalPecas: number;
      cabidePecas: number;
      b2bPecas: number;
      rowCount: number;
    }
  >();

  const derivedGroupAccs: Record<
    ExpedicaoOrderGroup,
    {
      totalPecas: number;
      totalRows: number;
      olpnSet: Set<string>;
      skuSet: Set<string>;
      pltSet: Set<string>;
    }
  > = {
    cabide: { totalPecas: 0, totalRows: 0, olpnSet: new Set(), skuSet: new Set(), pltSet: new Set() },
    b2b_transferencia: {
      totalPecas: 0,
      totalRows: 0,
      olpnSet: new Set(),
      skuSet: new Set(),
      pltSet: new Set(),
    },
    outros: { totalPecas: 0, totalRows: 0, olpnSet: new Set(), skuSet: new Set(), pltSet: new Set() },
  };

  let unpackedPecas = 0;

  for (const r of rows) {
    const qty = Number.isFinite(r.qty) ? r.qty : 0;
    const rc = Number.isFinite(r.rowCount) && r.rowCount > 0 ? r.rowCount : 1;
    unpackedPecas += qty;

    const pltDisplay = r.plt || UNASSIGNED_PLT_LABEL;
    const pltUnassigned = !r.plt;
    const olpnDisplay = r.olpn || UNASSIGNED_OLPN_LABEL;
    const olpnUnassigned = !r.olpn;
    const skuDisplay = r.sku || UNASSIGNED_SKU_LABEL;
    const skuUnassigned = !r.sku;

    const rowGroup: ExpedicaoOrderGroup = isV2
      ? r.orderGroup || 'outros'
      : classifyExpedicaoOrderTypes(pltMetaMap.get(r.plt)?.tiposOrdem || []);

    const dg = derivedGroupAccs[rowGroup];
    dg.totalPecas += qty;
    dg.totalRows += rc;
    if (!olpnUnassigned) dg.olpnSet.add(r.olpn);
    if (!skuUnassigned) dg.skuSet.add(r.sku);
    if (!pltUnassigned) dg.pltSet.add(r.plt);

    const pltNodeKey = `${rowGroup}::${pltDisplay}`;
    let pltNode = pltMap.get(pltNodeKey);
    if (!pltNode) {
      pltNode = {
        nodeKey: pltNodeKey,
        orderGroup: rowGroup,
        plt: pltDisplay,
        rawPltKey: r.plt,
        isUnassigned: pltUnassigned,
        totalPecas: 0,
        rowCount: 0,
        olpnSet: new Set(),
        skuSet: new Set(),
        olpnMap: new Map(),
      };
      pltMap.set(pltNodeKey, pltNode);
    }
    pltNode.totalPecas += qty;
    pltNode.rowCount += rc;
    if (!olpnUnassigned) pltNode.olpnSet.add(r.olpn);
    if (!skuUnassigned) pltNode.skuSet.add(r.sku);

    let olpnNode = pltNode.olpnMap.get(olpnDisplay);
    if (!olpnNode) {
      olpnNode = {
        olpn: olpnDisplay,
        isUnassigned: olpnUnassigned,
        totalPecas: 0,
        rowCount: 0,
        skuSet: new Set(),
        skuMap: new Map(),
      };
      pltNode.olpnMap.set(olpnDisplay, olpnNode);
    }
    olpnNode.totalPecas += qty;
    olpnNode.rowCount += rc;
    if (!skuUnassigned) olpnNode.skuSet.add(r.sku);

    let skuNode = olpnNode.skuMap.get(skuDisplay);
    if (!skuNode) {
      skuNode = {
        sku: skuDisplay,
        isUnassigned: skuUnassigned,
        qty: 0,
        rowCount: 0,
      };
      olpnNode.skuMap.set(skuDisplay, skuNode);
    }
    skuNode.qty += qty;
    skuNode.rowCount += rc;

    const olpnNodeKey = `${rowGroup}::${olpnDisplay}`;
    let fOlpn = flatOlpnMap.get(olpnNodeKey);
    if (!fOlpn) {
      fOlpn = {
        nodeKey: olpnNodeKey,
        orderGroup: rowGroup,
        olpn: olpnDisplay,
        isUnassigned: olpnUnassigned,
        pltSet: new Set(),
        rawPltKeys: new Set(),
        skuSet: new Set(),
        totalPecas: 0,
        rowCount: 0,
        skuMap: new Map(),
      };
      flatOlpnMap.set(olpnNodeKey, fOlpn);
    }
    fOlpn.totalPecas += qty;
    fOlpn.rowCount += rc;
    fOlpn.rawPltKeys.add(r.plt);
    if (!pltUnassigned) fOlpn.pltSet.add(r.plt);
    if (!skuUnassigned) fOlpn.skuSet.add(r.sku);
    let fOlpnSku = fOlpn.skuMap.get(skuDisplay);
    if (!fOlpnSku) {
      fOlpnSku = { sku: skuDisplay, isUnassigned: skuUnassigned, qty: 0, rowCount: 0 };
      fOlpn.skuMap.set(skuDisplay, fOlpnSku);
    }
    fOlpnSku.qty += qty;
    fOlpnSku.rowCount += rc;

    let fSku = flatSkuMap.get(skuDisplay);
    if (!fSku) {
      fSku = {
        sku: skuDisplay,
        isUnassigned: skuUnassigned,
        pltSet: new Set(),
        olpnSet: new Set(),
        totalPecas: 0,
        cabidePecas: 0,
        b2bPecas: 0,
        rowCount: 0,
      };
      flatSkuMap.set(skuDisplay, fSku);
    }
    fSku.totalPecas += qty;
    if (rowGroup === 'cabide') fSku.cabidePecas += qty;
    else if (rowGroup === 'b2b_transferencia') fSku.b2bPecas += qty;
    fSku.rowCount += rc;
    if (!pltUnassigned) fSku.pltSet.add(r.plt);
    if (!olpnUnassigned) fSku.olpnSet.add(r.olpn);
  }

  const grandTotal = summary.totalPecas;

  const lookupPltMeta = (group: ExpedicaoOrderGroup, rawPlt: string) =>
    isV2 ? pltMetaMap.get(makeGroupPltKey(group, rawPlt)) : pltMetaMap.get(rawPlt);

  const plts: ExpedicaoPltNode[] = Array.from(pltMap.values())
    .sort((a, b) => {
      if (a.isUnassigned !== b.isUnassigned) return a.isUnassigned ? 1 : -1;
      if (b.totalPecas !== a.totalPecas) return b.totalPecas - a.totalPecas;
      return a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true });
    })
    .map((p) => {
      const meta = lookupPltMeta(p.orderGroup, p.rawPltKey);
      const ondas = meta?.ondas || [];
      const tiposOrdem = meta?.tiposOrdem || [];
      const dates = meta?.dates || [];
      const oldestDateIso = dates.length > 0 ? dates[0]! : null;
      const daysOld = oldestDateIso ? computeDaysDiff(referenceDateIso, oldestDateIso) : null;
      const isPending = daysOld !== null && daysOld > EXPEDICAO_PENDING_DAYS_THRESHOLD;

      const olpns: ExpedicaoOlpnNode[] = Array.from(p.olpnMap.values())
        .sort((a, b) => {
          if (a.isUnassigned !== b.isUnassigned) return a.isUnassigned ? 1 : -1;
          if (b.totalPecas !== a.totalPecas) return b.totalPecas - a.totalPecas;
          return a.olpn.localeCompare(b.olpn, 'pt-BR', { numeric: true });
        })
        .map((o) => {
          const skus: ExpedicaoSkuNode[] = Array.from(o.skuMap.values())
            .sort((a, b) => {
              if (b.qty !== a.qty) return b.qty - a.qty;
              return a.sku.localeCompare(b.sku, 'pt-BR', { numeric: true });
            })
            .map((s) => ({
              sku: s.sku,
              isUnassigned: s.isUnassigned,
              qty: s.qty,
              rowCount: s.rowCount,
              shareInOlpn: o.totalPecas > 0 ? (s.qty / o.totalPecas) * 100 : 0,
            }));

          return {
            olpn: o.olpn,
            isUnassigned: o.isUnassigned,
            totalPecas: o.totalPecas,
            uniqueSkus: o.skuSet.size,
            rowCount: o.rowCount,
            shareInPlt: p.totalPecas > 0 ? (o.totalPecas / p.totalPecas) * 100 : 0,
            skus,
          };
        });

      return {
        nodeKey: p.nodeKey,
        plt: p.plt,
        isUnassigned: p.isUnassigned,
        ondas,
        tiposOrdem,
        dates,
        oldestDateIso,
        dateLabel: formatDateRangeLabel(dates),
        daysOld,
        isPending,
        ondaLabel: ondas.join(', '),
        tipoOrdemLabel: tiposOrdem.join(', '),
        orderGroup: p.orderGroup,
        totalPecas: p.totalPecas,
        uniqueOlpns: p.olpnSet.size,
        uniqueSkus: p.skuSet.size,
        rowCount: p.rowCount,
        sharePecas: grandTotal > 0 ? (p.totalPecas / grandTotal) * 100 : 0,
        olpns,
      };
    });

  // Compute Pending (> 5 dias) summary across all pending PLT slices
  const pendingPltSet = new Set<string>();
  const pendingOlpnSet = new Set<string>();
  const pendingSkuSet = new Set<string>();
  const pendingCabidePlts = new Set<string>();
  const pendingB2bPlts = new Set<string>();
  const pendingOutrosPlts = new Set<string>();
  let pendingTotalPecas = 0;
  let pendingCabidePecas = 0;
  let pendingB2bPecas = 0;
  let pendingOutrosPecas = 0;

  for (const p of plts) {
    if (!p.isPending) continue;
    pendingTotalPecas += p.totalPecas;
    if (!p.isUnassigned) pendingPltSet.add(p.plt);
    if (p.orderGroup === 'cabide') {
      pendingCabidePecas += p.totalPecas;
      if (!p.isUnassigned) pendingCabidePlts.add(p.plt);
    } else if (p.orderGroup === 'b2b_transferencia') {
      pendingB2bPecas += p.totalPecas;
      if (!p.isUnassigned) pendingB2bPlts.add(p.plt);
    } else {
      pendingOutrosPecas += p.totalPecas;
      if (!p.isUnassigned) pendingOutrosPlts.add(p.plt);
    }
    for (const o of p.olpns) {
      if (!o.isUnassigned) pendingOlpnSet.add(o.olpn);
      for (const s of o.skus) {
        if (!s.isUnassigned) pendingSkuSet.add(s.sku);
      }
    }
  }

  const pending: ExpedicaoPendingSummary = {
    totalPecas: Number(pendingTotalPecas.toFixed(4)),
    uniquePlts: pendingPltSet.size,
    uniqueOlpns: pendingOlpnSet.size,
    uniqueSkus: pendingSkuSet.size,
    cabidePecas: Number(pendingCabidePecas.toFixed(4)),
    cabidePlts: pendingCabidePlts.size,
    b2bPecas: Number(pendingB2bPecas.toFixed(4)),
    b2bPlts: pendingB2bPlts.size,
    outrosPecas: Number(pendingOutrosPecas.toFixed(4)),
    outrosPlts: pendingOutrosPlts.size,
  };

  const olpnList: ExpedicaoOlpnSummaryItem[] = Array.from(flatOlpnMap.values())
    .sort((a, b) => {
      if (a.isUnassigned !== b.isUnassigned) return a.isUnassigned ? 1 : -1;
      if (b.totalPecas !== a.totalPecas) return b.totalPecas - a.totalPecas;
      return a.olpn.localeCompare(b.olpn, 'pt-BR', { numeric: true });
    })
    .map((o) => {
      const ondaSet = new Set<string>();
      const tipoSet = new Set<string>();
      const dateSet = new Set<string>();
      for (const rawPlt of o.rawPltKeys) {
        const meta = lookupPltMeta(o.orderGroup, rawPlt);
        if (meta) {
          for (const v of meta.ondas) ondaSet.add(v);
          for (const v of meta.tiposOrdem) tipoSet.add(v);
          for (const d of meta.dates) dateSet.add(d);
        }
      }
      const tiposOrdem = Array.from(tipoSet).sort((a, b) =>
        a.localeCompare(b, 'pt-BR', { numeric: true })
      );
      const dates = Array.from(dateSet).sort();
      const oldestDateIso = dates.length > 0 ? dates[0]! : null;
      const daysOld = oldestDateIso ? computeDaysDiff(referenceDateIso, oldestDateIso) : null;
      const isPending = daysOld !== null && daysOld > EXPEDICAO_PENDING_DAYS_THRESHOLD;

      return {
        nodeKey: o.nodeKey,
        olpn: o.olpn,
        isUnassigned: o.isUnassigned,
        plts: Array.from(o.pltSet).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true })),
        ondas: Array.from(ondaSet).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true })),
        tiposOrdem,
        dates,
        oldestDateIso,
        dateLabel: formatDateRangeLabel(dates),
        daysOld,
        isPending,
        orderGroup: o.orderGroup,
        uniqueSkus: o.skuSet.size,
        totalPecas: o.totalPecas,
        rowCount: o.rowCount,
        sharePecas: grandTotal > 0 ? (o.totalPecas / grandTotal) * 100 : 0,
        skus: Array.from(o.skuMap.values()).sort((a, b) => b.qty - a.qty),
      };
    });

  const skuList: ExpedicaoSkuSummaryItem[] = Array.from(flatSkuMap.values())
    .sort((a, b) => {
      if (a.isUnassigned !== b.isUnassigned) return a.isUnassigned ? 1 : -1;
      if (b.totalPecas !== a.totalPecas) return b.totalPecas - a.totalPecas;
      return a.sku.localeCompare(b.sku, 'pt-BR', { numeric: true });
    })
    .map((s) => ({
      sku: s.sku,
      isUnassigned: s.isUnassigned,
      uniquePlts: s.pltSet.size,
      uniqueOlpns: s.olpnSet.size,
      totalPecas: s.totalPecas,
      cabidePecas: s.cabidePecas,
      b2bPecas: s.b2bPecas,
      rowCount: s.rowCount,
      sharePecas: grandTotal > 0 ? (s.totalPecas / grandTotal) * 100 : 0,
      plts: Array.from(s.pltSet).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true })),
      olpns: Array.from(s.olpnSet).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true })),
    }));

  const isDetailTruncated =
    summary.totalPecas > 0 && Math.abs(unpackedPecas - summary.totalPecas) > 0.5;

  const emptyGroupTotals = (): ExpedicaoGroupTotals => ({
    totalPecas: 0,
    uniqueOlpns: 0,
    uniqueSkus: 0,
    uniquePlts: 0,
    totalRows: 0,
  });

  const fromDerived = (g: ExpedicaoOrderGroup): ExpedicaoGroupTotals => ({
    totalPecas: Number(derivedGroupAccs[g].totalPecas.toFixed(4)),
    uniqueOlpns: derivedGroupAccs[g].olpnSet.size,
    uniqueSkus: derivedGroupAccs[g].skuSet.size,
    uniquePlts: derivedGroupAccs[g].pltSet.size,
    totalRows: derivedGroupAccs[g].totalRows,
  });

  const groupTotals = summary.byOrderGroup
    ? {
        cabide: summary.byOrderGroup.cabide || emptyGroupTotals(),
        b2bTransferencia: summary.byOrderGroup.b2bTransferencia || emptyGroupTotals(),
        outros: summary.byOrderGroup.outros || emptyGroupTotals(),
      }
    : {
        cabide: fromDerived('cabide'),
        b2bTransferencia: fromDerived('b2b_transferencia'),
        outros: fromDerived('outros'),
      };

  const availableDates = Array.from(allDatesSet)
    .sort()
    .map((iso) => {
      const daysOld = computeDaysDiff(referenceDateIso, iso);
      return {
        iso,
        label: formatIsoDatePtBr(iso),
        daysOld,
        isPending: daysOld !== null && daysOld > EXPEDICAO_PENDING_DAYS_THRESHOLD,
      };
    });

  return {
    totals: {
      totalPecas: summary.totalPecas,
      uniqueOlpns: summary.uniqueOlpns,
      uniqueSkus: summary.uniqueSkus,
      uniquePlts: summary.uniquePlts,
      totalRows: summary.totalRows,
    },
    groupTotals,
    pending,
    referenceDateIso,
    referenceDateLabel,
    dateColLetter: summary.dateColLetter,
    headers: {
      olpn: summary.headers?.olpn || 'OLPN',
      sku: summary.headers?.sku || 'SKU',
      plt: summary.headers?.plt || 'PLT',
      qty: summary.headers?.qty || 'Peças',
      onda: summary.headers?.onda || 'Onda',
      tipoOrdem: summary.headers?.tipoOrdem || 'Tipo da Ordem',
      date: summary.headers?.date || 'Data',
    },
    plts,
    olpnList,
    skuList,
    availableOndas: Array.from(allOndasSet).sort((a, b) =>
      a.localeCompare(b, 'pt-BR', { numeric: true })
    ),
    availableTiposOrdem: Array.from(allTiposSet).sort((a, b) =>
      a.localeCompare(b, 'pt-BR', { numeric: true })
    ),
    availableDates,
    hasPltMeta,
    hasRowGroupSplit: isV2,
    hasDateData,
    rows,
    isDetailTruncated,
  };
}

export function exportExpedicaoToExcel(
  summary: ExpedicaoCloudSummary,
  snapshotLabel: string,
  filterPlt?: string,
  filterGroup?: ExpedicaoOrderGroup,
  options?: { reportDateIso?: string; onlyPending?: boolean }
): void {
  const analytics = buildExpedicaoAnalytics(summary, options?.reportDateIso);
  const wb = XLSX.utils.book_new();
  const onlyPending = Boolean(options?.onlyPending);

  if (filterPlt) {
    const matchedNodes = analytics.plts.filter(
      (p) =>
        p.plt === filterPlt &&
        (!filterGroup || p.orderGroup === filterGroup) &&
        (!onlyPending || p.isPending)
    );
    const detailRows: Record<string, string | number>[] = [];
    for (const pltNode of matchedNodes) {
      for (const olpn of pltNode.olpns) {
        for (const sku of olpn.skus) {
          detailRows.push({
            Grupo: getExpedicaoOrderGroupLabel(pltNode.orderGroup),
            PLT: pltNode.plt,
            Onda: pltNode.ondaLabel || '-',
            'Tipo da Ordem': pltNode.tipoOrdemLabel || '-',
            Data: pltNode.dateLabel || '-',
            Dias: pltNode.daysOld ?? '-',
            Status: pltNode.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
            OLPN: olpn.olpn,
            SKU: sku.sku,
            Peças: sku.qty,
          });
        }
      }
    }
    const ws = XLSX.utils.json_to_sheet(
      detailRows.length > 0
        ? detailRows
        : [
            {
              Grupo: filterGroup ? getExpedicaoOrderGroupLabel(filterGroup) : '-',
              PLT: filterPlt,
              Onda: '-',
              'Tipo da Ordem': '-',
              Data: '-',
              Dias: '-',
              Status: '-',
              OLPN: '-',
              SKU: '-',
              Peças: 0,
            },
          ]
    );
    ws['!cols'] = [
      { wch: 18 },
      { wch: 22 },
      { wch: 16 },
      { wch: 20 },
      { wch: 18 },
      { wch: 8 },
      { wch: 20 },
      { wch: 22 },
      { wch: 22 },
      { wch: 14 },
    ];
    XLSX.utils.book_append_sheet(wb, ws, 'Detalhe PLT');
    const safePlt = filterPlt.replace(/[^a-zA-Z0-9_-]+/g, '_').slice(0, 32);
    const grpPart = filterGroup ? `${filterGroup}_` : '';
    XLSX.writeFile(wb, `expedicao_${grpPart}plt_${safePlt}.xlsx`);
    return;
  }

  const targetPlts = analytics.plts.filter(
    (p) => (!filterGroup || p.orderGroup === filterGroup) && (!onlyPending || p.isPending)
  );

  // Sheet 1: Visão Geral KPIs
  const overviewRows: Record<string, string | number>[] = [];
  if (onlyPending) {
    overviewRows.push(
      { Grupo: 'Pendentes (> 5 dias)', Indicador: 'Peças Pendentes', Valor: analytics.pending.totalPecas },
      { Grupo: 'Pendentes (> 5 dias)', Indicador: 'Pallets (PLT) Pendentes', Valor: analytics.pending.uniquePlts },
      { Grupo: 'Pendentes (> 5 dias)', Indicador: 'OLPN Pendentes', Valor: analytics.pending.uniqueOlpns },
      { Grupo: 'Pendentes (> 5 dias)', Indicador: 'SKUs Pendentes', Valor: analytics.pending.uniqueSkus },
      { Grupo: 'Cabide (> 5 dias)', Indicador: 'Peças Pendentes', Valor: analytics.pending.cabidePecas },
      { Grupo: 'Cabide (> 5 dias)', Indicador: 'PLT Pendentes', Valor: analytics.pending.cabidePlts },
      { Grupo: 'B2B Transferência (> 5 dias)', Indicador: 'Peças Pendentes', Valor: analytics.pending.b2bPecas },
      { Grupo: 'B2B Transferência (> 5 dias)', Indicador: 'PLT Pendentes', Valor: analytics.pending.b2bPlts }
    );
  } else if (filterGroup) {
    const gTotals =
      filterGroup === 'cabide'
        ? analytics.groupTotals.cabide
        : filterGroup === 'b2b_transferencia'
          ? analytics.groupTotals.b2bTransferencia
          : analytics.groupTotals.outros;
    const gName = getExpedicaoOrderGroupLabel(filterGroup);
    overviewRows.push(
      { Grupo: gName, Indicador: 'Peças / Quantidade', Valor: gTotals.totalPecas },
      { Grupo: gName, Indicador: 'OLPN / Quantidade', Valor: gTotals.uniqueOlpns },
      { Grupo: gName, Indicador: 'SKUs / Quantidade', Valor: gTotals.uniqueSkus },
      { Grupo: gName, Indicador: 'Pallets (PLT) / Quantidade', Valor: gTotals.uniquePlts }
    );
  } else {
    overviewRows.push(
      { Grupo: 'Geral', Indicador: 'Peças / Quantidade', Valor: analytics.totals.totalPecas },
      { Grupo: 'Geral', Indicador: 'OLPN / Quantidade', Valor: analytics.totals.uniqueOlpns },
      { Grupo: 'Geral', Indicador: 'SKUs / Quantidade', Valor: analytics.totals.uniqueSkus },
      { Grupo: 'Geral', Indicador: 'Pallets (PLT) / Quantidade', Valor: analytics.totals.uniquePlts },
      { Grupo: 'Cabide', Indicador: 'Peças / Quantidade', Valor: analytics.groupTotals.cabide.totalPecas },
      { Grupo: 'Cabide', Indicador: 'OLPN / Quantidade', Valor: analytics.groupTotals.cabide.uniqueOlpns },
      { Grupo: 'Cabide', Indicador: 'SKUs / Quantidade', Valor: analytics.groupTotals.cabide.uniqueSkus },
      { Grupo: 'Cabide', Indicador: 'Pallets (PLT) / Quantidade', Valor: analytics.groupTotals.cabide.uniquePlts },
      {
        Grupo: 'B2B Transferência',
        Indicador: 'Peças / Quantidade',
        Valor: analytics.groupTotals.b2bTransferencia.totalPecas,
      },
      {
        Grupo: 'B2B Transferência',
        Indicador: 'OLPN / Quantidade',
        Valor: analytics.groupTotals.b2bTransferencia.uniqueOlpns,
      },
      {
        Grupo: 'B2B Transferência',
        Indicador: 'SKUs / Quantidade',
        Valor: analytics.groupTotals.b2bTransferencia.uniqueSkus,
      },
      {
        Grupo: 'B2B Transferência',
        Indicador: 'Pallets (PLT) / Quantidade',
        Valor: analytics.groupTotals.b2bTransferencia.uniquePlts,
      },
      {
        Grupo: 'Pendentes (> 5 dias)',
        Indicador: 'Peças Pendentes',
        Valor: analytics.pending.totalPecas,
      },
      {
        Grupo: 'Pendentes (> 5 dias)',
        Indicador: 'PLT Pendentes',
        Valor: analytics.pending.uniquePlts,
      }
    );
  }
  const wsOverview = XLSX.utils.json_to_sheet(overviewRows);
  wsOverview['!cols'] = [{ wch: 26 }, { wch: 30 }, { wch: 18 }];
  XLSX.utils.book_append_sheet(wb, wsOverview, 'Visao Geral');

  // Sheet 2: Resumo por PLT
  const pltSummaryRows = targetPlts.map((p) => ({
    Grupo: getExpedicaoOrderGroupLabel(p.orderGroup),
    PLT: p.plt,
    Onda: p.ondaLabel || '-',
    'Tipo da Ordem': p.tipoOrdemLabel || '-',
    Data: p.dateLabel || '-',
    Dias: p.daysOld ?? '-',
    Status: p.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
    OLPNs: p.uniqueOlpns,
    SKUs: p.uniqueSkus,
    Peças: p.totalPecas,
    '% do Total': Number(p.sharePecas.toFixed(2)),
  }));
  const wsPlts = XLSX.utils.json_to_sheet(
    pltSummaryRows.length > 0
      ? pltSummaryRows
      : [
          {
            Grupo: '-',
            PLT: '-',
            Onda: '-',
            'Tipo da Ordem': '-',
            Data: '-',
            Dias: '-',
            Status: '-',
            OLPNs: 0,
            SKUs: 0,
            Peças: 0,
            '% do Total': 0,
          },
        ]
  );
  wsPlts['!cols'] = [
    { wch: 18 },
    { wch: 24 },
    { wch: 16 },
    { wch: 20 },
    { wch: 18 },
    { wch: 8 },
    { wch: 20 },
    { wch: 12 },
    { wch: 12 },
    { wch: 14 },
    { wch: 12 },
  ];
  XLSX.utils.book_append_sheet(wb, wsPlts, 'Resumo por PLT');

  // Sheet 3: Vínculo Completo PLT -> OLPN -> SKU
  const linkRows: Record<string, string | number>[] = [];
  for (const p of targetPlts) {
    for (const o of p.olpns) {
      for (const s of o.skus) {
        linkRows.push({
          Grupo: getExpedicaoOrderGroupLabel(p.orderGroup),
          PLT: p.plt,
          Onda: p.ondaLabel || '-',
          'Tipo da Ordem': p.tipoOrdemLabel || '-',
          Data: p.dateLabel || '-',
          Dias: p.daysOld ?? '-',
          Status: p.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
          OLPN: o.olpn,
          SKU: s.sku,
          Peças: s.qty,
        });
      }
    }
  }
  const wsLink = XLSX.utils.json_to_sheet(
    linkRows.length > 0
      ? linkRows
      : [
          {
            Grupo: '-',
            PLT: '-',
            Onda: '-',
            'Tipo da Ordem': '-',
            Data: '-',
            Dias: '-',
            Status: '-',
            OLPN: '-',
            SKU: '-',
            Peças: 0,
          },
        ]
  );
  wsLink['!cols'] = [
    { wch: 18 },
    { wch: 22 },
    { wch: 16 },
    { wch: 20 },
    { wch: 18 },
    { wch: 8 },
    { wch: 20 },
    { wch: 22 },
    { wch: 22 },
    { wch: 14 },
  ];
  XLSX.utils.book_append_sheet(wb, wsLink, 'Vinculo PLT-OLPN-SKU');

  const safeLabel = (snapshotLabel || 'expedicao')
    .replace(/[^a-zA-Z0-9_-]+/g, '_')
    .slice(0, 36);
  const suffix = onlyPending
    ? '_pendentes_5d'
    : filterGroup
      ? `_${filterGroup}`
      : '';
  XLSX.writeFile(wb, `expedicao${suffix}_${safeLabel}.xlsx`);
}

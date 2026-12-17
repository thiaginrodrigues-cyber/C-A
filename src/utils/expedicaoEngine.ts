import type {
  ExpedicaoCloudSummary,
  ExpedicaoCompactRow,
  ExpedicaoDestinoMappingConfig,
  ExpedicaoDestinoMappingRule,
  ExpedicaoGroupTotals,
  ParsedCell,
  ParsedSheetData,
  ParsedWorkbookData,
  SavedSnapshot,
} from '../types/warehouse';
import { colIndexToLetter, parseFlexibleDate, parseFlexibleNumber } from './excelParser';
import {
  addExecutiveTable,
  addExecutiveWorksheet,
  applyExecutiveBanner,
  applyExecutiveKpiStrip,
  applyExecutiveSectionTitle,
  createExecutiveWorkbook,
  downloadExecutiveWorkbook,
  formatPtBrTimestamp,
  sanitizeExcelFileSlug,
  truncateCellList,
  type ExecutiveKpiCard,
} from './executiveExcelEngine';
import { formatIsoDatePtBr, getTodayIsoDate } from './snapshotStorage';

// Fixed EXPEDIÇÃO column mapping (0-based indices):
// Coluna B (1)  = OLPN
// Coluna C (2)  = SKU
// Coluna D (3)  = PLT (Pallet)
// Coluna G (6)  = Número da Onda
// Coluna I (8)  = Destino (Código / Referência DE/PARA)
// Coluna J (9)  = Peças / Quantidade
// Coluna K (10) = Tipo da Ordem
// Data          = Detectada automaticamente na planilha
const COL_OLPN_IDX = 1;
const COL_SKU_IDX = 2;
const COL_PLT_IDX = 3;
const COL_ONDA_IDX = 6;
const COL_DESTINO_IDX = 8;
const COL_QTY_IDX = 9;
const COL_TIPO_ORDEM_IDX = 10;

const RESERVED_NON_DATE_COLS = new Set<number>([
  COL_OLPN_IDX,
  COL_SKU_IDX,
  COL_PLT_IDX,
  COL_ONDA_IDX,
  COL_DESTINO_IDX,
  COL_QTY_IDX,
  COL_TIPO_ORDEM_IDX,
]);

export const EXPEDICAO_PENDING_DAYS_THRESHOLD = 5;

export const UNASSIGNED_PLT_LABEL = '(Sem PLT)';
export const UNASSIGNED_OLPN_LABEL = '(Sem OLPN)';
export const UNASSIGNED_SKU_LABEL = '(Sem SKU)';
export const UNASSIGNED_DESTINO_LABEL = '(Sem Destino)';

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
    destino: string;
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
  hasDestinoData: boolean;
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

export function packExpedicaoRows(
  rows: ExpedicaoCompactRow[],
  mode: boolean | 'v2_grouped' | 'v3_destinos' = 'v3_destinos'
): string {
  if (rows.length === 0) return '';

  const format: 'v1' | 'v2_grouped' | 'v3_destinos' =
    mode === 'v3_destinos'
      ? 'v3_destinos'
      : mode === 'v2_grouped' || mode === true
        ? 'v2_grouped'
        : 'v1';

  if (format === 'v1') {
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

  if (format === 'v3_destinos') {
    // v3_destinos: GROUP\tDESTINO\tPLT\tOLPN\tSKU\tQTY[\tROWS]
    const sorted = [...rows].sort((a, b) => {
      const ga = encodeGroupCode(a.orderGroup || 'outros');
      const gb = encodeGroupCode(b.orderGroup || 'outros');
      if (ga !== gb) return ga.localeCompare(gb);
      const da = a.destino || '';
      const db = b.destino || '';
      if (da !== db) return da.localeCompare(db, 'pt-BR', { numeric: true });
      if (a.plt !== b.plt) return a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true });
      if (a.olpn !== b.olpn) return a.olpn.localeCompare(b.olpn, 'pt-BR', { numeric: true });
      return a.sku.localeCompare(b.sku, 'pt-BR', { numeric: true });
    });

    const lines: string[] = [];
    let prevGroup: string | null = null;
    let prevDest: string | null = null;
    let prevPlt: string | null = null;
    let prevOlpn: string | null = null;

    for (const r of sorted) {
      const grpTok = encodeGroupCode(r.orderGroup || 'outros');
      const destTok = sanitizeTokenForPack(r.destino || '');
      const pltTok = sanitizeTokenForPack(r.plt);
      const olpnTok = sanitizeTokenForPack(r.olpn);
      const skuTok = sanitizeTokenForPack(r.sku);

      const sameGroup = prevGroup !== null && grpTok === prevGroup;
      const sameDest = sameGroup && prevDest !== null && destTok === prevDest;
      const samePlt = sameDest && prevPlt !== null && pltTok === prevPlt;
      const sameOlpn = samePlt && prevOlpn !== null && olpnTok === prevOlpn;

      const outGrp = sameGroup ? '=' : grpTok;
      const outDest = sameDest ? '=' : destTok;
      const outPlt = samePlt ? '=' : pltTok;
      const outOlpn = sameOlpn ? '=' : olpnTok;

      prevGroup = grpTok;
      prevDest = destTok;
      prevPlt = pltTok;
      prevOlpn = olpnTok;

      const qtyRounded = Number.isFinite(r.qty) ? Number(r.qty.toFixed(4)) : 0;
      const cnt = r.rowCount > 1 ? `\t${r.rowCount}` : '';
      lines.push(`${outGrp}\t${outDest}\t${outPlt}\t${outOlpn}\t${skuTok}\t${qtyRounded}${cnt}`);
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
  rowFormat?: 'v2_grouped' | 'v3_destinos'
): ExpedicaoCompactRow[] {
  if (!packedRows || typeof packedRows !== 'string') return [];
  const rows: ExpedicaoCompactRow[] = [];
  const lines = packedRows.split('\n');

  if (rowFormat === 'v3_destinos') {
    let prevGrp = 'O';
    let prevDest = '';
    let prevPlt = '';
    let prevOlpn = '';

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (!line) continue;
      const parts = line.split('\t');
      if (parts.length < 6) continue;
      const rawGrp = parts[0] ?? 'O';
      const rawDest = parts[1] ?? '';
      const rawPlt = parts[2] ?? '';
      const rawOlpn = parts[3] ?? '';
      const sku = parts[4] ?? '';
      const qty = Number(parts[5]);
      const rowCount = parts.length >= 7 ? Number(parts[6]) : 1;

      const grp = rawGrp === '=' ? prevGrp : rawGrp;
      const dest = rawDest === '=' ? prevDest : rawDest;
      const plt = rawPlt === '=' ? prevPlt : rawPlt;
      const olpn = rawOlpn === '=' ? prevOlpn : rawOlpn;
      prevGrp = grp;
      prevDest = dest;
      prevPlt = plt;
      prevOlpn = olpn;

      rows.push({
        orderGroup: decodeGroupCode(grp),
        destino: dest,
        plt,
        olpn,
        sku,
        qty: Number.isFinite(qty) ? qty : 0,
        rowCount: Number.isFinite(rowCount) && rowCount > 0 ? rowCount : 1,
      });
    }
    return rows;
  }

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
  rowFormat?: 'v2_grouped' | 'v3_destinos'
): Map<string, { ondas: string[]; tiposOrdem: string[]; dates: string[] }> {
  const map = new Map<string, { ondas: string[]; tiposOrdem: string[]; dates: string[] }>();
  if (!pltMetaPacked || typeof pltMetaPacked !== 'string') return map;
  const lines = pltMetaPacked.split('\n');

  if (rowFormat === 'v2_grouped' || rowFormat === 'v3_destinos') {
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
    destino: (hasHeader && getCellText(firstRow?.[COL_DESTINO_IDX])) || 'Destino (Col. I)',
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
    const destino = cleanExpedicaoCode(row[COL_DESTINO_IDX]);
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

    const key = `${rowGroup}\u0000${destino}\u0000${plt}\u0000${olpn}\u0000${sku}`;
    const existing = aggMap.get(key);
    if (existing) {
      existing.qty += qty;
      existing.rowCount += 1;
    } else {
      aggMap.set(key, {
        orderGroup: rowGroup,
        destino,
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
    rowFormat: 'v3_destinos',
    packedRows: packExpedicaoRows(Array.from(aggMap.values()), 'v3_destinos'),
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

  const isGrouped = summary.rowFormat === 'v2_grouped' || summary.rowFormat === 'v3_destinos';
  const rows = unpackExpedicaoRows(summary.packedRows, summary.rowFormat);

  const sliceTotals = new Map<string, number>();
  const bySlice = new Map<string, ExpedicaoCompactRow[]>();
  for (const r of rows) {
    const sliceKey = isGrouped ? makeGroupPltKey(r.orderGroup || 'outros', r.plt) : r.plt;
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
      (acc, r) => acc + r.sku.length + r.olpn.length + (r.destino?.length || 0) + 18,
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

  let packed = packExpedicaoRows(kept, summary.rowFormat || false);
  if (packed.length > maxPackedChars) {
    const cut = packed.lastIndexOf('\n', maxPackedChars);
    packed = cut > 0 ? packed.slice(0, cut) : '';
  }

  let nextPltMetaPacked = summary.pltMetaPacked;
  if (typeof summary.pltMetaPacked === 'string' && summary.pltMetaPacked.length > 0) {
    const metaMap = unpackPltMetaMap(summary.pltMetaPacked, summary.rowFormat);
    if (isGrouped) {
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

function sanitizeLegacyExpedicaoSummary(raw: unknown): ExpedicaoCloudSummary | null {
  if (!raw || typeof raw !== 'object') return null;
  const src = raw as ExpedicaoCloudSummary;
  const rawPacked = typeof src.packedRows === 'string' ? src.packedRows : '';
  const packedRows = rawPacked.trim() === '-' ? '' : rawPacked;
  const rawMeta = typeof src.pltMetaPacked === 'string' ? src.pltMetaPacked : undefined;
  const pltMetaPacked =
    rawMeta !== undefined && rawMeta.trim() !== '-' && rawMeta.trim() !== '' ? rawMeta : undefined;
  const rawMaxDate = typeof src.maxDateIso === 'string' ? src.maxDateIso.trim() : '';
  const maxDateIso = /^\d{4}-\d{2}-\d{2}$/.test(rawMaxDate) ? rawMaxDate : undefined;
  const rawDateCol = typeof src.dateColLetter === 'string' ? src.dateColLetter.trim() : '';
  const dateColLetter = rawDateCol && rawDateCol !== '-' ? rawDateCol : undefined;
  const rowFormat =
    src.rowFormat === 'v3_destinos' || src.rowFormat === 'v2_grouped' ? src.rowFormat : undefined;
  const detailMeta =
    src.detailMeta &&
    typeof src.detailMeta === 'object' &&
    Number(src.detailMeta.chunkCount) > 0 &&
    typeof src.detailMeta.docPrefix === 'string' &&
    src.detailMeta.docPrefix.trim() !== '' &&
    src.detailMeta.docPrefix.trim() !== '-'
      ? src.detailMeta
      : undefined;

  return {
    ...src,
    packedRows,
    rowFormat,
    ...(pltMetaPacked !== undefined ? { pltMetaPacked } : { pltMetaPacked: undefined }),
    ...(maxDateIso !== undefined ? { maxDateIso } : { maxDateIso: undefined }),
    ...(dateColLetter !== undefined ? { dateColLetter } : { dateColLetter: undefined }),
    ...(detailMeta !== undefined ? { detailMeta } : { detailMeta: undefined }),
  };
}

export function getExpedicaoSummaryFromSnapshot(
  snapshot: SavedSnapshot | null | undefined
): ExpedicaoCloudSummary | null {
  if (!snapshot) return null;
  const cleaned = sanitizeLegacyExpedicaoSummary(snapshot.expedicaoData);
  if (
    cleaned &&
    cleaned.rowFormat === 'v3_destinos' &&
    cleaned.maxDateIso &&
    cleaned.packedRows.length > 0
  ) {
    return cleaned;
  }
  const sheet =
    snapshot.workbook?.sheets?.[snapshot.selectedSheetIndex] ||
    snapshot.workbook?.sheets?.[0];
  if (sheet && !sheet.isCloudCompact && sheet.rows && sheet.rows.length > 0 && sheet.colCount >= 10) {
    const extracted = extractExpedicaoFromSheet(sheet);
    if (extracted.totalRows > 0) return extracted;
  }
  if (cleaned) return cleaned;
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
  const safePackedRows =
    typeof summary.packedRows === 'string' && summary.packedRows.trim() !== '-'
      ? summary.packedRows
      : '';
  const safePltMetaPacked =
    typeof summary.pltMetaPacked === 'string' &&
    summary.pltMetaPacked.trim() !== '' &&
    summary.pltMetaPacked.trim() !== '-'
      ? summary.pltMetaPacked
      : undefined;
  const safeMaxDateIso =
    typeof summary.maxDateIso === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(summary.maxDateIso.trim())
      ? summary.maxDateIso.trim()
      : null;

  const isV2 = summary.rowFormat === 'v2_grouped' || summary.rowFormat === 'v3_destinos';
  const rows = unpackExpedicaoRows(safePackedRows, summary.rowFormat);
  const pltMetaMap = unpackPltMetaMap(safePltMetaPacked, summary.rowFormat);
  const hasPltMeta = safePltMetaPacked !== undefined;
  const hasDestinoData =
    summary.rowFormat === 'v3_destinos' || rows.some((r) => Boolean((r.destino || '').trim()));

  const allOndasSet = new Set<string>();
  const allTiposSet = new Set<string>();
  const allDatesSet = new Set<string>();
  let detectedMaxDateIso: string | null = safeMaxDateIso;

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

  const hasDateData = allDatesSet.size > 0 || Boolean(safeMaxDateIso);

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
      destino: summary.headers?.destino || 'Destino (Col. I)',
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
    hasDestinoData,
    hasDateData,
    rows,
    isDetailTruncated,
  };
}

export async function exportExpedicaoToExcel(
  summary: ExpedicaoCloudSummary,
  snapshotLabel: string,
  filterPlt?: string,
  filterGroup?: ExpedicaoOrderGroup,
  options?: { reportDateIso?: string; onlyPending?: boolean; accentHex?: string }
): Promise<void> {
  const analytics = buildExpedicaoAnalytics(summary, options?.reportDateIso);
  const workbook = await createExecutiveWorkbook();
  const onlyPending = Boolean(options?.onlyPending);
  const generatedAt = formatPtBrTimestamp(new Date());

  const accentHex =
    options?.accentHex ||
    (onlyPending
      ? 'F43F5E'
      : filterGroup === 'cabide'
        ? '34D399'
        : filterGroup === 'b2b_transferencia'
          ? '38BDF8'
          : 'D8B878');

  const safeLabel = sanitizeExcelFileSlug(snapshotLabel || 'expedicao', 36);

  // =========================================================================
  // MODO 1: EXPORTAÇÃO INDIVIDUAL DE UM PLT
  // =========================================================================
  if (filterPlt) {
    const matchedNodes = analytics.plts.filter(
      (p) =>
        p.plt === filterPlt &&
        (!filterGroup || p.orderGroup === filterGroup) &&
        (!onlyPending || p.isPending)
    );

    const totalPecasPlt = matchedNodes.reduce((s, p) => s + p.totalPecas, 0);
    const totalOlpnsPlt = matchedNodes.reduce((s, p) => s + p.uniqueOlpns, 0);
    const skuSetPlt = new Set<string>();
    for (const p of matchedNodes) {
      for (const o of p.olpns) {
        for (const s of o.skus) skuSetPlt.add(s.sku);
      }
    }
    const maxDaysOld = matchedNodes.reduce<number | null>(
      (best, p) => (p.daysOld !== null && (best === null || p.daysOld > best) ? p.daysOld : best),
      null
    );
    const anyPending = matchedNodes.some((p) => p.isPending);
    const groupTitle = filterGroup ? getExpedicaoOrderGroupLabel(filterGroup).toUpperCase() : 'GERAL';

    // Aba 1: Consolidado PLT (por OLPN)
    const wsPltSummary = addExecutiveWorksheet(workbook, 'Consolidado PLT', {
      freezeRow: 7,
      showGridLines: false,
    });
    const pltOlpnCols = 11;
    applyExecutiveBanner(
      wsPltSummary,
      pltOlpnCols,
      `EXPEDIÇÃO · ${groupTitle} — PLT ${filterPlt}`,
      `Relatório: ${snapshotLabel || 'Expedição'}  |  Gerado em ${generatedAt}  |  ${totalOlpnsPlt.toLocaleString('pt-BR')} OLPNs · ${totalPecasPlt.toLocaleString('pt-BR')} peças`,
      accentHex
    );

    const kpiCards: ExecutiveKpiCard[] = [
      { label: 'PLT', value: filterPlt, colSpan: 2 },
      { label: 'GRUPO', value: groupTitle, colSpan: 2 },
      { label: 'PEÇAS TOTAL', value: totalPecasPlt, numFmt: '#,##0', colSpan: 2 },
      { label: 'OLPNs ÚNICOS', value: totalOlpnsPlt, numFmt: '#,##0' },
      { label: 'SKUs ÚNICOS', value: skuSetPlt.size, numFmt: '#,##0' },
      { label: 'DIAS EM EXPEDIÇÃO', value: maxDaysOld !== null ? `${maxDaysOld}d` : '—' },
      {
        label: 'STATUS (> 5 DIAS)',
        value: anyPending ? 'PENDENTE' : 'NO PRAZO',
        colSpan: 2,
        tone: anyPending ? 'negative' : 'positive',
      },
    ];
    let nextRow = applyExecutiveKpiStrip(wsPltSummary, 4, kpiCards, accentHex);
    nextRow = applyExecutiveSectionTitle(
      wsPltSummary,
      nextRow,
      pltOlpnCols,
      'CONSOLIDADO POR OLPN (COM LISTA DE SKUs VINCULADOS)'
    );

    const olpnConsolidatedRows: (string | number)[][] = [];
    for (const p of matchedNodes) {
      for (const o of p.olpns) {
        const skuList = o.skus.map((s) => `${s.sku} (${s.qty.toLocaleString('pt-BR')})`);
        const { text: skusText } = truncateCellList(skuList);
        olpnConsolidatedRows.push([
          getExpedicaoOrderGroupLabel(p.orderGroup),
          p.plt,
          p.ondaLabel || '—',
          p.tipoOrdemLabel || '—',
          p.dateLabel || '—',
          p.daysOld ?? '—',
          p.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
          o.olpn,
          o.uniqueSkus,
          skusText,
          o.totalPecas,
        ]);
      }
    }

    addExecutiveTable(wsPltSummary, {
      tableName: 'Tabela_PLT_Consolidado',
      startRow: nextRow,
      columns: [
        { name: 'Grupo', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 16 },
        { name: 'PLT', kind: 'mono', minWidth: 18 },
        { name: 'Onda', kind: 'mono', minWidth: 14 },
        { name: 'Tipo da Ordem', kind: 'text', minWidth: 18 },
        { name: 'Data', kind: 'center', minWidth: 13 },
        { name: 'Dias', kind: 'center', minWidth: 9 },
        { name: 'Status', kind: 'status', minWidth: 20 },
        { name: 'OLPN', kind: 'mono', totals: 'count', minWidth: 20 },
        { name: 'Qtd SKUs', kind: 'number', totals: 'sum', minWidth: 12 },
        { name: 'SKUs (Qtd)', kind: 'monoWrap', minWidth: 26, maxWidth: 40 },
        { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
      ],
      rows: olpnConsolidatedRows,
    });

    // Aba 2: Base Detalhada (PLT -> OLPN -> SKU)
    const wsPltDetail = addExecutiveWorksheet(workbook, 'Base Detalhada', { freezeRow: 4 });
    const detailRows: (string | number)[][] = [];
    for (const pltNode of matchedNodes) {
      for (const olpn of pltNode.olpns) {
        for (const sku of olpn.skus) {
          detailRows.push([
            getExpedicaoOrderGroupLabel(pltNode.orderGroup),
            pltNode.plt,
            pltNode.ondaLabel || '—',
            pltNode.tipoOrdemLabel || '—',
            pltNode.dateLabel || '—',
            pltNode.daysOld ?? '—',
            pltNode.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
            olpn.olpn,
            sku.sku,
            sku.qty,
          ]);
        }
      }
    }

    applyExecutiveBanner(
      wsPltDetail,
      10,
      `EXPEDIÇÃO · PLT ${filterPlt} — BASE DETALHADA (PLT → OLPN → SKU)`,
      `Relatório: ${snapshotLabel || 'Expedição'}  |  Gerado em ${generatedAt}  |  ${detailRows.length.toLocaleString('pt-BR')} registros`,
      accentHex
    );
    addExecutiveTable(wsPltDetail, {
      tableName: 'Tabela_PLT_Detalhe',
      startRow: 4,
      columns: [
        { name: 'Grupo', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 16 },
        { name: 'PLT', kind: 'mono', minWidth: 18 },
        { name: 'Onda', kind: 'mono', minWidth: 14 },
        { name: 'Tipo da Ordem', kind: 'text', minWidth: 18 },
        { name: 'Data', kind: 'center', minWidth: 13 },
        { name: 'Dias', kind: 'center', minWidth: 9 },
        { name: 'Status', kind: 'status', minWidth: 20 },
        { name: 'OLPN', kind: 'mono', minWidth: 20 },
        { name: 'SKU', kind: 'mono', minWidth: 20 },
        { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
      ],
      rows: detailRows,
    });

    const safePlt = sanitizeExcelFileSlug(filterPlt, 32);
    const grpPart = filterGroup ? `${filterGroup}_` : '';
    await downloadExecutiveWorkbook(workbook, `expedicao_${grpPart}plt_${safePlt}.xlsx`);
    return;
  }

  // =========================================================================
  // MODO 2: EXPORTAÇÃO COMPLETA / CABIDE × B2B TRANSFERÊNCIA / GRUPO / PENDENTES
  // =========================================================================
  const groupOrderRank: Record<ExpedicaoOrderGroup, number> = {
    cabide: 0,
    b2b_transferencia: 1,
    outros: 2,
  };

  const targetPlts = analytics.plts
    .filter((p) => (!filterGroup || p.orderGroup === filterGroup) && (!onlyPending || p.isPending))
    .sort(
      (a, b) =>
        groupOrderRank[a.orderGroup] - groupOrderRank[b.orderGroup] ||
        a.totalPecas - b.totalPecas ||
        a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true })
    );

  const scopeTitle = onlyPending
    ? 'PENDENTES (> 5 DIAS)'
    : filterGroup
      ? getExpedicaoOrderGroupLabel(filterGroup).toUpperCase()
      : 'CABIDE × B2B TRANSFERÊNCIA';

  const targetTotalPecas = targetPlts.reduce((s, p) => s + p.totalPecas, 0);
  const targetPltSet = new Set<string>();
  const targetOlpnSet = new Set<string>();
  const targetSkuSet = new Set<string>();
  for (const p of targetPlts) {
    targetPltSet.add(p.plt);
    for (const o of p.olpns) {
      targetOlpnSet.add(o.olpn);
      for (const s of o.skus) targetSkuSet.add(s.sku);
    }
  }

  const subtitleBase = `Relatório: ${snapshotLabel || 'Expedição'}  |  Gerado em ${generatedAt}  |  Escopo: ${scopeTitle}  |  ${targetPltSet.size.toLocaleString('pt-BR')} PLTs · ${targetOlpnSet.size.toLocaleString('pt-BR')} OLPNs · ${targetTotalPecas.toLocaleString('pt-BR')} peças`;

  // -------------------------------------------------------------------------
  // ABA 1: CONSOLIDADO (1 linha por Grupo + PLT, com lista de OLPNs empilhada)
  // -------------------------------------------------------------------------
  const wsConsolidado = addExecutiveWorksheet(workbook, 'Consolidado', { freezeRow: 4 });
  applyExecutiveBanner(
    wsConsolidado,
    12,
    `EXPEDIÇÃO · ${scopeTitle} — CONSOLIDADO POR PLT`,
    `${subtitleBase}  |  Ordenado por Grupo e Peças (Menor → Maior)`,
    accentHex
  );

  const consolidadoRows: (string | number)[][] = targetPlts.map((p) => {
    const olpnCodes = p.olpns.map((o) => o.olpn);
    const { text: olpnsWrapped } = truncateCellList(olpnCodes);
    return [
      getExpedicaoOrderGroupLabel(p.orderGroup),
      p.plt,
      p.ondaLabel || '—',
      p.tipoOrdemLabel || '—',
      p.dateLabel || '—',
      p.daysOld !== null ? p.daysOld : '—',
      p.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
      p.uniqueOlpns,
      olpnsWrapped,
      p.uniqueSkus,
      p.totalPecas,
      targetTotalPecas > 0 ? p.totalPecas / targetTotalPecas : 0,
    ];
  });

  addExecutiveTable(wsConsolidado, {
    tableName: 'Tabela_Expedicao_Consolidado',
    startRow: 4,
    columns: [
      { name: 'Grupo', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 18 },
      { name: 'PLT', kind: 'mono', totals: 'count', minWidth: 18 },
      { name: 'Onda', kind: 'mono', minWidth: 14, maxWidth: 24 },
      { name: 'Tipo da Ordem', kind: 'text', minWidth: 18, maxWidth: 28 },
      { name: 'Data', kind: 'center', minWidth: 13 },
      { name: 'Dias', kind: 'center', minWidth: 8 },
      { name: 'Status', kind: 'status', minWidth: 20 },
      { name: 'Qtd OLPNs', kind: 'number', totals: 'sum', minWidth: 12 },
      { name: 'OLPNs', kind: 'monoWrap', minWidth: 24, maxWidth: 32 },
      { name: 'Qtd SKUs', kind: 'number', totals: 'sum', minWidth: 12 },
      { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
      { name: '% Peças', kind: 'percent', totals: 'sum', minWidth: 12 },
    ],
    rows: consolidadoRows,
  });

  // -------------------------------------------------------------------------
  // ABA 2: RESUMO EXECUTIVO (KPIs + Comparativo Cabide × B2B + Por Onda + Por Data)
  // -------------------------------------------------------------------------
  const wsSummary = addExecutiveWorksheet(workbook, 'Resumo', {
    freezeRow: 3,
    showGridLines: false,
  });
  const summaryColCount = 10;
  applyExecutiveBanner(
    wsSummary,
    summaryColCount,
    `EXPEDIÇÃO · ${scopeTitle} — RESUMO EXECUTIVO`,
    subtitleBase,
    accentHex
  );

  const pendingPltsInScope = targetPlts.filter((p) => p.isPending);
  const pendingPecasInScope = pendingPltsInScope.reduce((s, p) => s + p.totalPecas, 0);

  const summaryKpiCards: ExecutiveKpiCard[] = [
    { label: 'PEÇAS TOTAL', value: targetTotalPecas, numFmt: '#,##0', colSpan: 2 },
    { label: 'PLTs ÚNICOS', value: targetPltSet.size, numFmt: '#,##0' },
    { label: 'OLPNs ÚNICOS', value: targetOlpnSet.size, numFmt: '#,##0' },
    { label: 'SKUs ÚNICOS', value: targetSkuSet.size, numFmt: '#,##0' },
    {
      label: 'CABIDE (PEÇAS)',
      value: onlyPending ? analytics.pending.cabidePecas : analytics.groupTotals.cabide.totalPecas,
      numFmt: '#,##0',
    },
    {
      label: 'B2B TRANSF. (PEÇAS)',
      value: onlyPending
        ? analytics.pending.b2bPecas
        : analytics.groupTotals.b2bTransferencia.totalPecas,
      numFmt: '#,##0',
    },
    {
      label: 'PENDENTES > 5d (PEÇAS)',
      value: pendingPecasInScope,
      numFmt: '#,##0',
      colSpan: 2,
      tone: pendingPecasInScope > 0 ? 'negative' : 'positive',
    },
    {
      label: 'PLTs > 5 DIAS',
      value: pendingPltsInScope.length,
      numFmt: '#,##0',
      tone: pendingPltsInScope.length > 0 ? 'negative' : 'positive',
    },
  ];
  let nextSummaryRow = applyExecutiveKpiStrip(wsSummary, 4, summaryKpiCards, accentHex);

  // Seção 1: Comparativo Cabide × B2B Transferência
  nextSummaryRow = applyExecutiveSectionTitle(
    wsSummary,
    nextSummaryRow,
    summaryColCount,
    'COMPARATIVO · CABIDE × B2B TRANSFERÊNCIA'
  );

  const groupsToSummarize: ExpedicaoOrderGroup[] = filterGroup
    ? [filterGroup]
    : ['cabide', 'b2b_transferencia', 'outros'];

  const compGroupRows: (string | number)[][] = [];
  for (const grp of groupsToSummarize) {
    const grpPlts = targetPlts.filter((p) => p.orderGroup === grp);
    if (grp === 'outros' && grpPlts.length === 0) continue;
    const grpPltSet = new Set<string>();
    const grpOlpnSet = new Set<string>();
    const grpSkuSet = new Set<string>();
    let grpPecas = 0;
    let grpPendPlts = 0;
    let grpPendPecas = 0;
    for (const p of grpPlts) {
      grpPltSet.add(p.plt);
      grpPecas += p.totalPecas;
      if (p.isPending) {
        grpPendPlts++;
        grpPendPecas += p.totalPecas;
      }
      for (const o of p.olpns) {
        grpOlpnSet.add(o.olpn);
        for (const s of o.skus) grpSkuSet.add(s.sku);
      }
    }
    compGroupRows.push([
      getExpedicaoOrderGroupLabel(grp),
      grpPltSet.size,
      grpOlpnSet.size,
      grpSkuSet.size,
      grpPecas,
      targetTotalPecas > 0 ? grpPecas / targetTotalPecas : 0,
      grpPendPlts,
      grpPendPecas,
      grpPecas > 0 ? grpPendPecas / grpPecas : 0,
      grpPendPlts > 0 ? 'ATENÇÃO (> 5 dias)' : 'No Prazo',
    ]);
  }

  const grpRes = addExecutiveTable(wsSummary, {
    tableName: 'Tabela_Expedicao_Comparativo',
    startRow: nextSummaryRow,
    columns: [
      { name: 'Grupo', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 22 },
      { name: 'PLTs', kind: 'number', totals: 'sum', minWidth: 12 },
      { name: 'OLPNs', kind: 'number', totals: 'sum', minWidth: 12 },
      { name: 'SKUs', kind: 'number', totals: 'sum', minWidth: 12 },
      { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 15 },
      { name: '% Peças', kind: 'percent', totals: 'sum', minWidth: 12 },
      { name: 'PLTs > 5d', kind: 'number', totals: 'sum', minWidth: 13 },
      { name: 'Peças > 5d', kind: 'number', totals: 'sum', minWidth: 14 },
      { name: '% Pendente', kind: 'percent', totals: 'none', minWidth: 13 },
      { name: 'Status', kind: 'status', minWidth: 20 },
    ],
    rows: compGroupRows,
  });
  nextSummaryRow = grpRes.nextRow;

  // Seção 2: Resumo por Onda (Grupo + Onda)
  const ondaMap = new Map<
    string,
    {
      group: ExpedicaoOrderGroup;
      onda: string;
      tipos: Set<string>;
      dates: Set<string>;
      isPending: boolean;
      plts: Set<string>;
      olpns: Set<string>;
      skus: Set<string>;
      pecas: number;
    }
  >();
  for (const p of targetPlts) {
    const ondaKey = p.ondaLabel || 'Sem Onda';
    const mapKey = `${p.orderGroup}__${ondaKey}`;
    let acc = ondaMap.get(mapKey);
    if (!acc) {
      acc = {
        group: p.orderGroup,
        onda: ondaKey,
        tipos: new Set<string>(),
        dates: new Set<string>(),
        isPending: false,
        plts: new Set<string>(),
        olpns: new Set<string>(),
        skus: new Set<string>(),
        pecas: 0,
      };
      ondaMap.set(mapKey, acc);
    }
    if (p.tipoOrdemLabel) acc.tipos.add(p.tipoOrdemLabel);
    if (p.dateLabel) acc.dates.add(p.dateLabel);
    if (p.isPending) acc.isPending = true;
    acc.plts.add(p.plt);
    for (const o of p.olpns) {
      acc.olpns.add(o.olpn);
      for (const s of o.skus) acc.skus.add(s.sku);
    }
    acc.pecas += p.totalPecas;
  }

  const ondaRows: (string | number)[][] = Array.from(ondaMap.values())
    .sort(
      (a, b) =>
        groupOrderRank[a.group] - groupOrderRank[b.group] ||
        a.pecas - b.pecas ||
        a.onda.localeCompare(b.onda, 'pt-BR', { numeric: true })
    )
    .map((o) => [
      getExpedicaoOrderGroupLabel(o.group),
      o.onda,
      Array.from(o.tipos).join(', ') || '—',
      Array.from(o.dates).join(', ') || '—',
      o.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
      o.plts.size,
      o.olpns.size,
      o.skus.size,
      o.pecas,
      targetTotalPecas > 0 ? o.pecas / targetTotalPecas : 0,
    ]);

  if (ondaRows.length > 0) {
    nextSummaryRow = applyExecutiveSectionTitle(
      wsSummary,
      nextSummaryRow,
      summaryColCount,
      'RESUMO POR GRUPO E ONDA (PEÇAS: MENOR → MAIOR)'
    );
    const ondaRes = addExecutiveTable(wsSummary, {
      tableName: 'Tabela_Expedicao_Ondas',
      startRow: nextSummaryRow,
      columns: [
        { name: 'Grupo', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 20 },
        { name: 'Onda', kind: 'mono', minWidth: 15 },
        { name: 'Tipo da Ordem', kind: 'text', minWidth: 20, maxWidth: 28 },
        { name: 'Data', kind: 'center', minWidth: 14 },
        { name: 'Status', kind: 'status', minWidth: 20 },
        { name: 'PLTs', kind: 'number', totals: 'sum', minWidth: 10 },
        { name: 'OLPNs', kind: 'number', totals: 'sum', minWidth: 11 },
        { name: 'SKUs', kind: 'number', totals: 'sum', minWidth: 11 },
        { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
        { name: '% Peças', kind: 'percent', totals: 'sum', minWidth: 12 },
      ],
      rows: ondaRows,
    });
    nextSummaryRow = ondaRes.nextRow;
  }

  // Seção 3: Resumo por Data (quando houver datas na planilha)
  if (analytics.hasDateData) {
    const dateAgg = new Map<
      string,
      {
        iso: string;
        label: string;
        daysOld: number | null;
        isPending: boolean;
        plts: Set<string>;
        olpns: Set<string>;
        skus: Set<string>;
        pecas: number;
      }
    >();
    for (const p of targetPlts) {
      const iso = p.oldestDateIso || '9999-99-99';
      const label = p.dateLabel || 'Sem Data';
      let acc = dateAgg.get(iso);
      if (!acc) {
        acc = {
          iso,
          label,
          daysOld: p.daysOld,
          isPending: p.isPending,
          plts: new Set<string>(),
          olpns: new Set<string>(),
          skus: new Set<string>(),
          pecas: 0,
        };
        dateAgg.set(iso, acc);
      }
      if (p.isPending) acc.isPending = true;
      acc.plts.add(p.plt);
      for (const o of p.olpns) {
        acc.olpns.add(o.olpn);
        for (const s of o.skus) acc.skus.add(s.sku);
      }
      acc.pecas += p.totalPecas;
    }

    const dateRows: (string | number)[][] = Array.from(dateAgg.values())
      .sort((a, b) => a.iso.localeCompare(b.iso))
      .map((d) => [
        d.label,
        d.daysOld !== null ? d.daysOld : '—',
        d.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
        d.plts.size,
        d.olpns.size,
        d.skus.size,
        d.pecas,
        targetTotalPecas > 0 ? d.pecas / targetTotalPecas : 0,
      ]);

    if (dateRows.length > 0) {
      nextSummaryRow = applyExecutiveSectionTitle(
        wsSummary,
        nextSummaryRow,
        8,
        'RESUMO POR DATA (CRONOLÓGICO)'
      );
      addExecutiveTable(wsSummary, {
        tableName: 'Tabela_Expedicao_Datas',
        startRow: nextSummaryRow,
        columns: [
          { name: 'Data', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 16 },
          { name: 'Dias', kind: 'center', minWidth: 10 },
          { name: 'Status', kind: 'status', minWidth: 20 },
          { name: 'PLTs', kind: 'number', totals: 'sum', minWidth: 12 },
          { name: 'OLPNs', kind: 'number', totals: 'sum', minWidth: 12 },
          { name: 'SKUs', kind: 'number', totals: 'sum', minWidth: 12 },
          { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
          { name: '% Peças', kind: 'percent', totals: 'sum', minWidth: 12 },
        ],
        rows: dateRows,
      });
    }
  }

  // -------------------------------------------------------------------------
  // ABA 3: BASE DETALHADA (Vínculo Completo PLT → OLPN → SKU)
  // -------------------------------------------------------------------------
  const wsBase = addExecutiveWorksheet(workbook, 'Base Detalhada', { freezeRow: 4 });
  const linkRows: (string | number)[][] = [];
  for (const p of targetPlts) {
    for (const o of p.olpns) {
      for (const s of o.skus) {
        linkRows.push([
          getExpedicaoOrderGroupLabel(p.orderGroup),
          p.plt,
          p.ondaLabel || '—',
          p.tipoOrdemLabel || '—',
          p.dateLabel || '—',
          p.daysOld ?? '—',
          p.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
          o.olpn,
          s.sku,
          s.qty,
        ]);
      }
    }
  }

  applyExecutiveBanner(
    wsBase,
    10,
    `EXPEDIÇÃO · ${scopeTitle} — BASE DETALHADA (PLT → OLPN → SKU)`,
    `${subtitleBase}  |  ${linkRows.length.toLocaleString('pt-BR')} registros`,
    accentHex
  );

  addExecutiveTable(wsBase, {
    tableName: 'Tabela_Expedicao_Base',
    startRow: 4,
    columns: [
      { name: 'Grupo', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 18 },
      { name: 'PLT', kind: 'mono', minWidth: 18 },
      { name: 'Onda', kind: 'mono', minWidth: 14 },
      { name: 'Tipo da Ordem', kind: 'text', minWidth: 18 },
      { name: 'Data', kind: 'center', minWidth: 13 },
      { name: 'Dias', kind: 'center', minWidth: 8 },
      { name: 'Status', kind: 'status', minWidth: 20 },
      { name: 'OLPN', kind: 'mono', minWidth: 20 },
      { name: 'SKU', kind: 'mono', minWidth: 20 },
      { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
    ],
    rows: linkRows,
  });

  const suffix = onlyPending
    ? '_pendentes_5d'
    : filterGroup
      ? `_${filterGroup}`
      : '_cabide_b2b';
  await downloadExecutiveWorkbook(workbook, `expedicao${suffix}_${safeLabel}.xlsx`);
}

// ============================================================================
// EXPEDIÇÃO · DESTINOS (COLUNA I) + DE/PARA
// ============================================================================

export function normalizeDestinoCodeKey(raw: string | undefined | null): string {
  if (!raw) return '';
  let s = String(raw)
    .replace(/[\t\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
  if (!s) return '';
  // Strip trailing .0 from numeric Excel values like "104.0"
  if (/^\d+\.0+$/.test(s)) {
    s = s.replace(/\.0+$/, '');
  }
  return s;
}

export function buildDestinoLookupMap(
  mapping: ExpedicaoDestinoMappingConfig | null | undefined
): Map<string, ExpedicaoDestinoMappingRule> {
  const map = new Map<string, ExpedicaoDestinoMappingRule>();
  if (!mapping?.rules || mapping.rules.length === 0) return map;
  for (const rule of mapping.rules) {
    const key = normalizeDestinoCodeKey(rule.code);
    if (!key || !rule.label?.trim()) continue;
    map.set(key, rule);
    if (/^0+\d+$/.test(key)) {
      const stripped = key.replace(/^0+/, '');
      if (stripped && !map.has(stripped)) {
        map.set(stripped, rule);
      }
    }
  }
  return map;
}

export function resolveDestinoRule(
  rawCode: string | undefined | null,
  lookupMap: Map<string, ExpedicaoDestinoMappingRule>
): ExpedicaoDestinoMappingRule | null {
  if (lookupMap.size === 0) return null;
  const key = normalizeDestinoCodeKey(rawCode);
  if (!key) return null;
  const exact = lookupMap.get(key);
  if (exact) return exact;
  if (/^0+\d+$/.test(key)) {
    const stripped = key.replace(/^0+/, '');
    if (stripped) {
      const found = lookupMap.get(stripped);
      if (found) return found;
    }
  }
  return null;
}

export function parseExpedicaoDestinoDeParaWorkbook(
  workbook: ParsedWorkbookData
): ExpedicaoDestinoMappingConfig {
  // Pick the sheet with the most populated rows (minimum 2 columns)
  let bestSheet = workbook.sheets[0];
  let bestScore = -1;
  for (const sheet of workbook.sheets) {
    if (!sheet || !sheet.rows || sheet.rows.length === 0) continue;
    let nonEmptyTwoCol = 0;
    const lim = Math.min(sheet.rows.length, 80);
    for (let r = 0; r < lim; r++) {
      const row = sheet.rows[r];
      if (!row) continue;
      let filled = 0;
      for (let c = 0; c < Math.min(row.length, 12); c++) {
        if (getCellText(row[c])) filled++;
      }
      if (filled >= 2) nonEmptyTwoCol++;
    }
    const score = nonEmptyTwoCol * 100 + Math.min(sheet.rowCount, 50000);
    if (score > bestScore) {
      bestScore = score;
      bestSheet = sheet;
    }
  }

  if (!bestSheet || !bestSheet.rows || bestSheet.rows.length === 0) {
    throw new Error('A planilha de De/Para está vazia ou não possui colunas legíveis.');
  }

  // Find first non-empty row as candidate header
  let firstRowIdx = 0;
  while (firstRowIdx < bestSheet.rows.length) {
    const row = bestSheet.rows[firstRowIdx];
    if (row && row.some((cell) => getCellText(cell) !== '')) break;
    firstRowIdx++;
  }
  const firstRow = bestSheet.rows[firstRowIdx];
  if (!firstRow) {
    throw new Error('Nenhuma linha válida encontrada na planilha de De/Para.');
  }

  const maxCols = Math.min(
    Math.max(bestSheet.colCount || 0, firstRow.length, 2),
    20
  );

  const normHeaders = Array.from({ length: maxCols }, (_, c) =>
    getCellText(firstRow[c])
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .replace(/[_\-.]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
  );

  const codeHeaderRe =
    /^(?:DE|COD|CODIGO|NUM|NUMERO|ID|COLUNA I|COL I|LOJA|FILIAL|SITE|STORE|CD|DESTINO COD|COD DESTINO|CHAVE|REF|REFERENCIA)$|\b(?:CODIGO|COD|NUMERO|COLUNA I|COL I|ID DESTINO|COD LOJA|COD FILIAL|COD DESTINO)\b/;
  const nameHeaderRe =
    /^(?:PARA|DESTINO|NOME|DESCRICAO|DESC|LOJA|FILIAL|RAZAO|RAZAO SOCIAL|UNIDADE|LOCAL|CLIENTE|CIDADE|NOME DESTINO|DESCRICAO DESTINO)$|\b(?:DESTINO|DESCRICAO|NOME|RAZAO|UNIDADE|CLIENTE|LOCAL)\b/;
  const extraHeaderRe =
    /\b(?:UF|ESTADO|REGIAO|CIDADE|ROTA|CANAL|TIPO|TRANSPORTADORA|OBSERVACAO|OBS|ENDERECO|GRUPO)\b/;

  let codeColIdx = -1;
  let nameColIdx = -1;
  let extraColIdx = -1;

  for (let c = 0; c < maxCols; c++) {
    const h = normHeaders[c] || '';
    if (!h) continue;
    if (codeColIdx < 0 && codeHeaderRe.test(h)) {
      codeColIdx = c;
    }
  }
  for (let c = 0; c < maxCols; c++) {
    if (c === codeColIdx) continue;
    const h = normHeaders[c] || '';
    if (!h) continue;
    if (nameColIdx < 0 && nameHeaderRe.test(h)) {
      nameColIdx = c;
    }
  }
  for (let c = 0; c < maxCols; c++) {
    if (c === codeColIdx || c === nameColIdx) continue;
    const h = normHeaders[c] || '';
    if (!h) continue;
    if (extraColIdx < 0 && extraHeaderRe.test(h)) {
      extraColIdx = c;
    }
  }

  const hasDetectedHeader = codeColIdx >= 0 || nameColIdx >= 0;

  if (codeColIdx < 0) codeColIdx = 0;
  if (nameColIdx < 0) {
    nameColIdx = codeColIdx === 0 ? 1 : 0;
  }

  // Fallback check: if row 0 has text in both cols and row 1 has a numeric code in codeColIdx, treat row 0 as header
  let startIdx = firstRowIdx;
  if (hasDetectedHeader) {
    startIdx = firstRowIdx + 1;
  } else if (bestSheet.rows.length > firstRowIdx + 1) {
    const c0 = getCellText(firstRow[codeColIdx]);
    const c1 = getCellText(bestSheet.rows[firstRowIdx + 1]?.[codeColIdx]);
    if (c0 && !/^\d+$/.test(c0) && c1 && /^\d+$/.test(c1)) {
      startIdx = firstRowIdx + 1;
    }
  }

  const rulesByKey = new Map<string, ExpedicaoDestinoMappingRule>();
  for (let r = startIdx; r < bestSheet.rows.length; r++) {
    const row = bestSheet.rows[r];
    if (!row) continue;
    const rawCode = cleanExpedicaoCode(row[codeColIdx]);
    const rawLabel = getCellText(row[nameColIdx]).replace(/[\t\r\n]+/g, ' ').trim();
    const rawExtra =
      extraColIdx >= 0
        ? getCellText(row[extraColIdx]).replace(/[\t\r\n]+/g, ' ').trim()
        : '';

    const normKey = normalizeDestinoCodeKey(rawCode);
    if (!normKey || !rawLabel) continue;
    rulesByKey.set(normKey, {
      code: normKey,
      label: rawLabel.slice(0, 120),
      ...(rawExtra ? { extra: rawExtra.slice(0, 80) } : {}),
    });
  }

  const rules = Array.from(rulesByKey.values()).sort((a, b) =>
    a.code.localeCompare(b.code, 'pt-BR', { numeric: true })
  );

  if (rules.length === 0) {
    throw new Error(
      'Nenhum par Código (Coluna I) → Destino foi encontrado na planilha. Verifique se a Coluna A possui o código/número e a Coluna B possui o nome do destino.'
    );
  }

  return {
    fileName: workbook.fileName || 'depara_destinos.xlsx',
    sheetName: bestSheet.name || 'DePara',
    uploadedAtIso: new Date().toISOString(),
    rules,
  };
}

export interface ExpedicaoDestinoPltNode extends ExpedicaoPltNode {
  destinoCode: string;
  destinoDisplayCode: string;
  destinoName: string | null;
  destinoExtra: string | null;
  isDestinoMapped: boolean;
  isDestinoUnassigned: boolean;
}

export interface ExpedicaoDestinoGroup {
  destinoKey: string;
  code: string;
  displayCode: string;
  mappedName: string | null;
  extraInfo: string | null;
  displayTitle: string;
  isMapped: boolean;
  isUnassigned: boolean;
  totalPecas: number;
  uniquePlts: number;
  uniqueOlpns: number;
  uniqueSkus: number;
  rowCount: number;
  sharePecas: number;
  pendingPlts: number;
  pendingPecas: number;
  plts: ExpedicaoDestinoPltNode[];
}

export interface ExpedicaoDestinoOlpnItem extends ExpedicaoOlpnSummaryItem {
  destinoCode: string;
  destinoDisplayCode: string;
  destinoName: string | null;
  isDestinoMapped: boolean;
}

export interface ExpedicaoDestinoSkuItem {
  sku: string;
  isUnassigned: boolean;
  uniqueDestinos: number;
  uniquePlts: number;
  uniqueOlpns: number;
  totalPecas: number;
  rowCount: number;
  sharePecas: number;
  destinos: { code: string; label: string }[];
  plts: string[];
  olpns: string[];
}

export interface ExpedicaoDestinosAnalytics {
  totals: {
    totalPecas: number;
    uniqueDestinos: number;
    mappedDestinos: number;
    unmappedDestinos: number;
    uniquePlts: number;
    uniqueOlpns: number;
    uniqueSkus: number;
    pendingPlts: number;
    pendingPecas: number;
  };
  destinos: ExpedicaoDestinoGroup[];
  flatPlts: ExpedicaoDestinoPltNode[];
  flatOlpns: ExpedicaoDestinoOlpnItem[];
  flatSkus: ExpedicaoDestinoSkuItem[];
  availableDestinos: { code: string; label: string; isMapped: boolean; totalPecas: number }[];
  availableOndas: string[];
  availableTiposOrdem: string[];
  availableDates: { iso: string; label: string; daysOld: number | null; isPending: boolean }[];
  hasDestinoData: boolean;
  hasDateData: boolean;
  referenceDateIso: string;
  referenceDateLabel: string;
  destinoHeader: string;
}

export function buildExpedicaoDestinosAnalytics(
  summary: ExpedicaoCloudSummary,
  mapping: ExpedicaoDestinoMappingConfig | null | undefined,
  reportDateIso?: string
): ExpedicaoDestinosAnalytics {
  const isGrouped = summary.rowFormat === 'v2_grouped' || summary.rowFormat === 'v3_destinos';
  const rows = unpackExpedicaoRows(summary.packedRows, summary.rowFormat);
  const pltMetaMap = unpackPltMetaMap(summary.pltMetaPacked, summary.rowFormat);
  const lookupMap = buildDestinoLookupMap(mapping);

  const hasDestinoData =
    summary.rowFormat === 'v3_destinos' || rows.some((r) => Boolean((r.destino || '').trim()));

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
  const validReportIso =
    reportDateIso && /^\d{4}-\d{2}-\d{2}$/.test(reportDateIso) ? reportDateIso : null;
  let referenceDateIso = validReportIso || detectedMaxDateIso || getTodayIsoDate();
  if (validReportIso && detectedMaxDateIso && detectedMaxDateIso > validReportIso) {
    referenceDateIso = detectedMaxDateIso;
  }
  const referenceDateLabel = formatIsoDatePtBr(referenceDateIso);

  const lookupPltMeta = (group: ExpedicaoOrderGroup, rawPlt: string) =>
    isGrouped ? pltMetaMap.get(makeGroupPltKey(group, rawPlt)) : pltMetaMap.get(rawPlt);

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
  interface AccDestPlt {
    nodeKey: string;
    destinoCode: string;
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
  interface AccDestGroup {
    code: string;
    isUnassigned: boolean;
    totalPecas: number;
    rowCount: number;
    pltSet: Set<string>;
    olpnSet: Set<string>;
    skuSet: Set<string>;
    pltMap: Map<string, AccDestPlt>;
  }

  const destMap = new Map<string, AccDestGroup>();
  const flatOlpnMap = new Map<
    string,
    {
      nodeKey: string;
      destinoCode: string;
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
      destinoSet: Set<string>;
      pltSet: Set<string>;
      olpnSet: Set<string>;
      totalPecas: number;
      rowCount: number;
    }
  >();

  let totalPecasAcc = 0;
  const globalPltSet = new Set<string>();
  const globalOlpnSet = new Set<string>();
  const globalSkuSet = new Set<string>();

  for (const r of rows) {
    const qty = Number.isFinite(r.qty) ? r.qty : 0;
    const rc = Number.isFinite(r.rowCount) && r.rowCount > 0 ? r.rowCount : 1;
    totalPecasAcc += qty;

    const destCode = normalizeDestinoCodeKey(r.destino);
    const destUnassigned = !destCode;
    const pltDisplay = r.plt || UNASSIGNED_PLT_LABEL;
    const pltUnassigned = !r.plt;
    const olpnDisplay = r.olpn || UNASSIGNED_OLPN_LABEL;
    const olpnUnassigned = !r.olpn;
    const skuDisplay = r.sku || UNASSIGNED_SKU_LABEL;
    const skuUnassigned = !r.sku;

    if (!pltUnassigned) globalPltSet.add(r.plt);
    if (!olpnUnassigned) globalOlpnSet.add(r.olpn);
    if (!skuUnassigned) globalSkuSet.add(r.sku);

    const rowGroup: ExpedicaoOrderGroup = isGrouped
      ? r.orderGroup || 'outros'
      : classifyExpedicaoOrderTypes(pltMetaMap.get(r.plt)?.tiposOrdem || []);

    let dGroup = destMap.get(destCode);
    if (!dGroup) {
      dGroup = {
        code: destCode,
        isUnassigned: destUnassigned,
        totalPecas: 0,
        rowCount: 0,
        pltSet: new Set(),
        olpnSet: new Set(),
        skuSet: new Set(),
        pltMap: new Map(),
      };
      destMap.set(destCode, dGroup);
    }
    dGroup.totalPecas += qty;
    dGroup.rowCount += rc;
    if (!pltUnassigned) dGroup.pltSet.add(r.plt);
    if (!olpnUnassigned) dGroup.olpnSet.add(r.olpn);
    if (!skuUnassigned) dGroup.skuSet.add(r.sku);

    const pltNodeKey = `${destCode || '__NONE__'}::${rowGroup}::${pltDisplay}`;
    let pltNode = dGroup.pltMap.get(pltNodeKey);
    if (!pltNode) {
      pltNode = {
        nodeKey: pltNodeKey,
        destinoCode: destCode,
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
      dGroup.pltMap.set(pltNodeKey, pltNode);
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
      skuNode = { sku: skuDisplay, isUnassigned: skuUnassigned, qty: 0, rowCount: 0 };
      olpnNode.skuMap.set(skuDisplay, skuNode);
    }
    skuNode.qty += qty;
    skuNode.rowCount += rc;

    const flatOlpnKey = `${destCode || '__NONE__'}::${rowGroup}::${olpnDisplay}`;
    let fOlpn = flatOlpnMap.get(flatOlpnKey);
    if (!fOlpn) {
      fOlpn = {
        nodeKey: flatOlpnKey,
        destinoCode: destCode,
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
      flatOlpnMap.set(flatOlpnKey, fOlpn);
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
        destinoSet: new Set(),
        pltSet: new Set(),
        olpnSet: new Set(),
        totalPecas: 0,
        rowCount: 0,
      };
      flatSkuMap.set(skuDisplay, fSku);
    }
    fSku.totalPecas += qty;
    fSku.rowCount += rc;
    if (!destUnassigned) fSku.destinoSet.add(destCode);
    if (!pltUnassigned) fSku.pltSet.add(r.plt);
    if (!olpnUnassigned) fSku.olpnSet.add(r.olpn);
  }

  const grandTotal = summary.totalPecas > 0 ? summary.totalPecas : totalPecasAcc;
  const flatPlts: ExpedicaoDestinoPltNode[] = [];
  let mappedDestinosCount = 0;
  let unmappedDestinosCount = 0;
  const pendingPltSet = new Set<string>();
  let pendingPecasTotal = 0;

  const destinos: ExpedicaoDestinoGroup[] = Array.from(destMap.values())
    .sort((a, b) => {
      if (a.isUnassigned !== b.isUnassigned) return a.isUnassigned ? 1 : -1;
      if (b.totalPecas !== a.totalPecas) return b.totalPecas - a.totalPecas;
      return a.code.localeCompare(b.code, 'pt-BR', { numeric: true });
    })
    .map((d) => {
      const rule = d.isUnassigned ? null : resolveDestinoRule(d.code, lookupMap);
      const mappedName = rule?.label || null;
      const extraInfo = rule?.extra || null;
      const isMapped = Boolean(mappedName);
      if (!d.isUnassigned) {
        if (isMapped) mappedDestinosCount++;
        else unmappedDestinosCount++;
      }

      const displayCode = d.isUnassigned ? UNASSIGNED_DESTINO_LABEL : d.code;
      const displayTitle = d.isUnassigned
        ? UNASSIGNED_DESTINO_LABEL
        : mappedName
          ? `${d.code} · ${mappedName}`
          : d.code;

      let dPendingPlts = 0;
      let dPendingPecas = 0;

      const plts: ExpedicaoDestinoPltNode[] = Array.from(d.pltMap.values())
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

          if (isPending) {
            dPendingPlts++;
            dPendingPecas += p.totalPecas;
            if (!p.isUnassigned) pendingPltSet.add(p.plt);
            pendingPecasTotal += p.totalPecas;
          }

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

          const node: ExpedicaoDestinoPltNode = {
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
            destinoCode: d.code,
            destinoDisplayCode: displayCode,
            destinoName: mappedName,
            destinoExtra: extraInfo,
            isDestinoMapped: isMapped,
            isDestinoUnassigned: d.isUnassigned,
          };
          flatPlts.push(node);
          return node;
        });

      return {
        destinoKey: d.code || '__NONE__',
        code: d.code,
        displayCode,
        mappedName,
        extraInfo,
        displayTitle,
        isMapped,
        isUnassigned: d.isUnassigned,
        totalPecas: Number(d.totalPecas.toFixed(4)),
        uniquePlts: d.pltSet.size,
        uniqueOlpns: d.olpnSet.size,
        uniqueSkus: d.skuSet.size,
        rowCount: d.rowCount,
        sharePecas: grandTotal > 0 ? (d.totalPecas / grandTotal) * 100 : 0,
        pendingPlts: dPendingPlts,
        pendingPecas: Number(dPendingPecas.toFixed(4)),
        plts,
      };
    });

  flatPlts.sort((a, b) => {
    if (a.isUnassigned !== b.isUnassigned) return a.isUnassigned ? 1 : -1;
    if (b.totalPecas !== a.totalPecas) return b.totalPecas - a.totalPecas;
    return a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true });
  });

  const flatOlpns: ExpedicaoDestinoOlpnItem[] = Array.from(flatOlpnMap.values())
    .sort((a, b) => {
      if (a.isUnassigned !== b.isUnassigned) return a.isUnassigned ? 1 : -1;
      if (b.totalPecas !== a.totalPecas) return b.totalPecas - a.totalPecas;
      return a.olpn.localeCompare(b.olpn, 'pt-BR', { numeric: true });
    })
    .map((o) => {
      const rule = o.destinoCode ? resolveDestinoRule(o.destinoCode, lookupMap) : null;
      const ondaSet = new Set<string>();
      const tipoSet = new Set<string>();
      const dateSet = new Set<string>();
      for (const rawPlt of o.rawPltKeys) {
        const meta = lookupPltMeta(o.orderGroup, rawPlt);
        if (meta) {
          for (const v of meta.ondas) ondaSet.add(v);
          for (const v of meta.tiposOrdem) tipoSet.add(v);
          for (const dt of meta.dates) dateSet.add(dt);
        }
      }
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
        tiposOrdem: Array.from(tipoSet).sort((a, b) =>
          a.localeCompare(b, 'pt-BR', { numeric: true })
        ),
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
        destinoCode: o.destinoCode,
        destinoDisplayCode: o.destinoCode || UNASSIGNED_DESTINO_LABEL,
        destinoName: rule?.label || null,
        isDestinoMapped: Boolean(rule?.label),
      };
    });

  const flatSkus: ExpedicaoDestinoSkuItem[] = Array.from(flatSkuMap.values())
    .sort((a, b) => {
      if (a.isUnassigned !== b.isUnassigned) return a.isUnassigned ? 1 : -1;
      if (b.totalPecas !== a.totalPecas) return b.totalPecas - a.totalPecas;
      return a.sku.localeCompare(b.sku, 'pt-BR', { numeric: true });
    })
    .map((s) => {
      const destList = Array.from(s.destinoSet)
        .sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true }))
        .map((code) => {
          const rule = resolveDestinoRule(code, lookupMap);
          return {
            code,
            label: rule?.label ? `${code} · ${rule.label}` : code,
          };
        });
      return {
        sku: s.sku,
        isUnassigned: s.isUnassigned,
        uniqueDestinos: s.destinoSet.size,
        uniquePlts: s.pltSet.size,
        uniqueOlpns: s.olpnSet.size,
        totalPecas: s.totalPecas,
        rowCount: s.rowCount,
        sharePecas: grandTotal > 0 ? (s.totalPecas / grandTotal) * 100 : 0,
        destinos: destList,
        plts: Array.from(s.pltSet).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true })),
        olpns: Array.from(s.olpnSet).sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true })),
      };
    });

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

  const uniqueDestinosCount = destinos.filter((d) => !d.isUnassigned).length;

  return {
    totals: {
      totalPecas: summary.totalPecas,
      uniqueDestinos: uniqueDestinosCount,
      mappedDestinos: mappedDestinosCount,
      unmappedDestinos: unmappedDestinosCount,
      uniquePlts: globalPltSet.size,
      uniqueOlpns: globalOlpnSet.size,
      uniqueSkus: globalSkuSet.size,
      pendingPlts: pendingPltSet.size,
      pendingPecas: Number(pendingPecasTotal.toFixed(4)),
    },
    destinos,
    flatPlts,
    flatOlpns,
    flatSkus,
    availableDestinos: destinos.map((d) => ({
      code: d.destinoKey,
      label: d.displayTitle,
      isMapped: d.isMapped,
      totalPecas: d.totalPecas,
    })),
    availableOndas: Array.from(allOndasSet).sort((a, b) =>
      a.localeCompare(b, 'pt-BR', { numeric: true })
    ),
    availableTiposOrdem: Array.from(allTiposSet).sort((a, b) =>
      a.localeCompare(b, 'pt-BR', { numeric: true })
    ),
    availableDates,
    hasDestinoData,
    hasDateData,
    referenceDateIso,
    referenceDateLabel,
    destinoHeader: summary.headers?.destino || 'Destino (Col. I)',
  };
}

export async function exportExpedicaoDestinosToExcel(
  summary: ExpedicaoCloudSummary,
  snapshotLabel: string,
  mapping: ExpedicaoDestinoMappingConfig | null | undefined,
  options?: {
    reportDateIso?: string;
    filterDestinoKey?: string;
    onlyPending?: boolean;
    accentHex?: string;
  }
): Promise<void> {
  const analytics = buildExpedicaoDestinosAnalytics(summary, mapping, options?.reportDateIso);
  const workbook = await createExecutiveWorkbook();
  const onlyPending = Boolean(options?.onlyPending);
  const filterDestKey = options?.filterDestinoKey && options.filterDestinoKey !== 'ALL'
    ? options.filterDestinoKey
    : null;
  const generatedAt = formatPtBrTimestamp(new Date());
  const accentHex = options?.accentHex || (onlyPending ? 'F43F5E' : '38BDF8');

  const targetDestinos = analytics.destinos
    .filter((d) => !filterDestKey || d.destinoKey === filterDestKey)
    .map((d) => {
      if (!onlyPending) return d;
      const pendPlts = d.plts.filter((p) => p.isPending);
      const pltSet = new Set<string>();
      const olpnSet = new Set<string>();
      const skuSet = new Set<string>();
      let pecas = 0;
      for (const p of pendPlts) {
        pecas += p.totalPecas;
        if (!p.isUnassigned) pltSet.add(p.plt);
        for (const o of p.olpns) {
          if (!o.isUnassigned) olpnSet.add(o.olpn);
          for (const s of o.skus) {
            if (!s.isUnassigned) skuSet.add(s.sku);
          }
        }
      }
      return {
        ...d,
        plts: pendPlts,
        totalPecas: pecas,
        uniquePlts: pltSet.size,
        uniqueOlpns: olpnSet.size,
        uniqueSkus: skuSet.size,
        pendingPlts: pltSet.size,
        pendingPecas: pecas,
      };
    })
    .filter((d) => d.plts.length > 0);

  const totalPecasScope = targetDestinos.reduce((s, d) => s + d.totalPecas, 0);
  const totalPltsScope = new Set(
    targetDestinos.flatMap((d) => d.plts.filter((p) => !p.isUnassigned).map((p) => p.plt))
  ).size;
  const totalOlpnsScope = new Set(
    targetDestinos.flatMap((d) =>
      d.plts.flatMap((p) => p.olpns.filter((o) => !o.isUnassigned).map((o) => o.olpn))
    )
  ).size;
  const totalSkusScope = new Set(
    targetDestinos.flatMap((d) =>
      d.plts.flatMap((p) =>
        p.olpns.flatMap((o) => o.skus.filter((s) => !s.isUnassigned).map((s) => s.sku))
      )
    )
  ).size;
  const mappedCountScope = targetDestinos.filter((d) => !d.isUnassigned && d.isMapped).length;

  const deParaNote = mapping
    ? `De/Para: ${mapping.fileName} (${mapping.rules.length.toLocaleString('pt-BR')} regras)`
    : 'Sem De/Para anexado';
  const subtitle = `Relatório: ${snapshotLabel || 'Expedição'}  |  ${deParaNote}  |  Gerado em ${generatedAt}  |  ${targetDestinos.length.toLocaleString('pt-BR')} destinos · ${totalPltsScope.toLocaleString('pt-BR')} PLTs · ${totalPecasScope.toLocaleString('pt-BR')} peças`;

  // ABA 1: RESUMO POR DESTINO
  const wsResumo = addExecutiveWorksheet(workbook, 'Resumo Destinos', {
    freezeRow: 7,
    showGridLines: false,
  });
  const resumoCols = 11;
  applyExecutiveBanner(
    wsResumo,
    resumoCols,
    `EXPEDIÇÃO · DESTINOS (COLUNA I)${onlyPending ? ' — PENDENTES (> 5 DIAS)' : ''}`,
    subtitle,
    accentHex
  );

  const kpiCards: ExecutiveKpiCard[] = [
    { label: 'DESTINOS (COL. I)', value: targetDestinos.length, numFmt: '#,##0', colSpan: 2 },
    {
      label: 'IDENTIFICADOS (DE/PARA)',
      value: mappedCountScope,
      numFmt: '#,##0',
      colSpan: 2,
      tone: mappedCountScope > 0 ? 'positive' : 'warning',
    },
    { label: 'PLTs ÚNICOS', value: totalPltsScope, numFmt: '#,##0' },
    { label: 'OLPNs ÚNICOS', value: totalOlpnsScope, numFmt: '#,##0' },
    { label: 'SKUs ÚNICOS', value: totalSkusScope, numFmt: '#,##0' },
    { label: 'PEÇAS TOTAL', value: totalPecasScope, numFmt: '#,##0', colSpan: 2 },
    {
      label: 'PEÇAS > 5 DIAS',
      value: targetDestinos.reduce((s, d) => s + d.pendingPecas, 0),
      numFmt: '#,##0',
      colSpan: 2,
      tone: targetDestinos.some((d) => d.pendingPecas > 0) ? 'negative' : 'positive',
    },
  ];
  const resumoTableStart = applyExecutiveKpiStrip(wsResumo, 4, kpiCards, accentHex);

  const resumoRows: (string | number)[][] = targetDestinos.map((d) => [
    d.displayCode,
    d.mappedName || 'Não mapeado',
    d.extraInfo || '—',
    d.isUnassigned ? 'Sem Destino' : d.isMapped ? 'Mapeado' : 'Sem De/Para',
    d.uniquePlts,
    d.uniqueOlpns,
    d.uniqueSkus,
    d.totalPecas,
    totalPecasScope > 0 ? d.totalPecas / totalPecasScope : 0,
    d.pendingPlts,
    d.pendingPecas,
  ]);

  addExecutiveTable(wsResumo, {
    tableName: 'Tabela_Expedicao_Destinos_Resumo',
    startRow: resumoTableStart,
    columns: [
      { name: 'Cód. Col. I', kind: 'mono', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 14 },
      { name: 'Destino (De/Para)', kind: 'bold', minWidth: 26, maxWidth: 42 },
      { name: 'Complemento', kind: 'text', minWidth: 16, maxWidth: 28 },
      { name: 'Status De/Para', kind: 'status', minWidth: 15 },
      { name: 'PLTs', kind: 'number', totals: 'sum', minWidth: 10 },
      { name: 'OLPNs', kind: 'number', totals: 'sum', minWidth: 11 },
      { name: 'SKUs', kind: 'number', totals: 'sum', minWidth: 11 },
      { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
      { name: '% Peças', kind: 'percent', totals: 'sum', minWidth: 11 },
      { name: 'PLTs > 5d', kind: 'number', totals: 'sum', minWidth: 12 },
      { name: 'Peças > 5d', kind: 'number', totals: 'sum', minWidth: 13 },
    ],
    rows: resumoRows,
  });

  // ABA 2: CONSOLIDADO POR PLT (Destino -> PLT -> OLPNs)
  const wsPlts = addExecutiveWorksheet(workbook, 'Consolidado PLT', { freezeRow: 4 });
  applyExecutiveBanner(
    wsPlts,
    13,
    'EXPEDIÇÃO · DESTINOS — CONSOLIDADO POR PLT',
    subtitle,
    accentHex
  );

  const pltRows: (string | number)[][] = [];
  for (const d of targetDestinos) {
    for (const p of d.plts) {
      const { text: olpnsText } = truncateCellList(p.olpns.map((o) => o.olpn));
      pltRows.push([
        d.displayCode,
        d.mappedName || 'Não mapeado',
        getExpedicaoOrderGroupLabel(p.orderGroup),
        p.plt,
        p.ondaLabel || '—',
        p.tipoOrdemLabel || '—',
        p.dateLabel || '—',
        p.daysOld !== null ? p.daysOld : '—',
        p.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
        p.uniqueOlpns,
        olpnsText,
        p.uniqueSkus,
        p.totalPecas,
      ]);
    }
  }

  addExecutiveTable(wsPlts, {
    tableName: 'Tabela_Expedicao_Destinos_PLT',
    startRow: 4,
    columns: [
      { name: 'Cód. Col. I', kind: 'mono', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 13 },
      { name: 'Destino (De/Para)', kind: 'bold', minWidth: 24, maxWidth: 38 },
      { name: 'Grupo', kind: 'text', minWidth: 16 },
      { name: 'PLT', kind: 'mono', totals: 'count', minWidth: 18 },
      { name: 'Onda', kind: 'mono', minWidth: 13 },
      { name: 'Tipo da Ordem', kind: 'text', minWidth: 17 },
      { name: 'Data', kind: 'center', minWidth: 13 },
      { name: 'Dias', kind: 'center', minWidth: 8 },
      { name: 'Status', kind: 'status', minWidth: 20 },
      { name: 'Qtd OLPNs', kind: 'number', totals: 'sum', minWidth: 12 },
      { name: 'OLPNs', kind: 'monoWrap', minWidth: 24, maxWidth: 34 },
      { name: 'Qtd SKUs', kind: 'number', totals: 'sum', minWidth: 11 },
      { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
    ],
    rows: pltRows,
  });

  // ABA 3: BASE DETALHADA (Destino -> PLT -> OLPN -> SKU)
  const wsDetail = addExecutiveWorksheet(workbook, 'Base Detalhada', { freezeRow: 4 });
  const detailRows: (string | number)[][] = [];
  for (const d of targetDestinos) {
    for (const p of d.plts) {
      for (const o of p.olpns) {
        for (const s of o.skus) {
          detailRows.push([
            d.displayCode,
            d.mappedName || 'Não mapeado',
            getExpedicaoOrderGroupLabel(p.orderGroup),
            p.plt,
            p.ondaLabel || '—',
            p.tipoOrdemLabel || '—',
            p.dateLabel || '—',
            p.daysOld ?? '—',
            p.isPending ? 'PENDENTE (> 5 dias)' : 'No Prazo',
            o.olpn,
            s.sku,
            s.qty,
          ]);
        }
      }
    }
  }

  applyExecutiveBanner(
    wsDetail,
    12,
    'EXPEDIÇÃO · DESTINOS — BASE DETALHADA (DESTINO → PLT → OLPN → SKU)',
    `${subtitle}  |  ${detailRows.length.toLocaleString('pt-BR')} registros`,
    accentHex
  );

  addExecutiveTable(wsDetail, {
    tableName: 'Tabela_Expedicao_Destinos_Base',
    startRow: 4,
    columns: [
      { name: 'Cód. Col. I', kind: 'mono', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 13 },
      { name: 'Destino (De/Para)', kind: 'bold', minWidth: 24, maxWidth: 38 },
      { name: 'Grupo', kind: 'text', minWidth: 16 },
      { name: 'PLT', kind: 'mono', minWidth: 18 },
      { name: 'Onda', kind: 'mono', minWidth: 13 },
      { name: 'Tipo da Ordem', kind: 'text', minWidth: 17 },
      { name: 'Data', kind: 'center', minWidth: 13 },
      { name: 'Dias', kind: 'center', minWidth: 8 },
      { name: 'Status', kind: 'status', minWidth: 20 },
      { name: 'OLPN', kind: 'mono', minWidth: 20 },
      { name: 'SKU', kind: 'mono', minWidth: 20 },
      { name: 'Peças', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
    ],
    rows: detailRows,
  });

  const safeLabel = sanitizeExcelFileSlug(snapshotLabel || 'expedicao', 36);
  const suffix = filterDestKey ? `_${sanitizeExcelFileSlug(filterDestKey, 20)}` : '';
  await downloadExecutiveWorkbook(workbook, `expedicao_destinos${suffix}_${safeLabel}.xlsx`);
}

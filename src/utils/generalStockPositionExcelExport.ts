import type { Cell, Worksheet } from 'exceljs';
import type {
  GeneralStockCategorySummary,
  GeneralStockFileRecord,
  GeneralStockMappingConfig,
} from '../types/warehouse';
import {
  colLetterToIndex,
  normalizeIlpnCode,
  normalizePltCode,
} from './excelParser';
import {
  compileMappingLookup,
  extractGeneralStockReportAnalytics,
  getReportDefaultIsoDate,
  mapDetailedCategoryToMacro,
  normalizeCategoryName,
  resolveEffectiveGeneralStockCategory,
  resolvePositionWithMapping,
} from './generalStockEngine';
import { formatIsoDatePtBr, getOngoingDayCutoffIso } from './snapshotStorage';
import {
  classifyCalendarDateTier,
  type ActiveTimeAlertTier,
} from './timeAlertTiers';

export const MIN_ILPN_PER_PLT = 16;

export interface LowIlpnPltItem {
  plt: string;
  positions: string[];
  primaryPosition: string;
  ruas: string[];
  primaryRua: string;
  ilpnCount: number;
  missingToMin: number;
  qtyL: number;
  qtyM: number;
  diff: number;
  rowCount: number;
}

export interface PosicaoEstoqueLowIlpnReportStats {
  reportId: string;
  dateIso: string;
  dateLabel: string;
  hasPltIlpnData: boolean;
  totalPlts: number;
  belowMinCount: number;
  atOrAboveMinCount: number;
  belowMinPct: number;
  belowMinPlts: LowIlpnPltItem[];
  allPltIlpnCounts: Map<string, number>;
}

export type LowIlpnComparisonTrend = 'positive' | 'negative' | 'neutral' | 'unavailable';

export interface PosicaoEstoqueLowIlpnComparison {
  minIlpn: number;
  current: PosicaoEstoqueLowIlpnReportStats;
  previous: PosicaoEstoqueLowIlpnReportStats | null;
  /** current.belowMinCount - previous.belowMinCount (negativo = redução = POSITIVO) */
  delta: number | null;
  deltaPct: number | null;
  trend: LowIlpnComparisonTrend;
  regularizedFromPrevCount: number;
  persistedBelowCount: number;
  newBelowCount: number;
}

export interface GeneralStockPositionExcelExportParams {
  category: GeneralStockCategorySummary;
  report: GeneralStockFileRecord;
  previousReport?: GeneralStockFileRecord | null;
  mapping?: GeneralStockMappingConfig | null;
  viewMode?: 'macro' | 'detailed';
  reportDateLabel: string;
  headers: {
    pos: string;
    colL: string;
    colM: string;
    colN: string;
  };
  activeFilterLabel: string;
  selectedDateKeys?: string[];
  selectedTier?: 'ALL' | ActiveTimeAlertTier;
}

interface EnrichedPositionRow {
  rowNumber: number;
  rawPosition: string;
  dateKey: string;
  dateLabel: string;
  plt: string;
  ilpn: string;
  commodity: string;
  department: string;
  qtyL: number;
  qtyM: number;
  diff: number;
}

interface ConsolidatedPositionRow {
  rawPosition: string;
  datas: Set<string>;
  plt: string;
  commodities: Set<string>;
  departments: Set<string>;
  ilpns: Set<string>;
  rowCount: number;
  qtyL: number;
  qtyM: number;
  diff: number;
}

interface PositionSummaryRow {
  rawPosition: string;
  pltsCount: number;
  ilpnsCount: number;
  qtyL: number;
  qtyM: number;
  diff: number;
  sharePct: number;
}

interface PositionDateSummaryRow {
  rawPosition: string;
  dateLabel: string;
  pltsCount: number;
  ilpnsCount: number;
  qtyL: number;
  qtyM: number;
  sharePct: number;
}

const BANNER_BG = '0F172A';
const HEADER_BG = '1E293B';
const SUBHEADER_BG = 'F1F5F9';
const ZEBRA_BG = 'F8FAFC';
const TOTAL_BG = 'E2E8F0';
const BORDER_COLOR = 'CBD5E1';
const BORDER_DARK = '94A3B8';
const EXCEL_CELL_SAFE_MAX_CHARS = 30000;

// Colunas fixas do Relatório de Estoque CDA conforme regra operacional:
// Coluna E = ILPN (4) | Coluna G = Commodities (6) | Coluna K = Departamento (10) | Coluna P = PLT (15)
const ILPN_COL_INDEX = colLetterToIndex('E');
const COMMODITY_COL_INDEX = colLetterToIndex('G');
const DEPARTMENT_COL_INDEX = colLetterToIndex('K');
const PLT_COL_INDEX = colLetterToIndex('P');

function formatPtBrTimestamp(date: Date): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()} às ${pad(
    date.getHours()
  )}:${pad(date.getMinutes())}`;
}

function sanitizeFileSlug(raw: string): string {
  return (
    raw
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-zA-Z0-9_-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .toLowerCase() || 'posicao'
  );
}

function normalizeAccentHex(hex: string | undefined): string {
  const clean = (hex || '').replace('#', '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(clean) ? clean : 'D8B878';
}

function isRealCode(val: string | undefined): boolean {
  if (!val) return false;
  const clean = val.trim();
  return (
    clean !== '' &&
    clean !== '—' &&
    clean !== '-' &&
    clean !== 'Sem identificação' &&
    clean !== 'Sem ILPN'
  );
}

/**
 * Extrai a RUA a partir do código de Posição.
 * Exemplos:
 * - "C1-A-01-1-P1" -> "Rua A"
 * - "C1-l-51-2-P2" -> "Rua L"
 * - "C2-B-02-6-P2" -> "Rua B"
 * - "RUA A" / "RUA 05" -> "Rua A" / "Rua 05"
 */
function extractRuaFromPosition(rawPosition: string | undefined | null): string {
  if (!rawPosition) return '—';
  const cleaned = rawPosition
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toUpperCase();
  if (!cleaned || cleaned === '-' || cleaned === '—') return '—';

  // Padrão principal: letra(s) logo após C1- (ou C2-, C3-, etc.), ex: C1-A-01-1-P1 -> Rua A
  const cMatch = cleaned.match(/^C\d+\s*-\s*([A-Z]+)(?:\b|[-_\s]|$)/);
  if (cMatch?.[1]) {
    return `Rua ${cMatch[1]}`;
  }

  // Padrão alternativo quando a própria posição já começa com RUA
  const ruaMatch = cleaned.match(/^RUA\s*[-_\s]*([A-Z0-9]+)\b/);
  if (ruaMatch?.[1]) {
    return `Rua ${ruaMatch[1]}`;
  }

  return '—';
}

function joinWithExcelSafeCap(
  items: string[],
  separator: string,
  fallbackEmpty = '—'
): string {
  if (items.length === 0) return fallbackEmpty;
  let result = '';
  for (let i = 0; i < items.length; i++) {
    const piece = i === 0 ? items[i] : `${separator}${items[i]}`;
    if (result.length + piece.length > EXCEL_CELL_SAFE_MAX_CHARS) {
      const remaining = items.length - i;
      return `${result}${separator}(+${remaining} na aba Base ILPNs)`;
    }
    result += piece;
  }
  return result;
}

function applyThinBorder(cell: Cell, color = BORDER_COLOR): void {
  cell.border = {
    top: { style: 'thin', color: { argb: `FF${color}` } },
    left: { style: 'thin', color: { argb: `FF${color}` } },
    bottom: { style: 'thin', color: { argb: `FF${color}` } },
    right: { style: 'thin', color: { argb: `FF${color}` } },
  };
}

function applyBanner(
  ws: Worksheet,
  colCount: number,
  title: string,
  subtitle: string,
  accentBarHex: string
): void {
  ws.mergeCells(1, 1, 1, colCount);
  ws.mergeCells(2, 1, 2, colCount);

  const r1 = ws.getRow(1);
  r1.height = 30;
  const titleCell = ws.getCell(1, 1);
  titleCell.value = title;
  titleCell.font = {
    name: 'Calibri',
    size: 14,
    bold: true,
    color: { argb: 'FFFFFFFF' },
  };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  titleCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: `FF${BANNER_BG}` },
  };

  const r2 = ws.getRow(2);
  r2.height = 20;
  const subCell = ws.getCell(2, 1);
  subCell.value = subtitle;
  subCell.font = {
    name: 'Calibri',
    size: 10,
    italic: false,
    color: { argb: 'FFDFC48F' },
  };
  subCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  subCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: `FF${BANNER_BG}` },
  };

  for (let c = 1; c <= colCount; c++) {
    ws.getCell(2, c).border = {
      bottom: { style: 'medium', color: { argb: `FF${accentBarHex}` } },
    };
  }

  ws.getRow(3).height = 10;
}

function styleTableHeaderRow(ws: Worksheet, rowNumber: number, colCount: number): void {
  const row = ws.getRow(rowNumber);
  row.height = 26;
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    cell.font = {
      name: 'Calibri',
      size: 10,
      bold: true,
      color: { argb: 'FFFFFFFF' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: `FF${HEADER_BG}` },
    };
    cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: false };
    applyThinBorder(cell, '334155');
  }
}

function styleTotalsRow(
  ws: Worksheet,
  rowNumber: number,
  colCount: number,
  numericCols: number[],
  percentCols: number[] = []
): void {
  const row = ws.getRow(rowNumber);
  row.height = 24;
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    cell.font = {
      name: 'Calibri',
      size: 10,
      bold: true,
      color: { argb: 'FF0F172A' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: `FF${TOTAL_BG}` },
    };
    cell.border = {
      top: { style: 'medium', color: { argb: `FF${BORDER_DARK}` } },
      bottom: { style: 'double', color: { argb: `FF${HEADER_BG}` } },
      left: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
      right: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
    };
    if (percentCols.includes(c)) {
      cell.numFmt = '0.0%';
      cell.alignment = { vertical: 'middle', horizontal: 'right' };
    } else if (numericCols.includes(c)) {
      cell.numFmt = '#,##0';
      cell.alignment = { vertical: 'middle', horizontal: 'right' };
    } else {
      cell.alignment = { vertical: 'middle', horizontal: 'left' };
    }
  }
}

function computeColumnWidths(
  headers: string[],
  rows: (string | number)[][],
  minWidths: number[],
  maxWidths: number[]
): number[] {
  const sampleLimit = Math.min(rows.length, 1500);
  return headers.map((header, idx) => {
    let maxLen = header.length + 4;
    for (let r = 0; r < sampleLimit; r++) {
      const val = rows[r]?.[idx];
      if (val === undefined || val === null) continue;
      const rawText =
        typeof val === 'number' ? Math.round(val).toLocaleString('pt-BR') : String(val);
      const longestLine = rawText
        .split('\n')
        .reduce((best, line) => (line.length > best ? line.length : best), 0);
      if (longestLine + 3 > maxLen) {
        maxLen = longestLine + 3;
      }
    }
    const minW = minWidths[idx] ?? 12;
    const maxW = maxWidths[idx] ?? 36;
    return Math.min(maxW, Math.max(minW, maxLen));
  });
}

function computeReportOngoingCutoffIso(
  report: GeneralStockFileRecord,
  packedLines?: string[]
): string | null {
  const buckets = report.cloudBuckets || [];
  const distinctDates = new Set<string>();
  const calendarDates = new Set<string>();
  for (const b of buckets) {
    if (!b?.d) continue;
    distinctDates.add(b.d);
    if (b.cd && /^\d{4}-\d{2}-\d{2}$/.test(b.d)) {
      calendarDates.add(b.d);
    }
  }
  if (packedLines && distinctDates.size <= 1) {
    for (let i = 0; i < packedLines.length; i++) {
      const line = packedLines[i];
      if (!line) continue;
      const t1 = line.indexOf('\t');
      if (t1 < 0) continue;
      const t2 = line.indexOf('\t', t1 + 1);
      if (t2 < 0) continue;
      const dk = line.slice(t1 + 1, t2);
      if (!dk) continue;
      distinctDates.add(dk);
      if (/^\d{4}-\d{2}-\d{2}$/.test(dk)) {
        calendarDates.add(dk);
      }
    }
  }
  if (distinctDates.size <= 1 || calendarDates.size === 0) return null;
  return getOngoingDayCutoffIso(report.uploadedAtIso, calendarDates, {
    reportDateIso: getReportDefaultIsoDate(report),
  });
}

function extractEnrichedCategoryRows(
  category: GeneralStockCategorySummary,
  report: GeneralStockFileRecord,
  mapping: GeneralStockMappingConfig | null | undefined,
  viewMode: 'macro' | 'detailed',
  selectedDateKeys: string[],
  selectedTier: 'ALL' | ActiveTimeAlertTier
): {
  rows: EnrichedPositionRow[];
  isCompleteRowSet: boolean;
  uniquePlts: number;
  uniqueIlpns: number;
} {
  const sheet =
    report?.workbook?.sheets?.[report.selectedSheetIndex] ?? report?.workbook?.sheets?.[0];
  const sheetRows = sheet?.rows ?? [];
  const hasSheetRows = sheetRows.length > 0;

  const pltSet = new Set<string>();
  const ilpnSet = new Set<string>();

  // Caminho 1: Planilha com linhas brutas em memória — lê diretamente Colunas E, G, K e P
  if (hasSheetRows && (category.rows || []).length > 0) {
    const enriched: EnrichedPositionRow[] = (category.rows || []).map((row) => {
      const rawSheetRow = sheetRows[row.rowNumber - 1];
      const parsedPlt =
        row.plt || (rawSheetRow ? normalizePltCode(rawSheetRow[PLT_COL_INDEX]) : null);
      const parsedIlpn =
        row.ilpn || (rawSheetRow ? normalizeIlpnCode(rawSheetRow[ILPN_COL_INDEX]) : null);
      const parsedCommodity =
        row.commodity || (rawSheetRow ? normalizeIlpnCode(rawSheetRow[COMMODITY_COL_INDEX]) : null);
      const parsedDepartment =
        row.department ||
        (rawSheetRow ? normalizeIlpnCode(rawSheetRow[DEPARTMENT_COL_INDEX]) : null);

      const plt = parsedPlt || '—';
      const ilpn = parsedIlpn || '—';
      const commodity = parsedCommodity || '—';
      const department = parsedDepartment || '—';
      if (parsedPlt) pltSet.add(parsedPlt);
      if (parsedIlpn) ilpnSet.add(parsedIlpn);

      return {
        rowNumber: row.rowNumber,
        rawPosition: row.rawPosition || '—',
        dateKey: row.dateKey || '',
        dateLabel: row.dateLabel || '—',
        plt,
        ilpn,
        commodity,
        department,
        qtyL: Number.isFinite(row.qtyL) ? row.qtyL : 0,
        qtyM: Number.isFinite(row.qtyM) ? row.qtyM : 0,
        diff: Number.isFinite(row.diff) ? row.diff : 0,
      };
    });

    enriched.sort(
      (a, b) =>
        a.qtyL - b.qtyL ||
        a.rawPosition.localeCompare(b.rawPosition, 'pt-BR', { numeric: true }) ||
        a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true }) ||
        a.ilpn.localeCompare(b.ilpn, 'pt-BR', { numeric: true })
    );

    return {
      rows: enriched,
      isCompleteRowSet: true,
      uniquePlts: pltSet.size,
      uniqueIlpns: ilpnSet.size,
    };
  }

  // Caminho 2: Relatório compactado com índice pltIlpnPacked (Col. E=ILPN, Col. G=Commodities, Col. K=Departamento, Col. P=PLT)
  // Resolve a categoria de cada linha pela mesma regra do dashboard (evita perder posições agrupadas em "(Demais variações)")
  if (report.pltIlpnPacked && report.pltIlpnPacked.trim() !== '') {
    const compiledLookup = compileMappingLookup(mapping);
    const categoryCache = new Map<string, string | null>();
    const targetCategoryName = category.category;
    const selectedDaySet = new Set<string>(selectedDateKeys);
    const lines = report.pltIlpnPacked.split('\n');
    const ongoingCutoffIso = computeReportOngoingCutoffIso(report, lines);
    const refMs = Date.now();
    const enriched: EnrichedPositionRow[] = [];
    let rowSeq = 1;

    const resolveRowCategory = (
      rawPosition: string,
      storedCatRaw: string
    ): { detailed: string | null; effective: string | null } => {
      const cacheKey = `${rawPosition}\t${storedCatRaw}`;
      if (categoryCache.has(cacheKey)) {
        const cachedDetailed = categoryCache.get(cacheKey) ?? null;
        return {
          detailed: cachedDetailed,
          effective:
            viewMode === 'macro' ? mapDetailedCategoryToMacro(cachedDetailed) : cachedDetailed,
        };
      }
      const rawForLookup = rawPosition === '(Coluna C vazia)' ? '' : rawPosition;
      const resolvedFromMapping = resolvePositionWithMapping(
        rawForLookup,
        compiledLookup,
        true
      ).category;
      const storedCat = storedCatRaw ? normalizeCategoryName(storedCatRaw) : null;
      const detailed = resolveEffectiveGeneralStockCategory(
        rawForLookup,
        resolvedFromMapping || storedCat
      );
      categoryCache.set(cacheKey, detailed);
      return {
        detailed,
        effective: viewMode === 'macro' ? mapDetailedCategoryToMacro(detailed) : detailed,
      };
    };

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (!line) continue;
      const parts = line.split('\t');
      if (parts.length < 7) continue;

      const rawPosition = parts[0] || '';
      const storedCatRaw = (parts[10] || '').trim();
      const { detailed: detailedCategory, effective: effectiveCategory } = resolveRowCategory(
        rawPosition,
        storedCatRaw
      );
      if (effectiveCategory !== targetCategoryName) continue;

      const dateKey = parts[1] || '';
      const dateLabel = parts[2] || '—';
      const isCal = /^\d{4}-\d{2}-\d{2}$/.test(dateKey);

      if (
        ongoingCutoffIso &&
        detailedCategory !== 'Posição de estoque' &&
        isCal &&
        dateKey >= ongoingCutoffIso
      ) {
        continue;
      }
      if (selectedDaySet.size > 0 && !selectedDaySet.has(dateKey)) continue;
      if (selectedTier !== 'ALL') {
        if (detailedCategory === 'Posição de estoque') continue;
        const tier = classifyCalendarDateTier(dateKey, isCal, refMs);
        if (tier !== selectedTier) continue;
      }

      const rawPlt = (parts[3] || '').trim();
      const rawIlpn = (parts[4] || '').trim();
      const qtyL = Number(parts[5]) || 0;
      const qtyM = Number(parts[6]) || 0;
      const rawCommodity = (parts[8] || '').trim();
      const rawDepartment = (parts[9] || '').trim();
      const diff = qtyL - qtyM;
      if (qtyL < 0 || qtyM < 0 || diff < 0) continue;

      const plt = isRealCode(rawPlt) ? rawPlt : '—';
      const ilpn = isRealCode(rawIlpn) ? rawIlpn : '—';
      const commodity = isRealCode(rawCommodity) ? rawCommodity : '—';
      const department = isRealCode(rawDepartment) ? rawDepartment : '—';
      if (plt !== '—') pltSet.add(plt);
      if (ilpn !== '—') ilpnSet.add(ilpn);

      enriched.push({
        rowNumber: rowSeq++,
        rawPosition,
        dateKey,
        dateLabel,
        plt,
        ilpn,
        commodity,
        department,
        qtyL,
        qtyM,
        diff,
      });
    }

    if (enriched.length > 0) {
      enriched.sort(
        (a, b) =>
          a.qtyL - b.qtyL ||
          a.rawPosition.localeCompare(b.rawPosition, 'pt-BR', { numeric: true }) ||
          a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true }) ||
          a.ilpn.localeCompare(b.ilpn, 'pt-BR', { numeric: true })
      );

      return {
        rows: enriched,
        isCompleteRowSet: true,
        uniquePlts: pltSet.size,
        uniqueIlpns: ilpnSet.size,
      };
    }
  }

  // Caminho 3 (fallback para arquivos antigos sem pltIlpnPacked): usa variations para preservar 100% dos totais
  const fallbackRows: EnrichedPositionRow[] = (category.rows || []).map((row) => ({
    rowNumber: row.rowNumber,
    rawPosition: row.rawPosition || '—',
    dateKey: row.dateKey || '',
    dateLabel: row.dateLabel || '—',
    plt: row.plt || '—',
    ilpn: row.ilpn || '—',
    commodity: row.commodity || '—',
    department: row.department || '—',
    qtyL: Number.isFinite(row.qtyL) ? row.qtyL : 0,
    qtyM: Number.isFinite(row.qtyM) ? row.qtyM : 0,
    diff: Number.isFinite(row.diff) ? row.diff : 0,
  }));

  fallbackRows.sort(
    (a, b) =>
      a.qtyL - b.qtyL ||
      a.rawPosition.localeCompare(b.rawPosition, 'pt-BR', { numeric: true }) ||
      a.rowNumber - b.rowNumber
  );

  return {
    rows: fallbackRows,
    isCompleteRowSet: false,
    uniquePlts: 0,
    uniqueIlpns: 0,
  };
}

function buildConsolidatedPositionRows(
  enrichedRows: EnrichedPositionRow[],
  category: GeneralStockCategorySummary,
  isCompleteRowSet: boolean,
  fallbackDateLabel: string
): ConsolidatedPositionRow[] {
  const map = new Map<string, ConsolidatedPositionRow>();

  if (isCompleteRowSet && enrichedRows.length > 0) {
    for (const row of enrichedRows) {
      const hasPlt = isRealCode(row.plt);
      const cleanPlt = hasPlt ? row.plt.trim() : '—';

      // Agrupamento idêntico à aba PICKING:
      // - Com PLT (Col. P): 1 linha por Posição + PLT listando Commodities, Departamento e ILPNs
      // - Sem PLT: 1 linha por Posição + Data
      const groupKey = hasPlt
        ? `PLT__${row.rawPosition}__${cleanPlt}`
        : `NOPLT__${row.rawPosition}__${row.dateLabel}`;

      let bucket = map.get(groupKey);
      if (!bucket) {
        bucket = {
          rawPosition: row.rawPosition,
          datas: new Set<string>(),
          plt: cleanPlt,
          commodities: new Set<string>(),
          departments: new Set<string>(),
          ilpns: new Set<string>(),
          rowCount: 0,
          qtyL: 0,
          qtyM: 0,
          diff: 0,
        };
        map.set(groupKey, bucket);
      }

      if (row.dateLabel && row.dateLabel !== '—') {
        bucket.datas.add(row.dateLabel);
      }
      if (isRealCode(row.commodity)) {
        bucket.commodities.add(row.commodity.trim());
      }
      if (isRealCode(row.department)) {
        bucket.departments.add(row.department.trim());
      }
      if (isRealCode(row.ilpn)) {
        bucket.ilpns.add(row.ilpn.trim());
      }
      bucket.rowCount += 1;
      bucket.qtyL += row.qtyL;
      bucket.qtyM += row.qtyM;
      bucket.diff += row.diff;
    }
  } else {
    for (const v of category.variations || []) {
      map.set(v.rawPosition, {
        rawPosition: v.rawPosition,
        datas: new Set<string>(fallbackDateLabel ? [fallbackDateLabel] : []),
        plt: '—',
        commodities: new Set<string>(),
        departments: new Set<string>(),
        ilpns: new Set<string>(),
        rowCount: v.rowCount ?? 0,
        qtyL: v.totalL ?? 0,
        qtyM: v.totalM ?? 0,
        diff: v.diff ?? 0,
      });
    }
  }

  // Classificação em Quantidade do MENOR para o MAIOR
  return Array.from(map.values()).sort(
    (a, b) =>
      a.qtyL - b.qtyL ||
      a.rawPosition.localeCompare(b.rawPosition, 'pt-BR', { numeric: true }) ||
      a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true })
  );
}

/**
 * Calcula quantos PLTs (Col. P) na categoria "Posição de estoque" possuem
 * menos de 16 ILPNs distintos (Col. E) em um relatório de Estoque Geral.
 */
export function computePosicaoEstoqueLowIlpnStats(
  report: GeneralStockFileRecord,
  mapping?: GeneralStockMappingConfig | null,
  options?: { selectedDateKeys?: string[] }
): PosicaoEstoqueLowIlpnReportStats {
  const dateIso = getReportDefaultIsoDate(report);
  const dateLabel = formatIsoDatePtBr(dateIso);
  const selectedDateKeys = options?.selectedDateKeys ?? [];
  const selectedDaySet = new Set<string>(selectedDateKeys);

  interface PltAgg {
    ilpns: Set<string>;
    positions: Set<string>;
    ruas: Set<string>;
    qtyL: number;
    qtyM: number;
    diff: number;
    rowCount: number;
  }

  const pltMap = new Map<string, PltAgg>();
  let hasPltIlpnData = false;

  const pushRowToPlt = (
    rawPlt: string | null | undefined,
    rawIlpn: string | null | undefined,
    rawPosition: string,
    qtyL: number,
    qtyM: number,
    diff: number
  ) => {
    if (!isRealCode(rawPlt ?? undefined)) return;
    const plt = (rawPlt as string).trim();
    let agg = pltMap.get(plt);
    if (!agg) {
      agg = {
        ilpns: new Set<string>(),
        positions: new Set<string>(),
        ruas: new Set<string>(),
        qtyL: 0,
        qtyM: 0,
        diff: 0,
        rowCount: 0,
      };
      pltMap.set(plt, agg);
    }
    if (isRealCode(rawIlpn ?? undefined)) {
      agg.ilpns.add((rawIlpn as string).trim());
    }
    const cleanPos = (rawPosition || '').trim();
    if (cleanPos && cleanPos !== '—') {
      agg.positions.add(cleanPos);
      const rua = extractRuaFromPosition(cleanPos);
      if (rua !== '—') agg.ruas.add(rua);
    }
    agg.qtyL += qtyL;
    agg.qtyM += qtyM;
    agg.diff += diff;
    agg.rowCount += 1;
  };

  // Caminho 1: Planilha bruta em memória
  const sheet =
    report?.workbook?.sheets?.[report.selectedSheetIndex] ?? report?.workbook?.sheets?.[0];
  const sheetRows = sheet?.rows ?? [];

  if (sheetRows.length > 0) {
    hasPltIlpnData = true;
    const analytics = extractGeneralStockReportAnalytics(
      report,
      mapping ?? null,
      selectedDateKeys.length > 0 ? { selectedDateKeys } : undefined
    );
    const posCat = (analytics.categories || []).find(
      (c) => c?.category === 'Posição de estoque'
    );
    const rows = posCat?.rows || [];
    for (const row of rows) {
      const rawSheetRow = sheetRows[row.rowNumber - 1];
      const parsedPlt =
        row.plt || (rawSheetRow ? normalizePltCode(rawSheetRow[PLT_COL_INDEX]) : null);
      const parsedIlpn =
        row.ilpn || (rawSheetRow ? normalizeIlpnCode(rawSheetRow[ILPN_COL_INDEX]) : null);
      const qtyL = Number.isFinite(row.qtyL) ? row.qtyL : 0;
      const qtyM = Number.isFinite(row.qtyM) ? row.qtyM : 0;
      const diff = Number.isFinite(row.diff) ? row.diff : qtyL - qtyM;
      if (qtyL < 0 || qtyM < 0 || diff < 0) continue;
      pushRowToPlt(parsedPlt, parsedIlpn, row.rawPosition || '—', qtyL, qtyM, diff);
    }
  } else if (report.pltIlpnPacked && report.pltIlpnPacked.trim() !== '') {
    // Caminho 2: Índice compactado pltIlpnPacked (nuvem / modo leitura)
    hasPltIlpnData = true;
    const compiledLookup = compileMappingLookup(mapping);
    const categoryCache = new Map<string, string | null>();
    const lines = report.pltIlpnPacked.split('\n');

    const resolveDetailedCategory = (
      rawPosition: string,
      storedCatRaw: string
    ): string | null => {
      const cacheKey = `${rawPosition}\t${storedCatRaw}`;
      if (categoryCache.has(cacheKey)) {
        return categoryCache.get(cacheKey) ?? null;
      }
      const rawForLookup = rawPosition === '(Coluna C vazia)' ? '' : rawPosition;
      const resolvedFromMapping = resolvePositionWithMapping(
        rawForLookup,
        compiledLookup,
        true
      ).category;
      const storedCat = storedCatRaw ? normalizeCategoryName(storedCatRaw) : null;
      const detailed = resolveEffectiveGeneralStockCategory(
        rawForLookup,
        resolvedFromMapping || storedCat
      );
      categoryCache.set(cacheKey, detailed);
      return detailed;
    };

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (!line) continue;
      const parts = line.split('\t');
      if (parts.length < 7) continue;

      const rawPosition = parts[0] || '';
      const storedCatRaw = (parts[10] || '').trim();
      const detailedCategory = resolveDetailedCategory(rawPosition, storedCatRaw);
      if (detailedCategory !== 'Posição de estoque') continue;

      const dateKey = parts[1] || '';
      if (selectedDaySet.size > 0 && !selectedDaySet.has(dateKey)) continue;

      const rawPlt = (parts[3] || '').trim();
      const rawIlpn = (parts[4] || '').trim();
      const qtyL = Number(parts[5]) || 0;
      const qtyM = Number(parts[6]) || 0;
      const diff = qtyL - qtyM;
      if (qtyL < 0 || qtyM < 0 || diff < 0) continue;

      pushRowToPlt(rawPlt, rawIlpn, rawPosition, qtyL, qtyM, diff);
    }
  }

  const allPltIlpnCounts = new Map<string, number>();
  const belowMinPlts: LowIlpnPltItem[] = [];

  for (const [plt, agg] of pltMap.entries()) {
    const ilpnCount = agg.ilpns.size;
    allPltIlpnCounts.set(plt, ilpnCount);
    if (ilpnCount < MIN_ILPN_PER_PLT) {
      const positions = Array.from(agg.positions).sort((a, b) =>
        a.localeCompare(b, 'pt-BR', { numeric: true })
      );
      const ruas = Array.from(agg.ruas).sort((a, b) =>
        a.localeCompare(b, 'pt-BR', { numeric: true })
      );
      belowMinPlts.push({
        plt,
        positions,
        primaryPosition: positions[0] || '—',
        ruas,
        primaryRua: ruas[0] || '—',
        ilpnCount,
        missingToMin: Math.max(0, MIN_ILPN_PER_PLT - ilpnCount),
        qtyL: agg.qtyL,
        qtyM: agg.qtyM,
        diff: agg.diff,
        rowCount: agg.rowCount,
      });
    }
  }

  belowMinPlts.sort(
    (a, b) =>
      a.ilpnCount - b.ilpnCount ||
      a.primaryPosition.localeCompare(b.primaryPosition, 'pt-BR', { numeric: true }) ||
      a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true })
  );

  const totalPlts = pltMap.size;
  const belowMinCount = belowMinPlts.length;
  const atOrAboveMinCount = Math.max(0, totalPlts - belowMinCount);
  const belowMinPct = totalPlts > 0 ? (belowMinCount / totalPlts) * 100 : 0;

  return {
    reportId: report.id,
    dateIso,
    dateLabel,
    hasPltIlpnData,
    totalPlts,
    belowMinCount,
    atOrAboveMinCount,
    belowMinPct,
    belowMinPlts,
    allPltIlpnCounts,
  };
}

/**
 * Compara a quantidade de PLTs abaixo de 16 ILPN na "Posição de estoque"
 * entre o dia anterior e a data atual.
 * Regra operacional: diminuir a quantidade de PLTs < 16 ILPN é POSITIVO.
 */
export function computePosicaoEstoqueLowIlpnComparison(
  currentReport: GeneralStockFileRecord,
  previousReport: GeneralStockFileRecord | null,
  mapping?: GeneralStockMappingConfig | null,
  options?: { selectedDateKeys?: string[] }
): PosicaoEstoqueLowIlpnComparison {
  const current = computePosicaoEstoqueLowIlpnStats(currentReport, mapping, {
    selectedDateKeys: options?.selectedDateKeys,
  });
  const previous = previousReport
    ? computePosicaoEstoqueLowIlpnStats(previousReport, mapping)
    : null;

  if (current.hasPltIlpnData && previous && previous.hasPltIlpnData) {
    const delta = current.belowMinCount - previous.belowMinCount;
    const deltaPct =
      previous.belowMinCount > 0
        ? (delta / previous.belowMinCount) * 100
        : current.belowMinCount > 0
          ? 100
          : 0;
    const trend: LowIlpnComparisonTrend =
      delta < 0 ? 'positive' : delta > 0 ? 'negative' : 'neutral';

    const prevBelowSet = new Set(previous.belowMinPlts.map((p) => p.plt));
    const currBelowSet = new Set(current.belowMinPlts.map((p) => p.plt));

    let persistedBelowCount = 0;
    let newBelowCount = 0;
    for (const plt of currBelowSet) {
      if (prevBelowSet.has(plt)) persistedBelowCount++;
      else newBelowCount++;
    }
    let regularizedFromPrevCount = 0;
    for (const plt of prevBelowSet) {
      if (!currBelowSet.has(plt)) regularizedFromPrevCount++;
    }

    return {
      minIlpn: MIN_ILPN_PER_PLT,
      current,
      previous,
      delta,
      deltaPct,
      trend,
      regularizedFromPrevCount,
      persistedBelowCount,
      newBelowCount,
    };
  }

  return {
    minIlpn: MIN_ILPN_PER_PLT,
    current,
    previous,
    delta: null,
    deltaPct: null,
    trend: 'unavailable',
    regularizedFromPrevCount: 0,
    persistedBelowCount: 0,
    newBelowCount: 0,
  };
}

export async function exportGeneralStockPositionToExcel(
  params: GeneralStockPositionExcelExportParams
): Promise<void> {
  const {
    category,
    report,
    previousReport = null,
    mapping,
    viewMode = 'detailed',
    reportDateLabel,
    headers,
    activeFilterLabel,
    selectedDateKeys = [],
    selectedTier = 'ALL',
  } = params;

  const ExcelJSImport = await import('exceljs');
  const ExcelJS =
    (ExcelJSImport as unknown as { default?: typeof ExcelJSImport }).default ?? ExcelJSImport;

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'JOEL Plataforma Operacional';
  workbook.created = new Date();
  workbook.modified = new Date();
  workbook.calcProperties.fullCalcOnLoad = true;

  const now = new Date();
  const accentBarHex = normalizeAccentHex(category.color);
  const colLTitle = headers.colL || 'Quantidade';
  const colMTitle = headers.colM || 'Alocado';
  const colNTitle = headers.colN || 'Diferença';

  const {
    rows: enrichedRows,
    isCompleteRowSet,
    uniquePlts,
    uniqueIlpns,
  } = extractEnrichedCategoryRows(
    category,
    report,
    mapping,
    viewMode,
    selectedDateKeys,
    selectedTier
  );

  const consolidated = buildConsolidatedPositionRows(
    enrichedRows,
    category,
    isCompleteRowSet,
    reportDateLabel
  );

  let totalQtyL = category.totalL ?? 0;
  let totalQtyM = category.totalM ?? 0;
  let totalDiff = category.diff ?? 0;

  if (isCompleteRowSet && enrichedRows.length > 0) {
    totalQtyL = 0;
    totalQtyM = 0;
    for (const row of enrichedRows) {
      totalQtyL += row.qtyL;
      totalQtyM += row.qtyM;
    }
    totalDiff = totalQtyL - totalQtyM;
  }

  // Resumo por Posição com contagem de PLTs (Col. P) e ILPNs (Col. E) — ordenado Menor → Maior
  let posSummaryAsc: PositionSummaryRow[];
  if (isCompleteRowSet && enrichedRows.length > 0) {
    const posAggMap = new Map<
      string,
      { plts: Set<string>; ilpns: Set<string>; qtyL: number; qtyM: number; diff: number }
    >();
    for (const row of enrichedRows) {
      let stats = posAggMap.get(row.rawPosition);
      if (!stats) {
        stats = { plts: new Set<string>(), ilpns: new Set<string>(), qtyL: 0, qtyM: 0, diff: 0 };
        posAggMap.set(row.rawPosition, stats);
      }
      if (isRealCode(row.plt)) stats.plts.add(row.plt);
      if (isRealCode(row.ilpn)) stats.ilpns.add(row.ilpn);
      stats.qtyL += row.qtyL;
      stats.qtyM += row.qtyM;
      stats.diff += row.diff;
    }
    posSummaryAsc = Array.from(posAggMap.entries())
      .map(([rawPosition, stats]) => ({
        rawPosition,
        pltsCount: stats.plts.size,
        ilpnsCount: stats.ilpns.size,
        qtyL: stats.qtyL,
        qtyM: stats.qtyM,
        diff: stats.diff,
        sharePct: totalQtyL > 0 ? (stats.qtyL / totalQtyL) * 100 : 0,
      }))
      .sort(
        (a, b) =>
          a.qtyL - b.qtyL ||
          a.rawPosition.localeCompare(b.rawPosition, 'pt-BR', { numeric: true })
      );
  } else {
    posSummaryAsc = [...(category.variations || [])]
      .map((v) => ({
        rawPosition: v.rawPosition,
        pltsCount: 0,
        ilpnsCount: 0,
        qtyL: v.totalL ?? 0,
        qtyM: v.totalM ?? 0,
        diff: v.diff ?? 0,
        sharePct: totalQtyL > 0 ? ((v.totalL ?? 0) / totalQtyL) * 100 : 0,
      }))
      .sort(
        (a, b) =>
          a.qtyL - b.qtyL ||
          a.rawPosition.localeCompare(b.rawPosition, 'pt-BR', { numeric: true })
      );
  }

  // Resumo por Posição e Data com PLTs e ILPNs — ordenado Menor → Maior
  const dateSummaryMap = new Map<
    string,
    {
      rawPosition: string;
      dateLabel: string;
      plts: Set<string>;
      ilpns: Set<string>;
      qtyL: number;
      qtyM: number;
    }
  >();
  if (isCompleteRowSet && enrichedRows.length > 0) {
    for (const row of enrichedRows) {
      const key = `${row.rawPosition}__${row.dateLabel}`;
      let entry = dateSummaryMap.get(key);
      if (!entry) {
        entry = {
          rawPosition: row.rawPosition,
          dateLabel: row.dateLabel,
          plts: new Set<string>(),
          ilpns: new Set<string>(),
          qtyL: 0,
          qtyM: 0,
        };
        dateSummaryMap.set(key, entry);
      }
      if (isRealCode(row.plt)) entry.plts.add(row.plt);
      if (isRealCode(row.ilpn)) entry.ilpns.add(row.ilpn);
      entry.qtyL += row.qtyL;
      entry.qtyM += row.qtyM;
    }
  }

  const dateSummaryAsc: PositionDateSummaryRow[] = Array.from(dateSummaryMap.values())
    .map((d) => ({
      rawPosition: d.rawPosition,
      dateLabel: d.dateLabel,
      pltsCount: d.plts.size,
      ilpnsCount: d.ilpns.size,
      qtyL: d.qtyL,
      qtyM: d.qtyM,
      sharePct: totalQtyL > 0 ? (d.qtyL / totalQtyL) * 100 : 0,
    }))
    .sort(
      (a, b) =>
        a.qtyL - b.qtyL ||
        a.rawPosition.localeCompare(b.rawPosition, 'pt-BR', { numeric: true }) ||
        a.dateLabel.localeCompare(b.dateLabel, 'pt-BR')
    );

  const uniqueRuasSet = new Set<string>();
  for (const p of posSummaryAsc) {
    const rua = extractRuaFromPosition(p.rawPosition);
    if (rua !== '—') uniqueRuasSet.add(rua);
  }
  const uniqueRuasCount = uniqueRuasSet.size;

  const subtitleBase = `Exportado em ${formatPtBrTimestamp(now)}  |  Relatório: ${reportDateLabel}  |  ${activeFilterLabel}  |  Ordem: Quantidade (Menor → Maior)  |  Total (${colLTitle}): ${Math.round(totalQtyL).toLocaleString('pt-BR')}`;

  // =========================================================================
  // ABA 1: CONSOLIDADO (Posição + RUA + PLT + Commodities + Departamento + ILPNs)
  // =========================================================================
  const wsCompact = workbook.addWorksheet('Consolidado', {
    views: [{ state: 'frozen', ySplit: 4, showGridLines: true }],
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
    },
  });

  const compactHeaders = [
    'Posição',
    'RUA',
    'Data',
    'PLT',
    'Commodities',
    'Departamento',
    'Qtd ILPNs',
    'ILPNs',
    'Quantidade',
    colMTitle,
    colNTitle,
  ];
  const compactColCount = compactHeaders.length;
  const compactSumCols = [7, 9, 10, 11];

  applyBanner(
    wsCompact,
    compactColCount,
    `ESTOQUE GERAL · ${category.category.toUpperCase()} — VISÃO CONSOLIDADA POR PLT`,
    `${subtitleBase}  |  ${consolidated.length.toLocaleString('pt-BR')} linhas consolidadas  |  ${uniquePlts.toLocaleString('pt-BR')} PLTs  |  ${uniqueIlpns.toLocaleString('pt-BR')} ILPNs`,
    accentBarHex
  );

  const compactRowLineCounts: number[] = [];
  const compactTableRows: (string | number)[][] =
    consolidated.length > 0
      ? consolidated.map((item) => {
          const dataLines = Array.from(item.datas);
          const dataLabel = dataLines.length > 0 ? dataLines.join('\n') : reportDateLabel || '—';
          const commoditiesList = Array.from(item.commodities).sort((a, b) =>
            a.localeCompare(b, 'pt-BR', { numeric: true })
          );
          const departmentsList = Array.from(item.departments).sort((a, b) =>
            a.localeCompare(b, 'pt-BR', { numeric: true })
          );
          const ilpnList = Array.from(item.ilpns).sort((a, b) =>
            a.localeCompare(b, 'pt-BR', { numeric: true })
          );

          const commoditiesDisplay =
            commoditiesList.length > 0 ? joinWithExcelSafeCap(commoditiesList, '\n') : '—';
          const departmentsDisplay =
            departmentsList.length > 0 ? joinWithExcelSafeCap(departmentsList, '\n') : '—';
          const ilpnDisplay = ilpnList.length > 0 ? joinWithExcelSafeCap(ilpnList, '\n') : '—';
          const ruaLabel = extractRuaFromPosition(item.rawPosition);

          compactRowLineCounts.push(
            Math.max(
              1,
              dataLines.length,
              commoditiesList.length || 1,
              departmentsList.length || 1,
              ilpnList.length || 1
            )
          );

          return [
            item.rawPosition,
            ruaLabel,
            dataLabel,
            item.plt,
            commoditiesDisplay,
            departmentsDisplay,
            ilpnList.length,
            ilpnDisplay,
            item.qtyL,
            item.qtyM,
            item.diff,
          ];
        })
      : (() => {
          compactRowLineCounts.push(1);
          return [['Nenhum registro', '—', '—', '—', '—', '—', 0, '—', 0, 0, 0]];
        })();

  wsCompact.addTable({
    name: 'Tabela_Consolidado',
    ref: 'A4',
    headerRow: true,
    totalsRow: true,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
      showFirstColumn: false,
      showLastColumn: false,
    },
    columns: compactHeaders.map((name, idx) => {
      const col1Based = idx + 1;
      if (col1Based === 1) {
        return { name, filterButton: true, totalsRowLabel: 'TOTAL GERAL' };
      }
      if (compactSumCols.includes(col1Based)) {
        return { name, filterButton: true, totalsRowFunction: 'sum' };
      }
      return { name, filterButton: true };
    }),
    rows: compactTableRows,
  });

  styleTableHeaderRow(wsCompact, 4, compactColCount);
  wsCompact.getCell(4, 2).alignment = { vertical: 'middle', horizontal: 'center' };
  wsCompact.getCell(4, 3).alignment = { vertical: 'middle', horizontal: 'center' };
  compactSumCols.forEach((cIdx) => {
    wsCompact.getCell(4, cIdx).alignment = { vertical: 'middle', horizontal: 'right' };
  });

  const compactFirstData = 5;
  const compactLastData = compactFirstData + compactTableRows.length - 1;
  for (let r = compactFirstData; r <= compactLastData; r++) {
    const dataIdx = r - compactFirstData;
    const row = wsCompact.getRow(r);
    const lineCount = compactRowLineCounts[dataIdx] ?? 1;
    row.height = Math.min(180, Math.max(21, lineCount * 14.5 + 6));
    const isEven = dataIdx % 2 === 1;

    for (let c = 1; c <= compactColCount; c++) {
      const cell = row.getCell(c);
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: isEven ? `FF${ZEBRA_BG}` : 'FFFFFFFF' },
      };
      applyThinBorder(cell, BORDER_COLOR);
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: false };

      if (c === 1) {
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      } else if (c === 2) {
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E293B' } };
      } else if (c === 3) {
        cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
      } else if (c === 4) {
        const txt = String(cell.value ?? '');
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Consolas', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
      } else if (c === 5 || c === 6) {
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 9.5, color: { argb: 'FF1E293B' } };
      } else if (c === 8) {
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Consolas', size: 9, color: { argb: 'FF475569' } };
      } else if (compactSumCols.includes(c)) {
        cell.numFmt = '#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.font = {
          name: 'Calibri',
          size: 10,
          bold: c === 9 || c === 11,
          color: { argb: c === 9 ? 'FF0F172A' : 'FF334155' },
        };
      }
    }
  }

  styleTotalsRow(wsCompact, compactLastData + 1, compactColCount, compactSumCols);

  const compactWidths = computeColumnWidths(
    compactHeaders,
    compactTableRows,
    [18, 12, 13, 18, 18, 18, 12, 26, 15, 15, 16],
    [28, 16, 16, 24, 28, 28, 15, 34, 20, 20, 22]
  );
  compactWidths.forEach((w, idx) => {
    wsCompact.getColumn(idx + 1).width = w;
  });

  // =========================================================================
  // ABA 2: RESUMO (KPIs + Resumo por Posição + Resumo por Posição e Data)
  // =========================================================================
  const wsSummary = workbook.addWorksheet('Resumo', {
    views: [{ state: 'frozen', ySplit: 3, showGridLines: false }],
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
    },
  });

  const summaryColCount = 8;
  applyBanner(
    wsSummary,
    summaryColCount,
    `ESTOQUE GERAL · ${category.category.toUpperCase()} — RESUMO EXECUTIVO`,
    subtitleBase,
    accentBarHex
  );

  const kpiCards: { label: string; value: number; numFmt: string }[] = [
    { label: 'QUANTIDADE TOTAL', value: totalQtyL, numFmt: '#,##0' },
    { label: colMTitle.toUpperCase(), value: totalQtyM, numFmt: '#,##0' },
    { label: colNTitle.toUpperCase(), value: totalDiff, numFmt: '#,##0' },
    { label: 'POSIÇÕES ATIVAS', value: posSummaryAsc.length, numFmt: '#,##0' },
    { label: 'RUAS ÚNICAS', value: uniqueRuasCount, numFmt: '#,##0' },
    { label: 'PLTs ÚNICOS (COL. P)', value: uniquePlts, numFmt: '#,##0' },
    { label: 'ILPNs ÚNICOS (COL. E)', value: uniqueIlpns, numFmt: '#,##0' },
    {
      label: 'PARTICIPAÇÃO NO ESTOQUE',
      value: Number.isFinite(category.shareL) ? category.shareL / 100 : 0,
      numFmt: '0.0%',
    },
  ];

  wsSummary.getRow(4).height = 18;
  wsSummary.getRow(5).height = 28;
  kpiCards.forEach((card, idx) => {
    const col = idx + 1;
    const lblCell = wsSummary.getCell(4, col);
    lblCell.value = card.label;
    lblCell.font = { name: 'Calibri', size: 8.5, bold: true, color: { argb: 'FF475569' } };
    lblCell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: `FF${SUBHEADER_BG}` },
    };
    lblCell.alignment = { vertical: 'middle', horizontal: 'center' };
    lblCell.border = {
      top: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
      left: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
      right: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
    };

    const valCell = wsSummary.getCell(5, col);
    valCell.value = card.value;
    valCell.numFmt = card.numFmt;
    valCell.font = { name: 'Calibri', size: 14, bold: true, color: { argb: 'FF0F172A' } };
    valCell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFFFFFFF' },
    };
    valCell.alignment = { vertical: 'middle', horizontal: 'center' };
    valCell.border = {
      bottom: { style: 'medium', color: { argb: `FF${accentBarHex}` } },
      left: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
      right: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
    };
  });

  wsSummary.getRow(6).height = 14;

  const isPosicaoEstoque = category.category === 'Posição de estoque';
  const lowIlpnComparison = isPosicaoEstoque
    ? computePosicaoEstoqueLowIlpnComparison(report, previousReport, mapping, {
        selectedDateKeys,
      })
    : null;

  let nextSummaryRow = 7;

  // Bloco exclusivo para Posição de estoque: Comparativo PLTs inferior a 16 ILPN (Dia Anterior vs Data Atual)
  if (lowIlpnComparison) {
    wsSummary.mergeCells(nextSummaryRow, 1, nextSummaryRow, summaryColCount);
    const compTitle = wsSummary.getCell(nextSummaryRow, 1);
    compTitle.value = `COMPARATIVO · PLTs INFERIOR A ${MIN_ILPN_PER_PLT} ILPN (MÍNIMO OPERACIONAL: ${MIN_ILPN_PER_PLT} ILPNs/PLT · REDUÇÃO = POSITIVO)`;
    compTitle.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    compTitle.alignment = { vertical: 'middle', horizontal: 'left' };
    wsSummary.getRow(nextSummaryRow).height = 22;

    const compHeaderRow = nextSummaryRow + 1;
    const compHeaders = [
      'Referência',
      'Data',
      'Total PLTs',
      `PLTs < ${MIN_ILPN_PER_PLT} ILPN`,
      `PLTs ≥ ${MIN_ILPN_PER_PLT} ILPN`,
      `% < ${MIN_ILPN_PER_PLT} ILPN`,
      'Variação (vs Dia Anterior)',
      'Resultado',
    ];
    compHeaders.forEach((h, i) => {
      wsSummary.getCell(compHeaderRow, i + 1).value = h;
    });
    styleTableHeaderRow(wsSummary, compHeaderRow, summaryColCount);
    wsSummary.getCell(compHeaderRow, 2).alignment = { vertical: 'middle', horizontal: 'center' };
    for (let c = 3; c <= 7; c++) {
      wsSummary.getCell(compHeaderRow, c).alignment = { vertical: 'middle', horizontal: 'right' };
    }
    wsSummary.getCell(compHeaderRow, 8).alignment = { vertical: 'middle', horizontal: 'center' };

    const prevStats = lowIlpnComparison.previous;
    const currStats = lowIlpnComparison.current;

    const prevRowIdx = compHeaderRow + 1;
    const currRowIdx = compHeaderRow + 2;

    const formatDeltaLabel = (delta: number | null, deltaPct: number | null): string => {
      if (delta === null) return '—';
      const sign = delta > 0 ? '+' : '';
      const pctStr =
        deltaPct !== null && Number.isFinite(deltaPct)
          ? ` (${delta > 0 ? '+' : ''}${deltaPct.toFixed(1).replace('.', ',')}%)`
          : '';
      return `${sign}${delta.toLocaleString('pt-BR')} PLTs${pctStr}`;
    };

    const statusLabel =
      lowIlpnComparison.trend === 'positive'
        ? 'POSITIVO (Reduziu)'
        : lowIlpnComparison.trend === 'negative'
          ? 'NEGATIVO (Aumentou)'
          : lowIlpnComparison.trend === 'neutral'
            ? 'ESTÁVEL (0)'
            : 'SEM BASE ANTERIOR';

    const compRowsData: {
      rowIdx: number;
      values: (string | number)[];
      isCurrent: boolean;
      hasData: boolean;
    }[] = [
      {
        rowIdx: prevRowIdx,
        isCurrent: false,
        hasData: Boolean(prevStats?.hasPltIlpnData),
        values: prevStats?.hasPltIlpnData
          ? [
              'Dia Anterior',
              prevStats.dateLabel,
              prevStats.totalPlts,
              prevStats.belowMinCount,
              prevStats.atOrAboveMinCount,
              prevStats.belowMinPct / 100,
              'Base comparativa',
              'Referência',
            ]
          : [
              'Dia Anterior',
              prevStats ? prevStats.dateLabel : '—',
              0,
              0,
              0,
              0,
              'Sem base PLT/ILPN',
              'Indisponível',
            ],
      },
      {
        rowIdx: currRowIdx,
        isCurrent: true,
        hasData: currStats.hasPltIlpnData,
        values: [
          'Data Atual',
          currStats.dateLabel,
          currStats.totalPlts,
          currStats.belowMinCount,
          currStats.atOrAboveMinCount,
          currStats.belowMinPct / 100,
          formatDeltaLabel(lowIlpnComparison.delta, lowIlpnComparison.deltaPct),
          statusLabel,
        ],
      },
    ];

    for (const item of compRowsData) {
      const row = wsSummary.getRow(item.rowIdx);
      row.height = 22;
      item.values.forEach((v, idx) => {
        const c = idx + 1;
        const cell = row.getCell(c);
        cell.value = v;
        applyThinBorder(cell, BORDER_COLOR);
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: item.isCurrent ? 'FFFFFFFF' : `FF${ZEBRA_BG}` },
        };
        if (c === 1) {
          cell.font = {
            name: 'Calibri',
            size: 10,
            bold: true,
            color: { argb: item.isCurrent ? 'FF0F172A' : 'FF475569' },
          };
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        } else if (c === 2) {
          cell.font = { name: 'Calibri', size: 10, bold: item.isCurrent, color: { argb: 'FF334155' } };
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
        } else if (c === 3 || c === 4 || c === 5) {
          cell.numFmt = '#,##0';
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          cell.font = {
            name: 'Calibri',
            size: 10.5,
            bold: c === 4,
            color: {
              argb: !item.hasData
                ? 'FF94A3B8'
                : c === 4
                  ? 'FF0F172A'
                  : 'FF334155',
            },
          };
        } else if (c === 6) {
          cell.numFmt = '0.0%';
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          cell.font = { name: 'Calibri', size: 10, color: { argb: item.hasData ? 'FF334155' : 'FF94A3B8' } };
        } else if (c === 7) {
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          if (item.isCurrent && lowIlpnComparison.trend === 'positive') {
            cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF166534' } };
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
          } else if (item.isCurrent && lowIlpnComparison.trend === 'negative') {
            cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF991B1B' } };
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
          } else {
            cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF475569' } };
          }
        } else if (c === 8) {
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
          if (item.isCurrent && lowIlpnComparison.trend === 'positive') {
            cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF166534' } };
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
          } else if (item.isCurrent && lowIlpnComparison.trend === 'negative') {
            cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF991B1B' } };
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
          } else {
            cell.font = { name: 'Calibri', size: 10, bold: item.isCurrent, color: { argb: 'FF475569' } };
          }
        }
      });
    }

    wsSummary.getRow(currRowIdx + 1).height = 14;
    nextSummaryRow = currRowIdx + 2;
  }

  // Section 1: Resumo por Posição (Menor → Maior)
  wsSummary.mergeCells(nextSummaryRow, 1, nextSummaryRow, summaryColCount);
  const sec1 = wsSummary.getCell(nextSummaryRow, 1);
  sec1.value = 'RESUMO POR POSIÇÃO (QUANTIDADE: MENOR → MAIOR)';
  sec1.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
  sec1.alignment = { vertical: 'middle', horizontal: 'left' };
  wsSummary.getRow(nextSummaryRow).height = 22;

  const posHeaders = ['Posição', 'RUA', 'PLTs', 'ILPNs', 'Quantidade', colMTitle, colNTitle, '% na Fase'];
  const posTableRows: (string | number)[][] =
    posSummaryAsc.length > 0
      ? posSummaryAsc.map((p) => [
          p.rawPosition,
          extractRuaFromPosition(p.rawPosition),
          p.pltsCount,
          p.ilpnsCount,
          p.qtyL,
          p.qtyM,
          p.diff,
          p.sharePct / 100,
        ])
      : [['Nenhuma posição', '—', 0, 0, 0, 0, 0, 0]];

  const posTableStart = nextSummaryRow + 1;
  wsSummary.addTable({
    name: 'Tabela_Resumo_Posicoes',
    ref: `A${posTableStart}`,
    headerRow: true,
    totalsRow: true,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
    },
    columns: [
      { name: posHeaders[0], filterButton: true, totalsRowLabel: 'TOTAL GERAL' },
      { name: posHeaders[1], filterButton: true },
      { name: posHeaders[2], filterButton: true, totalsRowFunction: 'sum' },
      { name: posHeaders[3], filterButton: true, totalsRowFunction: 'sum' },
      { name: posHeaders[4], filterButton: true, totalsRowFunction: 'sum' },
      { name: posHeaders[5], filterButton: true, totalsRowFunction: 'sum' },
      { name: posHeaders[6], filterButton: true, totalsRowFunction: 'sum' },
      { name: posHeaders[7], filterButton: true, totalsRowFunction: 'sum' },
    ],
    rows: posTableRows,
  });

  styleTableHeaderRow(wsSummary, posTableStart, summaryColCount);
  wsSummary.getCell(posTableStart, 2).alignment = { vertical: 'middle', horizontal: 'center' };
  for (let c = 3; c <= 8; c++) {
    wsSummary.getCell(posTableStart, c).alignment = { vertical: 'middle', horizontal: 'right' };
  }

  const posFirstData = posTableStart + 1;
  const posLastData = posFirstData + posTableRows.length - 1;
  for (let r = posFirstData; r <= posLastData; r++) {
    const row = wsSummary.getRow(r);
    row.height = 21;
    const isEven = (r - posFirstData) % 2 === 1;
    for (let c = 1; c <= summaryColCount; c++) {
      const cell = row.getCell(c);
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: isEven ? `FF${ZEBRA_BG}` : 'FFFFFFFF' },
      };
      applyThinBorder(cell, BORDER_COLOR);
      if (c === 1) {
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        cell.alignment = { vertical: 'middle', horizontal: 'left' };
      } else if (c === 2) {
        const txt = String(cell.value ?? '');
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E293B' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else if (c === 8) {
        cell.numFmt = '0.0%';
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
      } else {
        cell.numFmt = '#,##0';
        cell.font = {
          name: 'Calibri',
          size: 10,
          bold: c === 5,
          color: { argb: c === 5 ? 'FF0F172A' : 'FF334155' },
        };
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
      }
    }
  }
  const posTotalRow = posLastData + 1;
  styleTotalsRow(wsSummary, posTotalRow, summaryColCount, [3, 4, 5, 6, 7], [8]);

  // Section 2: Resumo por Posição e Data (quando disponível)
  if (dateSummaryAsc.length > 0) {
    const sec2TitleRow = posTotalRow + 2;
    wsSummary.getRow(posTotalRow + 1).height = 14;
    wsSummary.mergeCells(sec2TitleRow, 1, sec2TitleRow, summaryColCount);
    const sec2 = wsSummary.getCell(sec2TitleRow, 1);
    sec2.value = 'RESUMO POR POSIÇÃO E DATA (QUANTIDADE: MENOR → MAIOR)';
    sec2.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    sec2.alignment = { vertical: 'middle', horizontal: 'left' };
    wsSummary.getRow(sec2TitleRow).height = 22;

    const dateHeaders = ['Posição', 'RUA', 'Data', 'PLTs', 'ILPNs', 'Quantidade', colMTitle, '% na Fase'];
    const dateTableRows: (string | number)[][] = dateSummaryAsc.map((d) => [
      d.rawPosition,
      extractRuaFromPosition(d.rawPosition),
      d.dateLabel,
      d.pltsCount,
      d.ilpnsCount,
      d.qtyL,
      d.qtyM,
      d.sharePct / 100,
    ]);

    const dateTableStart = sec2TitleRow + 1;
    wsSummary.addTable({
      name: 'Tabela_Resumo_Datas',
      ref: `A${dateTableStart}`,
      headerRow: true,
      totalsRow: true,
      style: {
        theme: 'TableStyleMedium2',
        showRowStripes: true,
      },
      columns: [
        { name: dateHeaders[0], filterButton: true, totalsRowLabel: 'TOTAL GERAL' },
        { name: dateHeaders[1], filterButton: true },
        { name: dateHeaders[2], filterButton: true },
        { name: dateHeaders[3], filterButton: true, totalsRowFunction: 'sum' },
        { name: dateHeaders[4], filterButton: true, totalsRowFunction: 'sum' },
        { name: dateHeaders[5], filterButton: true, totalsRowFunction: 'sum' },
        { name: dateHeaders[6], filterButton: true, totalsRowFunction: 'sum' },
        { name: dateHeaders[7], filterButton: true, totalsRowFunction: 'sum' },
      ],
      rows: dateTableRows,
    });

    styleTableHeaderRow(wsSummary, dateTableStart, summaryColCount);
    wsSummary.getCell(dateTableStart, 2).alignment = { vertical: 'middle', horizontal: 'center' };
    wsSummary.getCell(dateTableStart, 3).alignment = { vertical: 'middle', horizontal: 'center' };
    for (let c = 4; c <= 8; c++) {
      wsSummary.getCell(dateTableStart, c).alignment = { vertical: 'middle', horizontal: 'right' };
    }

    const dateFirstData = dateTableStart + 1;
    const dateLastData = dateFirstData + dateTableRows.length - 1;
    for (let r = dateFirstData; r <= dateLastData; r++) {
      const row = wsSummary.getRow(r);
      row.height = 20;
      const isEven = (r - dateFirstData) % 2 === 1;
      for (let c = 1; c <= summaryColCount; c++) {
        const cell = row.getCell(c);
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: isEven ? `FF${ZEBRA_BG}` : 'FFFFFFFF' },
        };
        applyThinBorder(cell, BORDER_COLOR);
        if (c === 1) {
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
          cell.alignment = { vertical: 'middle', horizontal: 'left' };
        } else if (c === 2) {
          const txt = String(cell.value ?? '');
          cell.font =
            txt === '—'
              ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
              : { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E293B' } };
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
        } else if (c === 3) {
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
        } else if (c === 8) {
          cell.numFmt = '0.0%';
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
        } else {
          cell.numFmt = '#,##0';
          cell.font = {
            name: 'Calibri',
            size: 10,
            bold: c === 6,
            color: { argb: c === 6 ? 'FF0F172A' : 'FF334155' },
          };
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
        }
      }
    }
    styleTotalsRow(wsSummary, dateLastData + 1, summaryColCount, [4, 5, 6, 7], [8]);
  }

  [24, 15, 16, 18, 18, 18, 24, 24].forEach((w, idx) => {
    wsSummary.getColumn(idx + 1).width = w;
  });

  // =========================================================================
  // ABA DEDICADA (somente Posição de estoque): PLTs < 16 ILPN (Comparativo + Detalhamento)
  // =========================================================================
  if (lowIlpnComparison) {
    const wsLowIlpn = workbook.addWorksheet(`PLTs abaixo ${MIN_ILPN_PER_PLT} ILPN`, {
      views: [{ state: 'frozen', ySplit: 9, showGridLines: true }],
      pageSetup: {
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
      },
    });

    const lowHeaders = [
      'Posição',
      'RUA',
      'PLT',
      'Qtd ILPNs',
      `Mínimo (${MIN_ILPN_PER_PLT})`,
      `Faltam p/ ${MIN_ILPN_PER_PLT}`,
      'ILPNs Dia Anterior',
      'Situação (vs Dia Anterior)',
      'Quantidade',
      colMTitle,
      colNTitle,
    ];
    const lowColCount = lowHeaders.length;
    const prevStats = lowIlpnComparison.previous;
    const currStats = lowIlpnComparison.current;
    const hasPrevComparison = Boolean(
      currStats.hasPltIlpnData && prevStats && prevStats.hasPltIlpnData
    );

    const deltaSummaryText =
      lowIlpnComparison.delta !== null
        ? `${lowIlpnComparison.delta > 0 ? '+' : ''}${lowIlpnComparison.delta.toLocaleString('pt-BR')} PLTs (${
            lowIlpnComparison.trend === 'positive'
              ? 'POSITIVO · Redução'
              : lowIlpnComparison.trend === 'negative'
                ? 'NEGATIVO · Aumento'
                : 'ESTÁVEL'
          })`
        : 'Sem base anterior para comparativo';

    applyBanner(
      wsLowIlpn,
      lowColCount,
      `POSIÇÃO DE ESTOQUE · PLTs INFERIOR A ${MIN_ILPN_PER_PLT} ILPN (COMPARATIVO DIÁRIO)`,
      `Atual: ${currStats.dateLabel} (${currStats.belowMinCount.toLocaleString('pt-BR')} PLTs < ${MIN_ILPN_PER_PLT})  |  Anterior: ${
        prevStats ? prevStats.dateLabel : '—'
      } (${prevStats?.hasPltIlpnData ? prevStats.belowMinCount.toLocaleString('pt-BR') : '—'})  |  Variação: ${deltaSummaryText}`,
      accentBarHex
    );

    // Mini-cards de comparativo (Linhas 4-5)
    const lowKpiCards: {
      colStart: number;
      colEnd: number;
      label: string;
      value: string | number;
      numFmt?: string;
      tone?: 'positive' | 'negative' | 'neutral';
    }[] = [
      {
        colStart: 1,
        colEnd: 2,
        label: `DIA ANTERIOR (${prevStats ? prevStats.dateLabel : '—'})`,
        value: prevStats?.hasPltIlpnData ? prevStats.belowMinCount : '—',
        numFmt: prevStats?.hasPltIlpnData ? '#,##0' : undefined,
      },
      {
        colStart: 3,
        colEnd: 4,
        label: `DATA ATUAL (${currStats.dateLabel})`,
        value: currStats.hasPltIlpnData ? currStats.belowMinCount : '—',
        numFmt: currStats.hasPltIlpnData ? '#,##0' : undefined,
      },
      {
        colStart: 5,
        colEnd: 6,
        label: 'VARIAÇÃO (MENOR = POSITIVO)',
        value:
          lowIlpnComparison.delta !== null
            ? `${lowIlpnComparison.delta > 0 ? '+' : ''}${lowIlpnComparison.delta.toLocaleString('pt-BR')} (${
                lowIlpnComparison.trend === 'positive'
                  ? 'POSITIVO'
                  : lowIlpnComparison.trend === 'negative'
                    ? 'NEGATIVO'
                    : 'ESTÁVEL'
              })`
            : 'Sem comparativo',
        tone:
          lowIlpnComparison.trend === 'positive'
            ? 'positive'
            : lowIlpnComparison.trend === 'negative'
              ? 'negative'
              : 'neutral',
      },
      {
        colStart: 7,
        colEnd: 7,
        label: 'TOTAL PLTs (ATUAL)',
        value: currStats.totalPlts,
        numFmt: '#,##0',
      },
      {
        colStart: 8,
        colEnd: 8,
        label: `% < ${MIN_ILPN_PER_PLT} ILPN`,
        value: currStats.belowMinPct / 100,
        numFmt: '0.0%',
      },
      {
        colStart: 9,
        colEnd: 9,
        label: 'REGULARIZADOS',
        value: hasPrevComparison ? lowIlpnComparison.regularizedFromPrevCount : '—',
        numFmt: hasPrevComparison ? '#,##0' : undefined,
        tone: hasPrevComparison && lowIlpnComparison.regularizedFromPrevCount > 0 ? 'positive' : 'neutral',
      },
      {
        colStart: 10,
        colEnd: 10,
        label: `PERMANECEM < ${MIN_ILPN_PER_PLT}`,
        value: hasPrevComparison ? lowIlpnComparison.persistedBelowCount : '—',
        numFmt: hasPrevComparison ? '#,##0' : undefined,
      },
      {
        colStart: 11,
        colEnd: 11,
        label: `NOVOS < ${MIN_ILPN_PER_PLT}`,
        value: hasPrevComparison ? lowIlpnComparison.newBelowCount : '—',
        numFmt: hasPrevComparison ? '#,##0' : undefined,
        tone: hasPrevComparison && lowIlpnComparison.newBelowCount > 0 ? 'negative' : 'neutral',
      },
    ];

    wsLowIlpn.getRow(4).height = 18;
    wsLowIlpn.getRow(5).height = 28;
    for (const card of lowKpiCards) {
      if (card.colEnd > card.colStart) {
        wsLowIlpn.mergeCells(4, card.colStart, 4, card.colEnd);
        wsLowIlpn.mergeCells(5, card.colStart, 5, card.colEnd);
      }
      const lblCell = wsLowIlpn.getCell(4, card.colStart);
      lblCell.value = card.label;
      lblCell.font = { name: 'Calibri', size: 8.5, bold: true, color: { argb: 'FF475569' } };
      lblCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: `FF${SUBHEADER_BG}` },
      };
      lblCell.alignment = { vertical: 'middle', horizontal: 'center' };

      const valCell = wsLowIlpn.getCell(5, card.colStart);
      valCell.value = card.value;
      if (card.numFmt) valCell.numFmt = card.numFmt;
      const valBg =
        card.tone === 'positive'
          ? 'FFDCFCE7'
          : card.tone === 'negative'
            ? 'FFFEE2E2'
            : 'FFFFFFFF';
      const valColor =
        card.tone === 'positive'
          ? 'FF166534'
          : card.tone === 'negative'
            ? 'FF991B1B'
            : 'FF0F172A';
      valCell.font = { name: 'Calibri', size: 12.5, bold: true, color: { argb: valColor } };
      valCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: valBg } };
      valCell.alignment = { vertical: 'middle', horizontal: 'center' };

      for (let c = card.colStart; c <= card.colEnd; c++) {
        wsLowIlpn.getCell(4, c).border = {
          top: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
          left: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
          right: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
        };
        wsLowIlpn.getCell(5, c).border = {
          bottom: { style: 'medium', color: { argb: `FF${accentBarHex}` } },
          left: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
          right: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
        };
      }
    }

    wsLowIlpn.getRow(6).height = 10;

    wsLowIlpn.mergeCells(7, 1, 7, lowColCount);
    const lowListTitle = wsLowIlpn.getCell(7, 1);
    lowListTitle.value = `RELAÇÃO DE PLTs COM MENOS DE ${MIN_ILPN_PER_PLT} ILPNs — DATA ATUAL (${currStats.dateLabel}) · ORDENADO POR MENOR QTD DE ILPNs`;
    lowListTitle.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF0F172A' } };
    lowListTitle.alignment = { vertical: 'middle', horizontal: 'left' };
    wsLowIlpn.getRow(7).height = 20;
    wsLowIlpn.getRow(8).height = 6;

    const prevCountsMap = prevStats?.hasPltIlpnData ? prevStats.allPltIlpnCounts : null;
    const lowTableRows: (string | number)[][] =
      currStats.belowMinPlts.length > 0
        ? currStats.belowMinPlts.map((item) => {
            const prevIlpnCount = prevCountsMap ? prevCountsMap.get(item.plt) : undefined;
            let situacao = 'Sem comparativo';
            if (prevCountsMap) {
              if (prevIlpnCount === undefined) {
                situacao = `Novo < ${MIN_ILPN_PER_PLT}`;
              } else if (prevIlpnCount < MIN_ILPN_PER_PLT) {
                situacao = `Permaneceu < ${MIN_ILPN_PER_PLT}`;
              } else {
                situacao = `Caiu p/ < ${MIN_ILPN_PER_PLT}`;
              }
            }
            return [
              item.positions.length > 1
                ? `${item.primaryPosition} (+${item.positions.length - 1})`
                : item.primaryPosition,
              item.primaryRua,
              item.plt,
              item.ilpnCount,
              MIN_ILPN_PER_PLT,
              item.missingToMin,
              prevIlpnCount !== undefined ? prevIlpnCount : '—',
              situacao,
              item.qtyL,
              item.qtyM,
              item.diff,
            ];
          })
        : [
            [
              currStats.hasPltIlpnData
                ? `Nenhum PLT abaixo de ${MIN_ILPN_PER_PLT} ILPNs`
                : 'Base PLT/ILPN indisponível',
              '—',
              '—',
              0,
              MIN_ILPN_PER_PLT,
              0,
              '—',
              '—',
              0,
              0,
              0,
            ],
          ];

    const lowTableStart = 9;
    const lowSumCols = [4, 6, 9, 10, 11];
    wsLowIlpn.addTable({
      name: 'Tabela_PLTs_Abaixo_16_ILPN',
      ref: `A${lowTableStart}`,
      headerRow: true,
      totalsRow: true,
      style: {
        theme: 'TableStyleMedium2',
        showRowStripes: true,
        showFirstColumn: false,
        showLastColumn: false,
      },
      columns: lowHeaders.map((name, idx) => {
        const c = idx + 1;
        if (c === 1) return { name, filterButton: true, totalsRowLabel: 'TOTAL GERAL' };
        if (c === 3) return { name, filterButton: true, totalsRowFunction: 'count' };
        if (lowSumCols.includes(c)) return { name, filterButton: true, totalsRowFunction: 'sum' };
        return { name, filterButton: true };
      }),
      rows: lowTableRows,
    });

    styleTableHeaderRow(wsLowIlpn, lowTableStart, lowColCount);
    wsLowIlpn.getCell(lowTableStart, 2).alignment = { vertical: 'middle', horizontal: 'center' };
    wsLowIlpn.getCell(lowTableStart, 8).alignment = { vertical: 'middle', horizontal: 'center' };
    [4, 5, 6, 7, 9, 10, 11].forEach((cIdx) => {
      wsLowIlpn.getCell(lowTableStart, cIdx).alignment = { vertical: 'middle', horizontal: 'right' };
    });

    const lowFirstData = lowTableStart + 1;
    const lowLastData = lowFirstData + lowTableRows.length - 1;
    for (let r = lowFirstData; r <= lowLastData; r++) {
      const row = wsLowIlpn.getRow(r);
      row.height = 20;
      const isEven = (r - lowFirstData) % 2 === 1;
      for (let c = 1; c <= lowColCount; c++) {
        const cell = row.getCell(c);
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: isEven ? `FF${ZEBRA_BG}` : 'FFFFFFFF' },
        };
        applyThinBorder(cell, BORDER_COLOR);
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
        cell.alignment = { vertical: 'middle', horizontal: 'left' };

        if (c === 1) {
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        } else if (c === 2) {
          const txt = String(cell.value ?? '');
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
          cell.font =
            txt === '—'
              ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
              : { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E293B' } };
        } else if (c === 3) {
          cell.font = { name: 'Consolas', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
        } else if (c === 4) {
          cell.numFmt = '#,##0';
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
        } else if (c === 5 || c === 6) {
          cell.numFmt = '#,##0';
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          cell.font = {
            name: 'Calibri',
            size: 10,
            bold: c === 6,
            color: { argb: c === 6 ? 'FF9A3412' : 'FF64748B' },
          };
        } else if (c === 7) {
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          if (typeof cell.value === 'number') {
            cell.numFmt = '#,##0';
            cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
          } else {
            cell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } };
          }
        } else if (c === 8) {
          const txt = String(cell.value ?? '');
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
          if (txt.startsWith('Novo') || txt.startsWith('Caiu')) {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
            cell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF991B1B' } };
          } else if (txt.startsWith('Permaneceu')) {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
            cell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF92400E' } };
          } else {
            cell.font = { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF64748B' } };
          }
        } else if (c === 9 || c === 10 || c === 11) {
          cell.numFmt = '#,##0';
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          cell.font = {
            name: 'Calibri',
            size: 10,
            bold: c === 9,
            color: { argb: c === 9 ? 'FF0F172A' : 'FF334155' },
          };
        }
      }
    }

    styleTotalsRow(wsLowIlpn, lowLastData + 1, lowColCount, [3, 4, 6, 9, 10, 11]);

    const lowWidths = computeColumnWidths(
      lowHeaders,
      lowTableRows,
      [20, 12, 18, 12, 13, 14, 18, 22, 15, 15, 16],
      [30, 16, 24, 16, 16, 18, 22, 26, 20, 20, 22]
    );
    lowWidths.forEach((w, idx) => {
      wsLowIlpn.getColumn(idx + 1).width = w;
    });
  }

  // =========================================================================
  // ABA 3: BASE ILPNs (Posição, RUA, Data, PLT [P], ILPN [E], Commodities [G], Departamento [K])
  // =========================================================================
  const wsDetail = workbook.addWorksheet('Base ILPNs', {
    views: [{ state: 'frozen', ySplit: 4, showGridLines: true }],
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
    },
  });

  const detailHeaders = [
    'Posição',
    'RUA',
    'Data',
    'PLT',
    'ILPN',
    'Commodities',
    'Departamento',
    'Quantidade',
    colMTitle,
    colNTitle,
  ];
  const detailColCount = detailHeaders.length;
  const detailSumCols = [8, 9, 10];

  const detailSourceRows: EnrichedPositionRow[] =
    isCompleteRowSet && enrichedRows.length > 0
      ? enrichedRows
      : posSummaryAsc.map((p, idx) => ({
          rowNumber: idx + 1,
          rawPosition: p.rawPosition,
          dateKey: '',
          dateLabel: reportDateLabel || '—',
          plt: '—',
          ilpn: '—',
          commodity: '—',
          department: '—',
          qtyL: p.qtyL,
          qtyM: p.qtyM,
          diff: p.diff,
        }));

  applyBanner(
    wsDetail,
    detailColCount,
    `ESTOQUE GERAL · ${category.category.toUpperCase()} — BASE DETALHADA (PLT / ILPN)`,
    `${subtitleBase}  |  ${detailSourceRows.length.toLocaleString('pt-BR')} registros (Col. E=ILPN · Col. G=Commodities · Col. K=Departamento · Col. P=PLT)`,
    accentBarHex
  );

  const detailTableRows: (string | number)[][] =
    detailSourceRows.length > 0
      ? detailSourceRows.map((row) => [
          row.rawPosition,
          extractRuaFromPosition(row.rawPosition),
          row.dateLabel,
          row.plt || '—',
          row.ilpn || '—',
          row.commodity || '—',
          row.department || '—',
          row.qtyL,
          row.qtyM,
          row.diff,
        ])
      : [['Nenhum registro', '—', '—', '—', '—', '—', '—', 0, 0, 0]];

  wsDetail.addTable({
    name: 'Tabela_Base_ILPNs',
    ref: 'A4',
    headerRow: true,
    totalsRow: true,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
      showFirstColumn: false,
      showLastColumn: false,
    },
    columns: detailHeaders.map((name, idx) => {
      const col1Based = idx + 1;
      if (col1Based === 1) {
        return { name, filterButton: true, totalsRowLabel: 'TOTAL GERAL' };
      }
      if (detailSumCols.includes(col1Based)) {
        return { name, filterButton: true, totalsRowFunction: 'sum' };
      }
      return { name, filterButton: true };
    }),
    rows: detailTableRows,
  });

  styleTableHeaderRow(wsDetail, 4, detailColCount);
  wsDetail.getCell(4, 2).alignment = { vertical: 'middle', horizontal: 'center' };
  wsDetail.getCell(4, 3).alignment = { vertical: 'middle', horizontal: 'center' };
  detailSumCols.forEach((cIdx) => {
    wsDetail.getCell(4, cIdx).alignment = { vertical: 'middle', horizontal: 'right' };
  });

  const firstDataRow = 5;
  const lastDataRow = firstDataRow + detailTableRows.length - 1;
  for (let r = firstDataRow; r <= lastDataRow; r++) {
    const row = wsDetail.getRow(r);
    row.height = 20;
    const isEvenStripe = (r - firstDataRow) % 2 === 1;

    for (let c = 1; c <= detailColCount; c++) {
      const cell = row.getCell(c);
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: isEvenStripe ? `FF${ZEBRA_BG}` : 'FFFFFFFF' },
      };
      applyThinBorder(cell, BORDER_COLOR);
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
      cell.alignment = { vertical: 'middle', horizontal: 'left' };

      if (c === 1) {
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      } else if (c === 2) {
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E293B' } };
      } else if (c === 3) {
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
      } else if (c === 4 || c === 5) {
        const txt = String(cell.value ?? '');
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Consolas', size: 9.5, bold: c === 4, color: { argb: 'FF0F172A' } };
      } else if (c === 6 || c === 7) {
        const txt = String(cell.value ?? '');
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
      } else if (detailSumCols.includes(c)) {
        cell.numFmt = '#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.font = {
          name: 'Calibri',
          size: 10,
          bold: c === 8,
          color: { argb: c === 8 ? 'FF0F172A' : 'FF334155' },
        };
      }
    }
  }

  styleTotalsRow(wsDetail, lastDataRow + 1, detailColCount, detailSumCols);

  const detailWidths = computeColumnWidths(
    detailHeaders,
    detailTableRows,
    [18, 12, 13, 18, 26, 18, 18, 15, 15, 16],
    [28, 16, 16, 24, 34, 28, 28, 20, 20, 22]
  );
  detailWidths.forEach((w, idx) => {
    wsDetail.getColumn(idx + 1).width = w;
  });

  // Download .xlsx
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const dateStamp = now.toISOString().slice(0, 10);
  link.href = url;
  link.download = `estoque_geral_${sanitizeFileSlug(category.category)}_${dateStamp}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

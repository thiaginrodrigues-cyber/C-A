import type { Cell, Worksheet } from 'exceljs';

export interface PickingAlertExportDetailRow {
  prazo: string;
  local: string;
  data: string;
  plt: string;
  ilpn: string;
  commodities?: string;
  departamento?: string;
  origemC1?: string;
  dataC1?: string;
  quantidade: number;
}

export interface PickingAlertExportLocalSummary {
  local: string;
  datasCount: number;
  pltsCount: number;
  ilpnsCount: number;
  quantidade: number;
  sharePct: number;
}

export interface PickingAlertExportDateSummary {
  local: string;
  data: string;
  pltsCount: number;
  ilpnsCount: number;
  quantidade: number;
  sharePct: number;
}

export interface PickingAlertExcelExportParams {
  tierKey: 'decision_48h' | 'critical_7d' | 'adjustable_over_7d';
  tierTitle: string;
  tierTag: string;
  locFilterLabel: string;
  totalPanelSharePct: number;
  includeC1Kardex: boolean;
  detailRows: PickingAlertExportDetailRow[];
  localSummary: PickingAlertExportLocalSummary[];
  dateSummary: PickingAlertExportDateSummary[];
  uniquePltsCount: number;
  uniqueIlpnsCount: number;
}

interface ConsolidatedRow {
  local: string;
  datas: Set<string>;
  plt: string;
  origensC1: Set<string>;
  ruas: Set<string>;
  commodities: Set<string>;
  departamentos: Set<string>;
  ilpns: Set<string>;
  extraIlpnCount: number;
  quantidade: number;
}

const TIER_ACCENT_HEX: Record<
  PickingAlertExcelExportParams['tierKey'],
  { bannerBg: string; accentBar: string; tagText: string }
> = {
  decision_48h: {
    bannerBg: '0F172A',
    accentBar: '0EA5E9',
    tagText: '7DD3FC',
  },
  critical_7d: {
    bannerBg: '0F172A',
    accentBar: 'F59E0B',
    tagText: 'FCD34D',
  },
  adjustable_over_7d: {
    bannerBg: '0F172A',
    accentBar: 'F43F5E',
    tagText: 'FDA4AF',
  },
};

const HEADER_BG = '1E293B';
const SUBHEADER_BG = 'F1F5F9';
const ZEBRA_BG = 'F8FAFC';
const TOTAL_BG = 'E2E8F0';
const BORDER_COLOR = 'CBD5E1';
const BORDER_DARK = '94A3B8';
const NO_C1_HISTORY_LABEL = 'Sem histórico C1-';
const EXCEL_CELL_SAFE_MAX_CHARS = 30000;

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
      .toLowerCase() || 'alerta'
  );
}

function isRealCode(val: string | undefined): boolean {
  if (!val) return false;
  const clean = val.trim();
  if (!clean || clean === '—' || clean === '-') return false;
  if (clean === 'Sem ILPN' || clean === 'Sem identificação') return false;
  return true;
}

function isRealC1Origin(val: string | undefined): boolean {
  if (!val) return false;
  const clean = val.trim();
  return clean !== '' && clean !== '—' && clean !== '-' && clean !== NO_C1_HISTORY_LABEL;
}

function formatOriginWithDate(origemC1?: string, dataC1?: string): string {
  if (!isRealC1Origin(origemC1)) return NO_C1_HISTORY_LABEL;
  const cleanOrigin = origemC1!.trim();
  const cleanDate = dataC1 && dataC1.trim() && dataC1.trim() !== '—' ? dataC1.trim() : '';
  return cleanDate ? `${cleanOrigin} (${cleanDate})` : cleanOrigin;
}

/**
 * Extrai a RUA a partir de uma posição (ex.: "C1-A-01-1-P1" -> "Rua A", "RUA 05" -> "Rua 05").
 */
export function extractRuaFromPosition(rawPosition: string | undefined | null): string {
  if (!rawPosition) return '—';
  const cleaned = rawPosition
    .replace(/[\u00A0\u200B\uFEFF]/g, ' ')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toUpperCase();
  if (!cleaned || cleaned === '-' || cleaned === '—' || cleaned === NO_C1_HISTORY_LABEL.toUpperCase()) {
    return '—';
  }

  // Padrão principal: letra(s) logo após C1- (ou C2-, etc.), ex.: C1-A-01-1-P1 -> Rua A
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

/**
 * Resolve a RUA no Picking: prioriza a Origem C1- (ex.: C1-A-01-1-P1 -> Rua A)
 * e faz fallback para o próprio Local/Posição caso seja um endereço C1- ou RUA.
 */
export function resolvePickingRua(
  origemC1: string | undefined | null,
  local?: string | undefined | null
): string {
  if (isRealC1Origin(origemC1 ?? undefined)) {
    const fromOrigin = extractRuaFromPosition(origemC1);
    if (fromOrigin !== '—') return fromOrigin;
  }
  return extractRuaFromPosition(local);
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

function buildConsolidatedRows(
  detailRows: PickingAlertExportDetailRow[],
  localOrder: string[],
  includeC1Kardex: boolean
): ConsolidatedRow[] {
  const map = new Map<string, ConsolidatedRow>();

  for (const row of detailRows) {
    const hasPlt = isRealCode(row.plt);
    const cleanPlt = hasPlt ? row.plt.trim() : '—';
    const originFormatted = includeC1Kardex
      ? formatOriginWithDate(row.origemC1, row.dataC1)
      : NO_C1_HISTORY_LABEL;

    // Agrupamento compacto tipo Tabela Dinâmica:
    // - Com PLT: 1 única linha por Local + PLT
    // - Sem PLT: 1 única linha por Local + Data + Origem C1-
    const groupKey = hasPlt
      ? `PLT__${row.local}__${cleanPlt}`
      : `NOPLT__${row.local}__${row.data}__${includeC1Kardex ? originFormatted : 'ALL'}`;

    let bucket = map.get(groupKey);
    if (!bucket) {
      bucket = {
        local: row.local,
        datas: new Set<string>(),
        plt: cleanPlt,
        origensC1: new Set<string>(),
        ruas: new Set<string>(),
        commodities: new Set<string>(),
        departamentos: new Set<string>(),
        ilpns: new Set<string>(),
        extraIlpnCount: 0,
        quantidade: 0,
      };
      map.set(groupKey, bucket);
    }

    if (row.data && row.data !== '—') {
      bucket.datas.add(row.data);
    }

    if (includeC1Kardex && isRealC1Origin(row.origemC1)) {
      bucket.origensC1.add(originFormatted);
    }

    const rowRua = resolvePickingRua(includeC1Kardex ? row.origemC1 : undefined, row.local);
    if (rowRua !== '—') {
      bucket.ruas.add(rowRua);
    }

    if (row.commodities) {
      row.commodities.split('\n').forEach((token) => {
        if (isRealCode(token)) bucket.commodities.add(token.trim());
      });
    }

    if (row.departamento) {
      row.departamento.split('\n').forEach((token) => {
        if (isRealCode(token)) bucket.departamentos.add(token.trim());
      });
    }

    if (isRealCode(row.ilpn)) {
      const ilpnTrim = row.ilpn.trim();
      const summaryMatch = ilpnTrim.match(/^(\d+)\s+ILPNs?$/i);
      if (summaryMatch) {
        bucket.extraIlpnCount += Number(summaryMatch[1]) || 0;
      } else {
        bucket.ilpns.add(ilpnTrim);
      }
    }

    bucket.quantidade += Number.isFinite(row.quantidade) ? row.quantidade : 0;
  }

  const localRank = new Map<string, number>();
  localOrder.forEach((loc, idx) => localRank.set(loc, idx));

  return Array.from(map.values()).sort((a, b) => {
    const rankA = localRank.get(a.local) ?? 9999;
    const rankB = localRank.get(b.local) ?? 9999;
    if (rankA !== rankB) return rankA - rankB;
    if (b.quantidade !== a.quantidade) return b.quantidade - a.quantidade;
    return a.plt.localeCompare(b.plt, 'pt-BR', { numeric: true });
  });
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
  theme: { bannerBg: string; accentBar: string; tagText: string }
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
    fgColor: { argb: `FF${theme.bannerBg}` },
  };

  const r2 = ws.getRow(2);
  r2.height = 20;
  const subCell = ws.getCell(2, 1);
  subCell.value = subtitle;
  subCell.font = {
    name: 'Calibri',
    size: 10,
    italic: false,
    color: { argb: `FF${theme.tagText}` },
  };
  subCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  subCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: `FF${theme.bannerBg}` },
  };

  for (let c = 1; c <= colCount; c++) {
    ws.getCell(2, c).border = {
      bottom: { style: 'medium', color: { argb: `FF${theme.accentBar}` } },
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
      // Measure longest single line so wrapped multi-line cells stay compact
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

export async function exportPickingAlertToExcel(
  params: PickingAlertExcelExportParams
): Promise<void> {
  const {
    tierKey,
    tierTitle,
    tierTag,
    locFilterLabel,
    totalPanelSharePct,
    includeC1Kardex,
    detailRows,
    localSummary,
    dateSummary,
    uniquePltsCount,
    uniqueIlpnsCount,
  } = params;

  const ExcelJSImport = await import('exceljs');
  const ExcelJS =
    (ExcelJSImport as unknown as { default?: typeof ExcelJSImport }).default ?? ExcelJSImport;

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'TransitoLog';
  workbook.created = new Date();
  workbook.modified = new Date();
  workbook.calcProperties.fullCalcOnLoad = true;

  const theme = TIER_ACCENT_HEX[tierKey];
  const now = new Date();
  const totalQty = detailRows.reduce(
    (sum, r) => sum + (Number.isFinite(r.quantidade) ? r.quantidade : 0),
    0
  );

  const localOrder = localSummary.map((l) => l.local);
  const consolidated = buildConsolidatedRows(detailRows, localOrder, includeC1Kardex);

  const subtitleBase = `Exportado em ${formatPtBrTimestamp(now)}  |  Filtro: ${locFilterLabel}  |  Total: ${totalQty.toLocaleString('pt-BR')} peças  |  ${localSummary.length} ${localSummary.length === 1 ? 'local' : 'locais'}`;

  // =========================================================================
  // ABA 1: CONSOLIDADO (Compacta tipo Tabela Dinâmica — colunas enxutas + quebra automática)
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

  const compactHeaders = includeC1Kardex
    ? [
        'Local',
        'Data',
        'PLT',
        'Origem C1-',
        'RUA',
        'Commodities',
        'Departamento',
        'Qtd ILPNs',
        'ILPNs',
        'Quantidade',
      ]
    : [
        'Local',
        'RUA',
        'Data',
        'PLT',
        'Commodities',
        'Departamento',
        'Qtd ILPNs',
        'ILPNs',
        'Quantidade',
      ];

  const compactColCount = compactHeaders.length;
  const compactDataColIdx = includeC1Kardex ? 2 : 3;
  const compactPltColIdx = includeC1Kardex ? 3 : 4;
  const compactRuaColIdx = includeC1Kardex ? 5 : 2;
  const compactCommodityColIdx = includeC1Kardex ? 6 : 5;
  const compactDepartmentColIdx = includeC1Kardex ? 7 : 6;
  const compactQtdIlpnColIdx = includeC1Kardex ? 8 : 7;
  const compactIlpnListColIdx = includeC1Kardex ? 9 : 8;
  const compactQtyColIdx = compactColCount;

  const compactSubtitle = `${subtitleBase}  |  ${consolidated.length.toLocaleString('pt-BR')} linhas consolidadas (de ${detailRows.length.toLocaleString('pt-BR')} registros)`;

  applyBanner(
    wsCompact,
    compactColCount,
    `${tierTitle} · ${tierTag} — VISÃO CONSOLIDADA`,
    compactSubtitle,
    theme
  );

  const compactRowLineCounts: number[] = [];
  const compactTableRows: (string | number)[][] =
    consolidated.length > 0
      ? consolidated.map((item) => {
          const dataLines = Array.from(item.datas);
          const dataLabel = dataLines.length > 0 ? dataLines.join('\n') : '—';
          const ruasList = Array.from(item.ruas).sort((a, b) =>
            a.localeCompare(b, 'pt-BR', { numeric: true })
          );
          const ruasDisplay =
            ruasList.length > 0 ? joinWithExcelSafeCap(ruasList, '\n') : '—';
          const commoditiesList = Array.from(item.commodities).sort((a, b) =>
            a.localeCompare(b, 'pt-BR', { numeric: true })
          );
          const departmentsList = Array.from(item.departamentos).sort((a, b) =>
            a.localeCompare(b, 'pt-BR', { numeric: true })
          );
          const commoditiesDisplay =
            commoditiesList.length > 0 ? joinWithExcelSafeCap(commoditiesList, '\n') : '—';
          const departmentsDisplay =
            departmentsList.length > 0 ? joinWithExcelSafeCap(departmentsList, '\n') : '—';
          const ilpnList = Array.from(item.ilpns);
          const ilpnCount = ilpnList.length + item.extraIlpnCount;
          const ilpnDisplay =
            ilpnList.length > 0
              ? joinWithExcelSafeCap(ilpnList, '\n')
              : item.extraIlpnCount > 0
                ? `${item.extraIlpnCount} ILPNs (ver Base ILPNs)`
                : '—';

          if (includeC1Kardex) {
            const originsList = Array.from(item.origensC1);
            const originDisplay =
              originsList.length > 0
                ? joinWithExcelSafeCap(originsList, '\n')
                : NO_C1_HISTORY_LABEL;

            const maxLines = Math.max(
              1,
              dataLines.length,
              originsList.length || 1,
              ruasList.length || 1,
              commoditiesList.length || 1,
              departmentsList.length || 1,
              ilpnList.length || 1
            );
            compactRowLineCounts.push(maxLines);

            return [
              item.local,
              dataLabel,
              item.plt,
              originDisplay,
              ruasDisplay,
              commoditiesDisplay,
              departmentsDisplay,
              ilpnCount,
              ilpnDisplay,
              item.quantidade,
            ];
          }

          compactRowLineCounts.push(
            Math.max(
              1,
              dataLines.length,
              ruasList.length || 1,
              commoditiesList.length || 1,
              departmentsList.length || 1,
              ilpnList.length || 1
            )
          );
          return [
            item.local,
            ruasDisplay,
            dataLabel,
            item.plt,
            commoditiesDisplay,
            departmentsDisplay,
            ilpnCount,
            ilpnDisplay,
            item.quantidade,
          ];
        })
      : (() => {
          compactRowLineCounts.push(1);
          return [
            includeC1Kardex
              ? ['Nenhum registro', '—', '—', '—', '—', '—', '—', 0, '—', 0]
              : ['Nenhum registro', '—', '—', '—', '—', '—', 0, '—', 0],
          ];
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
      if (col1Based === compactQtdIlpnColIdx || col1Based === compactQtyColIdx) {
        return { name, filterButton: true, totalsRowFunction: 'sum' };
      }
      return { name, filterButton: true };
    }),
    rows: compactTableRows,
  });

  styleTableHeaderRow(wsCompact, 4, compactColCount);
  wsCompact.getCell(4, compactDataColIdx).alignment = { vertical: 'middle', horizontal: 'center' };
  wsCompact.getCell(4, compactRuaColIdx).alignment = { vertical: 'middle', horizontal: 'center' };
  wsCompact.getCell(4, compactQtdIlpnColIdx).alignment = { vertical: 'middle', horizontal: 'right' };
  wsCompact.getCell(4, compactQtyColIdx).alignment = { vertical: 'middle', horizontal: 'right' };

  const compactFirstData = 5;
  const compactLastData = compactFirstData + compactTableRows.length - 1;
  for (let r = compactFirstData; r <= compactLastData; r++) {
    const dataIdx = r - compactFirstData;
    const row = wsCompact.getRow(r);
    const lineCount = compactRowLineCounts[dataIdx] ?? 1;
    // Altura dinâmica confortável (expande até ~10 linhas visíveis, com teto seguro para grupos grandes)
    row.height = Math.min(155, Math.max(21, lineCount * 14.5 + 6));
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
        // Local
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      } else if (c === compactDataColIdx) {
        // Data
        cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
      } else if (c === compactPltColIdx) {
        // PLT
        const txt = String(cell.value ?? '');
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Consolas', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
      } else if (includeC1Kardex && c === 4) {
        // Origem C1- (com data)
        const txt = String(cell.value ?? '');
        const hasOrigin = txt !== '' && txt !== '—' && txt !== NO_C1_HISTORY_LABEL;
        cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
        cell.font = hasOrigin
          ? { name: 'Consolas', size: 9.5, bold: true, color: { argb: 'FF047857' } }
          : { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } };
      } else if (c === compactRuaColIdx) {
        // RUA extraída da Origem C1- (ou do Local)
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      } else if (c === compactCommodityColIdx || c === compactDepartmentColIdx) {
        // Commodities (Col. G) / Departamento (Col. K)
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 9.5, color: { argb: 'FF1E293B' } };
      } else if (c === compactQtdIlpnColIdx) {
        // Qtd ILPNs
        cell.numFmt = '#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
      } else if (c === compactIlpnListColIdx) {
        // ILPNs com quebra de texto automática
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Consolas', size: 9, color: { argb: 'FF475569' } };
      } else if (c === compactQtyColIdx) {
        // Quantidade
        cell.numFmt = '#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      }
    }
  }

  styleTotalsRow(
    wsCompact,
    compactLastData + 1,
    compactColCount,
    [compactQtdIlpnColIdx, compactQtyColIdx]
  );

  const compactWidths = includeC1Kardex
    ? computeColumnWidths(
        compactHeaders,
        compactTableRows,
        [15, 13, 15, 28, 12, 18, 18, 12, 26, 14],
        [22, 16, 20, 34, 18, 28, 28, 15, 30, 18]
      )
    : computeColumnWidths(
        compactHeaders,
        compactTableRows,
        [15, 12, 13, 15, 18, 18, 12, 26, 14],
        [22, 18, 16, 20, 28, 28, 15, 30, 18]
      );
  compactWidths.forEach((w, idx) => {
    wsCompact.getColumn(idx + 1).width = w;
  });

  // =========================================================================
  // ABA 2: RESUMO (KPIs + Resumo por Local + Resumo por Local e Data)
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

  const summaryColCount = 6;
  applyBanner(
    wsSummary,
    summaryColCount,
    `${tierTitle} · ${tierTag} — RESUMO EXECUTIVO`,
    subtitleBase,
    theme
  );

  const kpiCards: { label: string; value: number; numFmt: string }[] = [
    { label: 'QUANTIDADE PENDENTE', value: totalQty, numFmt: '#,##0' },
    { label: 'LOCAIS ATIVOS', value: localSummary.length, numFmt: '#,##0' },
    { label: 'DATAS NO PRAZO', value: dateSummary.length, numFmt: '#,##0' },
    { label: 'PLTs ÚNICOS', value: uniquePltsCount, numFmt: '#,##0' },
    { label: 'ILPNs ÚNICOS', value: uniqueIlpnsCount, numFmt: '#,##0' },
    {
      label: 'PARTICIPAÇÃO NO TOTAL',
      value: Number.isFinite(totalPanelSharePct) ? totalPanelSharePct / 100 : 0,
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
      bottom: { style: 'medium', color: { argb: `FF${theme.accentBar}` } },
      left: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
      right: { style: 'thin', color: { argb: `FF${BORDER_COLOR}` } },
    };
  });

  wsSummary.getRow(6).height = 14;

  // Section 1: Resumo por Local
  wsSummary.mergeCells(7, 1, 7, summaryColCount);
  const sec1 = wsSummary.getCell(7, 1);
  sec1.value = 'RESUMO POR LOCAL';
  sec1.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
  sec1.alignment = { vertical: 'middle', horizontal: 'left' };
  wsSummary.getRow(7).height = 22;

  const localHeaders = ['Local', 'Datas', 'PLTs', 'ILPNs', 'Quantidade', '% no Prazo'];
  const localTableRows: (string | number)[][] =
    localSummary.length > 0
      ? localSummary.map((g) => [
          g.local,
          g.datasCount,
          g.pltsCount,
          g.ilpnsCount,
          g.quantidade,
          g.sharePct / 100,
        ])
      : [['Nenhum local', 0, 0, 0, 0, 0]];

  const localTableStart = 8;
  wsSummary.addTable({
    name: 'Tabela_Resumo_Locais',
    ref: `A${localTableStart}`,
    headerRow: true,
    totalsRow: true,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
    },
    columns: [
      { name: localHeaders[0], filterButton: true, totalsRowLabel: 'TOTAL GERAL' },
      { name: localHeaders[1], filterButton: true, totalsRowFunction: 'sum' },
      { name: localHeaders[2], filterButton: true, totalsRowFunction: 'sum' },
      { name: localHeaders[3], filterButton: true, totalsRowFunction: 'sum' },
      { name: localHeaders[4], filterButton: true, totalsRowFunction: 'sum' },
      { name: localHeaders[5], filterButton: true, totalsRowFunction: 'sum' },
    ],
    rows: localTableRows,
  });

  styleTableHeaderRow(wsSummary, localTableStart, summaryColCount);
  for (let c = 2; c <= 6; c++) {
    wsSummary.getCell(localTableStart, c).alignment = { vertical: 'middle', horizontal: 'right' };
  }

  const localFirstData = localTableStart + 1;
  const localLastData = localFirstData + localTableRows.length - 1;
  for (let r = localFirstData; r <= localLastData; r++) {
    const row = wsSummary.getRow(r);
    row.height = 21;
    const isEven = (r - localFirstData) % 2 === 1;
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
      } else if (c === 6) {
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
  const localTotalRow = localLastData + 1;
  styleTotalsRow(wsSummary, localTotalRow, summaryColCount, [2, 3, 4, 5], [6]);

  // Section 2: Resumo por Local e Data
  const sec2TitleRow = localTotalRow + 2;
  wsSummary.getRow(localTotalRow + 1).height = 14;
  wsSummary.mergeCells(sec2TitleRow, 1, sec2TitleRow, summaryColCount);
  const sec2 = wsSummary.getCell(sec2TitleRow, 1);
  sec2.value = 'RESUMO POR LOCAL E DATA';
  sec2.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
  sec2.alignment = { vertical: 'middle', horizontal: 'left' };
  wsSummary.getRow(sec2TitleRow).height = 22;

  const dateHeaders = ['Local', 'Data', 'PLTs', 'ILPNs', 'Quantidade', '% no Prazo'];
  const dateTableRows: (string | number)[][] =
    dateSummary.length > 0
      ? dateSummary.map((d) => [
          d.local,
          d.data,
          d.pltsCount,
          d.ilpnsCount,
          d.quantidade,
          d.sharePct / 100,
        ])
      : [['Nenhum registro', '—', 0, 0, 0, 0]];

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
      { name: dateHeaders[2], filterButton: true, totalsRowFunction: 'sum' },
      { name: dateHeaders[3], filterButton: true, totalsRowFunction: 'sum' },
      { name: dateHeaders[4], filterButton: true, totalsRowFunction: 'sum' },
      { name: dateHeaders[5], filterButton: true, totalsRowFunction: 'sum' },
    ],
    rows: dateTableRows,
  });

  styleTableHeaderRow(wsSummary, dateTableStart, summaryColCount);
  wsSummary.getCell(dateTableStart, 2).alignment = { vertical: 'middle', horizontal: 'center' };
  for (let c = 3; c <= 6; c++) {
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
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else if (c === 6) {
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
  const dateTotalRow = dateLastData + 1;
  styleTotalsRow(wsSummary, dateTotalRow, summaryColCount, [3, 4, 5], [6]);

  [24, 18, 18, 18, 20, 22].forEach((w, idx) => {
    wsSummary.getColumn(idx + 1).width = w;
  });

  // =========================================================================
  // ABA 3: BASE ILPNs (Detalhamento completo 1 a 1, colunas enxutas)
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

  const detailHeaders = includeC1Kardex
    ? ['Local', 'Data', 'PLT', 'ILPN', 'Origem C1-', 'RUA', 'Commodities', 'Departamento', 'Quantidade']
    : ['Local', 'RUA', 'Data', 'PLT', 'ILPN', 'Commodities', 'Departamento', 'Quantidade'];

  const detailColCount = detailHeaders.length;
  const detailDataColIdx = includeC1Kardex ? 2 : 3;
  const detailPltColIdx = includeC1Kardex ? 3 : 4;
  const detailIlpnColIdx = includeC1Kardex ? 4 : 5;
  const detailRuaColIdx = includeC1Kardex ? 6 : 2;
  const detailCommodityColIdx = includeC1Kardex ? 7 : 6;
  const detailDepartmentColIdx = includeC1Kardex ? 8 : 7;
  const qtyColIdx = detailColCount;

  applyBanner(
    wsDetail,
    detailColCount,
    `${tierTitle} · ${tierTag} — BASE DETALHADA POR ILPN`,
    `${subtitleBase}  |  ${detailRows.length.toLocaleString('pt-BR')} registros individuais`,
    theme
  );

  const detailRowLineCounts: number[] = [];
  const tableRows: (string | number)[][] =
    detailRows.length > 0
      ? detailRows.map((row) => {
          const commVal = row.commodities || '—';
          const deptVal = row.departamento || '—';
          const ruaVal = resolvePickingRua(includeC1Kardex ? row.origemC1 : undefined, row.local);
          detailRowLineCounts.push(
            Math.max(1, commVal.split('\n').length, deptVal.split('\n').length)
          );
          return includeC1Kardex
            ? [
                row.local,
                row.data,
                row.plt || '—',
                row.ilpn || '—',
                formatOriginWithDate(row.origemC1, row.dataC1),
                ruaVal,
                commVal,
                deptVal,
                row.quantidade,
              ]
            : [
                row.local,
                ruaVal,
                row.data,
                row.plt || '—',
                row.ilpn || '—',
                commVal,
                deptVal,
                row.quantidade,
              ];
        })
      : (() => {
          detailRowLineCounts.push(1);
          return [
            includeC1Kardex
              ? ['Nenhum registro', '—', '—', '—', '—', '—', '—', '—', 0]
              : ['Nenhum registro', '—', '—', '—', '—', '—', '—', 0],
          ];
        })();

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
      if (idx === 0) {
        return { name, filterButton: true, totalsRowLabel: 'TOTAL GERAL' };
      }
      if (idx === detailHeaders.length - 1) {
        return { name, filterButton: true, totalsRowFunction: 'sum' };
      }
      return { name, filterButton: true };
    }),
    rows: tableRows,
  });

  styleTableHeaderRow(wsDetail, 4, detailColCount);
  wsDetail.getCell(4, detailDataColIdx).alignment = { vertical: 'middle', horizontal: 'center' };
  wsDetail.getCell(4, detailRuaColIdx).alignment = { vertical: 'middle', horizontal: 'center' };
  wsDetail.getCell(4, qtyColIdx).alignment = { vertical: 'middle', horizontal: 'right' };

  const firstDataRow = 5;
  const lastDataRow = firstDataRow + tableRows.length - 1;
  for (let r = firstDataRow; r <= lastDataRow; r++) {
    const dataIdx = r - firstDataRow;
    const row = wsDetail.getRow(r);
    const lineCount = detailRowLineCounts[dataIdx] ?? 1;
    row.height = Math.min(120, Math.max(20, lineCount * 14.5 + 5));
    const isEvenStripe = dataIdx % 2 === 1;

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
      } else if (c === detailDataColIdx) {
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
      } else if (c === detailPltColIdx || c === detailIlpnColIdx) {
        const txt = String(cell.value ?? '');
        cell.font =
          txt === '—' || txt.startsWith('Sem ')
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Consolas', size: 9.5, color: { argb: 'FF0F172A' } };
      } else if (includeC1Kardex && c === 5) {
        const txt = String(cell.value ?? '');
        const hasOrigin = txt !== '' && txt !== '—' && txt !== NO_C1_HISTORY_LABEL;
        cell.font = hasOrigin
          ? { name: 'Consolas', size: 9.5, bold: true, color: { argb: 'FF047857' } }
          : { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } };
      } else if (c === detailRuaColIdx) {
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      } else if (c === detailCommodityColIdx || c === detailDepartmentColIdx) {
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
        cell.font =
          txt === '—'
            ? { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 9.5, color: { argb: 'FF1E293B' } };
      } else if (c === qtyColIdx) {
        cell.numFmt = '#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      }
    }
  }

  styleTotalsRow(wsDetail, lastDataRow + 1, detailColCount, [qtyColIdx]);

  const detailWidths = includeC1Kardex
    ? computeColumnWidths(
        detailHeaders,
        tableRows,
        [15, 13, 15, 26, 28, 12, 18, 18, 14],
        [22, 15, 20, 32, 34, 18, 28, 28, 18]
      )
    : computeColumnWidths(
        detailHeaders,
        tableRows,
        [15, 12, 13, 15, 26, 18, 18, 14],
        [22, 18, 15, 20, 32, 28, 28, 18]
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
  const locSuffix =
    locFilterLabel && locFilterLabel !== 'Todos os locais'
      ? `_${sanitizeFileSlug(locFilterLabel)}`
      : '';
  link.href = url;
  link.download = `alerta_picking_${sanitizeFileSlug(tierKey)}${locSuffix}_${dateStamp}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

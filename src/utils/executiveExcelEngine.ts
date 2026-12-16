import type { Cell, Workbook, Worksheet } from 'exceljs';

export const EXEC_BANNER_BG = '0F172A';
export const EXEC_HEADER_BG = '1E293B';
export const EXEC_SUBHEADER_BG = 'F1F5F9';
export const EXEC_ZEBRA_BG = 'F8FAFC';
export const EXEC_TOTAL_BG = 'E2E8F0';
export const EXEC_BORDER_COLOR = 'CBD5E1';
export const EXEC_BORDER_DARK = '94A3B8';
export const EXEC_DEFAULT_ACCENT = 'D8B878';
export const EXEC_CELL_SAFE_MAX_CHARS = 30000;

export type ExecutiveColumnKind =
  | 'text'
  | 'bold'
  | 'mono'
  | 'monoWrap'
  | 'wrap'
  | 'center'
  | 'number'
  | 'boldNumber'
  | 'currency'
  | 'percent'
  | 'status';

export interface ExecutiveTableColumn {
  name: string;
  kind?: ExecutiveColumnKind;
  totals?: 'label' | 'sum' | 'count' | 'none';
  totalsLabel?: string;
  minWidth?: number;
  maxWidth?: number;
}

export interface ExecutiveKpiCard {
  label: string;
  value: string | number;
  numFmt?: string;
  colSpan?: number;
  tone?: 'default' | 'positive' | 'negative' | 'warning';
}

export function formatPtBrTimestamp(date: Date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()} às ${pad(
    date.getHours()
  )}:${pad(date.getMinutes())}`;
}

export function todayStamp(date: Date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

export function sanitizeExcelFileSlug(raw: string, maxLen = 48): string {
  return (
    raw
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-zA-Z0-9_-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, maxLen) || 'export'
  );
}

export function sanitizeExcelSheetName(raw: string): string {
  const cleaned = raw
    .replace(/[\\/*?:[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 31);
  return cleaned || 'Relatorio';
}

export function sanitizeExcelTableName(raw: string): string {
  const cleaned = raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9_]+/g, '_')
    .replace(/^_+/, '')
    .slice(0, 48);
  const safe = cleaned || 'Tabela_Dados';
  return /^[A-Za-z_]/.test(safe) ? safe : `T_${safe}`;
}

export function normalizeAccentHex(hex: string | undefined): string {
  const clean = (hex || '').replace('#', '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(clean) ? clean : EXEC_DEFAULT_ACCENT;
}

export function truncateCellList(
  items: string[],
  separator = '\n',
  maxChars = EXEC_CELL_SAFE_MAX_CHARS
): { text: string; lineCount: number } {
  if (items.length === 0) return { text: '—', lineCount: 1 };
  let acc = '';
  let included = 0;
  for (let i = 0; i < items.length; i++) {
    const part = items[i];
    const next = included === 0 ? part : `${acc}${separator}${part}`;
    if (next.length > maxChars - 60) {
      const remaining = items.length - included;
      const suffix = `${separator}... (+${remaining} itens)`;
      return {
        text: `${acc}${suffix}`,
        lineCount: included + 1,
      };
    }
    acc = next;
    included++;
  }
  return { text: acc, lineCount: Math.max(1, included) };
}

export function applyThinBorder(cell: Cell, argbHex = EXEC_BORDER_COLOR): void {
  const color = { argb: `FF${argbHex}` };
  cell.border = {
    top: { style: 'thin', color },
    left: { style: 'thin', color },
    bottom: { style: 'thin', color },
    right: { style: 'thin', color },
  };
}

export async function createExecutiveWorkbook(): Promise<Workbook> {
  const ExcelJSImport = await import('exceljs');
  const ExcelJS =
    (ExcelJSImport as unknown as { default?: typeof ExcelJSImport }).default ?? ExcelJSImport;
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'JOEL Plataforma Operacional';
  workbook.created = new Date();
  workbook.modified = new Date();
  workbook.calcProperties.fullCalcOnLoad = true;
  return workbook;
}

export function addExecutiveWorksheet(
  workbook: Workbook,
  name: string,
  options?: { freezeRow?: number; showGridLines?: boolean; orientation?: 'landscape' | 'portrait' }
): Worksheet {
  return workbook.addWorksheet(sanitizeExcelSheetName(name), {
    views: [
      {
        state: 'frozen',
        ySplit: options?.freezeRow ?? 4,
        showGridLines: options?.showGridLines ?? true,
      },
    ],
    pageSetup: {
      orientation: options?.orientation ?? 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
    },
  });
}

export function applyExecutiveBanner(
  ws: Worksheet,
  colCount: number,
  title: string,
  subtitle: string,
  accentHex?: string
): void {
  const safeColCount = Math.max(1, colCount);
  const accent = normalizeAccentHex(accentHex);

  ws.mergeCells(1, 1, 1, safeColCount);
  const r1 = ws.getRow(1);
  r1.height = 30;
  const titleCell = ws.getCell(1, 1);
  titleCell.value = title;
  titleCell.font = { name: 'Calibri', size: 14.5, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  titleCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: `FF${EXEC_BANNER_BG}` },
  };

  ws.mergeCells(2, 1, 2, safeColCount);
  const r2 = ws.getRow(2);
  r2.height = 20;
  const subCell = ws.getCell(2, 1);
  subCell.value = subtitle;
  subCell.font = { name: 'Calibri', size: 9.5, color: { argb: 'FFCBD5E1' } };
  subCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  subCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: `FF${EXEC_BANNER_BG}` },
  };

  for (let c = 1; c <= safeColCount; c++) {
    ws.getCell(2, c).border = {
      bottom: { style: 'medium', color: { argb: `FF${accent}` } },
    };
  }

  ws.getRow(3).height = 10;
}

export function applyExecutiveKpiStrip(
  ws: Worksheet,
  startRow: number,
  cards: ExecutiveKpiCard[],
  accentHex?: string
): number {
  const accent = normalizeAccentHex(accentHex);
  const lblRow = startRow;
  const valRow = startRow + 1;
  ws.getRow(lblRow).height = 18;
  ws.getRow(valRow).height = 28;

  let colCursor = 1;
  for (const card of cards) {
    const span = Math.max(1, card.colSpan ?? 1);
    const colStart = colCursor;
    const colEnd = colCursor + span - 1;
    colCursor += span;

    if (span > 1) {
      ws.mergeCells(lblRow, colStart, lblRow, colEnd);
      ws.mergeCells(valRow, colStart, valRow, colEnd);
    }

    const lblCell = ws.getCell(lblRow, colStart);
    lblCell.value = card.label;
    lblCell.font = { name: 'Calibri', size: 8.5, bold: true, color: { argb: 'FF475569' } };
    lblCell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: `FF${EXEC_SUBHEADER_BG}` },
    };
    lblCell.alignment = { vertical: 'middle', horizontal: 'center' };

    const valCell = ws.getCell(valRow, colStart);
    valCell.value = card.value;
    if (card.numFmt) valCell.numFmt = card.numFmt;

    const bgArgb =
      card.tone === 'positive'
        ? 'FFDCFCE7'
        : card.tone === 'negative'
          ? 'FFFEE2E2'
          : card.tone === 'warning'
            ? 'FFFEF3C7'
            : 'FFFFFFFF';
    const fontArgb =
      card.tone === 'positive'
        ? 'FF166534'
        : card.tone === 'negative'
          ? 'FF991B1B'
          : card.tone === 'warning'
            ? 'FF92400E'
            : 'FF0F172A';

    valCell.font = { name: 'Calibri', size: 13.5, bold: true, color: { argb: fontArgb } };
    valCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
    valCell.alignment = { vertical: 'middle', horizontal: 'center' };

    for (let c = colStart; c <= colEnd; c++) {
      ws.getCell(lblRow, c).border = {
        top: { style: 'thin', color: { argb: `FF${EXEC_BORDER_COLOR}` } },
        left: { style: 'thin', color: { argb: `FF${EXEC_BORDER_COLOR}` } },
        right: { style: 'thin', color: { argb: `FF${EXEC_BORDER_COLOR}` } },
      };
      ws.getCell(valRow, c).border = {
        bottom: { style: 'medium', color: { argb: `FF${accent}` } },
        left: { style: 'thin', color: { argb: `FF${EXEC_BORDER_COLOR}` } },
        right: { style: 'thin', color: { argb: `FF${EXEC_BORDER_COLOR}` } },
      };
    }
  }

  ws.getRow(valRow + 1).height = 14;
  return valRow + 2;
}

export function applyExecutiveSectionTitle(
  ws: Worksheet,
  rowNumber: number,
  colCount: number,
  title: string
): number {
  const safeColCount = Math.max(1, colCount);
  ws.mergeCells(rowNumber, 1, rowNumber, safeColCount);
  const cell = ws.getCell(rowNumber, 1);
  cell.value = title;
  cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
  cell.alignment = { vertical: 'middle', horizontal: 'left' };
  ws.getRow(rowNumber).height = 22;
  return rowNumber + 1;
}

function classifyStatusStyle(rawText: string): { bg: string; color: string } | null {
  const upper = rawText
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .trim();
  if (!upper || upper === '—' || upper === '-') return null;
  if (
    upper.includes('PENDENTE') ||
    upper.includes('NEGATIVO') ||
    upper.includes('PASSIVO') ||
    upper.includes('CRITICO') ||
    upper.includes('ACIMA DE 1') ||
    upper.includes('NOVO <') ||
    upper.includes('CAIU')
  ) {
    return { bg: 'FFFEE2E2', color: 'FF991B1B' };
  }
  if (
    upper.includes('POSITIVO') ||
    upper.includes('NO PRAZO') ||
    upper.includes('ATE 48H') ||
    upper.includes('REGULARIZADO') ||
    upper.includes('RECUPERADO')
  ) {
    return { bg: 'FFDCFCE7', color: 'FF166534' };
  }
  if (
    upper.includes('1 SEMANA') ||
    upper.includes('ATENCAO') ||
    upper.includes('PERMANECEU') ||
    upper.includes('ALERTA')
  ) {
    return { bg: 'FFFEF3C7', color: 'FF92400E' };
  }
  return null;
}

export function addExecutiveTable(
  ws: Worksheet,
  config: {
    tableName: string;
    startRow: number;
    columns: ExecutiveTableColumn[];
    rows: (string | number)[][];
    includeTotalsRow?: boolean;
    emptyRowLabel?: string;
    applyColumnWidths?: boolean;
  }
): { lastDataRow: number; totalRow: number | null; nextRow: number } {
  const {
    tableName,
    startRow,
    columns,
    rows,
    includeTotalsRow = true,
    emptyRowLabel = 'Nenhum registro',
    applyColumnWidths = true,
  } = config;

  const colCount = columns.length;
  const safeRows: (string | number)[][] =
    rows.length > 0
      ? rows
      : [
          columns.map((col, idx) => {
            if (idx === 0) return emptyRowLabel;
            if (
              col.kind === 'number' ||
              col.kind === 'boldNumber' ||
              col.kind === 'currency' ||
              col.kind === 'percent'
            ) {
              return 0;
            }
            return '—';
          }),
        ];

  // Ensure unique header names for ExcelJS native table (Excel requires distinct headers)
  const seenHeaders = new Map<string, number>();
  const uniqueNames = columns.map((col, idx) => {
    const base = (col.name || `Coluna ${idx + 1}`).trim() || `Coluna ${idx + 1}`;
    const count = seenHeaders.get(base.toLowerCase()) || 0;
    seenHeaders.set(base.toLowerCase(), count + 1);
    return count === 0 ? base : `${base} (${count + 1})`;
  });

  ws.addTable({
    name: sanitizeExcelTableName(tableName),
    ref: `A${startRow}`,
    headerRow: true,
    totalsRow: includeTotalsRow,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
      showFirstColumn: false,
      showLastColumn: false,
    },
    columns: columns.map((col, idx) => {
      const name = uniqueNames[idx];
      if (!includeTotalsRow) {
        return { name, filterButton: true };
      }
      if (col.totals === 'label' || (idx === 0 && !col.totals)) {
        return { name, filterButton: true, totalsRowLabel: col.totalsLabel || 'TOTAL GERAL' };
      }
      if (col.totals === 'sum') {
        return { name, filterButton: true, totalsRowFunction: 'sum' as const };
      }
      if (col.totals === 'count') {
        return { name, filterButton: true, totalsRowFunction: 'count' as const };
      }
      return { name, filterButton: true };
    }),
    rows: safeRows,
  });

  // Style header row
  const headerRow = ws.getRow(startRow);
  headerRow.height = 26;
  for (let c = 1; c <= colCount; c++) {
    const col = columns[c - 1];
    const cell = headerRow.getCell(c);
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: `FF${EXEC_HEADER_BG}` },
    };
    const isNumeric =
      col.kind === 'number' ||
      col.kind === 'boldNumber' ||
      col.kind === 'currency' ||
      col.kind === 'percent';
    const isCentered = col.kind === 'center' || col.kind === 'status';
    cell.alignment = {
      vertical: 'middle',
      horizontal: isNumeric ? 'right' : isCentered ? 'center' : 'left',
      wrapText: false,
    };
    applyThinBorder(cell, '334155');
  }

  // Style data rows
  const firstDataRow = startRow + 1;
  const lastDataRow = firstDataRow + safeRows.length - 1;

  for (let r = firstDataRow; r <= lastDataRow; r++) {
    const dataIdx = r - firstDataRow;
    const rowValues = safeRows[dataIdx];
    const row = ws.getRow(r);
    const isEven = dataIdx % 2 === 1;

    let maxLineCount = 1;
    for (let c = 1; c <= colCount; c++) {
      const col = columns[c - 1];
      if (col.kind === 'monoWrap' || col.kind === 'wrap') {
        const str = String(rowValues[c - 1] ?? '');
        const lines = str.split('\n').length;
        if (lines > maxLineCount) maxLineCount = lines;
      }
    }
    row.height =
      maxLineCount > 1 ? Math.min(155, Math.max(21, maxLineCount * 14.5 + 6)) : 20.5;

    for (let c = 1; c <= colCount; c++) {
      const col = columns[c - 1];
      const cell = row.getCell(c);
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: isEven ? `FF${EXEC_ZEBRA_BG}` : 'FFFFFFFF' },
      };
      applyThinBorder(cell, EXEC_BORDER_COLOR);
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: false };

      const rawVal = cell.value;
      const strVal = String(rawVal ?? '');
      const isPlaceholder = strVal === '—' || strVal === '-' || strVal === '';

      switch (col.kind) {
        case 'bold':
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
          break;
        case 'mono':
          cell.font = isPlaceholder
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Consolas', size: 9.5, bold: true, color: { argb: 'FF0F172A' } };
          break;
        case 'monoWrap':
          cell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
          cell.font = isPlaceholder
            ? { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Consolas', size: 9, color: { argb: 'FF334155' } };
          break;
        case 'wrap':
          cell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
          cell.font = isPlaceholder
            ? { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 9.5, color: { argb: 'FF1E293B' } };
          break;
        case 'center':
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
          cell.font = isPlaceholder
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
          break;
        case 'number':
        case 'boldNumber':
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          if (typeof rawVal === 'number') {
            cell.numFmt = Math.abs(rawVal % 1) > 0.001 ? '#,##0.00' : '#,##0';
            cell.font = {
              name: 'Calibri',
              size: 10,
              bold: col.kind === 'boldNumber',
              color: { argb: col.kind === 'boldNumber' ? 'FF0F172A' : 'FF334155' },
            };
          } else {
            cell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } };
          }
          break;
        case 'currency':
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          if (typeof rawVal === 'number') {
            cell.numFmt = 'R$ #,##0.00';
            cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
          } else {
            cell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } };
          }
          break;
        case 'percent':
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
          if (typeof rawVal === 'number') {
            cell.numFmt = '0.0%';
            cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
          } else {
            cell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } };
          }
          break;
        case 'status': {
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
          const statusStyle = classifyStatusStyle(strVal);
          if (statusStyle) {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: statusStyle.bg } };
            cell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: statusStyle.color } };
          } else {
            cell.font = isPlaceholder
              ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
              : { name: 'Calibri', size: 9.5, bold: true, color: { argb: 'FF334155' } };
          }
          break;
        }
        default:
          break;
      }
    }
  }

  let totalRow: number | null = null;
  if (includeTotalsRow) {
    totalRow = lastDataRow + 1;
    const tRow = ws.getRow(totalRow);
    tRow.height = 24;
    for (let c = 1; c <= colCount; c++) {
      const col = columns[c - 1];
      const cell = tRow.getCell(c);
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: `FF${EXEC_TOTAL_BG}` },
      };
      cell.border = {
        top: { style: 'medium', color: { argb: `FF${EXEC_BORDER_DARK}` } },
        bottom: { style: 'double', color: { argb: `FF${EXEC_HEADER_BG}` } },
        left: { style: 'thin', color: { argb: `FF${EXEC_BORDER_COLOR}` } },
        right: { style: 'thin', color: { argb: `FF${EXEC_BORDER_COLOR}` } },
      };

      if (col.kind === 'percent') {
        cell.numFmt = '0.0%';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (col.kind === 'currency') {
        cell.numFmt = 'R$ #,##0.00';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
      } else if (
        col.kind === 'number' ||
        col.kind === 'boldNumber' ||
        col.totals === 'count' ||
        col.totals === 'sum'
      ) {
        cell.numFmt = '#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
      } else {
        cell.alignment = { vertical: 'middle', horizontal: 'left' };
      }
    }
  }

  if (applyColumnWidths) {
    const sampleLimit = Math.min(safeRows.length, 1200);
    columns.forEach((col, idx) => {
      let maxLen = uniqueNames[idx].length + 4;
      for (let r = 0; r < sampleLimit; r++) {
        const val = safeRows[r]?.[idx];
        if (val === undefined || val === null) continue;
        const rawText =
          typeof val === 'number'
            ? col.kind === 'currency'
              ? `R$ ${Math.round(val).toLocaleString('pt-BR')},00`
              : col.kind === 'percent'
                ? '100,0%'
                : Math.round(val).toLocaleString('pt-BR')
            : String(val);
        const longestLine = rawText
          .split('\n')
          .reduce((best, line) => (line.length > best ? line.length : best), 0);
        if (longestLine + 3 > maxLen) maxLen = longestLine + 3;
      }
      const minW = col.minWidth ?? 12;
      const maxW = col.maxWidth ?? 36;
      const computed = Math.min(maxW, Math.max(minW, maxLen));
      const existing = ws.getColumn(idx + 1).width ?? 0;
      if (computed > existing) {
        ws.getColumn(idx + 1).width = computed;
      }
    });
  }

  const endRow = totalRow ?? lastDataRow;
  return {
    lastDataRow,
    totalRow,
    nextRow: endRow + 2,
  };
}

export async function downloadExecutiveWorkbook(
  workbook: Workbook,
  filename: string
): Promise<void> {
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename.toLowerCase().endsWith('.xlsx') ? filename : `${filename}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * Converte qualquer matriz [header, ...rows] para o padrão executivo ExcelJS
 * (mesmo layout de PICKING e ESTOQUE GERAL: banner escuro, tabela nativa com filtro,
 * zebra, formatação de números/percentuais/R$/status e linha de total).
 */
export async function exportExecutiveMatrixToXlsx(params: {
  filename: string;
  sheetName: string;
  title?: string;
  subtitle?: string;
  rows: (string | number)[][];
  accentHex?: string;
}): Promise<void> {
  const { filename, sheetName, rows, accentHex } = params;
  const workbook = await createExecutiveWorkbook();
  const ws = addExecutiveWorksheet(workbook, sheetName, { freezeRow: 4 });

  if (!rows || rows.length === 0) {
    applyExecutiveBanner(
      ws,
      1,
      (params.title || sheetName || 'RELATÓRIO').toUpperCase(),
      `Gerado em ${formatPtBrTimestamp()}`,
      accentHex
    );
    addExecutiveTable(ws, {
      tableName: `Tabela_${sheetName}`,
      startRow: 4,
      columns: [{ name: 'Informação', kind: 'text', totals: 'none' }],
      rows: [['Nenhum registro disponível']],
      includeTotalsRow: false,
    });
    await downloadExecutiveWorkbook(workbook, filename);
    return;
  }

  const rawHeaders = rows[0].map((h, i) => String(h ?? `Coluna ${i + 1}`).trim() || `Coluna ${i + 1}`);
  let bodyRows = rows.slice(1).map((r) =>
    rawHeaders.map((_, idx) => {
      const val = r[idx];
      return val === undefined || val === null ? '' : val;
    })
  );

  // Detect if last row is already a manual TOTAL row — strip it and let Excel native TotalsRow compute cleanly
  let hasManualTotalRow = false;
  if (bodyRows.length > 0) {
    const lastFirstCell = String(bodyRows[bodyRows.length - 1]?.[0] ?? '')
      .trim()
      .toUpperCase();
    if (lastFirstCell === 'TOTAL' || lastFirstCell === 'TOTAL GERAL' || lastFirstCell.startsWith('TOTAL ')) {
      hasManualTotalRow = true;
      bodyRows = bodyRows.slice(0, -1);
    }
  }

  const columns: ExecutiveTableColumn[] = rawHeaders.map((header, colIdx) => {
    const hUpper = header
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase();

    // Inspect sample values
    let numericCount = 0;
    let nonEmptyCount = 0;
    let maxNumeric = 0;
    const sampleLen = Math.min(bodyRows.length, 200);
    for (let i = 0; i < sampleLen; i++) {
      const v = bodyRows[i]?.[colIdx];
      if (v !== '' && v !== '—' && v !== '-') {
        nonEmptyCount++;
        if (typeof v === 'number' && Number.isFinite(v)) {
          numericCount++;
          if (Math.abs(v) > maxNumeric) maxNumeric = Math.abs(v);
        }
      }
    }
    const mostlyNumeric = nonEmptyCount > 0 && numericCount / nonEmptyCount >= 0.7;

    if (colIdx === 0) {
      return {
        name: header,
        kind: hUpper.includes('PLT') || hUpper.includes('OLPN') || hUpper.includes('ILPN') ? 'mono' : 'bold',
        totals: 'label',
        totalsLabel: 'TOTAL GERAL',
        minWidth: 16,
        maxWidth: 36,
      };
    }

    if (hUpper.includes('STATUS') || hUpper.includes('SITUACAO') || hUpper.includes('ALERTA') || hUpper.includes('PRAZO')) {
      return { name: header, kind: 'status', totals: 'none', minWidth: 16, maxWidth: 28 };
    }

    if (hUpper.includes('DATA') || hUpper === 'MES' || hUpper === 'RUA') {
      return { name: header, kind: 'center', totals: 'none', minWidth: 12, maxWidth: 20 };
    }

    if (
      hUpper === 'PLT' ||
      hUpper === 'OLPN' ||
      hUpper === 'ILPN' ||
      hUpper === 'SKU' ||
      hUpper === 'ONDA'
    ) {
      return { name: header, kind: 'mono', totals: 'none', minWidth: 14, maxWidth: 26 };
    }

    if (hUpper.includes('R$') || hUpper.includes('VALOR') || hUpper.includes('PRECO')) {
      return {
        name: header,
        kind: 'currency',
        totals: mostlyNumeric && !hUpper.includes('UNIT') ? 'sum' : 'none',
        minWidth: 15,
        maxWidth: 22,
      };
    }

    if (hUpper.includes('%') || hUpper.includes('PARTICIPACAO') || hUpper.includes('VARIACAO')) {
      if (mostlyNumeric) {
        // Normalize 0..100 percentages to 0..1 if values look like 0..100 (e.g., 45.2%)
        const needsDivideBy100 =
          !hUpper.includes('DIAS') && (maxNumeric > 1.0001 || hUpper.includes('(%)'));
        if (needsDivideBy100) {
          for (let r = 0; r < bodyRows.length; r++) {
            const v = bodyRows[r][colIdx];
            if (typeof v === 'number' && Number.isFinite(v)) {
              bodyRows[r][colIdx] = v / 100;
            }
          }
        }
        return {
          name: header,
          kind: 'percent',
          totals: hUpper.includes('PARTICIPACAO') || hUpper.includes('SHARE') ? 'sum' : 'none',
          minWidth: 13,
          maxWidth: 20,
        };
      }
      return { name: header, kind: 'center', totals: 'none', minWidth: 13, maxWidth: 22 };
    }

    if (mostlyNumeric) {
      const isRowId = hUpper === 'LINHA' || hUpper === 'DIAS';
      const isPrimaryQty =
        hUpper.includes('QUANTIDADE') ||
        hUpper.includes('PECAS') ||
        hUpper.includes('SALDO') ||
        hUpper.includes('ON HAND') ||
        hUpper.includes('TOTAL');
      return {
        name: header,
        kind: isPrimaryQty ? 'boldNumber' : 'number',
        totals: isRowId ? 'none' : 'sum',
        minWidth: 13,
        maxWidth: 22,
      };
    }

    return { name: header, kind: 'text', totals: 'none', minWidth: 14, maxWidth: 34 };
  });

  const hasAnySumCol = columns.some((c) => c.totals === 'sum' || c.totals === 'count');
  const title = (params.title || sheetName.replace(/_/g, ' ')).toUpperCase();
  const subtitle =
    params.subtitle ||
    `Gerado em ${formatPtBrTimestamp()}  |  ${bodyRows.length.toLocaleString('pt-BR')} registros`;

  applyExecutiveBanner(ws, columns.length, title, subtitle, accentHex);
  addExecutiveTable(ws, {
    tableName: `Tabela_${sheetName}`,
    startRow: 4,
    columns,
    rows: bodyRows,
    includeTotalsRow: hasManualTotalRow || hasAnySumCol,
  });

  await downloadExecutiveWorkbook(workbook, filename);
}

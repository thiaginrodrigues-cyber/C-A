import type { Cell, Worksheet } from 'exceljs';

export interface PickingAlertExportDetailRow {
  prazo: string;
  local: string;
  data: string;
  plt: string;
  ilpn: string;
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

  // Bottom accent strip across row 2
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
    let maxLen = header.length + 4; // room for filter dropdown arrow
    for (let r = 0; r < sampleLimit; r++) {
      const val = rows[r]?.[idx];
      if (val === undefined || val === null) continue;
      const text =
        typeof val === 'number' ? Math.round(val).toLocaleString('pt-BR') : String(val);
      if (text.length + 3 > maxLen) {
        maxLen = text.length + 3;
      }
    }
    const minW = minWidths[idx] ?? 12;
    const maxW = maxWidths[idx] ?? 42;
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
  const totalQty = detailRows.reduce((sum, r) => sum + (Number.isFinite(r.quantidade) ? r.quantidade : 0), 0);
  const subtitleBase = `Exportado em ${formatPtBrTimestamp(now)}  |  Filtro: ${locFilterLabel}  |  Total: ${totalQty.toLocaleString('pt-BR')} peças  |  ${localSummary.length} ${localSummary.length === 1 ? 'local' : 'locais'}`;

  // =========================================================================
  // ABA 1: DETALHAMENTO (Tabela Excel Nativa, limpa, 1 linha por item)
  // =========================================================================
  const wsDetail = workbook.addWorksheet('Detalhamento', {
    views: [{ state: 'frozen', ySplit: 4, showGridLines: true }],
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
    },
  });

  const detailHeaders = includeC1Kardex
    ? ['Prazo', 'Local', 'Data', 'PLT', 'ILPN', 'Origem C1-', 'Data C1-', 'Quantidade']
    : ['Prazo', 'Local', 'Data', 'PLT', 'ILPN', 'Quantidade'];

  const detailColCount = detailHeaders.length;
  const qtyColIdx = detailColCount; // 1-based

  applyBanner(
    wsDetail,
    detailColCount,
    `${tierTitle} · ${tierTag} — DETALHAMENTO OPERACIONAL`,
    subtitleBase,
    theme
  );

  const tableRows: (string | number)[][] =
    detailRows.length > 0
      ? detailRows.map((row) =>
          includeC1Kardex
            ? [
                row.prazo,
                row.local,
                row.data,
                row.plt || '—',
                row.ilpn || '—',
                row.origemC1 || NO_C1_HISTORY_LABEL,
                row.dataC1 || '—',
                row.quantidade,
              ]
            : [row.prazo, row.local, row.data, row.plt || '—', row.ilpn || '—', row.quantidade]
        )
      : [
          includeC1Kardex
            ? [tierTitle, 'Nenhum registro', '—', '—', '—', '—', '—', 0]
            : [tierTitle, 'Nenhum registro', '—', '—', '—', 0],
        ];

  wsDetail.addTable({
    name: 'Tabela_Detalhamento',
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

  // Style header row (Row 4)
  styleTableHeaderRow(wsDetail, 4, detailColCount);
  wsDetail.getCell(4, qtyColIdx).alignment = { vertical: 'middle', horizontal: 'right' };
  wsDetail.getCell(4, 3).alignment = { vertical: 'middle', horizontal: 'center' };
  if (includeC1Kardex) {
    wsDetail.getCell(4, 7).alignment = { vertical: 'middle', horizontal: 'center' };
  }

  // Style data rows (Row 5 .. 4 + tableRows.length)
  const firstDataRow = 5;
  const lastDataRow = firstDataRow + tableRows.length - 1;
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

      // Default font & alignment
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
      cell.alignment = { vertical: 'middle', horizontal: 'left' };

      if (c === 1) {
        // Prazo
        cell.font = { name: 'Calibri', size: 9, bold: true, color: { argb: 'FF334155' } };
      } else if (c === 2) {
        // Local
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      } else if (c === 3) {
        // Data
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF334155' } };
      } else if (c === 4 || c === 5) {
        // PLT / ILPN
        const txt = String(cell.value ?? '');
        cell.font =
          txt === '—' || txt.startsWith('Sem ')
            ? { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF94A3B8' } }
            : { name: 'Consolas', size: 9.5, color: { argb: 'FF0F172A' } };
      } else if (includeC1Kardex && c === 6) {
        // Origem C1-
        const txt = String(cell.value ?? '');
        const hasOrigin = txt !== '' && txt !== '—' && txt !== NO_C1_HISTORY_LABEL;
        cell.font = hasOrigin
          ? { name: 'Consolas', size: 9.5, bold: true, color: { argb: 'FF047857' } }
          : { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF94A3B8' } };
      } else if (includeC1Kardex && c === 7) {
        // Data C1-
        const txt = String(cell.value ?? '');
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.font =
          txt !== '' && txt !== '—'
            ? { name: 'Calibri', size: 9.5, color: { argb: 'FF065F46' } }
            : { name: 'Calibri', size: 9.5, color: { argb: 'FF94A3B8' } };
      } else if (c === qtyColIdx) {
        // Quantidade
        cell.numFmt = '#,##0';
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      }
    }
  }

  // Style totals row
  const detailTotalRowNum = lastDataRow + 1;
  styleTotalsRow(wsDetail, detailTotalRowNum, detailColCount, [qtyColIdx]);

  // Column widths
  const detailWidths = includeC1Kardex
    ? computeColumnWidths(
        detailHeaders,
        tableRows,
        [16, 15, 13, 16, 26, 20, 13, 14],
        [24, 24, 15, 22, 34, 28, 15, 18]
      )
    : computeColumnWidths(
        detailHeaders,
        tableRows,
        [16, 15, 13, 16, 26, 14],
        [24, 24, 15, 22, 34, 18]
      );
  detailWidths.forEach((w, idx) => {
    wsDetail.getColumn(idx + 1).width = w;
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

  // KPI strip (Rows 4-5)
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

  // Section 1 heading: Resumo por Local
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

  // Fixed balanced column widths on Summary sheet
  [24, 18, 18, 18, 20, 22].forEach((w, idx) => {
    wsSummary.getColumn(idx + 1).width = w;
  });

  // Generate buffer and trigger download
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

import type {
  GeneralStockMappingConfig,
  GeneralStockReportAnalytics,
  TransientRecord,
} from '../types/warehouse';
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
  todayStamp,
  type ExecutiveKpiCard,
} from './executiveExcelEngine';
import { extractRuaFromPosition } from './pickingAlertExcelExport';
import type { SorterAnalyticsResult } from './sorterEngine';
import { classifyCalendarDateTier } from './timeAlertTiers';

export async function exportGeneralStockMappingToExcel(
  mapping: GeneralStockMappingConfig,
  rulesOverride?: GeneralStockMappingConfig['rules']
): Promise<void> {
  const rules = rulesOverride ?? mapping.rules;
  const workbook = await createExecutiveWorkbook();
  const generatedAt = formatPtBrTimestamp(new Date());
  const isFiltered = Boolean(rulesOverride && rulesOverride.length !== mapping.rules.length);

  // Aba 1: Resumo por FASE (KPIs + tabela)
  const countMap = new Map<string, number>();
  for (const r of rules) {
    countMap.set(r.category, (countMap.get(r.category) || 0) + 1);
  }
  const summaryRows: (string | number)[][] = Array.from(countMap.entries())
    .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'pt-BR'))
    .map(([fase, qtd]) => [fase, qtd, rules.length > 0 ? qtd / rules.length : 0]);

  const wsSummary = addExecutiveWorksheet(workbook, 'Resumo por FASE', {
    freezeRow: 3,
    showGridLines: false,
  });
  applyExecutiveBanner(
    wsSummary,
    4,
    'ESTOQUE GERAL · TABELA DE/PARA — RESUMO POR FASE',
    `Gerado em ${generatedAt}  |  ${rules.length.toLocaleString('pt-BR')} endereços vinculados${isFiltered ? ' (Filtrado)' : ''}`,
    'D8B878'
  );
  const kpiCards: ExecutiveKpiCard[] = [
    { label: 'ENDEREÇOS VINCULADOS', value: rules.length, numFmt: '#,##0', colSpan: 2 },
    { label: 'FASES ATIVAS', value: countMap.size, numFmt: '#,##0' },
    { label: 'ORIGEM', value: isFiltered ? 'FILTRADO' : 'COMPLETO' },
  ];
  let nextRow = applyExecutiveKpiStrip(wsSummary, 4, kpiCards, 'D8B878');
  nextRow = applyExecutiveSectionTitle(wsSummary, nextRow, 3, 'DISTRIBUIÇÃO POR FASE');
  addExecutiveTable(wsSummary, {
    tableName: 'Tabela_DePara_Resumo',
    startRow: nextRow,
    columns: [
      { name: 'FASE', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 26 },
      { name: 'Endereços Vinculados', kind: 'boldNumber', totals: 'sum', minWidth: 22 },
      { name: 'Participação (%)', kind: 'percent', totals: 'sum', minWidth: 18 },
    ],
    rows: summaryRows,
  });

  // Aba 2: De-Para completo
  const wsDePara = addExecutiveWorksheet(workbook, 'De-Para', { freezeRow: 4 });
  const deParaRows: (string | number)[][] = rules.map((r) => [
    r.variation,
    r.category,
    r.rawCategory || r.category,
  ]);
  applyExecutiveBanner(
    wsDePara,
    3,
    'ESTOQUE GERAL · TABELA DE/PARA — ENDEREÇOS',
    `Gerado em ${generatedAt}  |  ${deParaRows.length.toLocaleString('pt-BR')} vínculos`,
    'D8B878'
  );
  addExecutiveTable(wsDePara, {
    tableName: 'Tabela_DePara_Enderecos',
    startRow: 4,
    columns: [
      { name: 'Endereço / Variação', kind: 'mono', totals: 'count', minWidth: 28, maxWidth: 44 },
      { name: 'FASE', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL', minWidth: 24 },
      { name: 'FASE Original', kind: 'text', minWidth: 24 },
    ],
    rows: deParaRows,
  });

  const suffix = isFiltered ? '_filtrado' : '';
  await downloadExecutiveWorkbook(
    workbook,
    `de_para_estoque_geral${suffix}_${todayStamp()}.xlsx`
  );
}

export async function exportGeneralStockTabToExcel(
  analytics: GeneralStockReportAnalytics,
  reportLabel: string,
  mapping?: GeneralStockMappingConfig | null
): Promise<void> {
  const workbook = await createExecutiveWorkbook();
  const generatedAt = formatPtBrTimestamp(new Date());
  const colLLabel = analytics.headers.colL || 'Qtd Total (Col. L)';
  const colMLabel = analytics.headers.colM || 'Alocada (Col. M)';
  const colNLabel = analytics.headers.colN || 'QTY Alocável (L − M)';

  const activeCategories = (analytics?.categories || []).filter(
    (c) => (c?.rowCount ?? 0) > 0 || (c?.totalL ?? 0) !== 0 || (c?.totalM ?? 0) !== 0
  );
  const totalPositions = activeCategories.reduce((s, c) => s + (c?.variations || []).length, 0);

  // Aba 1: Resumo Executivo por FASE
  const wsSummary = addExecutiveWorksheet(workbook, 'Resumo por FASE', {
    freezeRow: 3,
    showGridLines: false,
  });
  const summaryCols = 7;
  applyExecutiveBanner(
    wsSummary,
    summaryCols,
    'ESTOQUE GERAL — RESUMO EXECUTIVO POR FASE',
    `Relatório: ${reportLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${activeCategories.length} fases ativas`,
    'D8B878'
  );

  const kpiCards: ExecutiveKpiCard[] = [
    { label: colLLabel.toUpperCase(), value: analytics?.totals?.totalL ?? 0, numFmt: '#,##0', colSpan: 2 },
    { label: colMLabel.toUpperCase(), value: analytics?.totals?.totalM ?? 0, numFmt: '#,##0' },
    { label: colNLabel.toUpperCase(), value: analytics?.totals?.diff ?? 0, numFmt: '#,##0', colSpan: 2 },
    { label: 'FASES ATIVAS', value: activeCategories.length, numFmt: '#,##0' },
    { label: 'POSIÇÕES DISTINTAS', value: totalPositions, numFmt: '#,##0' },
  ];
  let nextRow = applyExecutiveKpiStrip(wsSummary, 4, kpiCards, 'D8B878');
  nextRow = applyExecutiveSectionTitle(wsSummary, nextRow, summaryCols, 'CONSOLIDADO POR FASE');

  const phaseRows: (string | number)[][] = activeCategories.map((c) => [
    c.category,
    c?.totalL ?? 0,
    c?.totalM ?? 0,
    c?.diff ?? 0,
    (c?.shareL ?? 0) / 100,
    c?.rowCount ?? 0,
    (c?.variations || []).length,
  ]);

  addExecutiveTable(wsSummary, {
    tableName: 'Tabela_EstoqueGeral_Fases',
    startRow: nextRow,
    columns: [
      { name: 'FASE', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 24 },
      { name: colLLabel, kind: 'boldNumber', totals: 'sum', minWidth: 16 },
      { name: colMLabel, kind: 'number', totals: 'sum', minWidth: 16 },
      { name: colNLabel, kind: 'boldNumber', totals: 'sum', minWidth: 18 },
      { name: 'Participação (%)', kind: 'percent', totals: 'sum', minWidth: 15 },
      { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 12 },
      { name: 'Posições Distintas', kind: 'number', totals: 'sum', minWidth: 18 },
    ],
    rows: phaseRows,
  });

  // Aba 2: Posições por FASE
  const posRows: (string | number)[][] = [];
  for (const cat of analytics?.categories || []) {
    for (const v of cat?.variations || []) {
      posRows.push([
        cat.category,
        v.rawPosition,
        extractRuaFromPosition(v.rawPosition),
        v?.totalL ?? 0,
        v?.totalM ?? 0,
        v?.diff ?? 0,
        v?.rowCount ?? 0,
      ]);
    }
  }
  if (posRows.length > 0) {
    const wsPos = addExecutiveWorksheet(workbook, 'Posições por FASE', { freezeRow: 4 });
    applyExecutiveBanner(
      wsPos,
      7,
      'ESTOQUE GERAL — POSIÇÕES POR FASE',
      `Relatório: ${reportLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${posRows.length.toLocaleString('pt-BR')} posições`,
      'D8B878'
    );
    addExecutiveTable(wsPos, {
      tableName: 'Tabela_EstoqueGeral_Posicoes',
      startRow: 4,
      columns: [
        { name: 'FASE', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 22 },
        { name: 'Posição / Endereço', kind: 'mono', minWidth: 22, maxWidth: 34 },
        { name: 'RUA', kind: 'center', minWidth: 12 },
        { name: colLLabel, kind: 'boldNumber', totals: 'sum', minWidth: 16 },
        { name: colMLabel, kind: 'number', totals: 'sum', minWidth: 16 },
        { name: colNLabel, kind: 'boldNumber', totals: 'sum', minWidth: 18 },
        { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 12 },
      ],
      rows: posRows,
    });
  }

  // Aba 3: Alertas de Prazo (exclui Posição de estoque)
  if (analytics.deadlineTiers) {
    const alertRows: (string | number)[][] = [];
    const tierConfigs = [
      { label: 'Até 48h (Alerta Padrão)', data: analytics.deadlineTiers.decision48h },
      { label: 'Até 1 Semana (Alerta Médio)', data: analytics.deadlineTiers.critical7d },
      {
        label: 'Acima de 1 Semana (Passivo de Ajuste)',
        data: analytics.deadlineTiers.adjustableOver7d,
      },
    ];
    for (const tier of tierConfigs) {
      for (const p of tier.data.positions || []) {
        alertRows.push([
          tier.label,
          p.category,
          p.rawPosition,
          extractRuaFromPosition(p.rawPosition),
          p.diff,
          p.totalL,
          p.totalM,
          p.shareL / 100,
          p.rowCount,
        ]);
      }
    }
    if (alertRows.length > 0) {
      const wsAlerts = addExecutiveWorksheet(workbook, 'Alertas de Prazo', { freezeRow: 4 });
      applyExecutiveBanner(
        wsAlerts,
        9,
        'ESTOQUE GERAL — ALERTAS DE PRAZO (POSIÇÕES TRANSITÓRIAS)',
        `Relatório: ${reportLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${alertRows.length.toLocaleString('pt-BR')} posições em alerta`,
        'F59E0B'
      );
      addExecutiveTable(wsAlerts, {
        tableName: 'Tabela_EstoqueGeral_Alertas',
        startRow: 4,
        columns: [
          { name: 'Faixa de Alerta', kind: 'status', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 30 },
          { name: 'FASE', kind: 'bold', minWidth: 20 },
          { name: 'Posição / Endereço', kind: 'mono', minWidth: 22 },
          { name: 'RUA', kind: 'center', minWidth: 12 },
          { name: 'QTY Alocável', kind: 'boldNumber', totals: 'sum', minWidth: 15 },
          { name: colLLabel, kind: 'number', totals: 'sum', minWidth: 15 },
          { name: colMLabel, kind: 'number', totals: 'sum', minWidth: 15 },
          { name: '% no Alerta', kind: 'percent', minWidth: 13 },
          { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 11 },
        ],
        rows: alertRows,
      });
    }
  }

  // Aba 4: Registros Detalhados (até 50.000 linhas)
  const detailRows: (string | number)[][] = [];
  for (const cat of analytics.categories) {
    for (const row of cat.rows) {
      if (detailRows.length >= 50000) break;
      detailRows.push([
        row.rowNumber,
        row.dateLabel,
        row.monthLabel,
        row.category || 'Sem FASE',
        row.rawPosition,
        extractRuaFromPosition(row.rawPosition),
        row.qtyL,
        row.qtyM,
        row.diff,
      ]);
    }
    if (detailRows.length >= 50000) break;
  }
  if (detailRows.length > 0) {
    const wsDetail = addExecutiveWorksheet(workbook, 'Base Detalhada', { freezeRow: 4 });
    applyExecutiveBanner(
      wsDetail,
      9,
      'ESTOQUE GERAL — BASE DETALHADA DE REGISTROS',
      `Relatório: ${reportLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${detailRows.length.toLocaleString('pt-BR')} registros`,
      'D8B878'
    );
    addExecutiveTable(wsDetail, {
      tableName: 'Tabela_EstoqueGeral_Registros',
      startRow: 4,
      columns: [
        { name: 'Linha', kind: 'center', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 10 },
        { name: 'Data', kind: 'center', minWidth: 13 },
        { name: 'Mês', kind: 'center', minWidth: 12 },
        { name: 'FASE', kind: 'bold', minWidth: 20 },
        { name: 'Posição', kind: 'mono', minWidth: 22 },
        { name: 'RUA', kind: 'center', minWidth: 12 },
        { name: colLLabel, kind: 'boldNumber', totals: 'sum', minWidth: 15 },
        { name: colMLabel, kind: 'number', totals: 'sum', minWidth: 15 },
        { name: colNLabel, kind: 'boldNumber', totals: 'sum', minWidth: 16 },
      ],
      rows: detailRows,
    });
  }

  // Aba 5: De-Para (quando carregado)
  if (mapping && mapping.rules.length > 0) {
    const wsDePara = addExecutiveWorksheet(workbook, 'De-Para', { freezeRow: 4 });
    const deParaRows: (string | number)[][] = mapping.rules.map((r) => [
      r.variation,
      r.category,
      r.rawCategory || r.category,
    ]);
    applyExecutiveBanner(
      wsDePara,
      3,
      'ESTOQUE GERAL — TABELA DE/PARA',
      `Gerado em ${generatedAt}  |  ${deParaRows.length.toLocaleString('pt-BR')} regras`,
      'D8B878'
    );
    addExecutiveTable(wsDePara, {
      tableName: 'Tabela_EstoqueGeral_DePara',
      startRow: 4,
      columns: [
        { name: 'Endereço / Variação', kind: 'mono', totals: 'count', minWidth: 28, maxWidth: 44 },
        { name: 'FASE', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL', minWidth: 22 },
        { name: 'FASE Original', kind: 'text', minWidth: 22 },
      ],
      rows: deParaRows,
    });
  }

  await downloadExecutiveWorkbook(
    workbook,
    `estoque_geral_${sanitizeExcelFileSlug(reportLabel || todayStamp())}.xlsx`
  );
}

export async function exportTransientTabToExcel(params: {
  tabTitle: string;
  filePrefix: string;
  records: TransientRecord[];
  snapshotLabel: string;
  includePickingFamilies?: boolean;
}): Promise<void> {
  const {
    tabTitle,
    filePrefix,
    records,
    snapshotLabel,
    includePickingFamilies = false,
  } = params;
  const workbook = await createExecutiveWorkbook();
  const generatedAt = formatPtBrTimestamp(new Date());
  const totalQty = records.reduce((s, r) => s + r.quantity, 0);
  const titleUpper = (tabTitle || filePrefix || 'RELATÓRIO').toUpperCase();

  // Agregação por Posição
  const posMap = new Map<
    string,
    { code: string; family: string; qty: number; rowCount: number; plts: Set<string>; ilpns: Set<string> }
  >();
  const globalPlts = new Set<string>();
  const globalIlpns = new Set<string>();
  for (const r of records) {
    const key = r.normalizedCode || r.rawPosition || '(Sem posição)';
    const cur = posMap.get(key) || {
      code: key,
      family: r.family,
      qty: 0,
      rowCount: 0,
      plts: new Set<string>(),
      ilpns: new Set<string>(),
    };
    cur.qty += r.quantity;
    cur.rowCount += 1;
    if (r.plt?.trim()) {
      cur.plts.add(r.plt.trim());
      globalPlts.add(r.plt.trim());
    }
    if (r.ilpn?.trim()) {
      cur.ilpns.add(r.ilpn.trim());
      globalIlpns.add(r.ilpn.trim());
    }
    posMap.set(key, cur);
  }

  const posSummaryRows: (string | number)[][] = Array.from(posMap.values())
    .sort((a, b) => a.qty - b.qty || a.code.localeCompare(b.code, 'pt-BR', { numeric: true }))
    .map((p) =>
      includePickingFamilies
        ? [
            p.code,
            extractRuaFromPosition(p.code),
            p.family,
            p.plts.size,
            p.ilpns.size,
            p.qty,
            totalQty > 0 ? p.qty / totalQty : 0,
            p.rowCount,
          ]
        : [
            p.code,
            extractRuaFromPosition(p.code),
            p.plts.size,
            p.ilpns.size,
            p.qty,
            totalQty > 0 ? p.qty / totalQty : 0,
            p.rowCount,
          ]
    );

  // Aba 1: Resumo Executivo
  const summaryCols = includePickingFamilies ? 8 : 7;
  const wsSummary = addExecutiveWorksheet(workbook, 'Resumo', {
    freezeRow: 3,
    showGridLines: false,
  });
  applyExecutiveBanner(
    wsSummary,
    summaryCols,
    `${titleUpper} — RESUMO EXECUTIVO`,
    `Relatório: ${snapshotLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${records.length.toLocaleString('pt-BR')} registros`,
    'D8B878'
  );

  const kpiCards: ExecutiveKpiCard[] = includePickingFamilies
    ? [
        { label: 'QUANTIDADE TOTAL', value: totalQty, numFmt: '#,##0', colSpan: 2 },
        { label: 'POSIÇÕES ATIVAS', value: posMap.size, numFmt: '#,##0' },
        { label: 'PLTs ÚNICOS', value: globalPlts.size, numFmt: '#,##0' },
        { label: 'ILPNs ÚNICOS', value: globalIlpns.size, numFmt: '#,##0', colSpan: 2 },
        { label: 'LINHAS', value: records.length, numFmt: '#,##0', colSpan: 2 },
      ]
    : [
        { label: 'QUANTIDADE TOTAL', value: totalQty, numFmt: '#,##0', colSpan: 2 },
        { label: 'POSIÇÕES ATIVAS', value: posMap.size, numFmt: '#,##0' },
        { label: 'PLTs ÚNICOS', value: globalPlts.size, numFmt: '#,##0' },
        { label: 'ILPNs ÚNICOS', value: globalIlpns.size, numFmt: '#,##0' },
        { label: 'LINHAS', value: records.length, numFmt: '#,##0', colSpan: 2 },
      ];
  let nextSummaryRow = applyExecutiveKpiStrip(wsSummary, 4, kpiCards, 'D8B878');
  nextSummaryRow = applyExecutiveSectionTitle(
    wsSummary,
    nextSummaryRow,
    summaryCols,
    'RESUMO POR POSIÇÃO (QUANTIDADE: MENOR → MAIOR)'
  );

  const posRes = addExecutiveTable(wsSummary, {
    tableName: 'Tabela_Transitorio_Posicoes',
    startRow: nextSummaryRow,
    columns: includePickingFamilies
      ? [
          { name: 'Posição', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 20 },
          { name: 'RUA', kind: 'center', minWidth: 12 },
          { name: 'Família', kind: 'center', minWidth: 14 },
          { name: 'PLTs', kind: 'number', totals: 'sum', minWidth: 11 },
          { name: 'ILPNs', kind: 'number', totals: 'sum', minWidth: 11 },
          { name: 'Quantidade', kind: 'boldNumber', totals: 'sum', minWidth: 15 },
          { name: 'Participação (%)', kind: 'percent', totals: 'sum', minWidth: 15 },
          { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 11 },
        ]
      : [
          { name: 'Posição', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 22 },
          { name: 'RUA', kind: 'center', minWidth: 12 },
          { name: 'PLTs', kind: 'number', totals: 'sum', minWidth: 12 },
          { name: 'ILPNs', kind: 'number', totals: 'sum', minWidth: 12 },
          { name: 'Quantidade', kind: 'boldNumber', totals: 'sum', minWidth: 16 },
          { name: 'Participação (%)', kind: 'percent', totals: 'sum', minWidth: 16 },
          { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 12 },
        ],
    rows: posSummaryRows,
  });
  nextSummaryRow = posRes.nextRow;

  // Seção 2 na aba Resumo: Por Data
  const dayMap = new Map<
    string,
    { label: string; sortValue: number; qty: number; rua: number; subida: number; picshort: number; rowCount: number }
  >();
  for (const r of records) {
    const cur = dayMap.get(r.dateKey) || {
      label: r.dateLabel,
      sortValue: r.dateSortValue,
      qty: 0,
      rua: 0,
      subida: 0,
      picshort: 0,
      rowCount: 0,
    };
    cur.qty += r.quantity;
    if (r.family === 'RUA') cur.rua += r.quantity;
    if (r.family === 'SUBIDA') cur.subida += r.quantity;
    if (r.family === 'PICSHORT') cur.picshort += r.quantity;
    cur.rowCount += 1;
    dayMap.set(r.dateKey, cur);
  }
  const dayRows: (string | number)[][] = Array.from(dayMap.values())
    .sort((a, b) => a.sortValue - b.sortValue)
    .map((d) =>
      includePickingFamilies
        ? [d.label, d.qty, d.rua, d.subida, d.picshort, d.rowCount]
        : [d.label, d.qty, totalQty > 0 ? d.qty / totalQty : 0, d.rowCount]
    );
  if (dayRows.length > 0) {
    nextSummaryRow = applyExecutiveSectionTitle(
      wsSummary,
      nextSummaryRow,
      includePickingFamilies ? 6 : 4,
      'RESUMO POR DATA (CRONOLÓGICO)'
    );
    addExecutiveTable(wsSummary, {
      tableName: 'Tabela_Transitorio_Datas',
      startRow: nextSummaryRow,
      columns: includePickingFamilies
        ? [
            { name: 'Data', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 16 },
            { name: 'Quantidade Total', kind: 'boldNumber', totals: 'sum', minWidth: 16 },
            { name: 'RUA', kind: 'number', totals: 'sum', minWidth: 13 },
            { name: 'SUBIDA', kind: 'number', totals: 'sum', minWidth: 13 },
            { name: 'PICSHORT', kind: 'number', totals: 'sum', minWidth: 13 },
            { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 12 },
          ]
        : [
            { name: 'Data', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 16 },
            { name: 'Quantidade Total', kind: 'boldNumber', totals: 'sum', minWidth: 18 },
            { name: 'Participação (%)', kind: 'percent', totals: 'sum', minWidth: 16 },
            { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 12 },
          ],
      rows: dayRows,
    });
  }

  // Aba 2: Alertas de Prazo
  const nowMs = Date.now();
  const tierLabels: Record<'decision_48h' | 'critical_7d' | 'adjustable_over_7d', string> = {
    decision_48h: 'Até 48h (Alerta Padrão)',
    critical_7d: 'Até 1 Semana (Alerta Médio)',
    adjustable_over_7d: 'Acima de 1 Semana (Passivo de Ajuste)',
  };

  const alertDetailRows: (string | number)[][] = [];
  for (const r of records) {
    if (r.quantity < 0) continue;
    const tier = classifyCalendarDateTier(r.dateKey, r.isCalendarDate, nowMs);
    if (tier === 'undated') continue;
    const ruaVal =
      extractRuaFromPosition(r.rawPosition) !== '—'
        ? extractRuaFromPosition(r.rawPosition)
        : extractRuaFromPosition(r.normalizedCode);
    const row: (string | number)[] = [
      tierLabels[tier],
      r.normalizedCode || r.rawPosition || '(Sem posição)',
      ruaVal,
      r.dateLabel,
      r.plt?.trim() || '—',
      r.ilpn?.trim() || '—',
      r.commodity?.trim() || '—',
      r.department?.trim() || '—',
    ];
    if (includePickingFamilies) row.push(r.family);
    row.push(r.quantity);
    alertDetailRows.push(row);
  }

  if (alertDetailRows.length > 0) {
    const wsAlerts = addExecutiveWorksheet(workbook, 'Alertas de Prazo', { freezeRow: 4 });
    const alertColCount = includePickingFamilies ? 10 : 9;
    applyExecutiveBanner(
      wsAlerts,
      alertColCount,
      `${titleUpper} — ALERTAS DE PRAZO`,
      `Relatório: ${snapshotLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${alertDetailRows.length.toLocaleString('pt-BR')} registros em alerta`,
      'F59E0B'
    );
    addExecutiveTable(wsAlerts, {
      tableName: 'Tabela_Transitorio_Alertas',
      startRow: 4,
      columns: [
        { name: 'Faixa de Alerta', kind: 'status', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 30 },
        { name: 'Posição / Local', kind: 'bold', minWidth: 20 },
        { name: 'RUA', kind: 'center', minWidth: 12 },
        { name: 'Data', kind: 'center', minWidth: 13 },
        { name: 'PLT', kind: 'mono', minWidth: 18 },
        { name: 'ILPN', kind: 'mono', minWidth: 22 },
        { name: 'Commodities', kind: 'text', minWidth: 18 },
        { name: 'Departamento', kind: 'text', minWidth: 18 },
        ...(includePickingFamilies ? [{ name: 'Família', kind: 'center' as const, minWidth: 13 }] : []),
        { name: 'Quantidade', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
      ],
      rows: alertDetailRows.slice(0, 50000),
    });
  }

  // Aba 3: Base Detalhada (até 50.000 linhas)
  const detailRows: (string | number)[][] = records.slice(0, 50000).map((r) => {
    const tier = classifyCalendarDateTier(r.dateKey, r.isCalendarDate, nowMs);
    const tierLabel =
      tier === 'decision_48h'
        ? 'Até 48h'
        : tier === 'critical_7d'
          ? 'Até 1 Semana'
          : tier === 'adjustable_over_7d'
            ? 'Passivo de Ajuste (> 1 Semana)'
            : 'Sem data';
    const ruaVal =
      extractRuaFromPosition(r.rawPosition) !== '—'
        ? extractRuaFromPosition(r.rawPosition)
        : extractRuaFromPosition(r.normalizedCode);
    const row: (string | number)[] = [
      r.rawPosition,
      ruaVal,
      r.dateLabel,
      r.plt?.trim() || '—',
      r.ilpn?.trim() || '—',
      r.commodity?.trim() || '—',
      r.department?.trim() || '—',
      r.normalizedCode,
    ];
    if (includePickingFamilies) row.push(r.family);
    row.push(r.quantity, tierLabel);
    return row;
  });

  if (detailRows.length > 0) {
    const wsDetail = addExecutiveWorksheet(workbook, 'Base Detalhada', { freezeRow: 4 });
    const detCols = includePickingFamilies ? 11 : 10;
    applyExecutiveBanner(
      wsDetail,
      detCols,
      `${titleUpper} — BASE DETALHADA (PLT / ILPN)`,
      `Relatório: ${snapshotLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${detailRows.length.toLocaleString('pt-BR')} registros`,
      'D8B878'
    );
    addExecutiveTable(wsDetail, {
      tableName: 'Tabela_Transitorio_Base',
      startRow: 4,
      columns: [
        { name: 'Posição Original', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 20 },
        { name: 'RUA', kind: 'center', minWidth: 12 },
        { name: 'Data', kind: 'center', minWidth: 13 },
        { name: 'PLT', kind: 'mono', minWidth: 18 },
        { name: 'ILPN', kind: 'mono', minWidth: 22 },
        { name: 'Commodities', kind: 'text', minWidth: 18 },
        { name: 'Departamento', kind: 'text', minWidth: 18 },
        { name: 'Local Normalizado', kind: 'text', minWidth: 18 },
        ...(includePickingFamilies ? [{ name: 'Família', kind: 'center' as const, minWidth: 13 }] : []),
        { name: 'Quantidade', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
        { name: 'Alerta de Prazo', kind: 'status', minWidth: 26 },
      ],
      rows: detailRows,
    });
  }

  await downloadExecutiveWorkbook(
    workbook,
    `${filePrefix}_${sanitizeExcelFileSlug(snapshotLabel || todayStamp())}.xlsx`
  );
}

export async function exportSorterTabToExcel(
  analytics: SorterAnalyticsResult,
  snapshotLabel: string
): Promise<void> {
  const workbook = await createExecutiveWorkbook();
  const generatedAt = formatPtBrTimestamp(new Date());
  const fHeader = analytics.headers.f || 'Coluna F';
  const gHeader = analytics.headers.g || 'Coluna G';
  const totalDiff = analytics.geral.diff;

  // Aba 1: Resumo Executivo Sorter (KPIs + Por Sorter + Alertas de Prazo)
  const wsSummary = addExecutiveWorksheet(workbook, 'Resumo Sorter', {
    freezeRow: 3,
    showGridLines: false,
  });
  const summaryCols = 9;
  applyExecutiveBanner(
    wsSummary,
    summaryCols,
    'SORTER — RESUMO EXECUTIVO',
    `Relatório: ${snapshotLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${analytics.geral.rowCount.toLocaleString('pt-BR')} registros`,
    '56D0E8'
  );

  const kpiCards: ExecutiveKpiCard[] = [
    { label: fHeader.toUpperCase(), value: analytics.geral.totalF, numFmt: '#,##0', colSpan: 2 },
    { label: gHeader.toUpperCase(), value: analytics.geral.totalG, numFmt: '#,##0' },
    { label: 'SALDO (F − G)', value: analytics.geral.diff, numFmt: '#,##0', colSpan: 2 },
    { label: 'ATÉ 48H', value: analytics.geral.decision48h.diff, numFmt: '#,##0', tone: 'positive' },
    { label: 'ATÉ 1 SEMANA', value: analytics.geral.critical7d.diff, numFmt: '#,##0', tone: 'warning' },
    {
      label: 'PASSIVO > 1 SEM',
      value: analytics.geral.adjustableOver7d.diff,
      numFmt: '#,##0',
      colSpan: 2,
      tone: analytics.geral.adjustableOver7d.diff > 0 ? 'negative' : 'positive',
    },
  ];
  let nextRow = applyExecutiveKpiStrip(wsSummary, 4, kpiCards, '56D0E8');
  nextRow = applyExecutiveSectionTitle(wsSummary, nextRow, summaryCols, 'RESUMO POR SORTER');

  const sorterRows: (string | number)[][] = analytics.bySorter.map((s) => [
    s.sorter,
    s.totalF,
    s.totalG,
    s.diff,
    totalDiff > 0 ? s.diff / totalDiff : 0,
    s.decision48h.diff,
    s.critical7d.diff,
    s.adjustableOver7d.diff,
    s.rowCount,
  ]);
  const sRes = addExecutiveTable(wsSummary, {
    tableName: 'Tabela_Sorter_Resumo',
    startRow: nextRow,
    columns: [
      { name: 'Sorter', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 20 },
      { name: fHeader, kind: 'number', totals: 'sum', minWidth: 14 },
      { name: gHeader, kind: 'number', totals: 'sum', minWidth: 14 },
      { name: 'Saldo (F − G)', kind: 'boldNumber', totals: 'sum', minWidth: 15 },
      { name: 'Participação (%)', kind: 'percent', totals: 'sum', minWidth: 15 },
      { name: 'Até 48h (Saldo)', kind: 'number', totals: 'sum', minWidth: 15 },
      { name: 'Até 1 Sem. (Saldo)', kind: 'number', totals: 'sum', minWidth: 16 },
      { name: 'Passivo > 1 Sem.', kind: 'number', totals: 'sum', minWidth: 16 },
      { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 11 },
    ],
    rows: sorterRows,
  });

  // Seção 2: Alertas de Prazo
  const alertTitleRow = applyExecutiveSectionTitle(
    wsSummary,
    sRes.nextRow,
    6,
    'ALERTAS DE PRAZO'
  );
  const alertSummaryRows: (string | number)[][] = [
    [
      'Até 48h (Alerta Padrão)',
      analytics.geral.decision48h.totalF,
      analytics.geral.decision48h.totalG,
      analytics.geral.decision48h.diff,
      Number(analytics.geral.decision48h.totalValue.toFixed(2)),
      analytics.geral.decision48h.rowCount,
    ],
    [
      'Até 1 Semana (Alerta Médio)',
      analytics.geral.critical7d.totalF,
      analytics.geral.critical7d.totalG,
      analytics.geral.critical7d.diff,
      Number(analytics.geral.critical7d.totalValue.toFixed(2)),
      analytics.geral.critical7d.rowCount,
    ],
    [
      'Acima de 1 Semana (Passivo de Ajuste)',
      analytics.geral.adjustableOver7d.totalF,
      analytics.geral.adjustableOver7d.totalG,
      analytics.geral.adjustableOver7d.diff,
      Number(analytics.geral.adjustableOver7d.totalValue.toFixed(2)),
      analytics.geral.adjustableOver7d.rowCount,
    ],
  ];
  addExecutiveTable(wsSummary, {
    tableName: 'Tabela_Sorter_Alertas',
    startRow: alertTitleRow,
    columns: [
      { name: 'Faixa de Alerta', kind: 'status', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 32 },
      { name: fHeader, kind: 'number', totals: 'sum', minWidth: 14 },
      { name: gHeader, kind: 'number', totals: 'sum', minWidth: 14 },
      { name: 'Saldo (F − G)', kind: 'boldNumber', totals: 'sum', minWidth: 15 },
      { name: 'Valor Total (R$)', kind: 'currency', totals: 'sum', minWidth: 18 },
      { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 11 },
    ],
    rows: alertSummaryRows,
  });

  // Aba 2: Resumo por Setor
  if (analytics.bySetor.length > 0) {
    const wsSetor = addExecutiveWorksheet(workbook, 'Resumo por Setor', { freezeRow: 4 });
    applyExecutiveBanner(
      wsSetor,
      10,
      'SORTER — RESUMO POR SETOR',
      `Relatório: ${snapshotLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${analytics.bySetor.length} setores`,
      '56D0E8'
    );
    const setorRows: (string | number)[][] = analytics.bySetor.map((st) => [
      st.setor,
      st.styleCount,
      st.totalF,
      st.totalG,
      st.diff,
      Number(st.totalValue.toFixed(2)),
      st.decision48h.diff,
      st.critical7d.diff,
      st.adjustableOver7d.diff,
      st.rowCount,
    ]);
    addExecutiveTable(wsSetor, {
      tableName: 'Tabela_Sorter_Setores',
      startRow: 4,
      columns: [
        { name: 'Setor', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 22 },
        { name: 'Estilos Distintos', kind: 'number', totals: 'sum', minWidth: 16 },
        { name: fHeader, kind: 'number', totals: 'sum', minWidth: 14 },
        { name: gHeader, kind: 'number', totals: 'sum', minWidth: 14 },
        { name: 'Saldo (F − G)', kind: 'boldNumber', totals: 'sum', minWidth: 15 },
        { name: 'Valor Total (R$)', kind: 'currency', totals: 'sum', minWidth: 18 },
        { name: 'Até 48h', kind: 'number', totals: 'sum', minWidth: 12 },
        { name: 'Até 1 Semana', kind: 'number', totals: 'sum', minWidth: 14 },
        { name: 'Passivo de Ajuste', kind: 'number', totals: 'sum', minWidth: 16 },
        { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 11 },
      ],
      rows: setorRows,
    });
  }

  // Aba 3: Base Detalhada (até 50.000 linhas)
  if (analytics.rows.length > 0) {
    const wsDetail = addExecutiveWorksheet(workbook, 'Base Detalhada', { freezeRow: 4 });
    const detailRows: (string | number)[][] = analytics.rows.slice(0, 50000).map((r) => [
      r.rowNumber,
      r.dateLabel,
      r.sorter,
      r.setor,
      r.estilo,
      r.colF,
      r.colG,
      r.diff,
      Number(r.unitPrice.toFixed(2)),
      Number(r.totalValue.toFixed(2)),
      r.tier === 'decision_48h'
        ? 'Até 48h'
        : r.tier === 'critical_7d'
          ? 'Até 1 Semana'
          : r.tier === 'adjustable_over_7d'
            ? 'Passivo de Ajuste (> 1 Semana)'
            : 'Sem data',
    ]);
    applyExecutiveBanner(
      wsDetail,
      11,
      'SORTER — BASE DETALHADA DE REGISTROS',
      `Relatório: ${snapshotLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${detailRows.length.toLocaleString('pt-BR')} registros`,
      '56D0E8'
    );
    addExecutiveTable(wsDetail, {
      tableName: 'Tabela_Sorter_Registros',
      startRow: 4,
      columns: [
        { name: 'Linha', kind: 'center', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 10 },
        { name: 'Data', kind: 'center', minWidth: 13 },
        { name: 'Sorter', kind: 'bold', minWidth: 16 },
        { name: 'Setor', kind: 'text', minWidth: 18 },
        { name: 'Estilo', kind: 'mono', minWidth: 18 },
        { name: fHeader, kind: 'number', totals: 'sum', minWidth: 13 },
        { name: gHeader, kind: 'number', totals: 'sum', minWidth: 13 },
        { name: 'Saldo (F − G)', kind: 'boldNumber', totals: 'sum', minWidth: 14 },
        { name: 'Preço Unit. (R$)', kind: 'currency', minWidth: 16 },
        { name: 'Valor Total (R$)', kind: 'currency', totals: 'sum', minWidth: 17 },
        { name: 'Alerta de Prazo', kind: 'status', minWidth: 26 },
      ],
      rows: detailRows,
    });
  }

  await downloadExecutiveWorkbook(
    workbook,
    `sorter_${sanitizeExcelFileSlug(snapshotLabel || todayStamp())}.xlsx`
  );
}

export async function exportRecebimentoTabToExcel(
  records: TransientRecord[],
  snapshotLabel: string
): Promise<void> {
  const workbook = await createExecutiveWorkbook();
  const generatedAt = formatPtBrTimestamp(new Date());
  const validRecords = records.filter((r) => Number.isFinite(r.quantity) && r.quantity >= 0);
  const nowMs = Date.now();

  const getAlloc = (r: TransientRecord) =>
    Number.isFinite(r.allocatedQty) ? (r.allocatedQty as number) : 0;
  const getAvail = (r: TransientRecord) =>
    Number.isFinite(r.allocatableQty)
      ? (r.allocatableQty as number)
      : Math.max(0, r.quantity - getAlloc(r));

  let totalOnHand = 0;
  let totalAllocated = 0;
  let totalAllocatable = 0;

  const secMap = new Map<
    string,
    {
      code: string;
      onHand: number;
      allocated: number;
      allocatable: number;
      qty48h: number;
      qty7d: number;
      qtyOver7d: number;
      rowCount: number;
    }
  >();

  for (const r of validRecords) {
    const onHand = r.quantity;
    const allocated = getAlloc(r);
    const allocatable = getAvail(r);
    const tier = classifyCalendarDateTier(r.dateKey, r.isCalendarDate, nowMs);

    totalOnHand += onHand;
    totalAllocated += allocated;
    totalAllocatable += allocatable;

    const code = r.normalizedCode || r.rawPosition || 'SEM SETOR';
    const cur = secMap.get(code) || {
      code,
      onHand: 0,
      allocated: 0,
      allocatable: 0,
      qty48h: 0,
      qty7d: 0,
      qtyOver7d: 0,
      rowCount: 0,
    };
    cur.onHand += onHand;
    cur.allocated += allocated;
    cur.allocatable += allocatable;
    if (tier === 'decision_48h') cur.qty48h += onHand;
    else if (tier === 'critical_7d') cur.qty7d += onHand;
    else if (tier === 'adjustable_over_7d') cur.qtyOver7d += onHand;
    cur.rowCount += 1;
    secMap.set(code, cur);
  }

  // Aba 1: Resumo por Setor
  const wsSummary = addExecutiveWorksheet(workbook, 'Resumo por Setor', {
    freezeRow: 3,
    showGridLines: false,
  });
  const summaryCols = 9;
  applyExecutiveBanner(
    wsSummary,
    summaryCols,
    'RECEBIMENTO — RESUMO EXECUTIVO POR SETOR',
    `Relatório: ${snapshotLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${secMap.size} setores ativos`,
    '38BDF8'
  );

  const kpiCards: ExecutiveKpiCard[] = [
    { label: 'ON HAND (COL. L)', value: totalOnHand, numFmt: '#,##0', colSpan: 2 },
    { label: 'ALLOCATED (COL. M)', value: totalAllocated, numFmt: '#,##0', colSpan: 2 },
    { label: 'QTY ALOCÁVEL (COL. N)', value: totalAllocatable, numFmt: '#,##0', colSpan: 2 },
    { label: 'SETORES', value: secMap.size, numFmt: '#,##0' },
    { label: 'REGISTROS', value: validRecords.length, numFmt: '#,##0', colSpan: 2 },
  ];
  let nextRow = applyExecutiveKpiStrip(wsSummary, 4, kpiCards, '38BDF8');
  nextRow = applyExecutiveSectionTitle(wsSummary, nextRow, summaryCols, 'SALDOS POR SETOR E PRAZO');

  const sectorRows: (string | number)[][] = Array.from(secMap.values())
    .sort((a, b) => b.onHand - a.onHand || a.code.localeCompare(b.code, 'pt-BR'))
    .map((s) => [
      s.code,
      s.onHand,
      s.allocated,
      s.allocatable,
      totalOnHand > 0 ? s.onHand / totalOnHand : 0,
      s.qty48h,
      s.qty7d,
      s.qtyOver7d,
      s.rowCount,
    ]);

  addExecutiveTable(wsSummary, {
    tableName: 'Tabela_Recebimento_Setores',
    startRow: nextRow,
    columns: [
      { name: 'Setor', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 20 },
      { name: 'On Hand (Col. L)', kind: 'boldNumber', totals: 'sum', minWidth: 16 },
      { name: 'Allocated (Col. M)', kind: 'number', totals: 'sum', minWidth: 16 },
      { name: 'QTY Alocável (Col. N)', kind: 'boldNumber', totals: 'sum', minWidth: 18 },
      { name: 'Participação (%)', kind: 'percent', totals: 'sum', minWidth: 15 },
      { name: 'Até 48h (On Hand)', kind: 'number', totals: 'sum', minWidth: 16 },
      { name: 'Até 1 Sem. (On Hand)', kind: 'number', totals: 'sum', minWidth: 17 },
      { name: 'Acima 1 Sem. (On Hand)', kind: 'number', totals: 'sum', minWidth: 18 },
      { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 11 },
    ],
    rows: sectorRows,
  });

  // Aba 2: Setor e Data (com Prazo)
  const detailMap = new Map<
    string,
    {
      code: string;
      dateLabel: string;
      sortValue: number;
      tierLabel: string;
      onHand: number;
      allocated: number;
      allocatable: number;
      rowCount: number;
    }
  >();

  for (const r of validRecords) {
    const code = r.normalizedCode || r.rawPosition || 'SEM SETOR';
    const key = `${code}__${r.dateKey}`;
    const tier = classifyCalendarDateTier(r.dateKey, r.isCalendarDate, nowMs);
    const tierLabel =
      tier === 'decision_48h'
        ? 'Até 48h'
        : tier === 'critical_7d'
          ? 'Até 1 Semana'
          : tier === 'adjustable_over_7d'
            ? 'Acima de 1 Semana'
            : 'Sem data';

    const cur = detailMap.get(key) || {
      code,
      dateLabel: r.dateLabel,
      sortValue: r.dateSortValue,
      tierLabel,
      onHand: 0,
      allocated: 0,
      allocatable: 0,
      rowCount: 0,
    };
    cur.onHand += r.quantity;
    cur.allocated += getAlloc(r);
    cur.allocatable += getAvail(r);
    cur.rowCount += 1;
    detailMap.set(key, cur);
  }

  const byDateRows: (string | number)[][] = Array.from(detailMap.values())
    .sort((a, b) => a.code.localeCompare(b.code, 'pt-BR') || a.sortValue - b.sortValue)
    .map((d) => [d.code, d.dateLabel, d.tierLabel, d.onHand, d.allocated, d.allocatable, d.rowCount]);

  if (byDateRows.length > 0) {
    const wsDates = addExecutiveWorksheet(workbook, 'Setor e Data', { freezeRow: 4 });
    applyExecutiveBanner(
      wsDates,
      7,
      'RECEBIMENTO — DETALHAMENTO POR SETOR E DATA',
      `Relatório: ${snapshotLabel || todayStamp()}  |  Gerado em ${generatedAt}  |  ${byDateRows.length.toLocaleString('pt-BR')} grupos`,
      '38BDF8'
    );
    addExecutiveTable(wsDates, {
      tableName: 'Tabela_Recebimento_Datas',
      startRow: 4,
      columns: [
        { name: 'Setor', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 20 },
        { name: 'Data', kind: 'center', minWidth: 13 },
        { name: 'Prazo', kind: 'status', minWidth: 20 },
        { name: 'On Hand (Col. L)', kind: 'boldNumber', totals: 'sum', minWidth: 16 },
        { name: 'Allocated (Col. M)', kind: 'number', totals: 'sum', minWidth: 16 },
        { name: 'QTY Alocável (Col. N)', kind: 'boldNumber', totals: 'sum', minWidth: 18 },
        { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 11 },
      ],
      rows: byDateRows,
    });
  }

  await downloadExecutiveWorkbook(
    workbook,
    `recebimento_${sanitizeExcelFileSlug(snapshotLabel || todayStamp())}.xlsx`
  );
}

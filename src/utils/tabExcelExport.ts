import * as XLSX from 'xlsx';
import type {
  GeneralStockMappingConfig,
  GeneralStockReportAnalytics,
  TransientRecord,
} from '../types/warehouse';
import type { SorterAnalyticsResult } from './sorterEngine';
import { extractRuaFromPosition } from './pickingAlertExcelExport';
import { classifyCalendarDateTier } from './timeAlertTiers';

function sanitizeFilePart(raw: string): string {
  return (
    raw
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-zA-Z0-9_-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 48) || 'export'
  );
}

function autoFitSheet(rows: Record<string, string | number>[]): XLSX.WorkSheet {
  const ws = XLSX.utils.json_to_sheet(rows);
  if (rows.length === 0) return ws;
  const headers = Object.keys(rows[0] || {});
  ws['!cols'] = headers.map((h) => {
    let maxLen = h.length;
    const sampleLimit = Math.min(rows.length, 400);
    for (let i = 0; i < sampleLimit; i++) {
      const val = rows[i]?.[h];
      const len = val !== undefined && val !== null ? String(val).length : 0;
      if (len > maxLen) maxLen = len;
    }
    return { wch: Math.min(48, Math.max(12, maxLen + 3)) };
  });
  return ws;
}

function todayStamp(): string {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

export function exportGeneralStockMappingToExcel(
  mapping: GeneralStockMappingConfig,
  rulesOverride?: GeneralStockMappingConfig['rules']
): void {
  const rules = rulesOverride ?? mapping.rules;
  const wb = XLSX.utils.book_new();

  const deParaRows: Record<string, string | number>[] = rules.map((r) => ({
    'Endereço / Variação': r.variation,
    FASE: r.category,
    'FASE Original': r.rawCategory || r.category,
  }));

  XLSX.utils.book_append_sheet(
    wb,
    autoFitSheet(
      deParaRows.length > 0
        ? deParaRows
        : [{ 'Endereço / Variação': 'Nenhum registro', FASE: '', 'FASE Original': '' }]
    ),
    'De-Para'
  );

  const countMap = new Map<string, number>();
  for (const r of rules) {
    countMap.set(r.category, (countMap.get(r.category) || 0) + 1);
  }
  const summaryRows: Record<string, string | number>[] = Array.from(countMap.entries())
    .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0], 'pt-BR'))
    .map(([fase, qtd]) => ({
      FASE: fase,
      'Endereços Vinculados': qtd,
      'Participação (%)': rules.length > 0 ? Number(((qtd / rules.length) * 100).toFixed(2)) : 0,
    }));

  summaryRows.push({
    FASE: 'TOTAL GERAL',
    'Endereços Vinculados': rules.length,
    'Participação (%)': rules.length > 0 ? 100 : 0,
  });

  XLSX.utils.book_append_sheet(wb, autoFitSheet(summaryRows), 'Resumo por FASE');

  const suffix =
    rulesOverride && rulesOverride.length !== mapping.rules.length ? '_filtrado' : '';
  const fname = `de_para_estoque_geral${suffix}_${todayStamp()}.xlsx`;
  XLSX.writeFile(wb, fname);
}

export function exportGeneralStockTabToExcel(
  analytics: GeneralStockReportAnalytics,
  reportLabel: string,
  mapping?: GeneralStockMappingConfig | null
): void {
  const wb = XLSX.utils.book_new();
  const colLLabel = analytics.headers.colL || 'Qtd Total (Col. L)';
  const colMLabel = analytics.headers.colM || 'Alocada (Col. M)';
  const colNLabel = analytics.headers.colN || 'QTY Alocável (L − M)';

  // 1. Resumo por FASE
  const phaseRows: Record<string, string | number>[] = (analytics?.categories || [])
    .filter((c) => (c?.rowCount ?? 0) > 0 || (c?.totalL ?? 0) !== 0 || (c?.totalM ?? 0) !== 0)
    .map((c) => ({
      FASE: c.category,
      [colLLabel]: c?.totalL ?? 0,
      [colMLabel]: c?.totalM ?? 0,
      [colNLabel]: c?.diff ?? 0,
      'Participação (%)': Number((c?.shareL ?? 0).toFixed(2)),
      Linhas: c?.rowCount ?? 0,
      'Posições Distintas': (c?.variations || []).length,
    }));

  phaseRows.push({
    FASE: 'TOTAL GERAL',
    [colLLabel]: analytics?.totals?.totalL ?? 0,
    [colMLabel]: analytics?.totals?.totalM ?? 0,
    [colNLabel]: analytics?.totals?.diff ?? 0,
    'Participação (%)': 100,
    Linhas: analytics?.totals?.mappedRows ?? 0,
    'Posições Distintas': (analytics?.categories || []).reduce((s, c) => s + (c?.variations || []).length, 0),
  });
  XLSX.utils.book_append_sheet(wb, autoFitSheet(phaseRows), 'Resumo por FASE');

  // 2. Posições por FASE
  const posRows: Record<string, string | number>[] = [];
  for (const cat of (analytics?.categories || [])) {
    for (const v of (cat?.variations || [])) {
      posRows.push({
        FASE: cat.category,
        'Posição / Endereço': v.rawPosition,
        [colLLabel]: v?.totalL ?? 0,
        [colMLabel]: v?.totalM ?? 0,
        [colNLabel]: v?.diff ?? 0,
        Linhas: v?.rowCount ?? 0,
      });
    }
  }
  if (posRows.length > 0) {
    XLSX.utils.book_append_sheet(wb, autoFitSheet(posRows), 'Posicoes por FASE');
  }

  // 3. Alertas de Prazo (exclui Posição de estoque)
  if (analytics.deadlineTiers) {
    const alertRows: Record<string, string | number>[] = [];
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
        alertRows.push({
          'Faixa de Alerta': tier.label,
          FASE: p.category,
          'Posição / Endereço': p.rawPosition,
          'QTY Alocável': p.diff,
          [colLLabel]: p.totalL,
          [colMLabel]: p.totalM,
          'Participação no Alerta (%)': Number(p.shareL.toFixed(2)),
          Linhas: p.rowCount,
        });
      }
    }
    if (alertRows.length > 0) {
      XLSX.utils.book_append_sheet(wb, autoFitSheet(alertRows), 'Alertas de Prazo');
    }
  }

  // 4. Registros Detalhados (até 50.000 linhas)
  const detailRows: Record<string, string | number>[] = [];
  for (const cat of analytics.categories) {
    for (const row of cat.rows) {
      if (detailRows.length >= 50000) break;
      detailRows.push({
        Linha: row.rowNumber,
        Data: row.dateLabel,
        Mês: row.monthLabel,
        FASE: row.category || 'Sem FASE',
        Posição: row.rawPosition,
        [colLLabel]: row.qtyL,
        [colMLabel]: row.qtyM,
        [colNLabel]: row.diff,
      });
    }
    if (detailRows.length >= 50000) break;
  }
  if (detailRows.length > 0) {
    XLSX.utils.book_append_sheet(wb, autoFitSheet(detailRows), 'Registros');
  }

  // 5. Tabela De/Para (quando carregada)
  if (mapping && mapping.rules.length > 0) {
    const deParaRows: Record<string, string | number>[] = mapping.rules.map((r) => ({
      'Endereço / Variação': r.variation,
      FASE: r.category,
      'FASE Original': r.rawCategory || r.category,
    }));
    XLSX.utils.book_append_sheet(wb, autoFitSheet(deParaRows), 'De-Para');
  }

  const fname = `estoque_geral_${sanitizeFilePart(reportLabel || todayStamp())}.xlsx`;
  XLSX.writeFile(wb, fname);
}

export function exportTransientTabToExcel(params: {
  tabTitle: string;
  filePrefix: string;
  records: TransientRecord[];
  snapshotLabel: string;
  includePickingFamilies?: boolean;
}): void {
  const {
    filePrefix,
    records,
    snapshotLabel,
    includePickingFamilies = false,
  } = params;
  const wb = XLSX.utils.book_new();
  const totalQty = records.reduce((s, r) => s + r.quantity, 0);

  // 1. Resumo por Posição
  const posMap = new Map<
    string,
    { code: string; family: string; qty: number; rowCount: number }
  >();
  for (const r of records) {
    const key = r.normalizedCode || r.rawPosition || '(Sem posição)';
    const cur = posMap.get(key) || { code: key, family: r.family, qty: 0, rowCount: 0 };
    cur.qty += r.quantity;
    cur.rowCount += 1;
    posMap.set(key, cur);
  }
  const posSummaryRows: Record<string, string | number>[] = Array.from(posMap.values())
    .sort((a, b) => b.qty - a.qty)
    .map((p) => {
      const base: Record<string, string | number> = {
        Posição: p.code,
      };
      if (includePickingFamilies) {
        base['Família'] = p.family;
      }
      base['Quantidade'] = p.qty;
      base['Participação (%)'] =
        totalQty > 0 ? Number(((p.qty / totalQty) * 100).toFixed(2)) : 0;
      base['Linhas'] = p.rowCount;
      return base;
    });

  const totalRow: Record<string, string | number> = { Posição: 'TOTAL GERAL' };
  if (includePickingFamilies) totalRow['Família'] = 'TODAS';
  totalRow['Quantidade'] = totalQty;
  totalRow['Participação (%)'] = 100;
  totalRow['Linhas'] = records.length;
  posSummaryRows.push(totalRow);

  XLSX.utils.book_append_sheet(wb, autoFitSheet(posSummaryRows), 'Resumo por Posicao');

  // 2. Por Data
  const dayMap = new Map<
    string,
    {
      label: string;
      sortValue: number;
      qty: number;
      rua: number;
      subida: number;
      picshort: number;
      rowCount: number;
    }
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
  const dayRows: Record<string, string | number>[] = Array.from(dayMap.values())
    .sort((a, b) => a.sortValue - b.sortValue)
    .map((d) => {
      const base: Record<string, string | number> = {
        Data: d.label,
        'Quantidade Total': d.qty,
      };
      if (includePickingFamilies) {
        base['RUA'] = d.rua;
        base['SUBIDA'] = d.subida;
        base['PICSHORT'] = d.picshort;
      }
      base['Linhas'] = d.rowCount;
      return base;
    });
  if (dayRows.length > 0) {
    XLSX.utils.book_append_sheet(wb, autoFitSheet(dayRows), 'Por Data');
  }

  // 3. Alertas de Prazo
  const nowMs = Date.now();
  const tierBuckets: Record<
    'decision_48h' | 'critical_7d' | 'adjustable_over_7d',
    {
      label: string;
      totalQty: number;
      positions: Map<
        string,
        {
          position: string;
          family: string;
          qty: number;
          rowCount: number;
          records: TransientRecord[];
        }
      >;
    }
  > = {
    decision_48h: { label: 'Até 48h (Alerta Padrão)', totalQty: 0, positions: new Map() },
    critical_7d: { label: 'Até 1 Semana (Alerta Médio)', totalQty: 0, positions: new Map() },
    adjustable_over_7d: {
      label: 'Acima de 1 Semana (Passivo de Ajuste)',
      totalQty: 0,
      positions: new Map(),
    },
  };
  for (const r of records) {
    if (r.quantity < 0) continue;
    const tier = classifyCalendarDateTier(r.dateKey, r.isCalendarDate, nowMs);
    if (tier === 'undated') continue;
    const bucket = tierBuckets[tier];
    bucket.totalQty += r.quantity;
    const pos = r.normalizedCode || r.rawPosition || '(Sem posição)';
    const cur = bucket.positions.get(pos) || {
      position: pos,
      family: r.family,
      qty: 0,
      rowCount: 0,
      records: [],
    };
    cur.qty += r.quantity;
    cur.rowCount += 1;
    cur.records.push(r);
    bucket.positions.set(pos, cur);
  }
  const alertRows: Record<string, string | number>[] = [];
  for (const key of ['decision_48h', 'critical_7d', 'adjustable_over_7d'] as const) {
    const bucket = tierBuckets[key];
    const sortedPos = Array.from(bucket.positions.values()).sort((a, b) => b.qty - a.qty);
    for (const p of sortedPos) {
      const grpComms = Array.from(
        new Set(
          p.records
            .flatMap((rec) => (rec.commodity ? rec.commodity.split(/\s*\/\s*|\n/) : []))
            .map((v) => v.trim())
            .filter(Boolean)
        )
      ).sort((a, b) => a.localeCompare(b, 'pt-BR'));
      const grpDepts = Array.from(
        new Set(
          p.records
            .flatMap((rec) => (rec.department ? rec.department.split(/\s*\/\s*|\n/) : []))
            .map((v) => v.trim())
            .filter(Boolean)
        )
      ).sort((a, b) => a.localeCompare(b, 'pt-BR'));

      const parentRow: Record<string, string | number> = {
        'Faixa de Alerta': bucket.label,
        'Posição / Local': p.position,
        RUA: extractRuaFromPosition(p.position),
        ILPN: '—',
        PLT: '—',
        Commodities: grpComms.length > 0 ? grpComms.join(' / ') : '—',
        Departamento: grpDepts.length > 0 ? grpDepts.join(' / ') : '—',
        Local: p.position,
        Data: '—',
      };
      if (includePickingFamilies) parentRow['Família'] = p.family;
      parentRow['Quantidade'] = p.qty;
      parentRow['Participação no Alerta (%)'] =
        bucket.totalQty > 0 ? Number(((p.qty / bucket.totalQty) * 100).toFixed(2)) : 0;
      parentRow['Linhas'] = p.rowCount;
      alertRows.push(parentRow);

      for (const rec of p.records) {
        const childRua =
          extractRuaFromPosition(rec.rawPosition) !== '—'
            ? extractRuaFromPosition(rec.rawPosition)
            : extractRuaFromPosition(p.position);
        const childRow: Record<string, string | number> = {
          'Faixa de Alerta': '',
          'Posição / Local': rec.rawPosition,
          RUA: childRua,
          ILPN: rec.ilpn?.trim() ? rec.ilpn : '-',
          PLT: rec.plt?.trim() ? rec.plt : '-',
          Commodities: rec.commodity?.trim() ? rec.commodity.trim() : '-',
          Departamento: rec.department?.trim() ? rec.department.trim() : '-',
          Local: p.position,
          Data: rec.dateLabel,
        };
        if (includePickingFamilies) childRow['Família'] = rec.family;
        childRow['Quantidade'] = rec.quantity;
        childRow['Participação no Alerta (%)'] = '';
        childRow['Linhas'] = '';
        alertRows.push(childRow);
      }
    }
  }
  if (alertRows.length > 0) {
    XLSX.utils.book_append_sheet(wb, autoFitSheet(alertRows), 'Alertas de Prazo');
  }

  // 4. Registros (até 50.000 linhas)
  const detailRows: Record<string, string | number>[] = records
    .slice(0, 50000)
    .map((r) => {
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
      const row: Record<string, string | number> = {
        Linha: r.rowNumber,
        Data: r.dateLabel,
        'Posição Original': r.rawPosition,
        RUA: ruaVal,
        ILPN: r.ilpn?.trim() ? r.ilpn : '-',
        PLT: r.plt?.trim() ? r.plt : '-',
        Commodities: r.commodity?.trim() ? r.commodity.trim() : '-',
        Departamento: r.department?.trim() ? r.department.trim() : '-',
        'Posição Normalizada': r.normalizedCode,
      };
      if (includePickingFamilies) row['Família'] = r.family;
      row['Quantidade'] = r.quantity;
      row['Alerta de Prazo'] = tierLabel;
      return row;
    });
  if (detailRows.length > 0) {
    XLSX.utils.book_append_sheet(wb, autoFitSheet(detailRows), 'Registros');
  }

  const fname = `${filePrefix}_${sanitizeFilePart(snapshotLabel || todayStamp())}.xlsx`;
  XLSX.writeFile(wb, fname);
}

export function exportSorterTabToExcel(
  analytics: SorterAnalyticsResult,
  snapshotLabel: string
): void {
  const wb = XLSX.utils.book_new();
  const fHeader = analytics.headers.f || 'Coluna F';
  const gHeader = analytics.headers.g || 'Coluna G';
  const totalDiff = analytics.geral.diff;

  // 1. Resumo por Sorter
  const sorterRows: Record<string, string | number>[] = analytics.bySorter.map((s) => ({
    Sorter: s.sorter,
    [fHeader]: s.totalF,
    [gHeader]: s.totalG,
    'Saldo (F − G)': s.diff,
    'Participação (%)': totalDiff > 0 ? Number(((s.diff / totalDiff) * 100).toFixed(2)) : 0,
    'Até 48h (Saldo)': s.decision48h.diff,
    'Até 1 Semana (Saldo)': s.critical7d.diff,
    'Passivo de Ajuste > 1 Sem (Saldo)': s.adjustableOver7d.diff,
    Linhas: s.rowCount,
  }));
  sorterRows.push({
    Sorter: 'TOTAL GERAL',
    [fHeader]: analytics.geral.totalF,
    [gHeader]: analytics.geral.totalG,
    'Saldo (F − G)': analytics.geral.diff,
    'Participação (%)': 100,
    'Até 48h (Saldo)': analytics.geral.decision48h.diff,
    'Até 1 Semana (Saldo)': analytics.geral.critical7d.diff,
    'Passivo de Ajuste > 1 Sem (Saldo)': analytics.geral.adjustableOver7d.diff,
    Linhas: analytics.geral.rowCount,
  });
  XLSX.utils.book_append_sheet(wb, autoFitSheet(sorterRows), 'Resumo Sorter');

  // 2. Resumo por Setor
  if (analytics.bySetor.length > 0) {
    const setorRows: Record<string, string | number>[] = analytics.bySetor.map((st) => ({
      Setor: st.setor,
      'Estilos Distintos': st.styleCount,
      [fHeader]: st.totalF,
      [gHeader]: st.totalG,
      'Saldo (F − G)': st.diff,
      'Valor Total (R$)': Number(st.totalValue.toFixed(2)),
      'Até 48h': st.decision48h.diff,
      'Até 1 Semana': st.critical7d.diff,
      'Passivo de Ajuste': st.adjustableOver7d.diff,
      Linhas: st.rowCount,
    }));
    XLSX.utils.book_append_sheet(wb, autoFitSheet(setorRows), 'Resumo por Setor');
  }

  // 3. Alertas de Prazo
  const alertSummaryRows: Record<string, string | number>[] = [
    {
      'Faixa de Alerta': 'Até 48h (Alerta Padrão)',
      [fHeader]: analytics.geral.decision48h.totalF,
      [gHeader]: analytics.geral.decision48h.totalG,
      'Saldo (F − G)': analytics.geral.decision48h.diff,
      'Valor Total (R$)': Number(analytics.geral.decision48h.totalValue.toFixed(2)),
      Linhas: analytics.geral.decision48h.rowCount,
    },
    {
      'Faixa de Alerta': 'Até 1 Semana (Alerta Médio)',
      [fHeader]: analytics.geral.critical7d.totalF,
      [gHeader]: analytics.geral.critical7d.totalG,
      'Saldo (F − G)': analytics.geral.critical7d.diff,
      'Valor Total (R$)': Number(analytics.geral.critical7d.totalValue.toFixed(2)),
      Linhas: analytics.geral.critical7d.rowCount,
    },
    {
      'Faixa de Alerta': 'Acima de 1 Semana (Passivo de Ajuste)',
      [fHeader]: analytics.geral.adjustableOver7d.totalF,
      [gHeader]: analytics.geral.adjustableOver7d.totalG,
      'Saldo (F − G)': analytics.geral.adjustableOver7d.diff,
      'Valor Total (R$)': Number(analytics.geral.adjustableOver7d.totalValue.toFixed(2)),
      Linhas: analytics.geral.adjustableOver7d.rowCount,
    },
  ];
  XLSX.utils.book_append_sheet(wb, autoFitSheet(alertSummaryRows), 'Alertas de Prazo');

  // 4. Registros (até 50.000 linhas)
  if (analytics.rows.length > 0) {
    const detailRows: Record<string, string | number>[] = analytics.rows
      .slice(0, 50000)
      .map((r) => ({
        Linha: r.rowNumber,
        Data: r.dateLabel,
        Sorter: r.sorter,
        Setor: r.setor,
        Estilo: r.estilo,
        [fHeader]: r.colF,
        [gHeader]: r.colG,
        'Saldo (F − G)': r.diff,
        'Preço Unit. (R$)': Number(r.unitPrice.toFixed(2)),
        'Valor Total (R$)': Number(r.totalValue.toFixed(2)),
        'Alerta de Prazo':
          r.tier === 'decision_48h'
            ? 'Até 48h'
            : r.tier === 'critical_7d'
              ? 'Até 1 Semana'
              : r.tier === 'adjustable_over_7d'
                ? 'Passivo de Ajuste (> 1 Semana)'
                : 'Sem data',
      }));
    XLSX.utils.book_append_sheet(wb, autoFitSheet(detailRows), 'Registros');
  }

  const fname = `sorter_${sanitizeFilePart(snapshotLabel || todayStamp())}.xlsx`;
  XLSX.writeFile(wb, fname);
}

export function exportRecebimentoTabToExcel(
  records: TransientRecord[],
  snapshotLabel: string
): void {
  const wb = XLSX.utils.book_new();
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

  // 1. Resumo por Setor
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

  const sectorRows: Record<string, string | number>[] = Array.from(secMap.values())
    .sort((a, b) => b.onHand - a.onHand || a.code.localeCompare(b.code, 'pt-BR'))
    .map((s) => ({
      Setor: s.code,
      'On Hand (Col. L)': s.onHand,
      'Allocated (Col. M)': s.allocated,
      'QTY Alocável (Col. N)': s.allocatable,
      'Participação (%)':
        totalOnHand > 0 ? Number(((s.onHand / totalOnHand) * 100).toFixed(2)) : 0,
      'Até 48h (On Hand)': s.qty48h,
      'Até 1 Semana (On Hand)': s.qty7d,
      'Acima de 1 Semana (On Hand)': s.qtyOver7d,
      Linhas: s.rowCount,
    }));

  sectorRows.push({
    Setor: 'TOTAL GERAL',
    'On Hand (Col. L)': totalOnHand,
    'Allocated (Col. M)': totalAllocated,
    'QTY Alocável (Col. N)': totalAllocatable,
    'Participação (%)': 100,
    'Até 48h (On Hand)': Array.from(secMap.values()).reduce((s, r) => s + r.qty48h, 0),
    'Até 1 Semana (On Hand)': Array.from(secMap.values()).reduce((s, r) => s + r.qty7d, 0),
    'Acima de 1 Semana (On Hand)': Array.from(secMap.values()).reduce(
      (s, r) => s + r.qtyOver7d,
      0
    ),
    Linhas: validRecords.length,
  });

  XLSX.utils.book_append_sheet(wb, autoFitSheet(sectorRows), 'Resumo por Setor');

  // 2. Por Setor e Data (com Prazo)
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

  const byDateRows: Record<string, string | number>[] = Array.from(detailMap.values())
    .sort((a, b) => a.code.localeCompare(b.code, 'pt-BR') || a.sortValue - b.sortValue)
    .map((d) => ({
      Setor: d.code,
      Data: d.dateLabel,
      Prazo: d.tierLabel,
      'On Hand (Col. L)': d.onHand,
      'Allocated (Col. M)': d.allocated,
      'QTY Alocável (Col. N)': d.allocatable,
      Linhas: d.rowCount,
    }));

  if (byDateRows.length > 0) {
    XLSX.utils.book_append_sheet(wb, autoFitSheet(byDateRows), 'Setor e Data');
  }

  const fname = `recebimento_${sanitizeFilePart(snapshotLabel || todayStamp())}.xlsx`;
  XLSX.writeFile(wb, fname);
}


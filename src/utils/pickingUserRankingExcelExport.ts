import type { TransientRecord } from '../types/warehouse';
import {
  addExecutiveTable,
  addExecutiveWorksheet,
  applyExecutiveBanner,
  applyExecutiveKpiStrip,
  createExecutiveWorkbook,
  downloadExecutiveWorkbook,
  formatPtBrTimestamp,
  sanitizeExcelFileSlug,
  todayStamp,
  truncateCellList,
} from './executiveExcelEngine';

export interface PickingUserIlpnItem {
  ilpn: string;
  plt: string;
  location: string;
  rawPosition: string;
  dateKey: string;
  dateLabel: string;
  dateSortValue: number;
  quantity: number;
  commodity: string;
  department: string;
  rowCount: number;
}

export interface PickingUserRankEntry {
  rank: number;
  user: string;
  ilpnCount: number;
  ilpnSharePct: number;
  totalQty: number;
  qtySharePct: number;
  rowCount: number;
  locations: string[];
  locationCounts: { code: string; ilpnCount: number; qty: number }[];
  dates: string[];
  ilpnsList: string[];
  items: PickingUserIlpnItem[];
}

export interface PickingUserRankingResult {
  ranking: PickingUserRankEntry[];
  usersList: string[];
  hasUserData: boolean;
  totalUsers: number;
  totalUniqueIlpns: number;
  totalRankedQty: number;
  unassignedRows: number;
  unassignedQty: number;
}

export function computePickingUserRanking(
  records: TransientRecord[]
): PickingUserRankingResult {
  interface MutableUserBucket {
    user: string;
    distinctIlpns: Set<string>;
    totalQty: number;
    rowCount: number;
    locMap: Map<string, { ilpns: Set<string>; qty: number }>;
    dateMap: Map<string, { label: string; sortValue: number }>;
    itemMap: Map<
      string,
      {
        ilpn: string;
        plt: string;
        location: string;
        rawPosition: string;
        dateKey: string;
        dateLabel: string;
        dateSortValue: number;
        quantity: number;
        commodities: Set<string>;
        departments: Set<string>;
        rowCount: number;
      }
    >;
  }

  const userMap = new Map<string, MutableUserBucket>();
  const globalDistinctIlpns = new Set<string>();
  let totalRankedQty = 0;
  let unassignedRows = 0;
  let unassignedQty = 0;

  for (const rec of records) {
    const cleanUser = (rec.user || '').replace(/\s+/g, ' ').trim();
    const qty = Number.isFinite(rec.quantity) ? rec.quantity : 0;

    if (!cleanUser) {
      unassignedRows++;
      unassignedQty += qty;
      continue;
    }

    const userKey = cleanUser.toUpperCase();
    let bucket = userMap.get(userKey);
    if (!bucket) {
      bucket = {
        user: cleanUser,
        distinctIlpns: new Set<string>(),
        totalQty: 0,
        rowCount: 0,
        locMap: new Map(),
        dateMap: new Map(),
        itemMap: new Map(),
      };
      userMap.set(userKey, bucket);
    }

    const cleanIlpn = (rec.ilpn || '').trim();
    const cleanPlt = (rec.plt || '').trim();
    const locCode = (rec.normalizedCode || rec.rawPosition || '—').trim();
    const rawPos = (rec.rawPosition || locCode).trim();

    bucket.totalQty += qty;
    bucket.rowCount += 1;
    totalRankedQty += qty;

    if (cleanIlpn) {
      const upperIlpn = cleanIlpn.toUpperCase();
      bucket.distinctIlpns.add(upperIlpn);
      globalDistinctIlpns.add(upperIlpn);
    }

    let locBucket = bucket.locMap.get(locCode);
    if (!locBucket) {
      locBucket = { ilpns: new Set<string>(), qty: 0 };
      bucket.locMap.set(locCode, locBucket);
    }
    locBucket.qty += qty;
    if (cleanIlpn) locBucket.ilpns.add(cleanIlpn.toUpperCase());

    if (rec.dateKey && !bucket.dateMap.has(rec.dateKey)) {
      bucket.dateMap.set(rec.dateKey, {
        label: rec.dateLabel || rec.dateKey,
        sortValue: Number.isFinite(rec.dateSortValue) ? rec.dateSortValue : 0,
      });
    }

    const itemKey = `${cleanIlpn ? cleanIlpn.toUpperCase() : `ROW_${rec.rowNumber}`}||${locCode}||${rec.dateKey}`;
    let item = bucket.itemMap.get(itemKey);
    if (!item) {
      item = {
        ilpn: cleanIlpn || '—',
        plt: cleanPlt || '',
        location: locCode,
        rawPosition: rawPos,
        dateKey: rec.dateKey,
        dateLabel: rec.dateLabel || rec.dateKey || '—',
        dateSortValue: Number.isFinite(rec.dateSortValue) ? rec.dateSortValue : 0,
        quantity: 0,
        commodities: new Set<string>(),
        departments: new Set<string>(),
        rowCount: 0,
      };
      bucket.itemMap.set(itemKey, item);
    }
    item.quantity += qty;
    item.rowCount += 1;
    if (!item.plt && cleanPlt) item.plt = cleanPlt;
    if (rec.commodity) item.commodities.add(rec.commodity.trim());
    if (rec.department) item.departments.add(rec.department.trim());
  }

  const sortedBuckets = Array.from(userMap.values()).sort((a, b) => {
    if (b.distinctIlpns.size !== a.distinctIlpns.size) {
      return b.distinctIlpns.size - a.distinctIlpns.size;
    }
    if (b.totalQty !== a.totalQty) {
      return b.totalQty - a.totalQty;
    }
    return a.user.localeCompare(b.user, 'pt-BR');
  });

  const sumUserIlpns = sortedBuckets.reduce((acc, b) => acc + b.distinctIlpns.size, 0);

  const ranking: PickingUserRankEntry[] = sortedBuckets.map((b, idx) => {
    const locationCounts = Array.from(b.locMap.entries())
      .map(([code, data]) => ({
        code,
        ilpnCount: data.ilpns.size,
        qty: data.qty,
      }))
      .sort((x, y) => y.ilpnCount - x.ilpnCount || y.qty - x.qty || x.code.localeCompare(y.code));

    const dates = Array.from(b.dateMap.values())
      .sort((x, y) => y.sortValue - x.sortValue || y.label.localeCompare(x.label, 'pt-BR'))
      .map((d) => d.label);

    const ilpnsList = Array.from(b.distinctIlpns).sort((x, y) => x.localeCompare(y));

    const items: PickingUserIlpnItem[] = Array.from(b.itemMap.values())
      .map((it) => ({
        ilpn: it.ilpn,
        plt: it.plt,
        location: it.location,
        rawPosition: it.rawPosition,
        dateKey: it.dateKey,
        dateLabel: it.dateLabel,
        dateSortValue: it.dateSortValue,
        quantity: it.quantity,
        commodity: Array.from(it.commodities).sort().join(', '),
        department: Array.from(it.departments).sort().join(', '),
        rowCount: it.rowCount,
      }))
      .sort(
        (x, y) =>
          y.dateSortValue - x.dateSortValue ||
          y.quantity - x.quantity ||
          x.ilpn.localeCompare(y.ilpn)
      );

    return {
      rank: idx + 1,
      user: b.user,
      ilpnCount: b.distinctIlpns.size,
      ilpnSharePct: sumUserIlpns > 0 ? (b.distinctIlpns.size / sumUserIlpns) * 100 : 0,
      totalQty: b.totalQty,
      qtySharePct: totalRankedQty > 0 ? (b.totalQty / totalRankedQty) * 100 : 0,
      rowCount: b.rowCount,
      locations: locationCounts.map((l) => l.code),
      locationCounts,
      dates,
      ilpnsList,
      items,
    };
  });

  return {
    ranking,
    usersList: ranking.map((r) => r.user),
    hasUserData: ranking.length > 0,
    totalUsers: ranking.length,
    totalUniqueIlpns: globalDistinctIlpns.size,
    totalRankedQty,
    unassignedRows,
    unassignedQty,
  };
}

export interface ExportPickingUserRankingParams {
  title: string;
  locationLabel: string;
  dateFilterLabel?: string;
  userFilterLabel?: string;
  snapshotLabel?: string;
  records: TransientRecord[];
  accentHex?: string;
}

export async function exportPickingUserRankingToExcel(
  params: ExportPickingUserRankingParams
): Promise<void> {
  const {
    title,
    locationLabel,
    dateFilterLabel,
    userFilterLabel,
    snapshotLabel,
    records,
    accentHex = '#3B82F6',
  } = params;

  const result = computePickingUserRanking(records);
  const workbook = await createExecutiveWorkbook();

  const subtitleParts = [
    `Local: ${locationLabel}`,
    dateFilterLabel ? `Data: ${dateFilterLabel}` : null,
    userFilterLabel ? `Usuário: ${userFilterLabel}` : null,
    snapshotLabel ? `Referência: ${snapshotLabel}` : null,
    `Gerado em ${formatPtBrTimestamp()}`,
  ].filter(Boolean);
  const subtitle = subtitleParts.join('  |  ');

  // ABA 1: RANKING USUÁRIOS
  const wsRank = addExecutiveWorksheet(workbook, 'Ranking Usuarios', { freezeRow: 7 });
  applyExecutiveBanner(wsRank, 9, title.toUpperCase(), subtitle, accentHex);

  const topUser = result.ranking[0];
  const tableStartRow = applyExecutiveKpiStrip(
    wsRank,
    4,
    [
      { label: 'USUÁRIOS ATIVOS', value: result.totalUsers, numFmt: '#,##0', colSpan: 2 },
      { label: 'ILPNs ÚNICOS (COL. E)', value: result.totalUniqueIlpns, numFmt: '#,##0', colSpan: 2 },
      { label: 'QUANTIDADE TOTAL', value: result.totalRankedQty, numFmt: '#,##0', colSpan: 2 },
      {
        label: 'LÍDER DO RANKING',
        value: topUser
          ? `${topUser.user} (${topUser.ilpnCount.toLocaleString('pt-BR')} ILPNs)`
          : '—',
        colSpan: 3,
      },
    ],
    accentHex
  );

  const rankRows: (string | number)[][] = result.ranking.map((entry) => {
    const ilpnJoined = truncateCellList(entry.ilpnsList, ', ', 20000).text;
    const locsJoined = entry.locationCounts
      .map((l) => `${l.code} (${l.ilpnCount})`)
      .join(', ');
    const datesJoined = entry.dates.join(', ');
    return [
      `#${entry.rank}`,
      entry.user,
      entry.ilpnCount,
      entry.ilpnSharePct / 100,
      entry.totalQty,
      entry.qtySharePct / 100,
      locsJoined || '—',
      datesJoined || '—',
      ilpnJoined,
    ];
  });

  addExecutiveTable(wsRank, {
    tableName: 'Ranking_Usuarios_Picking',
    startRow: tableStartRow,
    columns: [
      { name: 'Rank', kind: 'center', totals: 'label', totalsLabel: 'TOTAL', minWidth: 9, maxWidth: 12 },
      { name: 'Usuário', kind: 'bold', totals: 'count', minWidth: 18, maxWidth: 32 },
      { name: 'ILPNs (Col. E)', kind: 'boldNumber', totals: 'sum', minWidth: 15, maxWidth: 18 },
      { name: '% ILPNs', kind: 'percent', totals: 'sum', minWidth: 12, maxWidth: 15 },
      { name: 'Quantidade', kind: 'boldNumber', totals: 'sum', minWidth: 15, maxWidth: 20 },
      { name: '% Qtd', kind: 'percent', totals: 'sum', minWidth: 12, maxWidth: 15 },
      { name: 'Locais (ILPNs)', kind: 'wrap', totals: 'none', minWidth: 24, maxWidth: 40 },
      { name: 'Datas', kind: 'wrap', totals: 'none', minWidth: 18, maxWidth: 32 },
      { name: 'ILPNs Adicionadas (Col. E)', kind: 'monoWrap', totals: 'none', minWidth: 34, maxWidth: 56 },
    ],
    rows: rankRows,
    includeTotalsRow: true,
    emptyRowLabel: 'Nenhum usuário identificado na planilha',
  });

  // ABA 2: DETALHAMENTO ILPNs POR USUÁRIO
  const wsDetail = addExecutiveWorksheet(workbook, 'Detalhamento ILPNs', { freezeRow: 4 });
  applyExecutiveBanner(
    wsDetail,
    9,
    `DETALHAMENTO DE ILPNs POR USUÁRIO · ${locationLabel.toUpperCase()}`,
    subtitle,
    accentHex
  );

  const detailRows: (string | number)[][] = [];
  for (const entry of result.ranking) {
    for (const item of entry.items) {
      detailRows.push([
        entry.user,
        item.location,
        item.rawPosition,
        item.ilpn,
        item.plt || '—',
        item.dateLabel,
        item.quantity,
        item.commodity || '—',
        item.department || '—',
      ]);
    }
  }

  // Caso ainda não haja usuário atribuído mas existam registros filtrados (ex.: exportando do olho do card antes de reanexar),
  // incluir as linhas detalhadas com Usuário = '—' para o relatório continuar útil.
  if (detailRows.length === 0 && records.length > 0) {
    for (const rec of records) {
      detailRows.push([
        rec.user || '—',
        rec.normalizedCode || '—',
        rec.rawPosition || '—',
        rec.ilpn || '—',
        rec.plt || '—',
        rec.dateLabel || '—',
        Number.isFinite(rec.quantity) ? rec.quantity : 0,
        rec.commodity || '—',
        rec.department || '—',
      ]);
    }
  }

  addExecutiveTable(wsDetail, {
    tableName: 'Detalhamento_ILPNs_Usuarios',
    startRow: 4,
    columns: [
      { name: 'Usuário', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 18, maxWidth: 30 },
      { name: 'Local', kind: 'bold', totals: 'none', minWidth: 16, maxWidth: 26 },
      { name: 'Posição', kind: 'mono', totals: 'none', minWidth: 16, maxWidth: 26 },
      { name: 'ILPN (Col. E)', kind: 'mono', totals: 'count', minWidth: 18, maxWidth: 28 },
      { name: 'PLT (Col. P)', kind: 'mono', totals: 'none', minWidth: 16, maxWidth: 24 },
      { name: 'Data', kind: 'center', totals: 'none', minWidth: 13, maxWidth: 16 },
      { name: 'Quantidade', kind: 'boldNumber', totals: 'sum', minWidth: 14, maxWidth: 18 },
      { name: 'Commodities', kind: 'text', totals: 'none', minWidth: 16, maxWidth: 28 },
      { name: 'Departamento', kind: 'text', totals: 'none', minWidth: 16, maxWidth: 28 },
    ],
    rows: detailRows,
    includeTotalsRow: true,
    emptyRowLabel: 'Nenhum registro encontrado',
  });

  const slug = sanitizeExcelFileSlug(locationLabel);
  await downloadExecutiveWorkbook(workbook, `picking_ranking_usuarios_${slug}_${todayStamp()}.xlsx`);
}

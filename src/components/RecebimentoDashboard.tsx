import React, { useMemo, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  AlertTriangle,
  ChevronDown,
  ChevronRight,
  Clock,
  Download,
  Eye,
  Inbox,
  Search,
  ShieldAlert,
  Upload,
  X,
} from 'lucide-react';
import type {
  SavedSnapshot,
  TransientExtractionResult,
  TransientRecord,
} from '../types/warehouse';
import { formatPtBrNumber } from '../utils/excelParser';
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
} from '../utils/executiveExcelEngine';
import { getLocationColor } from '../utils/locationColors';
import { formatIsoDatePtBr, getSnapshotReportDateKey } from '../utils/snapshotStorage';
import {
  ACTIVE_TIME_ALERT_ORDER,
  TIME_ALERT_TIER_META,
  classifyCalendarDateTier,
  type ActiveTimeAlertTier,
  type TimeAlertTier,
} from '../utils/timeAlertTiers';

interface RecebimentoDashboardProps {
  extraction: TransientExtractionResult;
  activeSnapshot?: SavedSnapshot | null;
  readOnly?: boolean;
  onRequestUpload?: () => void;
}

interface SectorDateBreakdown {
  dateKey: string;
  dateLabel: string;
  dateSortValue: number;
  isCalendarDate: boolean;
  tier: TimeAlertTier;
  onHand: number;
  allocated: number;
  allocatable: number;
  rowCount: number;
}

interface SectorSummaryRow {
  code: string;
  color: string;
  onHand: number;
  allocated: number;
  allocatable: number;
  rowCount: number;
  shareOnHand: number;
  qty48h: number;
  qty7d: number;
  qtyOver7d: number;
  byDate: SectorDateBreakdown[];
}

interface TierBucketData {
  tier: ActiveTimeAlertTier;
  onHand: number;
  allocated: number;
  allocatable: number;
  rowCount: number;
  shareOnHand: number;
  sectors: {
    code: string;
    color: string;
    onHand: number;
    allocated: number;
    allocatable: number;
    rowCount: number;
    shareInTier: number;
    dates: SectorDateBreakdown[];
  }[];
}

function getRecordAllocated(rec: TransientRecord): number {
  return Number.isFinite(rec.allocatedQty) ? (rec.allocatedQty as number) : 0;
}

function getRecordAllocatable(rec: TransientRecord): number {
  if (Number.isFinite(rec.allocatableQty)) return rec.allocatableQty as number;
  const onHand = Number.isFinite(rec.quantity) ? rec.quantity : 0;
  return Math.max(0, onHand - getRecordAllocated(rec));
}

function formatPct(part: number, total: number): string {
  if (total <= 0) return '0,0%';
  return `${((part / total) * 100).toLocaleString('pt-BR', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  })}%`;
}

function getTierIcon(tier: ActiveTimeAlertTier) {
  if (tier === 'decision_48h') return Clock;
  if (tier === 'critical_7d') return AlertTriangle;
  return ShieldAlert;
}

export const RecebimentoDashboard: React.FC<RecebimentoDashboardProps> = ({
  extraction,
  activeSnapshot = null,
  readOnly = false,
  onRequestUpload,
}) => {
  const [selectedTier, setSelectedTier] = useState<'ALL' | ActiveTimeAlertTier>('ALL');
  const [modalTierKey, setModalTierKey] = useState<ActiveTimeAlertTier | null>(null);
  const [modalTierSearch, setModalTierSearch] = useState('');
  const [modalTierSectorFilter, setModalTierSectorFilter] = useState<string>('ALL');
  const [expandedModalSectors, setExpandedModalSectors] = useState<Record<string, boolean>>({});
  const [detailSectorCode, setDetailSectorCode] = useState<string | null>(null);
  const [tableSearch, setTableSearch] = useState('');

  const refMs = useMemo(() => Date.now(), [extraction]);

  // All valid non-negative records from extraction (already respects Date / Setor global filters)
  const baseRecords = useMemo(
    () => extraction.records.filter((r) => Number.isFinite(r.quantity) && r.quantity >= 0),
    [extraction.records]
  );

  // 3-tier PRAZOS breakdown (always calculated over all filtered records so the 3 cards stay interactive)
  const deadlineTiers = useMemo(() => {
    const emptyMap = () =>
      new Map<
        string,
        {
          code: string;
          onHand: number;
          allocated: number;
          allocatable: number;
          rowCount: number;
          dateMap: Map<string, SectorDateBreakdown>;
        }
      >();

    const rawBuckets: Record<
      ActiveTimeAlertTier,
      {
        onHand: number;
        allocated: number;
        allocatable: number;
        rowCount: number;
        sectorMap: ReturnType<typeof emptyMap>;
      }
    > = {
      decision_48h: { onHand: 0, allocated: 0, allocatable: 0, rowCount: 0, sectorMap: emptyMap() },
      critical_7d: { onHand: 0, allocated: 0, allocatable: 0, rowCount: 0, sectorMap: emptyMap() },
      adjustable_over_7d: {
        onHand: 0,
        allocated: 0,
        allocatable: 0,
        rowCount: 0,
        sectorMap: emptyMap(),
      },
    };

    let totalDatedOnHand = 0;

    for (const rec of baseRecords) {
      const tier = classifyCalendarDateTier(rec.dateKey, rec.isCalendarDate, refMs);
      if (tier === 'undated') continue;

      const onHand = rec.quantity;
      const allocated = getRecordAllocated(rec);
      const allocatable = getRecordAllocatable(rec);
      totalDatedOnHand += onHand;

      const bucket = rawBuckets[tier];
      bucket.onHand += onHand;
      bucket.allocated += allocated;
      bucket.allocatable += allocatable;
      bucket.rowCount += 1;

      const code = rec.normalizedCode || rec.rawPosition || 'SEM SETOR';
      let sec = bucket.sectorMap.get(code);
      if (!sec) {
        sec = {
          code,
          onHand: 0,
          allocated: 0,
          allocatable: 0,
          rowCount: 0,
          dateMap: new Map(),
        };
        bucket.sectorMap.set(code, sec);
      }
      sec.onHand += onHand;
      sec.allocated += allocated;
      sec.allocatable += allocatable;
      sec.rowCount += 1;

      const dKey = rec.dateKey || 'SEM_DATA';
      let dEntry = sec.dateMap.get(dKey);
      if (!dEntry) {
        dEntry = {
          dateKey: dKey,
          dateLabel: rec.dateLabel || 'Sem data',
          dateSortValue: rec.dateSortValue,
          isCalendarDate: rec.isCalendarDate,
          tier,
          onHand: 0,
          allocated: 0,
          allocatable: 0,
          rowCount: 0,
        };
        sec.dateMap.set(dKey, dEntry);
      }
      dEntry.onHand += onHand;
      dEntry.allocated += allocated;
      dEntry.allocatable += allocatable;
      dEntry.rowCount += 1;
    }

    const result: Record<ActiveTimeAlertTier, TierBucketData> = {} as Record<
      ActiveTimeAlertTier,
      TierBucketData
    >;

    for (const tier of ACTIVE_TIME_ALERT_ORDER) {
      const raw = rawBuckets[tier];
      const sectors = Array.from(raw.sectorMap.values())
        .sort((a, b) => b.onHand - a.onHand || a.code.localeCompare(b.code, 'pt-BR'))
        .map((s, idx) => ({
          code: s.code,
          color: getLocationColor(s.code, idx),
          onHand: s.onHand,
          allocated: s.allocated,
          allocatable: s.allocatable,
          rowCount: s.rowCount,
          shareInTier: raw.onHand > 0 ? (s.onHand / raw.onHand) * 100 : 0,
          dates: Array.from(s.dateMap.values()).sort(
            (a, b) => a.dateSortValue - b.dateSortValue
          ),
        }));

      result[tier] = {
        tier,
        onHand: raw.onHand,
        allocated: raw.allocated,
        allocatable: raw.allocatable,
        rowCount: raw.rowCount,
        shareOnHand: totalDatedOnHand > 0 ? (raw.onHand / totalDatedOnHand) * 100 : 0,
        sectors,
      };
    }

    return result;
  }, [baseRecords, refMs]);

  // Apply selectedTier filter to the main summary & sector table
  const visibleRecords = useMemo(() => {
    if (selectedTier === 'ALL') return baseRecords;
    return baseRecords.filter(
      (rec) => classifyCalendarDateTier(rec.dateKey, rec.isCalendarDate, refMs) === selectedTier
    );
  }, [baseRecords, selectedTier, refMs]);

  // Totals & Sector summary table
  const { totals, sectors } = useMemo(() => {
    let totalOnHand = 0;
    let totalAllocated = 0;
    let totalAllocatable = 0;

    const map = new Map<
      string,
      {
        code: string;
        onHand: number;
        allocated: number;
        allocatable: number;
        rowCount: number;
        qty48h: number;
        qty7d: number;
        qtyOver7d: number;
        dateMap: Map<string, SectorDateBreakdown>;
      }
    >();

    for (const rec of visibleRecords) {
      const onHand = rec.quantity;
      const allocated = getRecordAllocated(rec);
      const allocatable = getRecordAllocatable(rec);
      const tier = classifyCalendarDateTier(rec.dateKey, rec.isCalendarDate, refMs);

      totalOnHand += onHand;
      totalAllocated += allocated;
      totalAllocatable += allocatable;

      const code = rec.normalizedCode || rec.rawPosition || 'SEM SETOR';
      let sec = map.get(code);
      if (!sec) {
        sec = {
          code,
          onHand: 0,
          allocated: 0,
          allocatable: 0,
          rowCount: 0,
          qty48h: 0,
          qty7d: 0,
          qtyOver7d: 0,
          dateMap: new Map(),
        };
        map.set(code, sec);
      }

      sec.onHand += onHand;
      sec.allocated += allocated;
      sec.allocatable += allocatable;
      sec.rowCount += 1;
      if (tier === 'decision_48h') sec.qty48h += onHand;
      else if (tier === 'critical_7d') sec.qty7d += onHand;
      else if (tier === 'adjustable_over_7d') sec.qtyOver7d += onHand;

      const dKey = rec.dateKey || 'SEM_DATA';
      let dEntry = sec.dateMap.get(dKey);
      if (!dEntry) {
        dEntry = {
          dateKey: dKey,
          dateLabel: rec.dateLabel || 'Sem data',
          dateSortValue: rec.dateSortValue,
          isCalendarDate: rec.isCalendarDate,
          tier,
          onHand: 0,
          allocated: 0,
          allocatable: 0,
          rowCount: 0,
        };
        sec.dateMap.set(dKey, dEntry);
      }
      dEntry.onHand += onHand;
      dEntry.allocated += allocated;
      dEntry.allocatable += allocatable;
      dEntry.rowCount += 1;
    }

    const sectorRows: SectorSummaryRow[] = Array.from(map.values())
      .sort((a, b) => b.onHand - a.onHand || a.code.localeCompare(b.code, 'pt-BR'))
      .map((s, idx) => ({
        code: s.code,
        color: getLocationColor(s.code, idx),
        onHand: s.onHand,
        allocated: s.allocated,
        allocatable: s.allocatable,
        rowCount: s.rowCount,
        shareOnHand: totalOnHand > 0 ? (s.onHand / totalOnHand) * 100 : 0,
        qty48h: s.qty48h,
        qty7d: s.qty7d,
        qtyOver7d: s.qtyOver7d,
        byDate: Array.from(s.dateMap.values()).sort(
          (a, b) => a.dateSortValue - b.dateSortValue
        ),
      }));

    return {
      totals: {
        onHand: totalOnHand,
        allocated: totalAllocated,
        allocatable: totalAllocatable,
        rowCount: visibleRecords.length,
        sectorCount: sectorRows.length,
      },
      sectors: sectorRows,
    };
  }, [visibleRecords, refMs]);

  const filteredTableSectors = useMemo(() => {
    const q = tableSearch.trim().toLowerCase();
    if (!q) return sectors;
    return sectors.filter((s) => s.code.toLowerCase().includes(q));
  }, [sectors, tableSearch]);

  const detailSector = useMemo(
    () => (detailSectorCode ? sectors.find((s) => s.code === detailSectorCode) || null : null),
    [sectors, detailSectorCode]
  );

  const reportDateLabel = useMemo(() => {
    if (!activeSnapshot) return null;
    const iso = getSnapshotReportDateKey(activeSnapshot);
    return iso ? formatIsoDatePtBr(iso) : null;
  }, [activeSnapshot]);

  const activeTierModalData = modalTierKey ? deadlineTiers[modalTierKey] : null;
  const activeTierMeta = modalTierKey ? TIME_ALERT_TIER_META[modalTierKey] : null;

  const filteredModalSectors = useMemo(() => {
    if (!activeTierModalData) return [];
    const q = modalTierSearch.trim().toLowerCase();
    return activeTierModalData.sectors
      .filter((s) => modalTierSectorFilter === 'ALL' || s.code === modalTierSectorFilter)
      .map((s) => {
        if (!q) return s;
        if (s.code.toLowerCase().includes(q)) return s;
        const matchedDates = s.dates.filter((d) => d.dateLabel.toLowerCase().includes(q));
        if (matchedDates.length === 0) return null;
        return {
          ...s,
          dates: matchedDates,
          onHand: matchedDates.reduce((sum, d) => sum + d.onHand, 0),
          allocated: matchedDates.reduce((sum, d) => sum + d.allocated, 0),
          allocatable: matchedDates.reduce((sum, d) => sum + d.allocatable, 0),
        };
      })
      .filter((x): x is NonNullable<typeof x> => Boolean(x));
  }, [activeTierModalData, modalTierSearch, modalTierSectorFilter]);

  const handleExportTierExcel = async (tierData: TierBucketData) => {
    const meta = TIME_ALERT_TIER_META[tierData.tier];
    const workbook = await createExecutiveWorkbook();
    const generatedAt = formatPtBrTimestamp(new Date());
    const accentHex =
      tierData.tier === 'decision_48h'
        ? '10B981'
        : tierData.tier === 'critical_7d'
          ? 'F59E0B'
          : 'F43F5E';

    const rows: (string | number)[][] = [];
    let sumOnHand = 0;
    let sumAllocated = 0;
    let sumAllocatable = 0;
    for (const sec of filteredModalSectors) {
      for (const d of sec.dates) {
        sumOnHand += d.onHand;
        sumAllocated += d.allocated;
        sumAllocatable += d.allocatable;
        rows.push([
          meta.badgeLabel,
          sec.code,
          d.dateLabel,
          d.onHand,
          d.allocated,
          d.allocatable,
          d.rowCount,
        ]);
      }
    }

    const ws = addExecutiveWorksheet(workbook, 'Prazo Recebimento', {
      freezeRow: 7,
      showGridLines: false,
    });
    applyExecutiveBanner(
      ws,
      7,
      `RECEBIMENTO · ${meta.title.toUpperCase()}`,
      `Gerado em ${generatedAt}  |  ${filteredModalSectors.length} setores · ${rows.length} registros`,
      accentHex
    );
    let nextRow = applyExecutiveKpiStrip(
      ws,
      4,
      [
        { label: 'ON HAND (COL. L)', value: sumOnHand, numFmt: '#,##0', colSpan: 2 },
        { label: 'ALLOCATED (COL. M)', value: sumAllocated, numFmt: '#,##0', colSpan: 2 },
        { label: 'QTY ALOCÁVEL (COL. N)', value: sumAllocatable, numFmt: '#,##0', colSpan: 2 },
        { label: 'SETORES', value: filteredModalSectors.length, numFmt: '#,##0' },
      ],
      accentHex
    );
    nextRow = applyExecutiveSectionTitle(ws, nextRow, 7, 'DETALHAMENTO POR SETOR E DATA');
    addExecutiveTable(ws, {
      tableName: 'Tabela_Recebimento_Prazo',
      startRow: nextRow,
      columns: [
        { name: 'Faixa de Prazo', kind: 'status', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 28 },
        { name: 'Setor', kind: 'bold', minWidth: 18 },
        { name: 'Data', kind: 'center', minWidth: 13 },
        { name: 'On Hand (Col. L)', kind: 'boldNumber', totals: 'sum', minWidth: 16 },
        { name: 'Allocated (Col. M)', kind: 'number', totals: 'sum', minWidth: 16 },
        { name: 'QTY Alocável (Col. N)', kind: 'boldNumber', totals: 'sum', minWidth: 18 },
        { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 10 },
      ],
      rows,
    });
    await downloadExecutiveWorkbook(workbook, `recebimento_${tierData.tier}.xlsx`);
  };

  const handleExportSectorExcel = async (sec: SectorSummaryRow) => {
    const workbook = await createExecutiveWorkbook();
    const generatedAt = formatPtBrTimestamp(new Date());
    const rows: (string | number)[][] = sec.byDate.map((d) => [
      sec.code,
      d.dateLabel,
      TIME_ALERT_TIER_META[d.tier]?.title || 'SEM DATA',
      d.onHand,
      d.allocated,
      d.allocatable,
      d.rowCount,
    ]);

    const ws = addExecutiveWorksheet(workbook, sec.code.slice(0, 31), {
      freezeRow: 7,
      showGridLines: false,
    });
    applyExecutiveBanner(
      ws,
      7,
      `RECEBIMENTO · SETOR ${sec.code.toUpperCase()}`,
      `Gerado em ${generatedAt}  |  ${sec.byDate.length} datas · ${sec.rowCount.toLocaleString('pt-BR')} linhas`,
      '38BDF8'
    );
    let nextRow = applyExecutiveKpiStrip(
      ws,
      4,
      [
        { label: 'ON HAND (COL. L)', value: sec.onHand, numFmt: '#,##0', colSpan: 2 },
        { label: 'ALLOCATED (COL. M)', value: sec.allocated, numFmt: '#,##0', colSpan: 2 },
        { label: 'QTY ALOCÁVEL (COL. N)', value: sec.allocatable, numFmt: '#,##0', colSpan: 2 },
        { label: 'LINHAS', value: sec.rowCount, numFmt: '#,##0' },
      ],
      '38BDF8'
    );
    nextRow = applyExecutiveSectionTitle(ws, nextRow, 7, 'SALDOS POR DATA E PRAZO');
    addExecutiveTable(ws, {
      tableName: 'Tabela_Recebimento_Setor',
      startRow: nextRow,
      columns: [
        { name: 'Setor', kind: 'bold', totals: 'label', totalsLabel: 'TOTAL GERAL', minWidth: 18 },
        { name: 'Data', kind: 'center', minWidth: 13 },
        { name: 'Prazo', kind: 'status', minWidth: 22 },
        { name: 'On Hand (Col. L)', kind: 'boldNumber', totals: 'sum', minWidth: 16 },
        { name: 'Allocated (Col. M)', kind: 'number', totals: 'sum', minWidth: 16 },
        { name: 'QTY Alocável (Col. N)', kind: 'boldNumber', totals: 'sum', minWidth: 18 },
        { name: 'Linhas', kind: 'number', totals: 'sum', minWidth: 10 },
      ],
      rows,
    });
    await downloadExecutiveWorkbook(
      workbook,
      `recebimento_${sanitizeExcelFileSlug(sec.code).toLowerCase()}.xlsx`
    );
  };

  return (
    <div className="space-y-6">
      {/* 1. Executive Hero Summary — On Hand (L) · Allocated (M) · QTY Alocável (N) */}
      <section className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/70 p-6 backdrop-blur-md">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.06] pb-4">
          <div className="flex items-center gap-2.5">
            <div className="flex h-8 w-8 items-center justify-center rounded-xl border border-cyan-400/25 bg-cyan-500/10 text-cyan-300">
              <Inbox className="h-4 w-4" />
            </div>
            <div>
              <h2 className="font-mono text-xs font-bold tracking-wider text-white">
                RECEBIMENTO · SALDOS POR SETOR
              </h2>
              <p className="mt-0.5 text-[11px] text-slate-400">
                Coluna C (Setor) · Colunas L (On Hand), M (Allocated) e N (QTY Alocável) · Prazo pela Coluna S
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {reportDateLabel && (
              <span className="inline-flex items-center rounded-full border border-white/10 bg-white/[0.04] px-3 py-1 font-mono text-[10.5px] font-medium text-slate-300">
                Relatório: {reportDateLabel}
              </span>
            )}
            {selectedTier !== 'ALL' && (
              <button
                type="button"
                onClick={() => setSelectedTier('ALL')}
                className="inline-flex items-center gap-1.5 rounded-full border border-amber-400/40 bg-amber-500/15 px-3 py-1 font-mono text-[10.5px] font-semibold text-amber-200 transition-colors hover:bg-amber-500/25"
              >
                <span>Prazo: {TIME_ALERT_TIER_META[selectedTier].title}</span>
                <X className="h-3 w-3" />
              </button>
            )}
          </div>
        </div>

        <div className="mt-5 grid grid-cols-1 gap-4 sm:grid-cols-3">
          {/* On Hand (Col. L) */}
          <div className="rounded-xl border border-white/[0.07] bg-[#0B0D11]/70 p-4">
            <div className="flex items-center justify-between gap-2">
              <span className="font-mono text-[10.5px] font-semibold tracking-wider text-slate-400">
                ON HAND
              </span>
              <span className="rounded-md border border-white/10 bg-white/[0.04] px-1.5 py-0.5 font-mono text-[10px] text-slate-400">
                COL. L
              </span>
            </div>
            <div className="mt-2 font-mono text-3xl font-bold tracking-tight text-white tabular-nums">
              {formatPtBrNumber(totals.onHand)}
            </div>
            <div className="mt-1.5 flex items-center justify-between text-[11px] text-slate-400">
              <span>{totals.sectorCount} setores ativos</span>
              <span className="font-mono text-slate-500">{formatPtBrNumber(totals.rowCount)} linhas</span>
            </div>
          </div>

          {/* Allocated (Col. M) */}
          <div className="rounded-xl border border-amber-500/20 bg-amber-500/[0.04] p-4">
            <div className="flex items-center justify-between gap-2">
              <span className="font-mono text-[10.5px] font-semibold tracking-wider text-amber-300/90">
                ALLOCATED
              </span>
              <span className="rounded-md border border-amber-400/25 bg-amber-500/10 px-1.5 py-0.5 font-mono text-[10px] text-amber-300">
                COL. M
              </span>
            </div>
            <div className="mt-2 font-mono text-3xl font-bold tracking-tight text-amber-200 tabular-nums">
              {formatPtBrNumber(totals.allocated)}
            </div>
            <div className="mt-1.5 flex items-center justify-between text-[11px] text-slate-400">
              <span>Alocado do total</span>
              <span className="font-mono font-semibold text-amber-300">
                {formatPct(totals.allocated, totals.onHand)}
              </span>
            </div>
          </div>

          {/* QTY Alocável (Col. N) */}
          <div className="rounded-xl border border-emerald-500/20 bg-emerald-500/[0.04] p-4">
            <div className="flex items-center justify-between gap-2">
              <span className="font-mono text-[10.5px] font-semibold tracking-wider text-emerald-300/90">
                QTY ALOCÁVEL
              </span>
              <span className="rounded-md border border-emerald-400/25 bg-emerald-500/10 px-1.5 py-0.5 font-mono text-[10px] text-emerald-300">
                COL. N
              </span>
            </div>
            <div className="mt-2 font-mono text-3xl font-bold tracking-tight text-emerald-200 tabular-nums">
              {formatPtBrNumber(totals.allocatable)}
            </div>
            <div className="mt-1.5 flex items-center justify-between text-[11px] text-slate-400">
              <span>Disponível p/ alocação</span>
              <span className="font-mono font-semibold text-emerald-300">
                {formatPct(totals.allocatable, totals.onHand)}
              </span>
            </div>
          </div>
        </div>
      </section>

      {/* 2. PRAZOS — Alertas 48h, Até 1 Semana e Acima de 1 Semana */}
      <section className="space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2 px-1">
          <div className="flex items-center gap-2">
            <Clock className="h-3.5 w-3.5 text-slate-400" />
            <h3 className="font-mono text-[11px] font-bold tracking-wider text-slate-300">
              ALERTAS DE PRAZO (COLUNA S)
            </h3>
          </div>
          <span className="text-[11px] text-slate-500">
            Clique em um alerta para abrir o detalhamento por setor e data
          </span>
        </div>

        <div className="grid grid-cols-1 gap-4 md:grid-cols-3">
          {ACTIVE_TIME_ALERT_ORDER.map((tierKey, idx) => {
            const meta = TIME_ALERT_TIER_META[tierKey];
            const bucket = deadlineTiers[tierKey];
            const Icon = getTierIcon(tierKey);
            const isSelected = selectedTier === tierKey;

            return (
              <button
                key={tierKey}
                type="button"
                onClick={() => {
                  setModalTierKey(tierKey);
                  setModalTierSearch('');
                  setModalTierSectorFilter('ALL');
                  setExpandedModalSectors({});
                }}
                style={{ '--beam-delay': `${idx * -1.8}s` } as React.CSSProperties}
                className={`glow-card group rounded-2xl border p-5 text-left backdrop-blur-md transition-all ${
                  isSelected
                    ? meta.activeBorderClass
                    : `${meta.borderClass} ${meta.bgClass}`
                }`}
              >
                <div className="flex items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <Icon className={`h-4 w-4 shrink-0 ${meta.textClass}`} />
                    <span className={`font-mono text-xs font-bold tracking-wider ${meta.textClass}`}>
                      {meta.title}
                    </span>
                  </div>
                  <span className="font-mono text-[10px] font-semibold tracking-wider text-slate-400">
                    {bucket.shareOnHand.toLocaleString('pt-BR', {
                      minimumFractionDigits: 1,
                      maximumFractionDigits: 1,
                    })}
                    %
                  </span>
                </div>

                <div className="mt-1 font-mono text-[10px] tracking-wider text-slate-500">
                  {meta.tag}
                </div>

                <div className="mt-3 flex items-baseline justify-between gap-2">
                  <span className="font-mono text-2xl font-bold text-white tabular-nums">
                    {formatPtBrNumber(bucket.onHand)}
                  </span>
                  <span className="font-mono text-[10px] text-slate-400">
                    On Hand
                  </span>
                </div>

                <div className="mt-3 grid grid-cols-2 gap-2 border-t border-white/[0.06] pt-3">
                  <div>
                    <div className="font-mono text-[9.5px] uppercase tracking-wider text-slate-500">
                      Allocated
                    </div>
                    <div className="mt-0.5 font-mono text-xs font-semibold text-amber-200 tabular-nums">
                      {formatPtBrNumber(bucket.allocated)}
                    </div>
                  </div>
                  <div>
                    <div className="font-mono text-[9.5px] uppercase tracking-wider text-slate-500">
                      QTY Alocável
                    </div>
                    <div className="mt-0.5 font-mono text-xs font-semibold text-emerald-300 tabular-nums">
                      {formatPtBrNumber(bucket.allocatable)}
                    </div>
                  </div>
                </div>

                <div className="mt-3 flex items-center justify-between text-[11px] text-slate-400">
                  <span>
                    {bucket.sectors.length}{' '}
                    {bucket.sectors.length === 1 ? 'setor' : 'setores'}
                  </span>
                  <span className="inline-flex items-center gap-1 font-mono text-[10px] text-slate-400 transition-colors group-hover:text-white">
                    <Eye className="h-3 w-3" />
                    Detalhar
                  </span>
                </div>
              </button>
            );
          })}
        </div>
      </section>

      {/* 3. Visão por Setor — Tabela Limpa (On Hand, Allocated, QTY Alocável) */}
      <section className="glow-card overflow-hidden rounded-2xl border border-white/[0.08] bg-[#101217]/70 backdrop-blur-md">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.07] px-6 py-4">
          <div>
            <h3 className="font-mono text-xs font-bold tracking-wider text-white">
              QUANTIDADE POR SETOR
            </h3>
            <p className="mt-0.5 text-[11px] text-slate-400">
              Clique em qualquer setor para visualizar o saldo por data (Coluna S)
            </p>
          </div>

          <div className="relative w-full sm:w-64">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
            <input
              type="text"
              value={tableSearch}
              onChange={(e) => setTableSearch(e.target.value)}
              placeholder="Buscar setor..."
              aria-label="Buscar setor no recebimento"
              className="w-full rounded-full border border-white/10 bg-[#0B0D11]/80 py-1.5 pl-8 pr-3 text-xs text-slate-200 placeholder:text-slate-500 focus:border-cyan-400/50 focus:outline-none"
            />
          </div>
        </div>

        {sectors.length === 0 ? (
          <div className="px-6 py-12 text-center">
            <p className="text-sm font-medium text-slate-300">
              Nenhum setor do Recebimento encontrado para os filtros atuais.
            </p>
            <p className="mt-1.5 text-xs text-slate-500">
              Setores monitorados na Coluna C: NUMEROS (1–1000), AJUSTEREC, AJUSTESTR, CQ, DEVO, HIGHTIMEPICK, HIGHTIMEREIT, IMPAJUSTE, IMPORTED, IMPPREARM, MESAPROC, PREARM e STRC.
            </p>
            {!readOnly && onRequestUpload && (
              <button
                type="button"
                onClick={onRequestUpload}
                className="mt-4 inline-flex items-center gap-2 rounded-full border border-white/15 bg-white/[0.06] px-4 py-2 font-mono text-[11px] font-medium text-white hover:bg-white/[0.12]"
              >
                <Upload className="h-3.5 w-3.5" />
                Anexar outra planilha
              </button>
            )}
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full min-w-[740px] border-collapse text-left">
              <thead>
                <tr className="border-b border-white/[0.07] bg-white/[0.02] font-mono text-[10.5px] font-semibold uppercase tracking-wider text-slate-400">
                  <th className="px-6 py-3.5">Setor (Col. C)</th>
                  <th className="px-4 py-3.5 text-right">On Hand (L)</th>
                  <th className="px-4 py-3.5 text-right">Allocated (M)</th>
                  <th className="px-4 py-3.5 text-right">QTY Alocável (N)</th>
                  <th className="px-4 py-3.5 text-right">Participação</th>
                  <th className="px-6 py-3.5 text-right">Prazos (48h · 1 Sem · &gt;1 Sem)</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-white/[0.05] text-sm">
                {filteredTableSectors.map((sec) => (
                  <tr
                    key={sec.code}
                    onClick={() => setDetailSectorCode(sec.code)}
                    className="cursor-pointer transition-colors hover:bg-white/[0.04]"
                  >
                    <td className="px-6 py-3.5">
                      <div className="flex items-center gap-2.5">
                        <span
                          className="h-2.5 w-2.5 shrink-0 rounded-full"
                          style={{ backgroundColor: sec.color }}
                        />
                        <span className="font-mono text-xs font-bold tracking-wide text-white">
                          {sec.code}
                        </span>
                      </div>
                    </td>
                    <td className="px-4 py-3.5 text-right font-mono text-sm font-bold text-white tabular-nums">
                      {formatPtBrNumber(sec.onHand)}
                    </td>
                    <td className="px-4 py-3.5 text-right font-mono text-sm font-medium text-amber-200 tabular-nums">
                      {formatPtBrNumber(sec.allocated)}
                    </td>
                    <td className="px-4 py-3.5 text-right font-mono text-sm font-semibold text-emerald-300 tabular-nums">
                      {formatPtBrNumber(sec.allocatable)}
                    </td>
                    <td className="px-4 py-3.5 text-right">
                      <div className="inline-flex items-center justify-end gap-2.5">
                        <div className="hidden h-1.5 w-20 overflow-hidden rounded-full bg-white/[0.07] sm:block">
                          <div
                            className="h-full rounded-full"
                            style={{
                              width: `${Math.min(100, Math.max(2, sec.shareOnHand))}%`,
                              backgroundColor: sec.color,
                            }}
                          />
                        </div>
                        <span className="w-12 text-right font-mono text-xs text-slate-300 tabular-nums">
                          {sec.shareOnHand.toLocaleString('pt-BR', {
                            minimumFractionDigits: 1,
                            maximumFractionDigits: 1,
                          })}
                          %
                        </span>
                      </div>
                    </td>
                    <td className="px-6 py-3.5 text-right">
                      <div className="inline-flex flex-wrap items-center justify-end gap-1.5 font-mono text-[10.5px] tabular-nums">
                        {sec.qty48h > 0 && (
                          <span
                            title="Até 48h"
                            className="rounded border border-amber-500/25 bg-amber-500/10 px-1.5 py-0.5 text-amber-300"
                          >
                            {formatPtBrNumber(sec.qty48h)}
                          </span>
                        )}
                        {sec.qty7d > 0 && (
                          <span
                            title="Até 1 Semana"
                            className="rounded border border-orange-500/25 bg-orange-500/10 px-1.5 py-0.5 text-orange-300"
                          >
                            {formatPtBrNumber(sec.qty7d)}
                          </span>
                        )}
                        {sec.qtyOver7d > 0 && (
                          <span
                            title="Acima de 1 Semana"
                            className="rounded border border-red-500/30 bg-red-500/12 px-1.5 py-0.5 font-semibold text-red-300"
                          >
                            {formatPtBrNumber(sec.qtyOver7d)}
                          </span>
                        )}
                        {sec.qty48h === 0 && sec.qty7d === 0 && sec.qtyOver7d === 0 && (
                          <span className="text-slate-600">—</span>
                        )}
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="border-t border-white/[0.12] bg-white/[0.03] font-mono text-xs font-bold">
                  <td className="px-6 py-4 text-slate-200">
                    TOTAL GERAL ({filteredTableSectors.length}{' '}
                    {filteredTableSectors.length === 1 ? 'setor' : 'setores'})
                  </td>
                  <td className="px-4 py-4 text-right text-sm text-white tabular-nums">
                    {formatPtBrNumber(
                      filteredTableSectors.reduce((s, r) => s + r.onHand, 0)
                    )}
                  </td>
                  <td className="px-4 py-4 text-right text-sm text-amber-200 tabular-nums">
                    {formatPtBrNumber(
                      filteredTableSectors.reduce((s, r) => s + r.allocated, 0)
                    )}
                  </td>
                  <td className="px-4 py-4 text-right text-sm text-emerald-300 tabular-nums">
                    {formatPtBrNumber(
                      filteredTableSectors.reduce((s, r) => s + r.allocatable, 0)
                    )}
                  </td>
                  <td className="px-4 py-4 text-right text-slate-300 tabular-nums">
                    {filteredTableSectors.length === sectors.length
                      ? '100,0%'
                      : formatPct(
                          filteredTableSectors.reduce((s, r) => s + r.onHand, 0),
                          totals.onHand
                        )}
                  </td>
                  <td className="px-6 py-4 text-right text-[10.5px] font-normal text-slate-400">
                    {formatPtBrNumber(
                      filteredTableSectors.reduce((s, r) => s + r.rowCount, 0)
                    )}{' '}
                    linhas
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </section>

      {/* Modal 1: Detalhamento do Alerta de Prazo */}
      {activeTierModalData &&
        activeTierMeta &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4 backdrop-blur-sm"
            onClick={() => setModalTierKey(null)}
          >
            <div
              className="flex max-h-[88vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl border border-white/[0.12] bg-[#0D1016] shadow-2xl"
              onClick={(e) => e.stopPropagation()}
            >
              {/* Modal Header */}
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.08] px-6 py-4">
                <div className="flex items-center gap-3">
                  <div className={`rounded-xl border p-2 ${activeTierMeta.borderClass}`}>
                    {React.createElement(getTierIcon(activeTierModalData.tier), {
                      className: `h-4 w-4 ${activeTierMeta.textClass}`,
                    })}
                  </div>
                  <div>
                    <h3 className={`font-mono text-sm font-bold tracking-wider ${activeTierMeta.textClass}`}>
                      {activeTierMeta.badgeLabel}
                    </h3>
                    <p className="text-xs text-slate-400">
                      {activeTierModalData.sectors.length}{' '}
                      {activeTierModalData.sectors.length === 1 ? 'setor' : 'setores'} ·{' '}
                      {formatPtBrNumber(activeTierModalData.rowCount)} linhas
                    </p>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
                    <input
                      type="text"
                      value={modalTierSearch}
                      onChange={(e) => setModalTierSearch(e.target.value)}
                      placeholder="Buscar setor ou data..."
                      className="w-48 rounded-lg border border-white/10 bg-[#090B10] py-1.5 pl-8 pr-3 text-xs text-slate-200 placeholder:text-slate-500 focus:border-white/25 focus:outline-none"
                    />
                  </div>
                  <button
                    type="button"
                    onClick={() => handleExportTierExcel(activeTierModalData)}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-white/15 bg-white/[0.05] px-3 py-1.5 text-xs font-medium text-slate-200 transition-colors hover:bg-white/[0.1]"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Exportar Excel
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setSelectedTier((prev) =>
                        prev === activeTierModalData.tier ? 'ALL' : activeTierModalData.tier
                      );
                      setModalTierKey(null);
                    }}
                    className="rounded-lg border border-white/15 bg-white/[0.05] px-3 py-1.5 text-xs font-medium text-slate-200 transition-colors hover:bg-white/[0.1]"
                  >
                    {selectedTier === activeTierModalData.tier
                      ? 'Remover filtro do painel'
                      : 'Filtrar painel por este prazo'}
                  </button>
                  <button
                    type="button"
                    onClick={() => setModalTierKey(null)}
                    className="inline-flex items-center gap-1 rounded-lg border border-white/15 bg-white/[0.05] px-3 py-1.5 text-xs font-medium text-slate-300 hover:bg-white/[0.1] hover:text-white"
                  >
                    <X className="h-3.5 w-3.5" />
                    Fechar
                  </button>
                </div>
              </div>

              {/* Modal KPI Strip */}
              <div className="grid grid-cols-2 gap-4 border-b border-white/[0.07] bg-white/[0.02] px-6 py-4 sm:grid-cols-4">
                <div>
                  <div className="text-[11px] text-slate-400">On Hand (Col. L)</div>
                  <div className="mt-1 font-mono text-xl font-bold text-white tabular-nums">
                    {formatPtBrNumber(activeTierModalData.onHand)}
                  </div>
                </div>
                <div>
                  <div className="text-[11px] text-slate-400">Allocated (Col. M)</div>
                  <div className="mt-1 font-mono text-xl font-bold text-amber-200 tabular-nums">
                    {formatPtBrNumber(activeTierModalData.allocated)}
                  </div>
                </div>
                <div>
                  <div className="text-[11px] text-slate-400">QTY Alocável (Col. N)</div>
                  <div className="mt-1 font-mono text-xl font-bold text-emerald-300 tabular-nums">
                    {formatPtBrNumber(activeTierModalData.allocatable)}
                  </div>
                </div>
                <div>
                  <div className="text-[11px] text-slate-400">Participação no total</div>
                  <div className={`mt-1 font-mono text-xl font-bold tabular-nums ${activeTierMeta.textClass}`}>
                    {activeTierModalData.shareOnHand.toLocaleString('pt-BR', {
                      minimumFractionDigits: 1,
                      maximumFractionDigits: 1,
                    })}
                    %
                  </div>
                </div>
              </div>

              {/* Sector Filter Chips */}
              {activeTierModalData.sectors.length > 1 && (
                <div className="flex flex-wrap items-center gap-1.5 border-b border-white/[0.07] px-6 py-3">
                  <button
                    type="button"
                    onClick={() => setModalTierSectorFilter('ALL')}
                    className={`rounded-lg border px-2.5 py-1 font-mono text-[10.5px] transition-colors ${
                      modalTierSectorFilter === 'ALL'
                        ? 'border-white/30 bg-white/15 font-semibold text-white'
                        : 'border-white/10 bg-white/[0.03] text-slate-400 hover:text-white'
                    }`}
                  >
                    TODOS ({activeTierModalData.sectors.length})
                  </button>
                  {activeTierModalData.sectors.map((sec) => (
                    <button
                      key={sec.code}
                      type="button"
                      onClick={() =>
                        setModalTierSectorFilter((prev) => (prev === sec.code ? 'ALL' : sec.code))
                      }
                      className={`inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1 font-mono text-[10.5px] transition-colors ${
                        modalTierSectorFilter === sec.code
                          ? 'border-white/30 bg-white/15 font-semibold text-white'
                          : 'border-white/10 bg-white/[0.03] text-slate-300 hover:border-white/20 hover:text-white'
                      }`}
                    >
                      <span
                        className="h-2 w-2 rounded-full"
                        style={{ backgroundColor: sec.color }}
                      />
                      <span>{sec.code}</span>
                      <span className="text-slate-400">{formatPtBrNumber(sec.onHand)}</span>
                    </button>
                  ))}
                </div>
              )}

              {/* Modal Table */}
              <div className="flex-1 overflow-y-auto px-6 py-4">
                {filteredModalSectors.length === 0 ? (
                  <p className="py-8 text-center text-xs text-slate-400">
                    Nenhum registro encontrado neste prazo.
                  </p>
                ) : (
                  <table className="w-full border-collapse text-left">
                    <thead>
                      <tr className="border-b border-white/[0.08] font-mono text-[10.5px] uppercase tracking-wider text-slate-400">
                        <th className="py-2.5 pr-4">Setor / Data</th>
                        <th className="px-3 py-2.5 text-right">On Hand (L)</th>
                        <th className="px-3 py-2.5 text-right">Allocated (M)</th>
                        <th className="px-3 py-2.5 text-right">QTY Alocável (N)</th>
                        <th className="py-2.5 pl-3 text-right">Linhas</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-white/[0.05] text-xs">
                      {filteredModalSectors.map((sec) => {
                        const isExpanded =
                          expandedModalSectors[sec.code] ??
                          (filteredModalSectors.length <= 3 || modalTierSectorFilter === sec.code);
                        return (
                          <React.Fragment key={sec.code}>
                            <tr
                              onClick={() =>
                                setExpandedModalSectors((prev) => ({
                                  ...prev,
                                  [sec.code]: !isExpanded,
                                }))
                              }
                              className="cursor-pointer bg-white/[0.025] transition-colors hover:bg-white/[0.05]"
                            >
                              <td className="py-3 pr-4">
                                <div className="flex items-center gap-2">
                                  {isExpanded ? (
                                    <ChevronDown className="h-3.5 w-3.5 text-slate-400" />
                                  ) : (
                                    <ChevronRight className="h-3.5 w-3.5 text-slate-400" />
                                  )}
                                  <span
                                    className="h-2.5 w-2.5 rounded-full"
                                    style={{ backgroundColor: sec.color }}
                                  />
                                  <span className="font-mono font-bold text-white">
                                    {sec.code}
                                  </span>
                                  <span className="text-[11px] text-slate-500">
                                    ({sec.dates.length}{' '}
                                    {sec.dates.length === 1 ? 'data' : 'datas'})
                                  </span>
                                </div>
                              </td>
                              <td className="px-3 py-3 text-right font-mono font-bold text-white tabular-nums">
                                {formatPtBrNumber(sec.onHand)}
                              </td>
                              <td className="px-3 py-3 text-right font-mono font-semibold text-amber-200 tabular-nums">
                                {formatPtBrNumber(sec.allocated)}
                              </td>
                              <td className="px-3 py-3 text-right font-mono font-semibold text-emerald-300 tabular-nums">
                                {formatPtBrNumber(sec.allocatable)}
                              </td>
                              <td className="py-3 pl-3 text-right font-mono text-slate-400 tabular-nums">
                                {formatPtBrNumber(sec.rowCount)}
                              </td>
                            </tr>
                            {isExpanded &&
                              sec.dates.map((d) => (
                                <tr
                                  key={`${sec.code}_${d.dateKey}`}
                                  className="hover:bg-white/[0.02]"
                                >
                                  <td className="py-2 pl-10 pr-4 font-mono text-slate-300">
                                    {d.dateLabel}
                                  </td>
                                  <td className="px-3 py-2 text-right font-mono text-slate-200 tabular-nums">
                                    {formatPtBrNumber(d.onHand)}
                                  </td>
                                  <td className="px-3 py-2 text-right font-mono text-amber-200/85 tabular-nums">
                                    {formatPtBrNumber(d.allocated)}
                                  </td>
                                  <td className="px-3 py-2 text-right font-mono text-emerald-300/90 tabular-nums">
                                    {formatPtBrNumber(d.allocatable)}
                                  </td>
                                  <td className="py-2 pl-3 text-right font-mono text-slate-500 tabular-nums">
                                    {formatPtBrNumber(d.rowCount)}
                                  </td>
                                </tr>
                              ))}
                          </React.Fragment>
                        );
                      })}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
          </div>,
          document.body
        )}

      {/* Modal 2: Detalhamento por Setor */}
      {detailSector &&
        typeof document !== 'undefined' &&
        createPortal(
          <div
            className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4 backdrop-blur-sm"
            onClick={() => setDetailSectorCode(null)}
          >
            <div
              className="flex max-h-[85vh] w-full max-w-3xl flex-col overflow-hidden rounded-2xl border border-white/[0.12] bg-[#0D1016] shadow-2xl"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.08] px-6 py-4">
                <div className="flex items-center gap-2.5">
                  <span
                    className="h-3 w-3 rounded-full"
                    style={{ backgroundColor: detailSector.color }}
                  />
                  <div>
                    <h3 className="font-mono text-sm font-bold tracking-wider text-white">
                      SETOR {detailSector.code}
                    </h3>
                    <p className="text-xs text-slate-400">
                      {detailSector.byDate.length}{' '}
                      {detailSector.byDate.length === 1 ? 'data' : 'datas'} ·{' '}
                      {formatPtBrNumber(detailSector.rowCount)} linhas
                    </p>
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => handleExportSectorExcel(detailSector)}
                    className="inline-flex items-center gap-1.5 rounded-lg border border-white/15 bg-white/[0.05] px-3 py-1.5 text-xs font-medium text-slate-200 hover:bg-white/[0.1]"
                  >
                    <Download className="h-3.5 w-3.5" />
                    Exportar Excel
                  </button>
                  <button
                    type="button"
                    onClick={() => setDetailSectorCode(null)}
                    className="inline-flex items-center gap-1 rounded-lg border border-white/15 bg-white/[0.05] px-3 py-1.5 text-xs font-medium text-slate-300 hover:bg-white/[0.1] hover:text-white"
                  >
                    <X className="h-3.5 w-3.5" />
                    Fechar
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-3 gap-4 border-b border-white/[0.07] bg-white/[0.02] px-6 py-4">
                <div>
                  <div className="text-[11px] text-slate-400">On Hand (L)</div>
                  <div className="mt-1 font-mono text-xl font-bold text-white tabular-nums">
                    {formatPtBrNumber(detailSector.onHand)}
                  </div>
                </div>
                <div>
                  <div className="text-[11px] text-slate-400">Allocated (M)</div>
                  <div className="mt-1 font-mono text-xl font-bold text-amber-200 tabular-nums">
                    {formatPtBrNumber(detailSector.allocated)}
                  </div>
                </div>
                <div>
                  <div className="text-[11px] text-slate-400">QTY Alocável (N)</div>
                  <div className="mt-1 font-mono text-xl font-bold text-emerald-300 tabular-nums">
                    {formatPtBrNumber(detailSector.allocatable)}
                  </div>
                </div>
              </div>

              <div className="flex-1 overflow-y-auto px-6 py-4">
                <table className="w-full border-collapse text-left">
                  <thead>
                    <tr className="border-b border-white/[0.08] font-mono text-[10.5px] uppercase tracking-wider text-slate-400">
                      <th className="py-2.5 pr-4">Data (Col. S)</th>
                      <th className="px-3 py-2.5">Prazo</th>
                      <th className="px-3 py-2.5 text-right">On Hand (L)</th>
                      <th className="px-3 py-2.5 text-right">Allocated (M)</th>
                      <th className="py-2.5 pl-3 text-right">QTY Alocável (N)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-white/[0.05] text-xs">
                    {detailSector.byDate.map((d) => {
                      const tMeta = TIME_ALERT_TIER_META[d.tier];
                      return (
                        <tr key={d.dateKey} className="hover:bg-white/[0.025]">
                          <td className="py-2.5 pr-4 font-mono text-slate-200">
                            {d.dateLabel}
                          </td>
                          <td className="px-3 py-2.5">
                            <span
                              className={`inline-flex rounded border px-1.5 py-0.5 font-mono text-[10px] font-semibold ${tMeta.borderClass} ${tMeta.textClass}`}
                            >
                              {tMeta.title}
                            </span>
                          </td>
                          <td className="px-3 py-2.5 text-right font-mono font-semibold text-white tabular-nums">
                            {formatPtBrNumber(d.onHand)}
                          </td>
                          <td className="px-3 py-2.5 text-right font-mono text-amber-200 tabular-nums">
                            {formatPtBrNumber(d.allocated)}
                          </td>
                          <td className="py-2.5 pl-3 text-right font-mono font-semibold text-emerald-300 tabular-nums">
                            {formatPtBrNumber(d.allocatable)}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>,
          document.body
        )}
    </div>
  );
};

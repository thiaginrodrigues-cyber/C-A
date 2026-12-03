import React, { useId, useMemo, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  Calendar,
  ChevronDown,
  ChevronRight,
  Download,
  Minus,
  Search,
  Upload,
} from 'lucide-react';
import type {
  GlobalFilterState,
  SavedSnapshot,
  TransientFamily,
} from '../types/warehouse';
import {
  exportRowsToXlsx,
  formatPtBrNumber,
} from '../utils/excelParser';
import {
  buildBaseRecordsByOriginDate,
  computeDailyHistory,
  computeDateGroups,
  extractSnapshotFiltered,
  formatSnapShortDate,
  getScopedRecords,
  resolveComparisonSnapshots,
  type CompareScope,
} from '../utils/inventoryComparison';
import {
  formatIsoDatePtBr,
  getBaselineCutoffDateKey,
  getSnapshotFinalDateKey,
} from '../utils/snapshotStorage';
import { DateMultiPicker, type AvailableDateOption } from './DateMultiPicker';

interface SnapshotCompareViewProps {
  snapshots: SavedSnapshot[];
  baselineSnapshotId: string;
  beforeSnapshotId: string;
  afterSnapshotId: string;
  globalFilter: GlobalFilterState;
  moduleKind?: 'picking' | 'recebimento' | 'expedicao';
  accentHex?: string;
  accentSoftHex?: string;
  readOnly?: boolean;
  onRequestUpload: () => void;
}

const FAMILY_COLORS: Record<TransientFamily, string> = {
  PICSHORT: '#22B8CF',
  SUBIDA: '#F59E0B',
  RUA: '#A78BFA',
  SORTER: '#22B8CF',
};

export const SnapshotCompareView: React.FC<SnapshotCompareViewProps> = ({
  snapshots,
  baselineSnapshotId,
  afterSnapshotId,
  globalFilter,
  moduleKind = 'picking',
  accentHex = '#3B82F6',
  accentSoftHex = '#60A5FA',
  readOnly = false,
  onRequestUpload,
}) => {
  const uid = useId();
  const [compareScope, setCompareScope] = useState<CompareScope>('before_and_after');
  const resetKey = `${afterSnapshotId}::${snapshots.length}`;
  const [customAfterState, setCustomAfterState] = useState<{
    key: string;
    value: string | null;
  }>({ key: resetKey, value: null });
  const customAfterId = customAfterState.key === resetKey ? customAfterState.value : null;
  const [onlyChanged, setOnlyChanged] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [collapsedDates, setCollapsedDates] = useState<Record<string, boolean>>({});
  const [expandedHistoryId, setExpandedHistoryId] = useState<string | null>(null);
  const [historyDetailFilter, setHistoryDetailFilter] = useState<'all' | 'before13' | 'after13'>('all');

  const {
    orderedSnapshots,
    baselineSnap,
    effectiveAfterSnap,
    previousSnap,
    postBaselineSnapshots,
  } = useMemo(
    () =>
      resolveComparisonSnapshots(
        snapshots,
        baselineSnapshotId,
        afterSnapshotId,
        customAfterId
      ),
    [snapshots, baselineSnapshotId, afterSnapshotId, customAfterId]
  );

  const cutoffDateKey = useMemo(
    () => getBaselineCutoffDateKey(baselineSnap),
    [baselineSnap]
  );

  const { baseRecords } = useMemo(
    () =>
      buildBaseRecordsByOriginDate(
        orderedSnapshots,
        baselineSnap?.id,
        cutoffDateKey,
        globalFilter,
        effectiveAfterSnap?.id
      ),
    [orderedSnapshots, baselineSnap?.id, cutoffDateKey, globalFilter, effectiveAfterSnap?.id]
  );

  const previousExt = useMemo(() => {
    if (!previousSnap) return null;
    if (previousSnap.id === baselineSnap?.id) {
      return extractSnapshotFiltered(baselineSnap, globalFilter);
    }
    return extractSnapshotFiltered(previousSnap, globalFilter);
  }, [previousSnap, baselineSnap, globalFilter]);

  const afterExt = useMemo(
    () => extractSnapshotFiltered(effectiveAfterSnap, globalFilter),
    [effectiveAfterSnap, globalFilter]
  );

  const { dailyHistoryRows, historyTotals, accumulatedOriginList } = useMemo(
    () =>
      computeDailyHistory(
        orderedSnapshots,
        baselineSnap?.id,
        cutoffDateKey,
        globalFilter
      ),
    [orderedSnapshots, baselineSnap?.id, cutoffDateKey, globalFilter]
  );

  const { scopedBaseRecords, scopedBeforeRecords, scopedAfterRecords } = useMemo(
    () =>
      getScopedRecords(
        compareScope,
        baseRecords,
        previousExt,
        afterExt,
        cutoffDateKey
      ),
    [compareScope, baseRecords, previousExt, afterExt, cutoffDateKey]
  );

  const dateGroups = useMemo(
    () =>
      computeDateGroups(
        scopedBaseRecords,
        scopedBeforeRecords,
        scopedAfterRecords,
        onlyChanged,
        searchTerm
      ),
    [scopedBaseRecords, scopedBeforeRecords, scopedAfterRecords, onlyChanged, searchTerm]
  );

  const toggleDateCollapse = (dateKey: string) => {
    setCollapsedDates((prev) => ({
      ...prev,
      [dateKey]: !prev[dateKey],
    }));
  };

  const allExpanded =
    dateGroups.length > 0 && dateGroups.every((g) => !collapsedDates[g.dateKey]);

  const toggleExpandAllDates = () => {
    if (allExpanded) {
      const next: Record<string, boolean> = {};
      for (const g of dateGroups) next[g.dateKey] = true;
      setCollapsedDates(next);
    } else {
      setCollapsedDates({});
    }
  };

  const baseShort = formatSnapShortDate(baselineSnap);
  const prevShort = formatSnapShortDate(previousSnap);
  const currShort = formatSnapShortDate(effectiveAfterSnap);
  const isSectorMode =
    moduleKind === 'recebimento' ||
    moduleKind === 'expedicao' ||
    baselineSnap?.criteria.positionMatchMode === 'all_positions';
  const cutoffShort = isSectorMode
    ? formatIsoDatePtBr(cutoffDateKey).slice(0, 5) || baseShort
    : '13/11';

  const handleExportCompare = () => {
    if (!baselineSnap || !effectiveAfterSnap) return;
    const prevLbl = formatSnapShortDate(previousSnap);
    const currLbl = formatSnapShortDate(effectiveAfterSnap);
    const header = [
      isSectorMode ? 'Data do Registro' : 'Data',
      'Posição / Local',
      'BASE',
      `Pendente Antes (${prevLbl})`,
      `Pendentes Agora (${currLbl})`,
      'Recuperado',
      'Adicionado (+)',
      'Variação (Δ)',
      'Situação',
    ];
    const body: (string | number)[][] = [];
    for (const grp of dateGroups) {
      for (const pos of grp.positions) {
        body.push([
          grp.dateLabel,
          pos.positionLabel,
          pos.baseQty,
          pos.beforeQty,
          pos.afterQty,
          pos.recoveredQty,
          pos.addedQty,
          pos.delta,
          pos.statusText,
        ]);
      }
    }
    const exportFile =
      moduleKind === 'recebimento'
        ? 'recebimento_historico.xlsx'
        : moduleKind === 'expedicao'
          ? 'expedicao_historico.xlsx'
          : 'recuperados_e_pendentes.xlsx';
    exportRowsToXlsx(exportFile, 'Historico_Comparativo', [header, ...body]);
  };

  const refDateOptions = useMemo<AvailableDateOption[]>(() => {
    return postBaselineSnapshots.map((s) => {
      const iso = getSnapshotFinalDateKey(s);
      const label = formatIsoDatePtBr(iso) || formatSnapShortDate(s);
      return {
        key: iso,
        label,
        sortValue: Number(iso.replace(/-/g, '')) || 0,
        isCalendarDate: /^\d{4}-\d{2}-\d{2}$/.test(iso),
      };
    });
  }, [postBaselineSnapshots]);

  return (
    <div className="space-y-6">
      {orderedSnapshots.length < 2 && (
        <div
          className="glow-card rounded-2xl border border-white/[0.1] bg-[#101217]/55 p-5 backdrop-blur-md"
          style={{ '--beam-speed': '6.5s' } as React.CSSProperties}
        >
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div>
              <h2 className="text-sm font-semibold text-white">
                Base Inicial ({baseShort || '13.11'}) gravada
              </h2>
              <p className="mt-1 text-xs leading-relaxed text-slate-300">
                Anexe novas planilhas diárias para liberar o{' '}
                <strong className="text-white">Histórico Diário</strong> e o{' '}
                <strong className="text-emerald-300">Detalhamento por Data e Posição</strong>.
              </p>
            </div>
            {!readOnly && (
              <button
                type="button"
                onClick={onRequestUpload}
                className="inline-flex items-center gap-2 rounded-full px-4 py-2 text-xs font-medium text-white transition-opacity hover:opacity-90 whitespace-nowrap shrink-0"
                style={{ backgroundColor: accentHex }}
              >
                <Upload className="h-3.5 w-3.5" />
                Anexar Arquivo Atualizado
              </button>
            )}
          </div>
        </div>
      )}

      {orderedSnapshots.length >= 1 && baselineSnap && effectiveAfterSnap && (
        <>
          {/* HISTÓRICO DIÁRIO (critério: total da data na Coluna S juntando todas as posições estabelecidas, dia anterior × dia atual) */}
          {dailyHistoryRows.some((r) => !r.isBaseline) && (
            <div
              className="glow-card relative z-10 overflow-hidden rounded-2xl border border-white/[0.08] bg-[#101217]/55 backdrop-blur-md"
              style={{ '--beam-delay': '-2.2s', '--beam-speed': '8.5s' } as React.CSSProperties}
            >
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.08] px-5 py-3.5">
                <h3 className="font-mono text-sm font-semibold tracking-wider text-white">
                  HISTÓRICO DIÁRIO
                </h3>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-white/[0.08] bg-white/[0.02] text-slate-400">
                      <th className="px-5 py-2.5 font-semibold">Data</th>
                      <th className="px-4 py-2.5 text-right font-semibold">BASE</th>
                      <th className="px-4 py-2.5 text-right font-semibold">
                        Recuperado (≤ {cutoffShort})
                      </th>
                      <th className="px-4 py-2.5 text-right font-semibold">
                        Recuperado (&gt; {cutoffShort})
                      </th>
                      <th className="px-4 py-2.5 text-right font-semibold">
                        Peças Adicionadas
                      </th>
                      <th className="px-4 py-2.5 text-right font-semibold">
                        Pendente Antes
                      </th>
                      <th className="px-5 py-2.5 text-right font-semibold">
                        Pendentes Agora
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-white/[0.05]">
                    {dailyHistoryRows
                      .filter((row) => !row.isBaseline)
                      .map((row) => {
                        const isSelected = effectiveAfterSnap?.id === row.snapshot.id;
                        const isExpanded = expandedHistoryId === row.snapshot.id;

                        const recBeforeDates = row.dateBreakdowns.filter(
                          (b) => !b.isAfter13 && b.recoveredQty > 0
                        );
                        const recAfterDates = row.dateBreakdowns.filter(
                          (b) => b.isAfter13 && b.recoveredQty > 0
                        );
                        const addedDates = row.dateBreakdowns.filter((b) => b.addedQty > 0);
                        const filteredBreakdowns = row.dateBreakdowns.filter((b) => {
                          if (historyDetailFilter === 'before13') return !b.isAfter13;
                          if (historyDetailFilter === 'after13') return b.isAfter13;
                          return true;
                        });

                        return (
                          <React.Fragment key={row.snapshot.id}>
                            <tr
                              onClick={() => {
                                setCustomAfterState({ key: resetKey, value: row.snapshot.id });
                                setExpandedHistoryId((prev) =>
                                  prev === row.snapshot.id ? null : row.snapshot.id
                                );
                              }}
                              className={`cursor-pointer transition-colors ${
                                isExpanded || isSelected ? 'bg-white/[0.06]' : 'hover:bg-white/[0.03]'
                              }`}
                            >
                              <td className="px-5 py-3 align-top">
                                <div className="flex items-center gap-2">
                                  {isExpanded ? (
                                    <ChevronDown className="h-3.5 w-3.5 text-slate-300 shrink-0" />
                                  ) : (
                                    <ChevronRight className="h-3.5 w-3.5 text-slate-500 shrink-0" />
                                  )}
                                  <span className="font-mono font-semibold text-white">
                                    {row.finalDateLabel}
                                  </span>
                                </div>
                              </td>

                              <td className="px-4 py-3 text-right align-top font-mono tabular-nums">
                                <div className="font-semibold text-slate-200">
                                  {formatPtBrNumber(row.fileDateBaseQty)} peças
                                </div>
                              </td>

                              <td className="px-4 py-3 text-right align-top font-mono tabular-nums">
                                <div
                                  className={`font-semibold ${
                                    row.recoveredBefore13 > 0
                                      ? 'text-emerald-400'
                                      : 'text-slate-500'
                                  }`}
                                >
                                  {row.recoveredBefore13 > 0
                                    ? `${formatPtBrNumber(row.recoveredBefore13)} peças`
                                    : '0 peças'}
                                </div>
                                {recBeforeDates.length > 0 ? (
                                  <div className="mt-1 flex flex-wrap justify-end gap-1">
                                    {recBeforeDates.slice(0, 5).map((bd) => (
                                      <span
                                        key={bd.dateKey}
                                        className="rounded bg-emerald-500/10 px-1.5 py-0.5 text-[10px] text-emerald-300/90"
                                      >
                                        {bd.shortDate}: {formatPtBrNumber(bd.recoveredQty)}
                                      </span>
                                    ))}
                                    {recBeforeDates.length > 5 && (
                                      <span className="rounded bg-white/[0.06] px-1.5 py-0.5 text-[10px] text-slate-400">
                                        +{recBeforeDates.length - 5} datas
                                      </span>
                                    )}
                                  </div>
                                ) : (
                                  <div className="mt-1 text-[10px] text-slate-500">
                                    Sem baixa ≤ {cutoffShort} neste dia
                                  </div>
                                )}
                              </td>

                              <td className="px-4 py-3 text-right align-top font-mono tabular-nums">
                                <div
                                  className={`font-semibold ${
                                    row.recoveredAfter13 > 0
                                      ? 'text-emerald-400'
                                      : 'text-slate-500'
                                  }`}
                                >
                                  {row.recoveredAfter13 > 0
                                    ? `${formatPtBrNumber(row.recoveredAfter13)} peças`
                                    : '0 peças'}
                                </div>
                                {recAfterDates.length > 0 ? (
                                  <div className="mt-1 flex flex-wrap justify-end gap-1">
                                    {recAfterDates.slice(0, 5).map((bd) => (
                                      <span
                                        key={bd.dateKey}
                                        className="rounded bg-emerald-500/10 px-1.5 py-0.5 text-[10px] text-emerald-300/90"
                                      >
                                        {bd.shortDate}: {formatPtBrNumber(bd.recoveredQty)}
                                      </span>
                                    ))}
                                    {recAfterDates.length > 5 && (
                                      <span className="rounded bg-white/[0.06] px-1.5 py-0.5 text-[10px] text-slate-400">
                                        +{recAfterDates.length - 5} datas
                                      </span>
                                    )}
                                  </div>
                                ) : (
                                  <div className="mt-1 text-[10px] text-slate-500">
                                    Sem baixa &gt; {cutoffShort} neste dia
                                  </div>
                                )}
                              </td>

                              <td className="px-4 py-3 text-right align-top font-mono tabular-nums">
                                <div
                                  className={`font-semibold ${
                                    row.addedStep > 0 ? 'text-amber-400' : 'text-slate-500'
                                  }`}
                                >
                                  {row.addedStep > 0
                                    ? `+${formatPtBrNumber(row.addedStep)} peças`
                                    : '0 peças'}
                                </div>
                                {addedDates.length > 0 && (
                                  <div className="mt-1 flex flex-wrap justify-end gap-1">
                                    {addedDates.slice(0, 5).map((bd) => (
                                      <span
                                        key={bd.dateKey}
                                        className="rounded bg-amber-500/10 px-1.5 py-0.5 text-[10px] text-amber-300/90"
                                      >
                                        {bd.shortDate}: +{formatPtBrNumber(bd.addedQty)}
                                      </span>
                                    ))}
                                    {addedDates.length > 5 && (
                                      <span className="rounded bg-white/[0.06] px-1.5 py-0.5 text-[10px] text-slate-400">
                                        +{addedDates.length - 5} datas
                                      </span>
                                    )}
                                  </div>
                                )}
                              </td>

                              <td className="px-4 py-3 text-right align-top font-mono text-slate-300 tabular-nums">
                                {formatPtBrNumber(row.pendingBeforeTotal)} peças
                              </td>

                              <td className="px-5 py-3 text-right align-top font-mono font-bold text-white tabular-nums">
                                {formatPtBrNumber(row.pendingTotal)} peças
                              </td>
                            </tr>

                            {isExpanded && (
                              <tr className="bg-[#0B0E14]/90">
                                <td colSpan={7} className="px-5 py-4">
                                  <div className="rounded-xl border border-white/[0.08] bg-[#101217]/80 p-4">
                                    <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                                      <div className="font-mono text-[11px] font-semibold text-white">
                                        SALDO POR DATA NO DIA {row.finalShortDate}
                                      </div>
                                      <div className="inline-flex items-center rounded-full border border-white/[0.08] bg-[#0B0D11] p-0.5 text-[10px] font-mono">
                                        <button
                                          type="button"
                                          onClick={(e) => {
                                            e.stopPropagation();
                                            setHistoryDetailFilter('all');
                                          }}
                                          className={`rounded-full px-2.5 py-0.5 transition-colors ${
                                            historyDetailFilter === 'all'
                                              ? 'bg-white/15 text-white font-semibold'
                                              : 'text-slate-400 hover:text-white'
                                          }`}
                                        >
                                          Todas ({row.dateBreakdowns.length})
                                        </button>
                                        <button
                                          type="button"
                                          onClick={(e) => {
                                            e.stopPropagation();
                                            setHistoryDetailFilter('before13');
                                          }}
                                          className={`rounded-full px-2.5 py-0.5 transition-colors ${
                                            historyDetailFilter === 'before13'
                                              ? 'bg-white/15 text-white font-semibold'
                                              : 'text-slate-400 hover:text-white'
                                          }`}
                                        >
                                          ≤ {cutoffShort}
                                        </button>
                                        <button
                                          type="button"
                                          onClick={(e) => {
                                            e.stopPropagation();
                                            setHistoryDetailFilter('after13');
                                          }}
                                          className={`rounded-full px-2.5 py-0.5 transition-colors ${
                                            historyDetailFilter === 'after13'
                                              ? 'bg-white/15 text-white font-semibold'
                                              : 'text-slate-400 hover:text-white'
                                          }`}
                                        >
                                          &gt; {cutoffShort}
                                        </button>
                                      </div>
                                    </div>

                                    {filteredBreakdowns.length === 0 ? (
                                      <div className="py-3 text-center font-mono text-[11px] text-slate-500">
                                        Nenhuma alteração de saldo registrada neste filtro para este dia.
                                      </div>
                                    ) : (
                                      <div className="overflow-x-auto">
                                        <table className="w-full border-collapse text-left font-mono text-[11px]">
                                          <thead>
                                            <tr className="border-b border-white/[0.08] text-slate-400">
                                              <th className="py-2 pr-3 font-medium">Data</th>
                                              <th className="py-2 px-3 text-right font-medium">BASE</th>
                                              <th className="py-2 px-3 text-right font-medium">Pendente Antes</th>
                                              <th className="py-2 px-3 text-right font-medium text-emerald-400">Recuperado no Dia</th>
                                              <th className="py-2 px-3 text-right font-medium text-amber-400">Adicionado no Dia</th>
                                              <th className="py-2 px-3 text-right font-medium">Pendentes Agora</th>
                                              <th className="py-2 pl-3 font-medium">Variação por Posição</th>
                                            </tr>
                                          </thead>
                                          <tbody className="divide-y divide-white/[0.05]">
                                            {filteredBreakdowns.map((bd) => (
                                              <tr key={bd.dateKey} className="hover:bg-white/[0.02]">
                                                <td className="py-2 pr-3 whitespace-nowrap">
                                                  <span className="font-semibold text-white">
                                                    {bd.dateLabel}
                                                  </span>
                                                  <span
                                                    className={`ml-2 rounded px-1.5 py-0.5 text-[9px] ${
                                                      bd.isAfter13
                                                        ? 'bg-blue-500/15 text-blue-300'
                                                        : 'bg-slate-500/20 text-slate-300'
                                                    }`}
                                                  >
                                                    {bd.isAfter13 ? `> ${cutoffShort}` : `≤ ${cutoffShort}`}
                                                  </span>
                                                </td>
                                                <td className="py-2 px-3 text-right text-slate-300 tabular-nums">
                                                  {formatPtBrNumber(bd.baseQty)}
                                                </td>
                                                <td className="py-2 px-3 text-right text-slate-400 tabular-nums">
                                                  {formatPtBrNumber(bd.prevQty)}
                                                </td>
                                                <td className="py-2 px-3 text-right font-semibold text-emerald-400 tabular-nums">
                                                  {bd.recoveredQty > 0
                                                    ? `${formatPtBrNumber(bd.recoveredQty)} peças`
                                                    : '—'}
                                                </td>
                                                <td className="py-2 px-3 text-right font-semibold text-amber-400 tabular-nums">
                                                  {bd.addedQty > 0
                                                    ? `+${formatPtBrNumber(bd.addedQty)} peças`
                                                    : '—'}
                                                </td>
                                                <td className="py-2 px-3 text-right font-semibold text-white tabular-nums">
                                                  {formatPtBrNumber(bd.currQty)}
                                                </td>
                                                <td className="py-2 pl-3 text-[10px] text-slate-300">
                                                  <div className="flex flex-wrap gap-1.5">
                                                    {bd.positions.map((pos) => (
                                                      <span
                                                        key={pos.code}
                                                        className="inline-flex items-center gap-1 rounded bg-white/[0.05] px-1.5 py-0.5"
                                                      >
                                                        <span
                                                          className="h-1.5 w-1.5 rounded-full"
                                                          style={{ backgroundColor: FAMILY_COLORS[pos.family] }}
                                                        />
                                                        <span>{pos.code}:</span>
                                                        <span
                                                          className={
                                                            pos.deltaQty < 0
                                                              ? 'text-emerald-400'
                                                              : 'text-amber-400'
                                                          }
                                                        >
                                                          {pos.deltaQty > 0
                                                            ? `+${formatPtBrNumber(pos.deltaQty)}`
                                                            : formatPtBrNumber(pos.deltaQty)}
                                                        </span>
                                                      </span>
                                                    ))}
                                                  </div>
                                                </td>
                                              </tr>
                                            ))}
                                          </tbody>
                                        </table>
                                      </div>
                                    )}
                                  </div>
                                </td>
                              </tr>
                            )}
                          </React.Fragment>
                        );
                      })}
                  </tbody>
                  <tfoot>
                    <tr
                      onClick={() =>
                        setExpandedHistoryId((prev) =>
                          prev === '__ACCUMULATED__' ? null : '__ACCUMULATED__'
                        )
                      }
                      className="cursor-pointer border-t border-white/[0.12] bg-white/[0.04] font-mono text-xs transition-colors hover:bg-white/[0.07]"
                    >
                      <td className="px-5 py-3 font-bold text-white">
                        <div className="flex items-center gap-2">
                          {expandedHistoryId === '__ACCUMULATED__' ? (
                            <ChevronDown className="h-3.5 w-3.5 text-slate-300 shrink-0" />
                          ) : (
                            <ChevronRight className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                          )}
                          <span>ACUMULADO</span>
                        </div>
                      </td>
                      <td className="px-4 py-3 text-right font-bold text-slate-200 tabular-nums">
                        {formatPtBrNumber(historyTotals.totalBase)} peças
                      </td>
                      <td className="px-4 py-3 text-right font-bold text-emerald-400 tabular-nums">
                        {formatPtBrNumber(historyTotals.recoveredBefore13)} peças
                      </td>
                      <td className="px-4 py-3 text-right font-bold text-emerald-400 tabular-nums">
                        {formatPtBrNumber(historyTotals.recoveredAfter13)} peças
                      </td>
                      <td className="px-4 py-3 text-right font-bold text-amber-400 tabular-nums">
                        +{formatPtBrNumber(historyTotals.addedStep)} peças
                      </td>
                      <td className="px-4 py-3 text-right font-bold text-slate-300 tabular-nums">
                        {formatPtBrNumber(historyTotals.prevPending)} peças
                      </td>
                      <td className="px-5 py-3 text-right font-bold text-white tabular-nums">
                        {formatPtBrNumber(historyTotals.latestPending)} peças
                      </td>
                    </tr>

                    {expandedHistoryId === '__ACCUMULATED__' && (
                      <tr className="bg-[#0B0E14]/90">
                        <td colSpan={7} className="px-5 py-4">
                          <div className="rounded-xl border border-white/[0.08] bg-[#101217]/80 p-4">
                            <div className="mb-3 font-mono text-[11px] font-semibold text-white">
                              ACUMULADO POR DATA
                            </div>
                            <div className="overflow-x-auto">
                              <table className="w-full border-collapse text-left font-mono text-[11px]">
                                <thead>
                                  <tr className="border-b border-white/[0.08] text-slate-400">
                                    <th className="py-2 pr-3 font-medium">Data</th>
                                    <th className="py-2 px-3 text-right font-medium">BASE</th>
                                    <th className="py-2 px-3 text-right font-medium text-emerald-400">
                                      Total Recuperado
                                    </th>
                                    <th className="py-2 px-3 text-right font-medium text-amber-400">
                                      Total Adicionado
                                    </th>
                                    <th className="py-2 px-3 text-right font-medium">
                                      Pendente Antes
                                    </th>
                                    <th className="py-2 pl-3 text-right font-medium">
                                      Pendentes Agora
                                    </th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-white/[0.05]">
                                  {accumulatedOriginList.map((item) => (
                                    <tr key={item.dateKey} className="hover:bg-white/[0.02]">
                                      <td className="py-2 pr-3 whitespace-nowrap">
                                        <span className="font-semibold text-white">
                                          {item.dateLabel}
                                        </span>
                                        <span
                                          className={`ml-2 rounded px-1.5 py-0.5 text-[9px] ${
                                            item.isAfter13
                                              ? 'bg-blue-500/15 text-blue-300'
                                              : 'bg-slate-500/20 text-slate-300'
                                          }`}
                                        >
                                          {item.isAfter13 ? `> ${cutoffShort}` : `≤ ${cutoffShort}`}
                                        </span>
                                      </td>
                                      <td className="py-2 px-3 text-right text-slate-300 tabular-nums">
                                        {item.initialQty > 0
                                          ? `${formatPtBrNumber(item.initialQty)} peças`
                                          : '—'}
                                      </td>
                                      <td className="py-2 px-3 text-right font-semibold text-emerald-400 tabular-nums">
                                        {item.totalRecovered > 0
                                          ? `${formatPtBrNumber(item.totalRecovered)} peças`
                                          : '—'}
                                      </td>
                                      <td className="py-2 px-3 text-right font-semibold text-amber-400 tabular-nums">
                                        {item.totalAdded > 0
                                          ? `+${formatPtBrNumber(item.totalAdded)} peças`
                                          : '—'}
                                      </td>
                                      <td className="py-2 px-3 text-right text-slate-400 tabular-nums">
                                        {formatPtBrNumber(item.prevPending)} peças
                                      </td>
                                      <td className="py-2 pl-3 text-right font-semibold text-white tabular-nums">
                                        {formatPtBrNumber(item.latestPending)} peças
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                          </div>
                        </td>
                      </tr>
                    )}
                  </tfoot>
                </table>
              </div>
            </div>
          )}

          {/* Detailed Table: Grouped by Date -> Positions stacked cleanly underneath each Date */}
          <div
            className="glow-card relative z-20 rounded-2xl border border-white/[0.08] bg-[#101217]/55 backdrop-blur-md"
            style={{ '--beam-delay': '-1s', '--beam-speed': '8.5s' } as React.CSSProperties}
          >
            {/* Discreet Period & Reference Filter Strip */}
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-white/[0.06] px-5 py-2.5">
              <div className="flex items-center gap-2 font-mono text-[10px] tracking-wider text-slate-500">
                <span>PERÍODO</span>
                <span className="text-slate-600">·</span>
                <span className="text-slate-400">
                  {compareScope === 'until_13'
                    ? `Base ${baseShort} → ${currShort}`
                    : compareScope === 'after_13'
                      ? `Ant. ${prevShort} → ${currShort}`
                      : `≤${cutoffShort} (${baseShort}) · >${cutoffShort} (${prevShort} → ${currShort})`}
                </span>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <div className="inline-flex items-center rounded-full border border-white/[0.07] bg-[#0B0D11]/70 p-0.5 font-mono text-[10px]">
                  <button
                    type="button"
                    onClick={() => setCompareScope('before_and_after')}
                    className={`rounded-full px-2.5 py-0.5 transition-colors whitespace-nowrap shrink-0 ${
                      compareScope === 'before_and_after'
                        ? 'bg-white/15 font-semibold text-white'
                        : 'text-slate-400 hover:text-slate-200'
                    }`}
                  >
                    Geral
                  </button>
                  <button
                    type="button"
                    onClick={() => setCompareScope('until_13')}
                    className={`rounded-full px-2.5 py-0.5 transition-colors whitespace-nowrap shrink-0 ${
                      compareScope === 'until_13'
                        ? 'bg-white/15 font-semibold text-white'
                        : 'text-slate-400 hover:text-slate-200'
                    }`}
                  >
                    Até {cutoffShort}
                  </button>
                  <button
                    type="button"
                    onClick={() => setCompareScope('after_13')}
                    className={`rounded-full px-2.5 py-0.5 transition-colors whitespace-nowrap shrink-0 ${
                      compareScope === 'after_13'
                        ? 'bg-white/15 font-semibold text-white'
                        : 'text-slate-400 hover:text-slate-200'
                    }`}
                  >
                    Após {cutoffShort}
                  </button>
                </div>

                {postBaselineSnapshots.length > 1 && (
                  <DateMultiPicker
                    mode="single"
                    align="right"
                    prefixLabel="Ref:"
                    allowClear={false}
                    availableDays={refDateOptions}
                    selectedDateKeys={[getSnapshotFinalDateKey(effectiveAfterSnap)]}
                    onChange={(keys) => {
                      const chosenKey = keys[0];
                      const match = postBaselineSnapshots.find(
                        (s) => getSnapshotFinalDateKey(s) === chosenKey
                      );
                      if (match) setCustomAfterState({ key: resetKey, value: match.id });
                    }}
                    accentHex={accentHex}
                  />
                )}
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-white/[0.08] px-5 py-3.5">
              <div>
                <h3 className="text-sm font-semibold text-white">
                  Visão Detalhada · Recuperados e Pendentes por Data e Posição
                </h3>
              </div>

              <div className="flex flex-wrap items-center gap-3">
                <div className="relative">
                  <Search className="pointer-events-none absolute top-1/2 left-3 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
                  <input
                    id={`${uid}-search`}
                    name="snapshot-compare-search"
                    aria-label="Buscar data ou posição no comparativo"
                    type="text"
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    placeholder="Buscar data ou posição..."
                    className="h-8 w-48 rounded-full border border-white/10 bg-[#0B0D11]/90 pr-3 pl-8 text-xs text-white placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
                  />
                </div>

                <label
                  htmlFor={`${uid}-only-changed`}
                  className="flex cursor-pointer items-center gap-2 text-xs text-slate-300 select-none"
                >
                  <input
                    id={`${uid}-only-changed`}
                    name="snapshot-compare-only-changed"
                    type="checkbox"
                    checked={onlyChanged}
                    onChange={(e) => setOnlyChanged(e.target.checked)}
                    className="h-3.5 w-3.5 rounded border-white/20 bg-[#0B0D11] text-blue-600"
                  />
                  Apenas alterados
                </label>

                {dateGroups.length > 0 && (
                  <button
                    type="button"
                    onClick={toggleExpandAllDates}
                    className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-[#0B0D11]/90 px-3 py-1.5 text-xs font-medium text-slate-200 hover:border-white/30 whitespace-nowrap shrink-0"
                  >
                    {allExpanded ? 'Recolher datas' : 'Expandir datas'}
                  </button>
                )}

                <button
                  type="button"
                  onClick={handleExportCompare}
                  disabled={dateGroups.length === 0}
                  className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-[#0B0D11]/90 px-3.5 py-1.5 text-xs font-medium text-slate-200 hover:border-white/30 disabled:opacity-40 whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" />
                  Exportar (.xlsx)
                </button>
              </div>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-white/[0.08] bg-white/[0.02] text-slate-400">
                    <th className="px-5 py-3 font-semibold">Data / Posição</th>
                    <th className="px-4 py-3 text-right font-semibold">BASE</th>
                    <th className="px-4 py-3 text-right font-semibold">Pendente Antes</th>
                    <th className="px-4 py-3 text-right font-semibold">Pendentes Agora</th>
                    <th className="px-4 py-3 text-right font-semibold">Recuperado</th>
                    <th className="px-4 py-3 text-right font-semibold">Adicionado (+)</th>
                    <th className="px-4 py-3 text-right font-semibold">Variação (Δ)</th>
                    <th className="px-5 py-3 font-semibold">Situação</th>
                  </tr>
                </thead>
                <tbody>
                  {dateGroups.length === 0 ? (
                    <tr>
                      <td colSpan={8} className="px-5 py-10 text-center text-slate-500">
                        Nenhum registro encontrado para os filtros aplicados.
                      </td>
                    </tr>
                  ) : (
                    dateGroups.map((group) => {
                      const isCollapsed = Boolean(collapsedDates[group.dateKey]);
                      return (
                        <React.Fragment key={group.dateKey}>
                          <tr
                            onClick={() => toggleDateCollapse(group.dateKey)}
                            className="cursor-pointer border-t border-white/[0.1] bg-white/[0.045] transition-colors hover:bg-white/[0.075]"
                          >
                            <td className="px-5 py-3">
                              <div className="flex items-center gap-2.5">
                                {isCollapsed ? (
                                  <ChevronRight className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                                ) : (
                                  <ChevronDown className="h-3.5 w-3.5 text-slate-400 shrink-0" />
                                )}
                                <Calendar
                                  className="h-3.5 w-3.5 shrink-0"
                                  style={{ color: accentSoftHex }}
                                />
                                <span className="font-mono text-xs font-bold tracking-wide text-white">
                                  {group.dateLabel}
                                </span>
                                <span className="rounded-md bg-white/[0.06] px-2 py-0.5 font-mono text-[10px] text-slate-400">
                                  {group.positions.length}{' '}
                                  {group.positions.length === 1 ? 'posição' : 'posições'}
                                </span>
                              </div>
                            </td>
                            <td className="px-4 py-3 text-right font-mono font-medium text-slate-200 tabular-nums">
                              {formatPtBrNumber(group.totalBase)}
                            </td>
                            <td className="px-4 py-3 text-right font-mono font-medium text-slate-400 tabular-nums">
                              {formatPtBrNumber(group.totalBefore)}
                            </td>
                            <td className="px-4 py-3 text-right font-mono font-bold text-white tabular-nums">
                              {formatPtBrNumber(group.totalAfter)}
                            </td>
                            <td className="px-4 py-3 text-right font-mono font-bold text-emerald-400 tabular-nums">
                              {group.totalRecovered > 0
                                ? formatPtBrNumber(group.totalRecovered)
                                : '—'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono font-bold text-amber-400 tabular-nums">
                              {group.totalAdded > 0
                                ? `+${formatPtBrNumber(group.totalAdded)}`
                                : '—'}
                            </td>
                            <td className="px-4 py-3 text-right font-mono font-semibold tabular-nums">
                              {group.delta < 0 ? (
                                <span className="inline-flex items-center gap-1 text-emerald-400">
                                  <ArrowDown className="h-3 w-3" />
                                  {formatPtBrNumber(group.delta)}
                                </span>
                              ) : group.delta > 0 ? (
                                <span className="inline-flex items-center gap-1 text-amber-400">
                                  <ArrowUp className="h-3 w-3" />+{formatPtBrNumber(group.delta)}
                                </span>
                              ) : (
                                <span className="inline-flex items-center gap-1 text-slate-500">
                                  <Minus className="h-3 w-3" />0
                                </span>
                              )}
                            </td>
                            <td className="px-5 py-3 font-mono text-[11px] text-slate-400">
                              Total da data
                            </td>
                          </tr>

                          {!isCollapsed &&
                            group.positions.map((row) => (
                              <tr
                                key={row.id}
                                className="h-10 border-t border-white/[0.05] transition-colors hover:bg-white/[0.03]"
                              >
                                <td className="py-2.5 pr-4 pl-12 font-mono font-medium text-slate-100">
                                  <div
                                    className="inline-flex items-center gap-2.5 border-l-2 pl-3"
                                    style={{ borderColor: `${FAMILY_COLORS[row.family]}66` }}
                                  >
                                    <span
                                      className="inline-block h-2 w-2 rounded-full shrink-0"
                                      style={{ backgroundColor: FAMILY_COLORS[row.family] }}
                                    />
                                    <span>{row.positionLabel}</span>
                                  </div>
                                </td>
                                <td className="px-4 py-2.5 text-right font-mono text-slate-300 tabular-nums">
                                  {formatPtBrNumber(row.baseQty)}
                                </td>
                                <td className="px-4 py-2.5 text-right font-mono text-slate-400 tabular-nums">
                                  {formatPtBrNumber(row.beforeQty)}
                                </td>
                                <td className="px-4 py-2.5 text-right font-mono font-semibold text-white tabular-nums">
                                  {formatPtBrNumber(row.afterQty)}
                                </td>
                                <td className="px-4 py-2.5 text-right font-mono font-semibold text-emerald-400 tabular-nums">
                                  {row.recoveredQty > 0
                                    ? formatPtBrNumber(row.recoveredQty)
                                    : '—'}
                                </td>
                                <td className="px-4 py-2.5 text-right font-mono font-semibold text-amber-400 tabular-nums">
                                  {row.addedQty > 0
                                    ? `+${formatPtBrNumber(row.addedQty)}`
                                    : '—'}
                                </td>
                                <td className="px-4 py-2.5 text-right font-mono tabular-nums">
                                  {row.delta < 0 ? (
                                    <span className="inline-flex items-center gap-1 text-emerald-400">
                                      <ArrowDown className="h-3 w-3" />
                                      {formatPtBrNumber(row.delta)}
                                    </span>
                                  ) : row.delta > 0 ? (
                                    <span className="inline-flex items-center gap-1 text-amber-400">
                                      <ArrowUp className="h-3 w-3" />+{formatPtBrNumber(row.delta)}
                                    </span>
                                  ) : (
                                    <span className="inline-flex items-center gap-1 text-slate-500">
                                      <Minus className="h-3 w-3" />0
                                    </span>
                                  )}
                                </td>
                                <td
                                  className={`px-5 py-2.5 font-medium ${
                                    row.delta < 0
                                      ? 'text-emerald-400'
                                      : row.delta > 0
                                        ? 'text-amber-400'
                                        : 'text-slate-500'
                                  }`}
                                >
                                  {row.statusText}
                                </td>
                              </tr>
                            ))}
                        </React.Fragment>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
    </div>
  );
};

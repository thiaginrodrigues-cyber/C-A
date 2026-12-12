import React, { useId, useMemo, useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  ChevronDown,
  ChevronRight,
  Download,
  Layers,
  Minus,
  Search,
  Upload,
} from 'lucide-react';
import type { SorterSavedSnapshot } from '../types/warehouse';
import { exportRowsToXlsx, formatPtBrNumber } from '../utils/excelParser';
import {
  computeSorterComparison,
  computeSorterDailyHistory,
} from '../utils/sorterEngine';

interface SorterHistoryViewProps {
  snapshots: SorterSavedSnapshot[];
  selectedSorter: string;
  selectedDateKeys: string[];
  onRequestUpload?: () => void;
  readOnly?: boolean;
  accentHex?: string;
  accentSoftHex?: string;
}

function formatQty(val: number): string {
  const hasDecimals = Math.abs(val % 1) > 0.001;
  return formatPtBrNumber(val, hasDecimals ? 2 : 0);
}

function formatSignedQty(val: number): string {
  const abs = Math.abs(val);
  const hasDecimals = Math.abs(abs % 1) > 0.001;
  const formatted = formatPtBrNumber(abs, hasDecimals ? 2 : 0);
  if (val > 0.0001) return `+${formatted}`;
  if (val < -0.0001) return `−${formatted}`;
  return '0';
}

function formatBrl(val: number): string {
  const abs = Math.abs(val);
  const formatted = formatPtBrNumber(abs, 2);
  if (val < -0.0001) return `−R$ ${formatted}`;
  return `R$ ${formatted}`;
}

function formatSignedBrl(val: number): string {
  const abs = Math.abs(val);
  const formatted = formatPtBrNumber(abs, 2);
  if (val > 0.0001) return `+R$ ${formatted}`;
  if (val < -0.0001) return `−R$ ${formatted}`;
  return 'R$ 0,00';
}

export const SorterHistoryView: React.FC<SorterHistoryViewProps> = ({
  snapshots,
  selectedSorter,
  selectedDateKeys,
  onRequestUpload,
  readOnly = false,
  accentHex = '#3B82F6',
  accentSoftHex = '#60A5FA',
}) => {
  const orderedSnapshots = useMemo(
    () =>
      [...snapshots].sort((a, b) => {
        const dc = a.extractedDate.localeCompare(b.extractedDate);
        if (dc !== 0) return dc;
        return a.extractedAtIso.localeCompare(b.extractedAtIso);
      }),
    [snapshots]
  );

  const uid = useId();
  const [beforeId, setBeforeId] = useState<string>('');
  const [afterId, setAfterId] = useState<string>('');
  const [expandedHistoryId, setExpandedHistoryId] = useState<string | null>(null);
  const [expandedGroups, setExpandedGroups] = useState<Record<string, boolean>>({});
  const [searchTerm, setSearchTerm] = useState('');
  const [onlyChanged, setOnlyChanged] = useState(false);

  const effectiveAfter = useMemo(() => {
    if (orderedSnapshots.length === 0) return null;
    const latest = orderedSnapshots[orderedSnapshots.length - 1] ?? null;
    return orderedSnapshots.find((s) => s.id === afterId) ?? latest;
  }, [orderedSnapshots, afterId]);

  const effectiveBefore = useMemo(() => {
    if (orderedSnapshots.length === 0) return null;
    if (orderedSnapshots.length === 1) return orderedSnapshots[0] ?? null;
    const prevDefault =
      orderedSnapshots[Math.max(0, orderedSnapshots.length - 2)] ??
      orderedSnapshots[0] ??
      null;
    const selected = orderedSnapshots.find((s) => s.id === beforeId);
    if (selected && (!effectiveAfter || selected.id !== effectiveAfter.id)) {
      return selected;
    }
    return prevDefault;
  }, [orderedSnapshots, beforeId, effectiveAfter]);

  const { rows: historyRows, periodSummary } = useMemo(
    () =>
      computeSorterDailyHistory(orderedSnapshots, {
        sorterFilter: selectedSorter,
        selectedDateKeys,
      }),
    [orderedSnapshots, selectedSorter, selectedDateKeys]
  );

  const comparison = useMemo(() => {
    if (!effectiveBefore || !effectiveAfter) return null;
    return computeSorterComparison(effectiveBefore, effectiveAfter, {
      sorterFilter: selectedSorter,
      selectedDateKeys,
    });
  }, [effectiveBefore, effectiveAfter, selectedSorter, selectedDateKeys]);

  const filteredGroups = useMemo(() => {
    if (!comparison) return [];
    const q = searchTerm.trim().toLowerCase();
    return comparison.byGroup
      .map((grp) => {
        const grpMatch = q ? grp.setor.toLowerCase().includes(q) : true;
        const subs = grp.subgroups.filter((sub) => {
          if (
            onlyChanged &&
            Math.abs(sub.deltaDiff) < 0.001 &&
            Math.abs(sub.deltaValue) < 0.01 &&
            Math.abs(sub.deltaAdjustableDiff) < 0.001
          ) {
            return false;
          }
          if (q && !grpMatch && !sub.estilo.toLowerCase().includes(q)) return false;
          return true;
        });

        const hasGrpDelta =
          Math.abs(grp.deltaDiff) >= 0.001 ||
          Math.abs(grp.deltaValue) >= 0.01 ||
          Math.abs(grp.deltaAdjustableDiff) >= 0.001;

        if (onlyChanged && !hasGrpDelta && subs.length === 0) return null;
        if (q && !grpMatch && subs.length === 0) return null;
        return { ...grp, subgroups: subs };
      })
      .filter((g): g is NonNullable<typeof g> => Boolean(g));
  }, [comparison, searchTerm, onlyChanged]);

  const allExpanded =
    filteredGroups.length > 0 &&
    filteredGroups.every((g) => Boolean(expandedGroups[g.setor]));

  const toggleExpandAll = () => {
    if (allExpanded) {
      setExpandedGroups({});
    } else {
      const next: Record<string, boolean> = {};
      for (const g of filteredGroups) next[g.setor] = true;
      setExpandedGroups(next);
    }
  };

  const handleExportComparison = () => {
    if (!comparison) return;
    const header = [
      'Grupo',
      'Subgrupo',
      `Diferença (${comparison.beforeLabel})`,
      `Diferença (${comparison.afterLabel})`,
      'Δ Diferença (Peças)',
      `Valor (${comparison.beforeLabel})`,
      `Valor (${comparison.afterLabel})`,
      'Δ Valor (R$)',
      `Ajustável > 1 sem (${comparison.beforeLabel})`,
      `Ajustável > 1 sem (${comparison.afterLabel})`,
      'Δ Ajustável',
    ];
    const body: (string | number)[][] = [];
    for (const grp of filteredGroups) {
      body.push([
        grp.setor,
        'TOTAL DO GRUPO',
        grp.beforeDiff,
        grp.afterDiff,
        grp.deltaDiff,
        Number(grp.beforeValue.toFixed(2)),
        Number(grp.afterValue.toFixed(2)),
        Number(grp.deltaValue.toFixed(2)),
        grp.beforeAdjustableDiff,
        grp.afterAdjustableDiff,
        grp.deltaAdjustableDiff,
      ]);
      for (const sub of grp.subgroups) {
        body.push([
          grp.setor,
          sub.estilo,
          sub.beforeDiff,
          sub.afterDiff,
          sub.deltaDiff,
          Number(sub.beforeValue.toFixed(2)),
          Number(sub.afterValue.toFixed(2)),
          Number(sub.deltaValue.toFixed(2)),
          sub.beforeAdjustableDiff,
          sub.afterAdjustableDiff,
          sub.deltaAdjustableDiff,
        ]);
      }
    }
    exportRowsToXlsx(
      `comparativo_sorter_${comparison.beforeLabel.replace(/\//g, '-')}_vs_${comparison.afterLabel.replace(/\//g, '-')}.xlsx`,
      'Comparativo_Sorter',
      [header, ...body]
    );
  };

  if (orderedSnapshots.length === 0) {
    return (
      <div className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/55 p-8 text-center backdrop-blur-md">
        <p className="text-sm font-semibold text-white">
          Nenhuma planilha do Sorter carregada para histórico
        </p>
        <p className="mt-1.5 text-xs text-slate-400">
          Anexe planilhas diárias do Sorter para acompanhar a evolução de peças, valor e saldo ajustável (&gt; 1 semana).
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-6 pb-12">
      {orderedSnapshots.length < 2 && (
        <div
          className="glow-card rounded-2xl border border-white/[0.1] bg-[#101217]/55 p-5 backdrop-blur-md"
          style={{ '--beam-speed': '6.5s' } as React.CSSProperties}
        >
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div>
              <h2 className="text-sm font-semibold text-white">
                Primeira extração Sorter registrada ({historyRows[0]?.dateLabel})
              </h2>
              <p className="mt-1 text-xs leading-relaxed text-slate-300">
                Anexe novas planilhas diárias do Sorter para liberar o{' '}
                <strong className="text-white">Histórico Diário</strong> e o{' '}
                <strong className="text-emerald-300">Comparativo Entre Datas</strong> por Sorter e Grupo.
              </p>
            </div>
            {!readOnly && onRequestUpload && (
              <button
                type="button"
                onClick={onRequestUpload}
                className="inline-flex items-center gap-2 rounded-full px-4 py-2 text-xs font-semibold text-[#11151C] transition-opacity hover:opacity-90 whitespace-nowrap shrink-0"
                style={{ backgroundColor: accentHex }}
              >
                <Upload className="h-3.5 w-3.5" />
                Anexar Planilha Sorter
              </button>
            )}
          </div>
        </div>
      )}

      {/* HISTÓRICO DIÁRIO */}
      <div
        className="glow-card relative z-10 overflow-hidden rounded-2xl border border-white/[0.08] bg-[#101217]/55 backdrop-blur-md"
        style={{ '--beam-delay': '-1.8s', '--beam-speed': '8.5s' } as React.CSSProperties}
      >
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.08] px-5 py-3.5">
          <h3 className="font-mono text-sm font-semibold tracking-wider text-white">
            HISTÓRICO DIÁRIO · SORTER
          </h3>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-white/[0.08] bg-white/[0.02] text-slate-400">
                <th className="px-5 py-2.5 font-semibold">Data</th>
                <th className="px-4 py-2.5 text-right font-semibold">On Hand (F)</th>
                <th className="px-4 py-2.5 text-right font-semibold">Allocated (G)</th>
                <th className="px-4 py-2.5 text-right font-semibold">Diferença</th>
                <th className="px-4 py-2.5 text-right font-semibold">Valor Total</th>
                <th className="px-4 py-2.5 text-right font-semibold">Passivo de ajuste</th>
                <th className="px-4 py-2.5 text-right font-semibold">Δ Peças</th>
                <th className="px-5 py-2.5 text-right font-semibold">Δ Valor</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-white/[0.05]">
              {historyRows.map((row) => {
                const isExpanded = expandedHistoryId === row.snapshot.id;
                return (
                  <React.Fragment key={row.snapshot.id}>
                    <tr
                      onClick={() =>
                        setExpandedHistoryId((prev) =>
                          prev === row.snapshot.id ? null : row.snapshot.id
                        )
                      }
                      className={`cursor-pointer transition-colors ${
                        isExpanded ? 'bg-white/[0.06]' : 'hover:bg-white/[0.03]'
                      }`}
                    >
                      <td className="px-5 py-3 align-top">
                        <div className="flex items-center gap-2">
                          {isExpanded ? (
                            <ChevronDown className="h-3.5 w-3.5 shrink-0 text-slate-300" />
                          ) : (
                            <ChevronRight className="h-3.5 w-3.5 shrink-0 text-slate-500" />
                          )}
                          <div className="font-mono font-semibold text-white">
                            {row.dateLabel}
                          </div>
                        </div>
                      </td>

                      <td className="px-4 py-3 text-right align-top font-mono text-cyan-200 tabular-nums">
                        {formatQty(row.totalF)}
                      </td>

                      <td className="px-4 py-3 text-right align-top font-mono text-violet-200 tabular-nums">
                        {formatQty(row.totalG)}
                      </td>

                      <td className="px-4 py-3 text-right align-top font-mono font-bold text-white tabular-nums">
                        {formatQty(row.diff)}
                      </td>

                      <td className="px-4 py-3 text-right align-top font-mono font-semibold text-slate-200 tabular-nums">
                        {formatBrl(row.totalValue)}
                      </td>

                      <td className="px-4 py-3 text-right align-top font-mono font-semibold text-red-300 tabular-nums">
                        {formatQty(row.adjustableDiff)}
                      </td>

                      <td className="px-4 py-3 text-right align-top font-mono font-semibold tabular-nums">
                        {row.deltaDiff === null ? (
                          <span className="text-slate-500">Base</span>
                        ) : row.deltaDiff < -0.001 ? (
                          <span className="inline-flex items-center gap-1 text-emerald-400">
                            <ArrowDown className="h-3 w-3" />
                            {formatSignedQty(row.deltaDiff)}
                          </span>
                        ) : row.deltaDiff > 0.001 ? (
                          <span className="inline-flex items-center gap-1 text-amber-400">
                            <ArrowUp className="h-3 w-3" />
                            {formatSignedQty(row.deltaDiff)}
                          </span>
                        ) : (
                          <span className="text-slate-500">0</span>
                        )}
                      </td>

                      <td className="px-5 py-3 text-right align-top font-mono font-semibold tabular-nums">
                        {row.deltaValue === null ? (
                          <span className="text-slate-500">Base</span>
                        ) : row.deltaValue < -0.01 ? (
                          <span className="text-emerald-400">
                            {formatSignedBrl(row.deltaValue)}
                          </span>
                        ) : row.deltaValue > 0.01 ? (
                          <span className="text-amber-400">
                            {formatSignedBrl(row.deltaValue)}
                          </span>
                        ) : (
                          <span className="text-slate-500">R$ 0,00</span>
                        )}
                      </td>
                    </tr>

                    {isExpanded && (
                      <tr className="bg-[#0B0E14]/90">
                        <td colSpan={8} className="px-5 py-4">
                          <div className="rounded-xl border border-white/[0.08] bg-[#101217]/80 p-4">
                            <div className="mb-3 font-mono text-[11px] font-semibold text-white">
                              ABERTURA POR SORTER EM {row.dateLabel}
                            </div>
                            <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                              {row.sorterDeltas.map((sd) => (
                                <div
                                  key={sd.sorter}
                                  className="rounded-xl border border-white/[0.08] bg-[#0B0D11]/80 px-4 py-3"
                                >
                                  <div className="flex items-center justify-between">
                                    <span className="font-mono text-xs font-bold text-white">
                                      {sd.sorter}
                                    </span>
                                    {row.deltaDiff !== null && (
                                      <span
                                        className={`font-mono text-[10px] font-semibold ${
                                          sd.deltaDiff < -0.001
                                            ? 'text-emerald-400'
                                            : sd.deltaDiff > 0.001
                                              ? 'text-amber-400'
                                              : 'text-slate-500'
                                        }`}
                                      >
                                        Δ {formatSignedQty(sd.deltaDiff)} pç
                                      </span>
                                    )}
                                  </div>
                                  <div className="mt-2 font-mono text-lg font-bold text-white tabular-nums">
                                    {formatQty(sd.currDiff)} pç
                                  </div>
                                  <div className="mt-0.5 flex items-center justify-between font-mono text-[11px] text-slate-400 tabular-nums">
                                    <span>{formatBrl(sd.currValue)}</span>
                                    {row.deltaValue !== null && (
                                      <span
                                        className={
                                          sd.deltaValue < -0.01
                                            ? 'text-emerald-400'
                                            : sd.deltaValue > 0.01
                                              ? 'text-amber-400'
                                              : 'text-slate-500'
                                        }
                                      >
                                        {formatSignedBrl(sd.deltaValue)}
                                      </span>
                                    )}
                                  </div>
                                </div>
                              ))}
                            </div>
                          </div>
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                );
              })}
            </tbody>

            {periodSummary && (
              <tfoot>
                <tr className="border-t border-white/[0.12] bg-white/[0.04] font-mono text-xs">
                  <td colSpan={3} className="px-5 py-3 font-bold text-white">
                    VARIAÇÃO DO PERÍODO ({periodSummary.firstDateLabel} → {periodSummary.lastDateLabel})
                  </td>
                  <td className="px-4 py-3 text-right font-bold text-white tabular-nums">
                    {formatQty(periodSummary.lastDiff)}
                  </td>
                  <td className="px-4 py-3 text-right font-bold text-slate-200 tabular-nums">
                    {formatBrl(periodSummary.lastValue)}
                  </td>
                  <td className="px-4 py-3 text-right font-mono text-[11px] text-slate-400 tabular-nums">
                    Base: {formatQty(periodSummary.firstDiff)}
                  </td>
                  <td
                    className={`px-4 py-3 text-right font-bold tabular-nums ${
                      periodSummary.netDeltaDiff < -0.001
                        ? 'text-emerald-400'
                        : periodSummary.netDeltaDiff > 0.001
                          ? 'text-amber-400'
                          : 'text-slate-400'
                    }`}
                  >
                    {formatSignedQty(periodSummary.netDeltaDiff)}
                  </td>
                  <td
                    className={`px-5 py-3 text-right font-bold tabular-nums ${
                      periodSummary.netDeltaValue < -0.01
                        ? 'text-emerald-400'
                        : periodSummary.netDeltaValue > 0.01
                          ? 'text-amber-400'
                          : 'text-slate-400'
                    }`}
                  >
                    {formatSignedBrl(periodSummary.netDeltaValue)}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

      {/* COMPARATIVO ENTRE DATAS */}
      {orderedSnapshots.length >= 2 && comparison && effectiveBefore && effectiveAfter && (
        <div className="space-y-4">
          {/* Summary by Sorter Strip */}
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
            {comparison.bySorter.map((sr) => (
              <div
                key={sr.sorter}
                className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/55 px-4 py-3.5 backdrop-blur-md"
              >
                <div className="flex items-center justify-between">
                  <span className="font-mono text-xs font-bold text-white">{sr.sorter}</span>
                  <span
                    className={`font-mono text-[11px] font-semibold tabular-nums ${
                      sr.deltaDiff < -0.001
                        ? 'text-emerald-400'
                        : sr.deltaDiff > 0.001
                          ? 'text-amber-400'
                          : 'text-slate-500'
                    }`}
                  >
                    Δ {formatSignedQty(sr.deltaDiff)} pç
                  </span>
                </div>
                <div className="mt-2 flex items-baseline justify-between gap-2 font-mono tabular-nums">
                  <span className="text-xs text-slate-400">
                    {formatQty(sr.beforeDiff)} →{' '}
                    <strong className="text-sm text-white">{formatQty(sr.afterDiff)} pç</strong>
                  </span>
                  <span
                    className={`text-xs font-semibold ${
                      sr.deltaValue < -0.01
                        ? 'text-emerald-400'
                        : sr.deltaValue > 0.01
                          ? 'text-amber-400'
                          : 'text-slate-400'
                    }`}
                  >
                    {formatSignedBrl(sr.deltaValue)}
                  </span>
                </div>
              </div>
            ))}
          </div>

          <div
            className="glow-card relative z-20 overflow-hidden rounded-2xl border border-white/[0.08] bg-[#101217]/55 backdrop-blur-md"
            style={{ '--beam-delay': '-0.9s', '--beam-speed': '8.5s' } as React.CSSProperties}
          >
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.06] px-5 py-3">
              <div className="flex flex-wrap items-center gap-2 font-mono text-[11px]">
                <span className="text-slate-400">COMPARATIVO:</span>
                <select
                  id={`${uid}-before`}
                  name="sorter-history-before"
                  aria-label="Extração anterior do Sorter"
                  value={effectiveBefore.id}
                  onChange={(e) => setBeforeId(e.target.value)}
                  className="h-7 rounded-full border border-white/15 bg-[#0B0D11] px-3 text-[11px] text-slate-200 focus:outline-none"
                >
                  {orderedSnapshots.map((s, idx) => (
                    <option key={s.id} value={s.id}>
                      Ant: {historyRows[idx]?.dateLabel}
                    </option>
                  ))}
                </select>
                <span className="text-slate-500">→</span>
                <select
                  id={`${uid}-after`}
                  name="sorter-history-after"
                  aria-label="Extração atual do Sorter"
                  value={effectiveAfter.id}
                  onChange={(e) => setAfterId(e.target.value)}
                  className="h-7 rounded-full border border-white/15 bg-[#0B0D11] px-3 text-[11px] text-white focus:outline-none"
                >
                  {orderedSnapshots.map((s, idx) => (
                    <option key={s.id} value={s.id}>
                      Atual: {historyRows[idx]?.dateLabel}
                    </option>
                  ))}
                </select>
              </div>

              <div className="flex flex-wrap items-center gap-4 font-mono text-[11px] tabular-nums">
                <span className="text-slate-400">
                  Δ Dif:{' '}
                  <strong
                    className={
                      comparison.totals.deltaDiff < -0.001
                        ? 'text-emerald-400'
                        : comparison.totals.deltaDiff > 0.001
                          ? 'text-amber-400'
                          : 'text-slate-200'
                    }
                  >
                    {formatSignedQty(comparison.totals.deltaDiff)} pç
                  </strong>
                </span>
                <span className="text-slate-400">
                  Δ Valor:{' '}
                  <strong
                    className={
                      comparison.totals.deltaValue < -0.01
                        ? 'text-emerald-400'
                        : comparison.totals.deltaValue > 0.01
                          ? 'text-amber-400'
                          : 'text-slate-200'
                    }
                  >
                    {formatSignedBrl(comparison.totals.deltaValue)}
                  </strong>
                </span>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-white/[0.08] px-5 py-3.5">
              <div>
                <h3 className="text-sm font-semibold text-white">
                  Comparativo por Grupo e Subgrupo
                </h3>
                <p className="mt-0.5 text-[11px] text-slate-400">
                  {comparison.beforeLabel} × {comparison.afterLabel}
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-3">
                <div className="relative">
                  <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
                  <input
                    id={`${uid}-search`}
                    name="sorter-history-search"
                    type="text"
                    aria-label="Buscar grupo ou subgrupo no histórico do Sorter"
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    placeholder="Buscar grupo ou subgrupo..."
                    className="h-8 w-48 rounded-full border border-white/10 bg-[#0B0D11]/90 pl-8 pr-3 text-xs text-white placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
                  />
                </div>

                <label
                  htmlFor={`${uid}-only-changed`}
                  className="flex cursor-pointer items-center gap-2 text-xs text-slate-300 select-none"
                >
                  <input
                    id={`${uid}-only-changed`}
                    name="sorter-history-only-changed"
                    type="checkbox"
                    checked={onlyChanged}
                    onChange={(e) => setOnlyChanged(e.target.checked)}
                    className="h-3.5 w-3.5 rounded border-white/20 bg-[#0B0D11] text-blue-600"
                  />
                  Apenas alterados
                </label>

                {filteredGroups.length > 0 && (
                  <button
                    type="button"
                    onClick={toggleExpandAll}
                    className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-[#0B0D11]/90 px-3 py-1.5 text-xs font-medium text-slate-200 hover:border-white/30 whitespace-nowrap shrink-0"
                  >
                    {allExpanded ? 'Recolher grupos' : 'Expandir grupos'}
                  </button>
                )}

                <button
                  type="button"
                  onClick={handleExportComparison}
                  disabled={filteredGroups.length === 0}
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
                    <th className="px-5 py-3 font-semibold">Grupo / Subgrupo</th>
                    <th className="px-4 py-3 text-right font-semibold">
                      Dif. ({comparison.beforeLabel})
                    </th>
                    <th className="px-4 py-3 text-right font-semibold">
                      Dif. ({comparison.afterLabel})
                    </th>
                    <th className="px-4 py-3 text-right font-semibold">Δ Peças</th>
                    <th className="px-4 py-3 text-right font-semibold">Valor Atual</th>
                    <th className="px-4 py-3 text-right font-semibold">Δ Valor</th>
                    <th className="px-5 py-3 text-right font-semibold">
                      Passivo de ajuste
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {filteredGroups.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="px-5 py-10 text-center text-slate-500">
                        Nenhuma alteração encontrada para os filtros aplicados.
                      </td>
                    </tr>
                  ) : (
                    filteredGroups.map((grp) => {
                      const isOpen = Boolean(expandedGroups[grp.setor]);
                      return (
                        <React.Fragment key={grp.setor}>
                          <tr
                            onClick={() =>
                              setExpandedGroups((prev) => ({
                                ...prev,
                                [grp.setor]: !prev[grp.setor],
                              }))
                            }
                            className="cursor-pointer border-t border-white/[0.1] bg-white/[0.04] transition-colors hover:bg-white/[0.07]"
                          >
                            <td className="px-5 py-3">
                              <div className="flex items-center gap-2.5">
                                {isOpen ? (
                                  <ChevronDown className="h-3.5 w-3.5 shrink-0 text-slate-300" />
                                ) : (
                                  <ChevronRight className="h-3.5 w-3.5 shrink-0 text-slate-500" />
                                )}
                                <Layers
                                  className="h-3.5 w-3.5 shrink-0"
                                  style={{ color: accentSoftHex }}
                                />
                                <span className="font-mono font-bold text-white">
                                  {grp.setor}
                                </span>
                                <span className="rounded-md bg-white/[0.06] px-2 py-0.5 font-mono text-[10px] text-slate-400">
                                  {grp.subgroups.length}{' '}
                                  {grp.subgroups.length === 1 ? 'subgrupo' : 'subgrupos'}
                                </span>
                              </div>
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-400 tabular-nums">
                              {formatQty(grp.beforeDiff)}
                            </td>
                            <td className="px-4 py-3 text-right font-mono font-bold text-white tabular-nums">
                              {formatQty(grp.afterDiff)}
                            </td>
                            <td className="px-4 py-3 text-right font-mono font-semibold tabular-nums">
                              {grp.deltaDiff < -0.001 ? (
                                <span className="inline-flex items-center gap-1 text-emerald-400">
                                  <ArrowDown className="h-3 w-3" />
                                  {formatSignedQty(grp.deltaDiff)}
                                </span>
                              ) : grp.deltaDiff > 0.001 ? (
                                <span className="inline-flex items-center gap-1 text-amber-400">
                                  <ArrowUp className="h-3 w-3" />
                                  {formatSignedQty(grp.deltaDiff)}
                                </span>
                              ) : (
                                <span className="inline-flex items-center gap-1 text-slate-500">
                                  <Minus className="h-3 w-3" />0
                                </span>
                              )}
                            </td>
                            <td className="px-4 py-3 text-right font-mono text-slate-200 tabular-nums">
                              {formatBrl(grp.afterValue)}
                            </td>
                            <td
                              className={`px-4 py-3 text-right font-mono font-semibold tabular-nums ${
                                grp.deltaValue < -0.01
                                  ? 'text-emerald-400'
                                  : grp.deltaValue > 0.01
                                    ? 'text-amber-400'
                                    : 'text-slate-500'
                              }`}
                            >
                              {formatSignedBrl(grp.deltaValue)}
                            </td>
                            <td className="px-5 py-3 text-right font-mono text-red-300 tabular-nums">
                              {formatQty(grp.afterAdjustableDiff)}
                              {Math.abs(grp.deltaAdjustableDiff) >= 0.001 && (
                                <span className="ml-1.5 text-[10px] text-slate-400">
                                  ({formatSignedQty(grp.deltaAdjustableDiff)})
                                </span>
                              )}
                            </td>
                          </tr>

                          {isOpen &&
                            grp.subgroups.map((sub) => (
                              <tr
                                key={`${grp.setor}__${sub.estilo}`}
                                className="border-t border-white/[0.04] hover:bg-white/[0.03]"
                              >
                                <td className="py-2 pr-4 pl-12 font-mono text-[11px] text-slate-200">
                                  {sub.estilo}
                                </td>
                                <td className="px-4 py-2 text-right font-mono text-[11px] text-slate-400 tabular-nums">
                                  {formatQty(sub.beforeDiff)}
                                </td>
                                <td className="px-4 py-2 text-right font-mono text-[11px] font-semibold text-white tabular-nums">
                                  {formatQty(sub.afterDiff)}
                                </td>
                                <td
                                  className={`px-4 py-2 text-right font-mono text-[11px] font-semibold tabular-nums ${
                                    sub.deltaDiff < -0.001
                                      ? 'text-emerald-400'
                                      : sub.deltaDiff > 0.001
                                        ? 'text-amber-400'
                                        : 'text-slate-500'
                                  }`}
                                >
                                  {formatSignedQty(sub.deltaDiff)}
                                </td>
                                <td className="px-4 py-2 text-right font-mono text-[11px] text-slate-300 tabular-nums">
                                  {formatBrl(sub.afterValue)}
                                </td>
                                <td
                                  className={`px-4 py-2 text-right font-mono text-[11px] font-semibold tabular-nums ${
                                    sub.deltaValue < -0.01
                                      ? 'text-emerald-400'
                                      : sub.deltaValue > 0.01
                                        ? 'text-amber-400'
                                        : 'text-slate-500'
                                  }`}
                                >
                                  {formatSignedBrl(sub.deltaValue)}
                                </td>
                                <td className="px-5 py-2 text-right font-mono text-[11px] text-red-300 tabular-nums">
                                  {formatQty(sub.afterAdjustableDiff)}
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
        </div>
      )}
    </div>
  );
};

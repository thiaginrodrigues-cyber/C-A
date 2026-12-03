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
  GeneralStockFileRecord,
  GeneralStockMappingConfig,
} from '../types/warehouse';
import { exportRowsToXlsx, formatPtBrNumber } from '../utils/excelParser';
import {
  computeGeneralStockComparison,
  computeGeneralStockHistory,
  normalizePlainText,
} from '../utils/generalStockEngine';
import { sortGeneralStockFilesChronologically } from '../utils/snapshotStorage';

interface GeneralStockHistoryViewProps {
  reports: GeneralStockFileRecord[];
  mapping: GeneralStockMappingConfig | null;
  onRequestUploadReport?: () => void;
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

export const GeneralStockHistoryView: React.FC<GeneralStockHistoryViewProps> = ({
  reports,
  mapping,
  onRequestUploadReport,
  readOnly = false,
  accentHex = '#3B82F6',
  accentSoftHex = '#60A5FA',
}) => {
  const orderedReports = useMemo(
    () => sortGeneralStockFilesChronologically(reports),
    [reports]
  );

  const uid = useId();
  const [beforeId, setBeforeId] = useState<string>('');
  const [afterId, setAfterId] = useState<string>('');
  const [expandedHistoryId, setExpandedHistoryId] = useState<string | null>(null);
  const [expandedPhases, setExpandedPhases] = useState<Record<string, boolean>>({});
  const [searchTerm, setSearchTerm] = useState('');
  const [onlyChanged, setOnlyChanged] = useState(false);

  const effectiveAfter = useMemo(() => {
    if (orderedReports.length === 0) return null;
    const latest = orderedReports[orderedReports.length - 1] ?? null;
    return orderedReports.find((r) => r.id === afterId) ?? latest;
  }, [orderedReports, afterId]);

  const effectiveBefore = useMemo(() => {
    if (orderedReports.length === 0) return null;
    if (orderedReports.length === 1) return orderedReports[0] ?? null;
    const prevDefault =
      orderedReports[Math.max(0, orderedReports.length - 2)] ?? orderedReports[0] ?? null;
    const selected = orderedReports.find((r) => r.id === beforeId);
    if (selected && (!effectiveAfter || selected.id !== effectiveAfter.id)) {
      return selected;
    }
    return prevDefault;
  }, [orderedReports, beforeId, effectiveAfter]);

  const { rows: historyRows, periodSummary } = useMemo(
    () => computeGeneralStockHistory(orderedReports, mapping),
    [orderedReports, mapping]
  );

  const comparison = useMemo(() => {
    if (!effectiveBefore || !effectiveAfter) return null;
    return computeGeneralStockComparison(effectiveBefore, effectiveAfter, mapping);
  }, [effectiveBefore, effectiveAfter, mapping]);

  const filteredCategories = useMemo(() => {
    if (!comparison) return [];
    const q = normalizePlainText(searchTerm);
    return comparison.categories
      .map((cat) => {
        const catMatches = q ? normalizePlainText(cat.category).includes(q) : true;
        const filteredVars = cat.variations.filter((v) => {
          if (
            onlyChanged &&
            Math.abs(v.deltaL) < 0.001 &&
            Math.abs(v.deltaM) < 0.001 &&
            Math.abs(v.deltaDiff) < 0.001
          ) {
            return false;
          }
          if (q && !catMatches && !normalizePlainText(v.rawPosition).includes(q)) {
            return false;
          }
          return true;
        });

        const hasCatDelta =
          Math.abs(cat.deltaL) >= 0.001 ||
          Math.abs(cat.deltaM) >= 0.001 ||
          Math.abs(cat.deltaDiff) >= 0.001;

        if (onlyChanged && !hasCatDelta && filteredVars.length === 0) return null;
        if (q && !catMatches && filteredVars.length === 0) return null;
        if (
          !q &&
          !onlyChanged &&
          Math.abs(cat.beforeL) < 0.001 &&
          Math.abs(cat.afterL) < 0.001 &&
          Math.abs(cat.beforeM) < 0.001 &&
          Math.abs(cat.afterM) < 0.001
        ) {
          return null;
        }
        return { ...cat, variations: filteredVars };
      })
      .filter((c): c is NonNullable<typeof c> => Boolean(c));
  }, [comparison, searchTerm, onlyChanged]);

  const allExpanded =
    filteredCategories.length > 0 &&
    filteredCategories.every((c) => Boolean(expandedPhases[c.category]));

  const toggleExpandAll = () => {
    if (allExpanded) {
      setExpandedPhases({});
    } else {
      const next: Record<string, boolean> = {};
      for (const c of filteredCategories) next[c.category] = true;
      setExpandedPhases(next);
    }
  };

  const handleExportComparison = () => {
    if (!comparison) return;
    const header = [
      'FASE',
      'Posição / Variação',
      `${comparison.headers.colL} (${comparison.beforeDateLabel})`,
      `${comparison.headers.colL} (${comparison.afterDateLabel})`,
      `Δ ${comparison.headers.colL}`,
      `${comparison.headers.colM} (${comparison.beforeDateLabel})`,
      `${comparison.headers.colM} (${comparison.afterDateLabel})`,
      `Δ ${comparison.headers.colM}`,
      `${comparison.headers.colN} (${comparison.beforeDateLabel})`,
      `${comparison.headers.colN} (${comparison.afterDateLabel})`,
      `Δ ${comparison.headers.colN}`,
    ];
    const body: (string | number)[][] = [];
    for (const cat of filteredCategories) {
      body.push([
        cat.category,
        'TOTAL DA FASE',
        cat.beforeL,
        cat.afterL,
        cat.deltaL,
        cat.beforeM,
        cat.afterM,
        cat.deltaM,
        cat.beforeDiff,
        cat.afterDiff,
        cat.deltaDiff,
      ]);
      for (const v of cat.variations) {
        body.push([
          cat.category,
          v.rawPosition,
          v.beforeL,
          v.afterL,
          v.deltaL,
          v.beforeM,
          v.afterM,
          v.deltaM,
          v.beforeDiff,
          v.afterDiff,
          v.deltaDiff,
        ]);
      }
    }
    exportRowsToXlsx(
      `comparativo_estoque_geral_${comparison.beforeDateLabel.replace(/\//g, '-')}_vs_${comparison.afterDateLabel.replace(/\//g, '-')}.xlsx`,
      'Comparativo_Estoque',
      [header, ...body]
    );
  };

  if (orderedReports.length === 0) {
    return (
      <div className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/55 p-8 text-center backdrop-blur-md">
        <p className="text-sm font-semibold text-white">
          Nenhum Relatório de Estoque CDA carregado para histórico
        </p>
        <p className="mt-1.5 text-xs text-slate-400">
          Anexe relatórios diários de Estoque CDA para acompanhar a evolução de On Hand, Allocated e QTY Alocavel.
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      {orderedReports.length < 2 && (
        <div
          className="glow-card rounded-2xl border border-white/[0.1] bg-[#101217]/55 p-5 backdrop-blur-md"
          style={{ '--beam-speed': '6.5s' } as React.CSSProperties}
        >
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div>
              <h2 className="text-sm font-semibold text-white">
                Primeiro relatório CDA registrado ({historyRows[0]?.dateLabel})
              </h2>
              <p className="mt-1 text-xs leading-relaxed text-slate-300">
                Anexe mais relatórios diários para acompanhar a{' '}
                <strong className="text-white">evolução diária por FASE</strong> e o{' '}
                <strong className="text-emerald-300">comparativo entre datas</strong>.
              </p>
            </div>
            {!readOnly && onRequestUploadReport && (
              <button
                type="button"
                onClick={onRequestUploadReport}
                className="inline-flex items-center gap-2 rounded-full px-4 py-2 text-xs font-medium text-white transition-opacity hover:opacity-90 whitespace-nowrap shrink-0"
                style={{ backgroundColor: accentHex }}
              >
                <Upload className="h-3.5 w-3.5" />
                Anexar Novo Relatório CDA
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
            HISTÓRICO DIÁRIO · ESTOQUE GERAL
          </h3>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-white/[0.08] bg-white/[0.02] text-slate-400">
                <th className="px-5 py-2.5 font-semibold">Data</th>
                <th className="px-4 py-2.5 text-right font-semibold">
                  {comparison?.headers.colL || 'On Hand'}
                </th>
                <th className="px-4 py-2.5 text-right font-semibold">
                  {comparison?.headers.colM || 'Allocated'}
                </th>
                <th className="px-4 py-2.5 text-right font-semibold">
                  {comparison?.headers.colN || 'QTY Alocavel'}
                </th>
                <th className="px-4 py-2.5 text-right font-semibold">Δ On Hand</th>
                <th className="px-5 py-2.5 text-right font-semibold">Δ Alocavel</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-white/[0.05]">
              {historyRows.map((row) => {
                const isExpanded = expandedHistoryId === row.report.id;
                const activePhaseDeltas = row.phaseDeltas.filter(
                  (p) =>
                    Math.abs(p.currL) > 0.001 ||
                    Math.abs(p.prevL) > 0.001 ||
                    Math.abs(p.deltaL) > 0.001
                );

                return (
                  <React.Fragment key={row.report.id}>
                    <tr
                      onClick={() =>
                        setExpandedHistoryId((prev) =>
                          prev === row.report.id ? null : row.report.id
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

                      <td className="px-4 py-3 text-right align-top font-mono font-semibold text-cyan-200 tabular-nums">
                        {formatQty(row.totalL)}
                      </td>

                      <td className="px-4 py-3 text-right align-top font-mono text-violet-200 tabular-nums">
                        {formatQty(row.totalM)}
                      </td>

                      <td className="px-4 py-3 text-right align-top font-mono font-bold text-white tabular-nums">
                        {formatQty(row.diff)}
                      </td>

                      <td className="px-4 py-3 text-right align-top font-mono font-semibold tabular-nums">
                        {row.deltaL === null ? (
                          <span className="text-slate-500">Base</span>
                        ) : row.deltaL < -0.001 ? (
                          <span className="inline-flex items-center gap-1 text-emerald-400">
                            <ArrowDown className="h-3 w-3" />
                            {formatSignedQty(row.deltaL)}
                          </span>
                        ) : row.deltaL > 0.001 ? (
                          <span className="inline-flex items-center gap-1 text-amber-400">
                            <ArrowUp className="h-3 w-3" />
                            {formatSignedQty(row.deltaL)}
                          </span>
                        ) : (
                          <span className="text-slate-500">0</span>
                        )}
                      </td>

                      <td className="px-5 py-3 text-right align-top font-mono font-semibold tabular-nums">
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
                    </tr>

                    {isExpanded && (
                      <tr className="bg-[#0B0E14]/90">
                        <td colSpan={6} className="px-5 py-4">
                          <div className="rounded-xl border border-white/[0.08] bg-[#101217]/80 p-4">
                            <div className="mb-3 font-mono text-[11px] font-semibold text-white">
                              DETALHAMENTO POR FASE NO DIA {row.dateLabel}
                            </div>
                            <div className="overflow-x-auto">
                              <table className="w-full border-collapse text-left font-mono text-[11px]">
                                <thead>
                                  <tr className="border-b border-white/[0.08] text-slate-400">
                                    <th className="py-2 pr-3 font-medium">FASE</th>
                                    <th className="py-2 px-3 text-right font-medium">
                                      Anterior (On Hand)
                                    </th>
                                    <th className="py-2 px-3 text-right font-medium">
                                      Atual (On Hand)
                                    </th>
                                    <th className="py-2 px-3 text-right font-medium">Δ On Hand</th>
                                    <th className="py-2 px-3 text-right font-medium">
                                      Atual (Alocável)
                                    </th>
                                    <th className="py-2 pl-3 text-right font-medium">
                                      Δ Alocável
                                    </th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-white/[0.05]">
                                  {activePhaseDeltas.map((pd) => (
                                    <tr key={pd.category} className="hover:bg-white/[0.02]">
                                      <td className="py-2 pr-3 font-semibold text-white">
                                        <span className="inline-flex items-center gap-2">
                                          <span
                                            className="h-2 w-2 rounded-full shrink-0"
                                            style={{ backgroundColor: pd.color }}
                                          />
                                          {pd.category}
                                        </span>
                                      </td>
                                      <td className="py-2 px-3 text-right text-slate-400 tabular-nums">
                                        {row.deltaL === null ? '—' : formatQty(pd.prevL)}
                                      </td>
                                      <td className="py-2 px-3 text-right text-cyan-200 tabular-nums">
                                        {formatQty(pd.currL)}
                                      </td>
                                      <td
                                        className={`py-2 px-3 text-right font-semibold tabular-nums ${
                                          row.deltaL === null
                                            ? 'text-slate-500'
                                            : pd.deltaL < -0.001
                                              ? 'text-emerald-400'
                                              : pd.deltaL > 0.001
                                                ? 'text-amber-400'
                                                : 'text-slate-500'
                                        }`}
                                      >
                                        {row.deltaL === null
                                          ? 'Base'
                                          : formatSignedQty(pd.deltaL)}
                                      </td>
                                      <td className="py-2 px-3 text-right text-white tabular-nums">
                                        {formatQty(pd.currDiff)}
                                      </td>
                                      <td
                                        className={`py-2 pl-3 text-right font-semibold tabular-nums ${
                                          row.deltaDiff === null
                                            ? 'text-slate-500'
                                            : pd.deltaDiff < -0.001
                                              ? 'text-emerald-400'
                                              : pd.deltaDiff > 0.001
                                                ? 'text-amber-400'
                                                : 'text-slate-500'
                                        }`}
                                      >
                                        {row.deltaDiff === null
                                          ? 'Base'
                                          : formatSignedQty(pd.deltaDiff)}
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
                  </React.Fragment>
                );
              })}
            </tbody>

            {periodSummary && (
              <tfoot>
                <tr className="border-t border-white/[0.12] bg-white/[0.04] font-mono text-xs">
                  <td className="px-5 py-3 font-bold text-white">
                    VARIAÇÃO DO PERÍODO ({periodSummary.firstDateLabel} → {periodSummary.lastDateLabel})
                  </td>
                  <td className="px-4 py-3 text-right font-bold text-cyan-200 tabular-nums">
                    {formatQty(periodSummary.lastL)}
                  </td>
                  <td className="px-4 py-3 text-right font-bold text-slate-400 tabular-nums">
                    Base: {formatQty(periodSummary.firstL)}
                  </td>
                  <td className="px-4 py-3 text-right font-bold text-white tabular-nums">
                    {formatQty(periodSummary.lastDiff)}
                  </td>
                  <td
                    className={`px-4 py-3 text-right font-bold tabular-nums ${
                      periodSummary.netDeltaL < -0.001
                        ? 'text-emerald-400'
                        : periodSummary.netDeltaL > 0.001
                          ? 'text-amber-400'
                          : 'text-slate-400'
                    }`}
                  >
                    {formatSignedQty(periodSummary.netDeltaL)}
                  </td>
                  <td
                    className={`px-5 py-3 text-right font-bold tabular-nums ${
                      periodSummary.netDeltaDiff < -0.001
                        ? 'text-emerald-400'
                        : periodSummary.netDeltaDiff > 0.001
                          ? 'text-amber-400'
                          : 'text-slate-400'
                    }`}
                  >
                    {formatSignedQty(periodSummary.netDeltaDiff)}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

      {/* COMPARATIVO ENTRE DATAS */}
      {orderedReports.length >= 2 && comparison && effectiveBefore && effectiveAfter && (
        <div
          className="glow-card relative z-20 overflow-hidden rounded-2xl border border-white/[0.08] bg-[#101217]/55 backdrop-blur-md"
          style={{ '--beam-delay': '-0.9s', '--beam-speed': '8.5s' } as React.CSSProperties}
        >
          {/* Selectors + Summary Bar */}
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.06] px-5 py-3">
            <div className="flex flex-wrap items-center gap-2 font-mono text-[11px]">
              <span className="text-slate-400">COMPARATIVO:</span>
              <select
                id={`${uid}-before`}
                name="general-stock-before"
                aria-label="Data anterior Estoque Geral"
                value={effectiveBefore.id}
                onChange={(e) => setBeforeId(e.target.value)}
                className="h-7 rounded-full border border-white/15 bg-[#0B0D11] px-3 text-[11px] text-slate-200 focus:outline-none"
              >
                {orderedReports.map((r, idx) => (
                  <option key={r.id} value={r.id}>
                    Ant: {historyRows[idx]?.dateLabel}
                  </option>
                ))}
              </select>
              <span className="text-slate-500">→</span>
              <select
                id={`${uid}-after`}
                name="general-stock-after"
                aria-label="Data atual Estoque Geral"
                value={effectiveAfter.id}
                onChange={(e) => setAfterId(e.target.value)}
                className="h-7 rounded-full border border-white/15 bg-[#0B0D11] px-3 text-[11px] text-white focus:outline-none"
              >
                {orderedReports.map((r, idx) => (
                  <option key={r.id} value={r.id}>
                    Atual: {historyRows[idx]?.dateLabel}
                  </option>
                ))}
              </select>
            </div>

            <div className="flex flex-wrap items-center gap-4 font-mono text-[11px] tabular-nums">
              <span className="text-slate-400">
                Δ On Hand:{' '}
                <strong
                  className={
                    comparison.totals.deltaL < -0.001
                      ? 'text-emerald-400'
                      : comparison.totals.deltaL > 0.001
                        ? 'text-amber-400'
                        : 'text-slate-200'
                  }
                >
                  {formatSignedQty(comparison.totals.deltaL)}
                </strong>
              </span>
              <span className="text-slate-400">
                Δ Alocavel:{' '}
                <strong
                  className={
                    comparison.totals.deltaDiff < -0.001
                      ? 'text-emerald-400'
                      : comparison.totals.deltaDiff > 0.001
                        ? 'text-amber-400'
                        : 'text-slate-200'
                  }
                >
                  {formatSignedQty(comparison.totals.deltaDiff)}
                </strong>
              </span>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-4 border-b border-white/[0.08] px-5 py-3.5">
            <div>
              <h3 className="text-sm font-semibold text-white">
                Comparativo por FASE e Posição
              </h3>
              <p className="mt-0.5 text-[11px] text-slate-400">
                {comparison.beforeDateLabel} × {comparison.afterDateLabel}
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-3">
              <div className="relative">
                <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
                <input
                  id={`${uid}-search`}
                  name="general-stock-history-search"
                  type="text"
                  aria-label="Buscar fase ou posição no histórico"
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  placeholder="Buscar FASE ou posição..."
                  className="h-8 w-48 rounded-full border border-white/10 bg-[#0B0D11]/90 pl-8 pr-3 text-xs text-white placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
                />
              </div>

              <label
                htmlFor={`${uid}-only-changed`}
                className="flex cursor-pointer items-center gap-2 text-xs text-slate-300 select-none"
              >
                <input
                  id={`${uid}-only-changed`}
                  name="general-stock-only-changed"
                  type="checkbox"
                  checked={onlyChanged}
                  onChange={(e) => setOnlyChanged(e.target.checked)}
                  className="h-3.5 w-3.5 rounded border-white/20 bg-[#0B0D11] text-blue-600"
                />
                Apenas alterados
              </label>

              {filteredCategories.length > 0 && (
                <button
                  type="button"
                  onClick={toggleExpandAll}
                  className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-[#0B0D11]/90 px-3 py-1.5 text-xs font-medium text-slate-200 hover:border-white/30 whitespace-nowrap shrink-0"
                >
                  {allExpanded ? 'Recolher fases' : 'Expandir fases'}
                </button>
              )}

              <button
                type="button"
                onClick={handleExportComparison}
                disabled={filteredCategories.length === 0}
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
                  <th className="px-5 py-3 font-semibold">FASE / Posição</th>
                  <th className="px-4 py-3 text-right font-semibold">
                    {comparison.headers.colL} ({comparison.beforeDateLabel})
                  </th>
                  <th className="px-4 py-3 text-right font-semibold">
                    {comparison.headers.colL} ({comparison.afterDateLabel})
                  </th>
                  <th className="px-4 py-3 text-right font-semibold">Δ On Hand</th>
                  <th className="px-4 py-3 text-right font-semibold">
                    {comparison.headers.colN} ({comparison.beforeDateLabel})
                  </th>
                  <th className="px-4 py-3 text-right font-semibold">
                    {comparison.headers.colN} ({comparison.afterDateLabel})
                  </th>
                  <th className="px-5 py-3 text-right font-semibold">Δ Alocavel</th>
                </tr>
              </thead>
              <tbody>
                {filteredCategories.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="px-5 py-10 text-center text-slate-500">
                      Nenhuma alteração encontrada para os filtros aplicados.
                    </td>
                  </tr>
                ) : (
                  filteredCategories.map((cat) => {
                    const isOpen = Boolean(expandedPhases[cat.category]);
                    return (
                      <React.Fragment key={cat.category}>
                        <tr
                          onClick={() =>
                            setExpandedPhases((prev) => ({
                              ...prev,
                              [cat.category]: !prev[cat.category],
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
                              <span
                                className="h-2.5 w-2.5 rounded-full shrink-0"
                                style={{ backgroundColor: cat.color }}
                              />
                              <span className="font-semibold text-white">{cat.category}</span>
                              <span className="rounded-md bg-white/[0.06] px-2 py-0.5 font-mono text-[10px] text-slate-400">
                                {cat.variations.length}{' '}
                                {cat.variations.length === 1 ? 'posição' : 'posições'}
                              </span>
                            </div>
                          </td>
                          <td className="px-4 py-3 text-right font-mono text-slate-400 tabular-nums">
                            {formatQty(cat.beforeL)}
                          </td>
                          <td className="px-4 py-3 text-right font-mono font-semibold text-cyan-200 tabular-nums">
                            {formatQty(cat.afterL)}
                          </td>
                          <td className="px-4 py-3 text-right font-mono font-semibold tabular-nums">
                            {cat.deltaL < -0.001 ? (
                              <span className="inline-flex items-center gap-1 text-emerald-400">
                                <ArrowDown className="h-3 w-3" />
                                {formatSignedQty(cat.deltaL)}
                              </span>
                            ) : cat.deltaL > 0.001 ? (
                              <span className="inline-flex items-center gap-1 text-amber-400">
                                <ArrowUp className="h-3 w-3" />
                                {formatSignedQty(cat.deltaL)}
                              </span>
                            ) : (
                              <span className="inline-flex items-center gap-1 text-slate-500">
                                <Minus className="h-3 w-3" />0
                              </span>
                            )}
                          </td>
                          <td className="px-4 py-3 text-right font-mono text-slate-400 tabular-nums">
                            {formatQty(cat.beforeDiff)}
                          </td>
                          <td className="px-4 py-3 text-right font-mono font-bold text-white tabular-nums">
                            {formatQty(cat.afterDiff)}
                          </td>
                          <td className="px-5 py-3 text-right font-mono font-semibold tabular-nums">
                            {cat.deltaDiff < -0.001 ? (
                              <span className="inline-flex items-center gap-1 text-emerald-400">
                                <ArrowDown className="h-3 w-3" />
                                {formatSignedQty(cat.deltaDiff)}
                              </span>
                            ) : cat.deltaDiff > 0.001 ? (
                              <span className="inline-flex items-center gap-1 text-amber-400">
                                <ArrowUp className="h-3 w-3" />
                                {formatSignedQty(cat.deltaDiff)}
                              </span>
                            ) : (
                              <span className="inline-flex items-center gap-1 text-slate-500">
                                <Minus className="h-3 w-3" />0
                              </span>
                            )}
                          </td>
                        </tr>

                        {isOpen &&
                          cat.variations.map((v) => (
                            <tr
                              key={`${cat.category}__${v.rawPosition}`}
                              className="border-t border-white/[0.04] hover:bg-white/[0.03]"
                            >
                              <td className="py-2 pr-4 pl-12 font-mono text-[11px] text-slate-200">
                                <span className="inline-flex items-center gap-2">
                                  <Calendar
                                    className="h-3 w-3 shrink-0 opacity-60"
                                    style={{ color: accentSoftHex }}
                                  />
                                  {v.rawPosition}
                                </span>
                              </td>
                              <td className="px-4 py-2 text-right font-mono text-[11px] text-slate-400 tabular-nums">
                                {formatQty(v.beforeL)}
                              </td>
                              <td className="px-4 py-2 text-right font-mono text-[11px] text-cyan-200 tabular-nums">
                                {formatQty(v.afterL)}
                              </td>
                              <td
                                className={`px-4 py-2 text-right font-mono text-[11px] font-semibold tabular-nums ${
                                  v.deltaL < -0.001
                                    ? 'text-emerald-400'
                                    : v.deltaL > 0.001
                                      ? 'text-amber-400'
                                      : 'text-slate-500'
                                }`}
                              >
                                {formatSignedQty(v.deltaL)}
                              </td>
                              <td className="px-4 py-2 text-right font-mono text-[11px] text-slate-400 tabular-nums">
                                {formatQty(v.beforeDiff)}
                              </td>
                              <td className="px-4 py-2 text-right font-mono text-[11px] font-semibold text-white tabular-nums">
                                {formatQty(v.afterDiff)}
                              </td>
                              <td
                                className={`px-5 py-2 text-right font-mono text-[11px] font-semibold tabular-nums ${
                                  v.deltaDiff < -0.001
                                    ? 'text-emerald-400'
                                    : v.deltaDiff > 0.001
                                      ? 'text-amber-400'
                                      : 'text-slate-500'
                                }`}
                              >
                                {formatSignedQty(v.deltaDiff)}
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
      )}
    </div>
  );
};

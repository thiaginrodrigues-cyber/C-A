import React, { useId, useMemo } from 'react';
import { Download, Plus, Trash2 } from 'lucide-react';
import type {
  AggregationType,
  CustomExplorerConfig,
  CustomFilterRule,
  FilterOperator,
  ParsedSheetData,
  SheetColumnInfo,
} from '../types/warehouse';
import {
  exportRowsToXlsx,
  formatPtBrNumber,
  runCustomExplorerQuery,
} from '../utils/excelParser';

interface CustomExplorerViewProps {
  sheet: ParsedSheetData;
  columns: SheetColumnInfo[];
  hasHeaderRow: boolean;
  config: CustomExplorerConfig;
  onChangeConfig: (next: CustomExplorerConfig) => void;
}

const AGGREGATION_LABELS: Record<AggregationType, string> = {
  sum: 'Soma',
  count: 'Contagem de Linhas',
  avg: 'Média',
  min: 'Mínimo',
  max: 'Máximo',
};

const OPERATOR_LABELS: Record<FilterOperator, string> = {
  contains: 'Contém',
  equals: 'Igual a',
  not_equals: 'Diferente de',
  gt: 'Maior que (>)',
  gte: 'Maior ou igual (>=)',
  lt: 'Menor que (<)',
  lte: 'Menor ou igual (<=)',
};

export const CustomExplorerView: React.FC<CustomExplorerViewProps> = ({
  sheet,
  columns,
  hasHeaderRow,
  config,
  onChangeConfig,
}) => {
  const uid = useId();
  const result = useMemo(
    () => runCustomExplorerQuery(sheet, hasHeaderRow, config),
    [sheet, hasHeaderRow, config]
  );

  const addFilter = () => {
    const newRule: CustomFilterRule = {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      colLetter: columns[2]?.letter || columns[0]?.letter || 'A',
      operator: 'contains',
      value: '',
    };
    onChangeConfig({ ...config, filters: [...config.filters, newRule] });
  };

  const updateFilter = (id: string, patch: Partial<CustomFilterRule>) => {
    onChangeConfig({
      ...config,
      filters: config.filters.map((f) => (f.id === id ? { ...f, ...patch } : f)),
    });
  };

  const removeFilter = (id: string) => {
    onChangeConfig({
      ...config,
      filters: config.filters.filter((f) => f.id !== id),
    });
  };

  const maxBarValue = useMemo(() => {
    return result.groups.reduce((m, g) => Math.max(m, g.value), 0) || 1;
  }, [result.groups]);

  const handleExport = () => {
    const groupCol = columns.find((c) => c.letter === config.groupByCol);
    const valCol = columns.find((c) => c.letter === config.valueCol);
    const header = [
      `${groupCol?.header || config.groupByCol} (${config.groupByCol})`,
      'Linhas',
      `${AGGREGATION_LABELS[config.aggregation]} (${valCol?.header || config.valueCol})`,
      ...result.compareKeys.slice(0, 12),
    ];
    const body = result.groups.map((g) => [
      g.groupKey,
      g.count,
      Number(g.value.toFixed(2)),
      ...result.compareKeys.slice(0, 12).map((ck) => Number((g.byCompareKey[ck] || 0).toFixed(2))),
    ]);
    exportRowsToXlsx('explorador_criterios_custom.xlsx', 'Criterios_Custom', [header, ...body]);
  };

  return (
    <div className="space-y-6">
      <div className="rounded-2xl border border-white/[0.09] bg-[#101217]/65 p-5 backdrop-blur-md">
        <div className="flex flex-wrap items-center justify-between gap-4 border-b border-white/[0.08] pb-4">
          <div>
            <h2 className="text-sm font-semibold text-white">
              Explorador Dinâmico por Critérios
            </h2>
            <p className="mt-0.5 text-xs text-slate-400">
              Agrupe, calcule e filtre quaisquer colunas da planilha.
            </p>
          </div>
          <button
            type="button"
            onClick={handleExport}
            disabled={result.groups.length === 0}
            className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-[#0B0D11] px-3.5 py-1.5 text-xs font-medium text-slate-200 hover:border-white/30 disabled:opacity-40 whitespace-nowrap shrink-0"
          >
            <Download className="h-3.5 w-3.5" />
            Exportar (.xlsx)
          </button>
        </div>

        <div className="mt-4 grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
          <div>
            <label htmlFor={`${uid}-group-col`} className="block text-xs font-medium text-slate-300">
              Agrupar por
            </label>
            <select
              id={`${uid}-group-col`}
              name="explorer-group-col"
              value={config.groupByCol}
              onChange={(e) => onChangeConfig({ ...config, groupByCol: e.target.value })}
              className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
            >
              {columns.map((c) => (
                <option key={c.letter} value={c.letter}>
                  {c.letter} — {c.header}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor={`${uid}-value-col`} className="block text-xs font-medium text-slate-300">
              Coluna de Valor
            </label>
            <select
              id={`${uid}-value-col`}
              name="explorer-value-col"
              value={config.valueCol}
              onChange={(e) => onChangeConfig({ ...config, valueCol: e.target.value })}
              className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
            >
              {columns.map((c) => (
                <option key={c.letter} value={c.letter}>
                  {c.letter} — {c.header}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor={`${uid}-agg`} className="block text-xs font-medium text-slate-300">
              Cálculo
            </label>
            <select
              id={`${uid}-agg`}
              name="explorer-aggregation"
              value={config.aggregation}
              onChange={(e) =>
                onChangeConfig({ ...config, aggregation: e.target.value as AggregationType })
              }
              className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 text-xs text-white focus:border-blue-500 focus:outline-none"
            >
              {Object.entries(AGGREGATION_LABELS).map(([k, label]) => (
                <option key={k} value={k}>
                  {label}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor={`${uid}-compare-col`} className="block text-xs font-medium text-slate-300">
              Comparar por Coluna (Opcional)
            </label>
            <select
              id={`${uid}-compare-col`}
              name="explorer-compare-col"
              value={config.compareCol}
              onChange={(e) => onChangeConfig({ ...config, compareCol: e.target.value })}
              className="mt-1.5 h-9 w-full rounded-lg border border-white/10 bg-[#0B0D11] px-3 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
            >
              <option value="">Sem quebra comparativa</option>
              {columns.map((c) => (
                <option key={c.letter} value={c.letter}>
                  {c.letter} — {c.header}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="mt-5 border-t border-white/[0.08] pt-4">
          <div className="flex items-center justify-between">
            <span className="text-xs font-medium text-slate-300">
              Regras de Filtro ({config.filters.length})
            </span>
            <button
              type="button"
              onClick={addFilter}
              className="inline-flex items-center gap-1.5 rounded-full border border-blue-500/40 bg-blue-500/10 px-3.5 py-1.5 text-xs font-medium text-blue-300 hover:bg-blue-500/20 whitespace-nowrap shrink-0"
            >
              <Plus className="h-3.5 w-3.5" />
              Adicionar Critério
            </button>
          </div>

          {config.filters.length > 0 && (
            <div className="mt-3 space-y-2.5">
              {config.filters.map((rule) => (
                <div key={rule.id} className="flex flex-wrap items-center gap-2">
                  <select
                    id={`${uid}-rule-${rule.id}-col`}
                    name={`explorer-filter-col-${rule.id}`}
                    aria-label="Coluna do filtro"
                    value={rule.colLetter}
                    onChange={(e) => updateFilter(rule.id, { colLetter: e.target.value })}
                    className="h-9 rounded-lg border border-white/10 bg-[#0B0D11] px-2.5 font-mono text-xs text-white focus:border-blue-500 focus:outline-none"
                  >
                    {columns.map((c) => (
                      <option key={c.letter} value={c.letter}>
                        {c.letter} — {c.header}
                      </option>
                    ))}
                  </select>

                  <select
                    id={`${uid}-rule-${rule.id}-op`}
                    name={`explorer-filter-op-${rule.id}`}
                    aria-label="Operador do filtro"
                    value={rule.operator}
                    onChange={(e) =>
                      updateFilter(rule.id, { operator: e.target.value as FilterOperator })
                    }
                    className="h-9 rounded-lg border border-white/10 bg-[#0B0D11] px-2.5 text-xs text-white focus:border-blue-500 focus:outline-none"
                  >
                    {Object.entries(OPERATOR_LABELS).map(([k, label]) => (
                      <option key={k} value={k}>
                        {label}
                      </option>
                    ))}
                  </select>

                  <input
                    id={`${uid}-rule-${rule.id}-val`}
                    name={`explorer-filter-val-${rule.id}`}
                    aria-label="Valor do critério"
                    type="text"
                    value={rule.value}
                    onChange={(e) => updateFilter(rule.id, { value: e.target.value })}
                    placeholder="Valor do critério..."
                    className="h-9 min-w-[180px] flex-1 rounded-lg border border-white/10 bg-[#0B0D11] px-3 text-xs text-white placeholder:text-slate-500 focus:border-blue-500 focus:outline-none"
                  />

                  <button
                    type="button"
                    onClick={() => removeFilter(rule.id)}
                    title="Remover critério"
                    className="flex h-9 w-9 items-center justify-center rounded-lg border border-white/10 text-slate-400 hover:border-red-500/40 hover:bg-red-500/10 hover:text-red-400"
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>

      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        <div className="rounded-2xl border border-white/[0.09] bg-[#101217]/65 p-5 backdrop-blur-md lg:col-span-5">
          <div className="flex items-center justify-between border-b border-white/[0.08] pb-3">
            <h3 className="text-sm font-semibold text-white">Ranking Top 12 Grupos</h3>
            <span className="font-mono text-xs text-slate-400 tabular-nums">
              {formatPtBrNumber(result.matchedRowCount)} linhas
            </span>
          </div>

          {result.groups.length === 0 ? (
            <div className="py-12 text-center text-xs text-slate-500">
              Nenhuma linha atendeu aos critérios informados.
            </div>
          ) : (
            <div className="mt-4 space-y-3">
              {result.groups.slice(0, 12).map((g) => {
                const widthPct = Math.max((g.value / maxBarValue) * 100, 2);
                return (
                  <div key={g.groupKey} className="space-y-1">
                    <div className="flex items-center justify-between gap-2 text-xs">
                      <span className="truncate font-mono font-medium text-slate-200">
                        {g.groupKey}
                      </span>
                      <span className="font-mono font-semibold text-white tabular-nums">
                        {formatPtBrNumber(g.value, config.aggregation === 'avg' ? 1 : 0)}
                      </span>
                    </div>
                    <div className="h-2 w-full overflow-hidden rounded-full bg-white/[0.06]">
                      <div
                        className="h-full rounded-full bg-cyan-400"
                        style={{ width: `${widthPct}%` }}
                      />
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>

        <div className="overflow-hidden rounded-2xl border border-white/[0.09] bg-[#101217]/65 backdrop-blur-md lg:col-span-7">
          <div className="flex items-center justify-between border-b border-white/[0.08] px-5 py-4">
            <h3 className="text-sm font-semibold text-white">
              Tabela Consolidada ({result.groups.length} grupos)
            </h3>
            <span className="font-mono text-xs font-semibold text-white tabular-nums">
              Total: {formatPtBrNumber(result.totalValue, config.aggregation === 'avg' ? 1 : 0)}
            </span>
          </div>

          <div className="max-h-[420px] overflow-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="sticky top-0 border-b border-white/[0.08] bg-[#14171F] text-slate-400">
                  <th className="px-5 py-3 font-semibold">Grupo ({config.groupByCol})</th>
                  <th className="px-4 py-3 text-right font-semibold">Linhas</th>
                  <th className="px-4 py-3 text-right font-semibold">
                    {AGGREGATION_LABELS[config.aggregation]} ({config.valueCol})
                  </th>
                  {result.compareKeys.slice(0, 6).map((ck) => (
                    <th key={ck} className="px-4 py-3 text-right font-mono font-semibold">
                      {ck}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-white/[0.06]">
                {result.groups.slice(0, 100).map((g) => (
                  <tr key={g.groupKey} className="h-9 hover:bg-white/[0.03]">
                    <td className="px-5 py-2 font-mono font-medium text-white">
                      {g.groupKey}
                    </td>
                    <td className="px-4 py-2 text-right font-mono text-slate-400 tabular-nums">
                      {formatPtBrNumber(g.count)}
                    </td>
                    <td className="px-4 py-2 text-right font-mono font-semibold text-white tabular-nums">
                      {formatPtBrNumber(g.value, config.aggregation === 'avg' ? 1 : 0)}
                    </td>
                    {result.compareKeys.slice(0, 6).map((ck) => (
                      <td
                        key={ck}
                        className="px-4 py-2 text-right font-mono text-slate-300 tabular-nums"
                      >
                        {g.byCompareKey[ck] !== undefined
                          ? formatPtBrNumber(
                              g.byCompareKey[ck],
                              config.aggregation === 'avg' ? 1 : 0
                            )
                          : '—'}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
};

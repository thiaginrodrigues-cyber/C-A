import React, { useMemo, useState } from 'react';
import { Download } from 'lucide-react';
import type { TransientExtractionResult, TransientFamily } from '../types/warehouse';
import { exportRowsToXlsx, formatPtBrNumber } from '../utils/excelParser';

interface DailyMatrixViewProps {
  extraction: TransientExtractionResult;
}

const FAMILIES: TransientFamily[] = ['PICSHORT', 'SUBIDA', 'RUA'];

export const DailyMatrixView: React.FC<DailyMatrixViewProps> = ({ extraction }) => {
  const [granularity, setGranularity] = useState<'family' | 'variation'>('variation');
  const [familyFilter, setFamilyFilter] = useState<'ALL' | TransientFamily>('ALL');

  const days = extraction.days;

  const matrixRows = useMemo(() => {
    const rowMap = new Map<
      string,
      {
        label: string;
        family: TransientFamily;
        byDay: Record<string, number>;
        total: number;
      }
    >();

    for (const rec of extraction.records) {
      if (familyFilter !== 'ALL' && rec.family !== familyFilter) continue;
      const key = granularity === 'family' ? rec.family : rec.normalizedCode;
      let item = rowMap.get(key);
      if (!item) {
        item = { label: key, family: rec.family, byDay: {}, total: 0 };
        rowMap.set(key, item);
      }
      item.byDay[rec.dateKey] = (item.byDay[rec.dateKey] || 0) + rec.quantity;
      item.total += rec.quantity;
    }

    const arr = Array.from(rowMap.values());
    if (granularity === 'family') {
      arr.sort((a, b) => FAMILIES.indexOf(a.family) - FAMILIES.indexOf(b.family));
    } else {
      arr.sort((a, b) => a.label.localeCompare(b.label, 'pt-BR', { numeric: true }));
    }
    return arr;
  }, [extraction.records, granularity, familyFilter]);

  const dayTotals = useMemo(() => {
    const totals: Record<string, number> = {};
    let grandTotal = 0;
    for (const d of days) totals[d.key] = 0;
    for (const row of matrixRows) {
      for (const d of days) {
        totals[d.key] = (totals[d.key] || 0) + (row.byDay[d.key] || 0);
      }
      grandTotal += row.total;
    }
    return { totals, grandTotal };
  }, [matrixRows, days]);

  const handleExport = () => {
    const header = [
      granularity === 'family' ? 'Posição Padrão' : 'Variação / Posição',
      'Grupo',
      ...days.map((d) => d.label),
      'Média/Dia',
      'Acumulado',
    ];
    const body = matrixRows.map((row) => [
      row.label,
      row.family,
      ...days.map((d) => row.byDay[d.key] || 0),
      days.length > 0 ? Number((row.total / days.length).toFixed(1)) : 0,
      row.total,
    ]);
    const footer = [
      'TOTAL',
      '',
      ...days.map((d) => dayTotals.totals[d.key] || 0),
      days.length > 0 ? Number((dayTotals.grandTotal / days.length).toFixed(1)) : 0,
      dayTotals.grandTotal,
    ];
    exportRowsToXlsx('matriz_comparativa_diaria.xlsx', 'Matriz_Diaria', [header, ...body, footer]);
  };

  return (
    <div className="space-y-6">
      <div className="rounded-2xl border border-white/[0.09] bg-[#101217]/65 p-4 backdrop-blur-md">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div>
            <h2 className="text-sm font-semibold text-white">
              Matriz Comparativa por Dia
            </h2>
            <p className="mt-0.5 text-xs text-slate-400">
              Visualização cruzada de todos os dias identificados lado a lado
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-3">
            <div className="flex items-center rounded-full border border-white/[0.08] bg-[#0B0D11] p-1">
              <button
                type="button"
                onClick={() => setGranularity('family')}
                className={`rounded-full px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  granularity === 'family'
                    ? 'bg-[#2563EB] text-white'
                    : 'text-slate-400 hover:text-white'
                }`}
              >
                Consolidado (3 Posições)
              </button>
              <button
                type="button"
                onClick={() => setGranularity('variation')}
                className={`rounded-full px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  granularity === 'variation'
                    ? 'bg-[#2563EB] text-white'
                    : 'text-slate-400 hover:text-white'
                }`}
              >
                Detalhado (Variações)
              </button>
            </div>

            <div className="flex items-center rounded-full border border-white/[0.08] bg-[#0B0D11] p-1">
              <button
                type="button"
                onClick={() => setFamilyFilter('ALL')}
                className={`rounded-full px-2.5 py-1.5 text-xs font-medium whitespace-nowrap shrink-0 ${
                  familyFilter === 'ALL' ? 'bg-white/15 text-white' : 'text-slate-400 hover:text-white'
                }`}
              >
                Todas
              </button>
              {FAMILIES.map((f) => (
                <button
                  key={f}
                  type="button"
                  onClick={() => setFamilyFilter(f)}
                  className={`rounded-full px-2.5 py-1.5 font-mono text-xs font-medium whitespace-nowrap shrink-0 ${
                    familyFilter === f ? 'bg-white/15 text-white' : 'text-slate-400 hover:text-white'
                  }`}
                >
                  {f}
                </button>
              ))}
            </div>

            <button
              type="button"
              onClick={handleExport}
              className="inline-flex items-center gap-1.5 rounded-full border border-white/15 bg-[#0B0D11] px-3.5 py-1.5 text-xs font-medium text-slate-200 hover:border-white/30 whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              Exportar (.xlsx)
            </button>
          </div>
        </div>
      </div>

      <div className="overflow-hidden rounded-2xl border border-white/[0.09] bg-[#101217]/65 backdrop-blur-md">
        {days.length === 0 || matrixRows.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            Nenhum dado disponível para montar a matriz comparativa diária.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-white/[0.08] bg-white/[0.02] text-slate-400">
                  <th className="sticky left-0 z-10 bg-[#13161D]/95 px-5 py-3 font-semibold backdrop-blur-md">
                    {granularity === 'family' ? 'Posição' : 'Posição / Variação'}
                  </th>
                  {granularity === 'variation' && (
                    <th className="px-4 py-3 font-semibold">Grupo</th>
                  )}
                  {days.map((d) => (
                    <th
                      key={d.key}
                      className="px-4 py-3 text-right font-mono font-semibold whitespace-nowrap"
                    >
                      {d.label}
                    </th>
                  ))}
                  <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">
                    Média/Dia
                  </th>
                  <th className="px-5 py-3 text-right font-semibold whitespace-nowrap">
                    Último vs 1º
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-white/[0.06]">
                {matrixRows.map((row) => {
                  const firstDayKey = days[0]?.key;
                  const lastDayKey = days[days.length - 1]?.key;
                  const firstVal = firstDayKey ? row.byDay[firstDayKey] || 0 : 0;
                  const lastVal = lastDayKey ? row.byDay[lastDayKey] || 0 : 0;
                  const diff = lastVal - firstVal;
                  const avg = days.length > 0 ? row.total / days.length : 0;

                  return (
                    <tr key={row.label} className="h-10 hover:bg-white/[0.03]">
                      <td className="sticky left-0 z-10 bg-[#101217]/95 px-5 py-2.5 font-mono font-semibold text-white backdrop-blur-md">
                        {row.label}
                      </td>
                      {granularity === 'variation' && (
                        <td className="px-4 py-2.5 font-mono text-slate-400">{row.family}</td>
                      )}
                      {days.map((d) => {
                        const val = row.byDay[d.key] || 0;
                        return (
                          <td
                            key={d.key}
                            className={`px-4 py-2.5 text-right font-mono tabular-nums ${
                              val === 0 ? 'text-slate-600' : 'text-slate-200'
                            }`}
                          >
                            {formatPtBrNumber(val)}
                          </td>
                        );
                      })}
                      <td className="px-4 py-2.5 text-right font-mono text-slate-400 tabular-nums">
                        {formatPtBrNumber(avg, 1)}
                      </td>
                      <td
                        className={`px-5 py-2.5 text-right font-mono font-medium tabular-nums ${
                          diff > 0
                            ? 'text-amber-400'
                            : diff < 0
                              ? 'text-emerald-400'
                              : 'text-slate-500'
                        }`}
                      >
                        {diff > 0 ? `+${formatPtBrNumber(diff)}` : formatPtBrNumber(diff)}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr className="border-t border-white/15 bg-white/[0.03] font-semibold text-white">
                  <td className="sticky left-0 z-10 bg-[#151821]/95 px-5 py-3 backdrop-blur-md">Total Geral</td>
                  {granularity === 'variation' && <td className="px-4 py-3" />}
                  {days.map((d) => (
                    <td key={d.key} className="px-4 py-3 text-right font-mono tabular-nums">
                      {formatPtBrNumber(dayTotals.totals[d.key] || 0)}
                    </td>
                  ))}
                  <td className="px-4 py-3 text-right font-mono tabular-nums">
                    {formatPtBrNumber(
                      days.length > 0 ? dayTotals.grandTotal / days.length : 0,
                      1
                    )}
                  </td>
                  <td className="px-5 py-3 text-right font-mono tabular-nums">
                    {(() => {
                      const firstKey = days[0]?.key;
                      const lastKey = days[days.length - 1]?.key;
                      const first = firstKey ? dayTotals.totals[firstKey] || 0 : 0;
                      const last = lastKey ? dayTotals.totals[lastKey] || 0 : 0;
                      const diff = last - first;
                      return diff > 0 ? `+${formatPtBrNumber(diff)}` : formatPtBrNumber(diff);
                    })()}
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};

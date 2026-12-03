import React, { useMemo, useState } from 'react';
import type { PickingFamily } from '../types/warehouse';
import { formatPtBrNumber } from '../utils/excelParser';

export interface DailySeriesPoint {
  dateKey: string;
  dateLabel: string;
  PICSHORT: number;
  SUBIDA: number;
  RUA: number;
  total: number;
}

interface TransientBarChartProps {
  data: DailySeriesPoint[];
  enabledFamilies: Record<PickingFamily, boolean>;
  selectedBaseDate: string;
  selectedCompareDate: string;
}

const SERIES_META: { key: PickingFamily; label: string; color: string }[] = [
  { key: 'PICSHORT', label: 'PICSHORT', color: '#1D4ED8' },
  { key: 'SUBIDA', label: 'SUBIDA', color: '#D97706' },
  { key: 'RUA', label: 'RUA', color: '#0F766E' },
];

export const TransientBarChart: React.FC<TransientBarChartProps> = ({
  data,
  enabledFamilies,
  selectedBaseDate,
  selectedCompareDate,
}) => {
  const [mode, setMode] = useState<'grouped' | 'stacked'>('grouped');
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);

  const activeSeries = useMemo(
    () => SERIES_META.filter((s) => enabledFamilies[s.key]),
    [enabledFamilies]
  );

  // Limit visible bars to keep labels crisp if file has many days (show last 14 days by default or all if <= 14)
  const [showAllDays, setShowAllDays] = useState(false);
  const visibleData = useMemo(() => {
    if (showAllDays || data.length <= 12) return data;
    return data.slice(-12);
  }, [data, showAllDays]);

  const maxY = useMemo(() => {
    if (visibleData.length === 0) return 100;
    let max = 0;
    for (const d of visibleData) {
      if (mode === 'stacked') {
        const sum = activeSeries.reduce((acc, s) => acc + d[s.key], 0);
        if (sum > max) max = sum;
      } else {
        for (const s of activeSeries) {
          if (d[s.key] > max) max = d[s.key];
        }
      }
    }
    if (max === 0) return 100;
    const magnitude = Math.pow(10, Math.floor(Math.log10(max)));
    return Math.ceil((max * 1.12) / (magnitude / 2)) * (magnitude / 2);
  }, [visibleData, mode, activeSeries]);

  const chartHeight = 250;
  const paddingTop = 20;
  const paddingBottom = 38;
  const paddingLeft = 56;
  const paddingRight = 16;
  const plotHeight = chartHeight - paddingTop - paddingBottom;
  const viewWidth = 720;
  const plotWidth = viewWidth - paddingLeft - paddingRight;

  const ticks = [0, 0.25, 0.5, 0.75, 1];
  const hoveredPoint = hoveredIdx !== null ? visibleData[hoveredIdx] : null;

  return (
    <div className="rounded-xl border border-slate-200 bg-white p-5">
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-4">
        <div>
          <h3 className="text-sm font-semibold text-slate-900">
            Evolução Diária de Saldo por Posição
          </h3>
          <p className="mt-0.5 text-xs text-slate-500">
            {data.length > 12 && !showAllDays
              ? `Exibindo os últimos 12 dias de ${data.length} encontrados`
              : `${data.length} ${data.length === 1 ? 'dia identificado' : 'dias identificados'}`}
          </p>
        </div>

        <div className="flex items-center gap-3">
          {data.length > 12 && (
            <button
              type="button"
              onClick={() => setShowAllDays((v) => !v)}
              className="text-xs font-medium text-blue-700 hover:underline whitespace-nowrap shrink-0"
            >
              {showAllDays ? 'Mostrar últimos 12' : `Ver todos (${data.length})`}
            </button>
          )}
          <div className="flex items-center rounded-lg bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => setMode('grouped')}
              className={`rounded-md px-3 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                mode === 'grouped'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Lado a Lado
            </button>
            <button
              type="button"
              onClick={() => setMode('stacked')}
              className={`rounded-md px-3 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                mode === 'stacked'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Empilhado
            </button>
          </div>
        </div>
      </div>

      {visibleData.length === 0 ? (
        <div className="flex h-64 items-center justify-center text-sm text-slate-500">
          Nenhum dado encontrado para os critérios selecionados.
        </div>
      ) : (
        <div className="relative mt-4">
          <div className="overflow-x-auto">
            <svg
              viewBox={`0 0 ${viewWidth} ${chartHeight}`}
              className="h-64 w-full min-w-[540px]"
              role="img"
              aria-label="Gráfico comparativo diário de posições transitórias"
            >
              {/* Grid lines */}
              {ticks.map((t) => {
                const y = paddingTop + plotHeight * (1 - t);
                const val = Math.round(maxY * t);
                return (
                  <g key={t}>
                    <line
                      x1={paddingLeft}
                      x2={viewWidth - paddingRight}
                      y1={y}
                      y2={y}
                      stroke="#E2E8F0"
                      strokeDasharray={t === 0 ? undefined : '3 3'}
                    />
                    <text
                      x={paddingLeft - 8}
                      y={y + 4}
                      textAnchor="end"
                      className="fill-slate-500 font-mono text-[10px]"
                    >
                      {formatPtBrNumber(val)}
                    </text>
                  </g>
                );
              })}

              {/* Bars */}
              {visibleData.map((d, i) => {
                const slotWidth = plotWidth / visibleData.length;
                const slotX = paddingLeft + i * slotWidth;
                const isBase = d.dateKey === selectedBaseDate;
                const isCompare = d.dateKey === selectedCompareDate;
                const isHovered = hoveredIdx === i;

                const groupWidth = Math.min(slotWidth * 0.72, 56);
                const groupStart = slotX + (slotWidth - groupWidth) / 2;

                let stackedY = paddingTop + plotHeight;

                return (
                  <g
                    key={d.dateKey}
                    onMouseEnter={() => setHoveredIdx(i)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className="cursor-pointer"
                  >
                    {/* Hover highlight backdrop */}
                    <rect
                      x={slotX + 2}
                      y={paddingTop}
                      width={Math.max(slotWidth - 4, 8)}
                      height={plotHeight}
                      rx={4}
                      fill={
                        isHovered
                          ? 'rgba(37, 99, 235, 0.06)'
                          : isCompare
                            ? 'rgba(15, 23, 42, 0.035)'
                            : isBase
                              ? 'rgba(100, 116, 139, 0.03)'
                              : 'transparent'
                      }
                    />

                    {mode === 'grouped'
                      ? activeSeries.map((s, sIdx) => {
                          const barGap = 3;
                          const count = Math.max(activeSeries.length, 1);
                          const barW = Math.max(
                            (groupWidth - barGap * (count - 1)) / count,
                            4
                          );
                          const val = d[s.key];
                          const h = Math.max((val / maxY) * plotHeight, val > 0 ? 2 : 0);
                          const x = groupStart + sIdx * (barW + barGap);
                          const y = paddingTop + plotHeight - h;
                          return (
                            <rect
                              key={s.key}
                              x={x}
                              y={y}
                              width={barW}
                              height={h}
                              rx={2}
                              fill={s.color}
                              opacity={hoveredIdx !== null && !isHovered ? 0.55 : 1}
                            />
                          );
                        })
                      : activeSeries.map((s) => {
                          const val = d[s.key];
                          const h = Math.max((val / maxY) * plotHeight, val > 0 ? 2 : 0);
                          const y = stackedY - h;
                          stackedY = y;
                          const barW = Math.min(groupWidth, 36);
                          const x = slotX + (slotWidth - barW) / 2;
                          return (
                            <rect
                              key={s.key}
                              x={x}
                              y={y}
                              width={barW}
                              height={h}
                              fill={s.color}
                              opacity={hoveredIdx !== null && !isHovered ? 0.55 : 1}
                            />
                          );
                        })}

                    {/* X Axis label */}
                    <text
                      x={slotX + slotWidth / 2}
                      y={chartHeight - 16}
                      textAnchor="middle"
                      className={`font-mono text-[10px] ${
                        isCompare
                          ? 'fill-blue-700 font-semibold'
                          : isBase
                            ? 'fill-slate-900 font-semibold'
                            : 'fill-slate-500'
                      }`}
                    >
                      {d.dateLabel.length > 10 ? d.dateLabel.slice(0, 10) : d.dateLabel.slice(0, 5)}
                    </text>

                    {(isBase || isCompare) && (
                      <text
                        x={slotX + slotWidth / 2}
                        y={chartHeight - 4}
                        textAnchor="middle"
                        className={`text-[9px] font-medium ${
                          isCompare ? 'fill-blue-700' : 'fill-slate-600'
                        }`}
                      >
                        {isBase && isCompare ? 'Base / Atual' : isCompare ? 'Atual' : 'Base'}
                      </text>
                    )}
                  </g>
                );
              })}
            </svg>
          </div>

          {/* Interactive Hover Summary Bar */}
          <div className="mt-3 flex flex-wrap items-center justify-between gap-4 border-t border-slate-100 pt-3 text-xs">
            <div className="flex flex-wrap items-center gap-4">
              {activeSeries.map((s) => (
                <div key={s.key} className="flex items-center gap-2 text-slate-700">
                  <span
                    className="inline-block h-2.5 w-2.5 rounded-xs"
                    style={{ backgroundColor: s.color }}
                  />
                  <span className="font-mono font-medium">{s.label}</span>
                </div>
              ))}
            </div>

            {hoveredPoint ? (
              <div className="flex flex-wrap items-center gap-3 font-mono text-xs text-slate-700 tabular-nums">
                <span className="font-semibold text-slate-900">{hoveredPoint.dateLabel}</span>
                <span className="text-slate-300">·</span>
                {activeSeries.map((s) => (
                  <span key={s.key}>
                    {s.label}: <strong className="text-slate-900">{formatPtBrNumber(hoveredPoint[s.key])}</strong>
                  </span>
                ))}
                <span className="text-slate-300">·</span>
                <span>
                  Total: <strong className="text-blue-700">{formatPtBrNumber(hoveredPoint.total)}</strong>
                </span>
              </div>
            ) : (
              <span className="text-xs text-slate-400">
                Passe o mouse sobre uma barra para ver os saldos exatos do dia
              </span>
            )}
          </div>
        </div>
      )}
    </div>
  );
};

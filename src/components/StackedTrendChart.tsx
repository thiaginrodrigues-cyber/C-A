import React, { useEffect, useId, useMemo, useRef, useState } from 'react';
import { Calendar, ChevronDown, X } from 'lucide-react';
import { formatPtBrNumber } from '../utils/excelParser';
import { DateMultiPicker, type AvailableDateOption } from './DateMultiPicker';

export interface StackedLocationSeries {
  code: string;
  color: string;
}

export interface StackedDateBucket {
  key: string;
  label: string;
  shortLabel: string;
  values: Record<string, number>;
  total: number;
}

interface StackedTrendChartProps {
  buckets: StackedDateBucket[];
  weeklyBuckets: StackedDateBucket[];
  locations: StackedLocationSeries[];
  highlightedCode: string | null;
  onSelectLocation: (code: string | null) => void;
  accentHex?: string;
  accentSoftHex?: string;
  hideTitle?: boolean;
}

function formatCompactYAxis(val: number): string {
  if (val === 0) return '0';
  if (val >= 1_000_000) {
    const m = val / 1_000_000;
    return `${Number.isInteger(m) ? m : m.toFixed(1).replace('.', ',')}M`;
  }
  if (val >= 1000) {
    const k = val / 1000;
    return `${Number.isInteger(k) ? k : k.toFixed(1).replace('.', ',')}k`;
  }
  return String(val);
}

function adjustHexBrightness(hex: string, factor: number): string {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return hex;
  const r = Math.min(255, Math.max(0, Math.round(parseInt(clean.slice(0, 2), 16) * factor)));
  const g = Math.min(255, Math.max(0, Math.round(parseInt(clean.slice(2, 4), 16) * factor)));
  const b = Math.min(255, Math.max(0, Math.round(parseInt(clean.slice(4, 6), 16) * factor)));
  return `rgb(${r}, ${g}, ${b})`;
}

export const StackedTrendChart: React.FC<StackedTrendChartProps> = ({
  buckets,
  weeklyBuckets,
  locations,
  highlightedCode,
  onSelectLocation,
  accentHex = '#2563EB',
  accentSoftHex = '#60A5FA',
  hideTitle = false,
}) => {
  const uid = useId().replace(/:/g, '');
  const [granularity, setGranularity] = useState<'day' | 'week'>('day');
  const [dateFilter, setDateFilter] = useState<string>('ALL');
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);
  const [weekMenuOpen, setWeekMenuOpen] = useState(false);
  const weekMenuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!weekMenuOpen) return;
    const onDown = (e: MouseEvent) => {
      if (weekMenuRef.current && !weekMenuRef.current.contains(e.target as Node)) {
        setWeekMenuOpen(false);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setWeekMenuOpen(false);
    };
    document.addEventListener('mousedown', onDown);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('mousedown', onDown);
      document.removeEventListener('keydown', onKey);
    };
  }, [weekMenuOpen]);

  const activeSource = granularity === 'day' ? buckets : weeklyBuckets;

  const dayDateOptions = useMemo<AvailableDateOption[]>(() => {
    return buckets.map((b) => ({
      key: b.key,
      label: b.label,
      sortValue: Number(b.key.replace(/-/g, '')) || 0,
      isCalendarDate: /^\d{4}-\d{2}-\d{2}$/.test(b.key),
    }));
  }, [buckets]);

  // Visually show only the last 5 days or last 5 weeks by default; allow picking any historical item via filter
  const visibleBuckets = useMemo(() => {
    if (dateFilter === 'ALL') {
      return activeSource.slice(-5);
    }
    return activeSource.filter((b) => b.key === dateFilter);
  }, [activeSource, dateFilter]);

  const activeLocations = useMemo(() => {
    if (!highlightedCode) return locations;
    return locations.filter((l) => l.code === highlightedCode);
  }, [locations, highlightedCode]);

  const maxY = useMemo(() => {
    let max = 0;
    for (const b of visibleBuckets) {
      const sum = activeLocations.reduce((acc, loc) => acc + (b.values[loc.code] || 0), 0);
      if (sum > max) max = sum;
    }
    if (max === 0) return 1000;
    const mag = Math.pow(10, Math.floor(Math.log10(max)));
    const step = mag / 2;
    return Math.ceil((max * 1.18) / step) * step;
  }, [visibleBuckets, activeLocations]);

  const viewWidth = 760;
  const chartHeight = 326;
  const paddingTop = 32;
  const paddingBottom = 42;
  const paddingLeft = 56;
  const paddingRight = 28;
  const plotHeight = chartHeight - paddingTop - paddingBottom;
  const plotWidth = viewWidth - paddingLeft - paddingRight;

  const yTicks = [0, 0.25, 0.5, 0.75, 1];

  const barPoints = useMemo(() => {
    if (visibleBuckets.length === 0) return [];
    const slotW = plotWidth / visibleBuckets.length;
    return visibleBuckets.map((b, i) => {
      const xCenter = paddingLeft + i * slotW + slotW / 2;
      const total = activeLocations.reduce((acc, l) => acc + (b.values[l.code] || 0), 0);
      const yTop = paddingTop + plotHeight - (total / maxY) * plotHeight;
      return { x: xCenter, y: yTop, total, bucket: b, slotW };
    });
  }, [visibleBuckets, activeLocations, maxY, plotWidth, plotHeight]);

  const hoveredPoint = hoveredIdx !== null ? barPoints[hoveredIdx] : null;

  return (
    <div
      className="glow-card relative z-10 flex h-full flex-col rounded-2xl border border-white/[0.08] bg-[#101217]/55 p-5 backdrop-blur-md"
      style={{ '--beam-delay': '-2.2s', '--beam-speed': '8s' } as React.CSSProperties}
    >
      {/* Card Header */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          {!hideTitle && (
            <h3 className="text-base font-semibold text-white">Comparativo por data</h3>
          )}
          <p className={`${hideTitle ? '' : 'mt-0.5 '}text-xs text-slate-400`}>
            {dateFilter === 'ALL'
              ? granularity === 'day'
                ? 'Últimos 5 dias por local'
                : 'Últimas 5 semanas por local'
              : `Quantidade de cada local em ${
                  visibleBuckets[0]?.label || (granularity === 'day' ? 'data selecionada' : 'semana selecionada')
                }`}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {/* Minimalist Dia / Semana segmented control */}
          <div className="inline-flex items-center rounded-full border border-white/[0.07] bg-[#0B0D11]/70 p-0.5 font-mono text-[10px]">
            <button
              type="button"
              onClick={() => {
                setGranularity('day');
                setDateFilter('ALL');
              }}
              className={`rounded-full px-2.5 py-0.5 transition-colors whitespace-nowrap shrink-0 ${
                granularity === 'day'
                  ? 'bg-white/15 font-semibold text-white'
                  : 'text-slate-400 hover:text-slate-200'
              }`}
            >
              Dia
            </button>
            <button
              type="button"
              onClick={() => {
                setGranularity('week');
                setDateFilter('ALL');
              }}
              className={`rounded-full px-2.5 py-0.5 transition-colors whitespace-nowrap shrink-0 ${
                granularity === 'week'
                  ? 'bg-white/15 font-semibold text-white'
                  : 'text-slate-400 hover:text-slate-200'
              }`}
            >
              Semana
            </button>
          </div>

          {/* Minimalist Calendar Date Picker (Dia) or Minimalist ISO Week Picker (Semana) */}
          {granularity === 'day' ? (
            <DateMultiPicker
              mode="single"
              align="right"
              allLabel="Últimos 5 dias"
              availableDays={dayDateOptions}
              selectedDateKeys={dateFilter === 'ALL' ? [] : [dateFilter]}
              onChange={(keys) => setDateFilter(keys[0] || 'ALL')}
              accentHex={accentHex}
            />
          ) : (
            <div ref={weekMenuRef} className="relative inline-block">
              <div
                className={`inline-flex h-6 items-center rounded-full border transition-colors ${
                  dateFilter !== 'ALL'
                    ? 'border-white/25 bg-white/[0.08]'
                    : 'border-white/[0.08] bg-[#0B0D11]/75 hover:border-white/20'
                }`}
              >
                <button
                  type="button"
                  onClick={() => setWeekMenuOpen((o) => !o)}
                  aria-expanded={weekMenuOpen}
                  aria-label="Filtrar semanas do ano"
                  className="inline-flex h-full items-center gap-1.5 px-2.5 font-mono text-[10px] text-slate-300 focus:outline-none whitespace-nowrap"
                >
                  <Calendar
                    className="h-2.5 w-2.5 shrink-0 opacity-80"
                    style={{ color: dateFilter !== 'ALL' ? accentHex : undefined }}
                  />
                  <span
                    className={
                      dateFilter !== 'ALL'
                        ? 'font-semibold text-white tabular-nums'
                        : 'text-slate-200 tabular-nums'
                    }
                  >
                    {dateFilter === 'ALL'
                      ? 'Últimas 5 sem.'
                      : weeklyBuckets.find((w) => w.key === dateFilter)?.shortLabel || dateFilter}
                  </span>
                  <ChevronDown
                    className={`h-2.5 w-2.5 text-slate-500 transition-transform ${
                      weekMenuOpen ? 'rotate-180' : ''
                    }`}
                  />
                </button>
                {dateFilter !== 'ALL' && (
                  <button
                    type="button"
                    onClick={() => {
                      setDateFilter('ALL');
                      setWeekMenuOpen(false);
                    }}
                    title="Limpar semana"
                    className="mr-1 rounded-full p-0.5 text-slate-400 hover:bg-white/10 hover:text-white"
                  >
                    <X className="h-2.5 w-2.5" />
                  </button>
                )}
              </div>

              {weekMenuOpen && (
                <div className="absolute right-0 top-full z-50 mt-1.5 w-[236px] rounded-xl border border-white/[0.1] bg-[#0B0E14]/95 p-2 shadow-[0_14px_38px_rgba(0,0,0,0.65)] backdrop-blur-xl">
                  <div className="px-2 pb-1.5 font-mono text-[9.5px] tracking-wider text-slate-500">
                    SEMANAS DO ANO
                  </div>
                  <div className="max-h-56 space-y-0.5 overflow-y-auto">
                    <button
                      type="button"
                      onClick={() => {
                        setDateFilter('ALL');
                        setWeekMenuOpen(false);
                      }}
                      className={`flex w-full items-center justify-between rounded-md px-2 py-1.5 font-mono text-[11px] transition-colors ${
                        dateFilter === 'ALL'
                          ? 'bg-white/15 font-semibold text-white'
                          : 'text-slate-300 hover:bg-white/[0.06]'
                      }`}
                    >
                      <span>Últimas 5 semanas</span>
                      <span className="text-[9.5px] text-slate-500">Padrão</span>
                    </button>
                    {weeklyBuckets.map((w) => {
                      const active = dateFilter === w.key;
                      return (
                        <button
                          key={w.key}
                          type="button"
                          onClick={() => {
                            setDateFilter(w.key);
                            setWeekMenuOpen(false);
                          }}
                          className={`flex w-full items-center justify-between rounded-md px-2 py-1.5 font-mono text-[11px] transition-colors ${
                            active
                              ? 'font-semibold text-[#11151C]'
                              : 'text-slate-200 hover:bg-white/[0.06]'
                          }`}
                          style={active ? { backgroundColor: accentHex } : undefined}
                        >
                          <span>{w.label}</span>
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      </div>

      {/* Legend Row */}
      <div className="mt-3 flex flex-wrap items-center gap-x-4 gap-y-2 text-[11px] font-mono">
        {locations.slice(0, 10).map((loc) => {
          const isDimmed = highlightedCode !== null && highlightedCode !== loc.code;
          return (
            <button
              key={loc.code}
              type="button"
              onClick={() =>
                onSelectLocation(highlightedCode === loc.code ? null : loc.code)
              }
              className={`inline-flex items-center gap-1.5 transition-opacity whitespace-nowrap shrink-0 ${
                isDimmed ? 'opacity-35 hover:opacity-75' : 'opacity-100'
              }`}
            >
              <span
                className="inline-block h-2 w-2 rounded-full"
                style={{ backgroundColor: loc.color }}
              />
              <span className="text-slate-300">{loc.code}</span>
            </button>
          );
        })}
        {highlightedCode && (
          <button
            type="button"
            onClick={() => onSelectLocation(null)}
            className="text-[11px] font-sans font-medium hover:underline whitespace-nowrap shrink-0"
            style={{ color: accentSoftHex }}
          >
            Mostrar todos
          </button>
        )}
      </div>

      {/* Floating 3D Chart Area (no enclosing box, no dashed lines) */}
      {visibleBuckets.length === 0 ? (
        <div className="flex flex-1 min-h-[260px] items-center justify-center text-xs text-slate-500">
          Nenhuma data disponível para exibição.
        </div>
      ) : (
        <div className="relative mt-2 flex flex-1 items-center">
          <svg
            viewBox={`0 0 ${viewWidth} ${chartHeight}`}
            className="h-[300px] w-full overflow-visible"
            role="img"
            aria-label="Gráfico 3D flutuante comparativo por data"
          >
            <defs>
              {activeLocations.map((loc, idx) => (
                <linearGradient
                  key={loc.code}
                  id={`${uid}-front-${idx}`}
                  x1="0"
                  y1="0"
                  x2="0"
                  y2="1"
                >
                  <stop offset="0%" stopColor={adjustHexBrightness(loc.color, 1.18)} />
                  <stop offset="100%" stopColor={adjustHexBrightness(loc.color, 0.78)} />
                </linearGradient>
              ))}
              <filter id={`${uid}-float-shadow`} x="-35%" y="-35%" width="170%" height="190%">
                <feGaussianBlur stdDeviation="5.5" />
              </filter>
            </defs>

            {/* Minimal Floating Y-Axis Scale Labels (no grid lines) */}
            {yTicks.map((t) => {
              const y = paddingTop + plotHeight * (1 - t);
              const val = Math.round(maxY * t);
              return (
                <text
                  key={t}
                  x={paddingLeft - 14}
                  y={y + 3.5}
                  textAnchor="end"
                  className="fill-slate-500 font-mono text-[10px]"
                >
                  {formatCompactYAxis(val)}
                </text>
              );
            })}

            {/* Floating 3D Isometric Columns */}
            {barPoints.map((pt, i) => {
              const slotW = pt.slotW;
              const barW = Math.min(Math.max(slotW * 0.36, 32), 52);
              const dx = Math.round(barW * 0.32);
              const dy = Math.round(dx * 0.58);
              // Suspend columns slightly above shadow plane for floating 3D feel
              const floatLift = isNaN(pt.y) ? 0 : 12;
              const baseY = paddingTop + plotHeight - floatLift;
              const shadowY = paddingTop + plotHeight + 5;
              const barX = pt.x - barW / 2 - dx * 0.35;
              const isHovered = hoveredIdx === i;
              const dimOthers = hoveredIdx !== null && !isHovered;

              let curY = baseY;
              const segments: {
                code: string;
                color: string;
                idx: number;
                yTop: number;
                yBot: number;
              }[] = [];

              activeLocations.forEach((loc, locIdx) => {
                const val = pt.bucket.values[loc.code] || 0;
                if (val <= 0) return;
                const h = Math.max((val / maxY) * (plotHeight - floatLift), 4);
                const yTop = curY - h;
                segments.push({
                  code: loc.code,
                  color: loc.color,
                  idx: locIdx,
                  yTop,
                  yBot: curY,
                });
                curY = yTop;
              });

              return (
                <g
                  key={pt.bucket.key}
                  onMouseEnter={() => setHoveredIdx(i)}
                  onMouseLeave={() => setHoveredIdx(null)}
                  className="cursor-pointer transition-opacity duration-200"
                  opacity={dimOthers ? 0.45 : 1}
                >
                  {/* Full-column hit zone */}
                  <rect
                    x={paddingLeft + i * slotW}
                    y={paddingTop - 10}
                    width={slotW}
                    height={plotHeight + paddingBottom + 10}
                    fill="transparent"
                  />

                  {/* Detached soft ambient shadow underneath each floating 3D column */}
                  {segments.length > 0 && (
                    <ellipse
                      cx={barX + barW / 2 + dx * 0.45}
                      cy={shadowY}
                      rx={barW * 0.62}
                      ry={5.5}
                      fill="rgba(0,0,0,0.68)"
                      filter={`url(#${uid}-float-shadow)`}
                    />
                  )}

                  {/* Floating Column Group (lifts subtly on hover) */}
                  <g
                    style={{
                      transform: isHovered ? 'translateY(-5px)' : 'translateY(0px)',
                      transition: 'transform 180ms cubic-bezier(0.22, 1, 0.36, 1)',
                    }}
                  >
                    {segments.map((seg, sIdx) => {
                      const isTopMost = sIdx === segments.length - 1;
                      const frontFill = `url(#${uid}-front-${seg.idx})`;
                      const sideFill = adjustHexBrightness(seg.color, 0.54);
                      const topFill = adjustHexBrightness(seg.color, 1.34);

                      return (
                        <g key={seg.code}>
                          {/* Right 3D Extruded Side Face */}
                          <polygon
                            points={`${barX + barW},${seg.yTop} ${barX + barW + dx},${seg.yTop - dy} ${barX + barW + dx},${seg.yBot - dy} ${barX + barW},${seg.yBot}`}
                            fill={sideFill}
                          />

                          {/* Front Face */}
                          <rect
                            x={barX}
                            y={seg.yTop}
                            width={barW}
                            height={seg.yBot - seg.yTop}
                            fill={frontFill}
                          />

                          {/* Crisp Top-Edge Specular Bevel */}
                          <line
                            x1={barX}
                            x2={barX + barW}
                            y1={seg.yTop}
                            y2={seg.yTop}
                            stroke="rgba(255,255,255,0.28)"
                            strokeWidth={0.9}
                          />

                          {/* Illuminated 3D Top Cap */}
                          {isTopMost && (
                            <polygon
                              points={`${barX},${seg.yTop} ${barX + dx},${seg.yTop - dy} ${barX + barW + dx},${seg.yTop - dy} ${barX + barW},${seg.yTop}`}
                              fill={topFill}
                              stroke="rgba(255,255,255,0.42)"
                              strokeWidth={0.8}
                            />
                          )}
                        </g>
                      );
                    })}

                    {/* Compact Total Floating Above 3D Cap */}
                    {pt.total > 0 && (
                      <text
                        x={pt.x + dx * 0.15}
                        y={Math.max(curY - dy - 9, paddingTop - 4)}
                        textAnchor="middle"
                        className={`font-mono text-[10.5px] tabular-nums ${
                          isHovered ? 'fill-white font-bold' : 'fill-slate-300 font-medium'
                        }`}
                      >
                        {formatCompactYAxis(pt.total)}
                      </text>
                    )}
                  </g>

                  {/* Spacious Framed X-Axis Label */}
                  <text
                    x={pt.x}
                    y={chartHeight - 14}
                    textAnchor="middle"
                    className={`font-mono text-[11px] ${
                      isHovered ? 'fill-white font-semibold' : 'fill-slate-400'
                    }`}
                  >
                    {pt.bucket.shortLabel}
                  </text>
                </g>
              );
            })}
          </svg>

          {/* Centered Translucent Glass Floating Tooltip */}
          {hoveredPoint && (
            <div
              className="glow-card pointer-events-none absolute z-20 w-[240px] rounded-xl border border-white/[0.12] bg-[#0B0E14]/75 px-4 py-3.5 shadow-[0_14px_38px_rgba(0,0,0,0.55)] backdrop-blur-md"
              style={{
                '--beam-speed': '5s',
                top: '44%',
                left: `${Math.min(Math.max((hoveredPoint.x / viewWidth) * 100, 18), 82)}%`,
                transform: 'translate(-50%, -50%)',
              } as React.CSSProperties}
            >
              <div
                className="mb-2.5 font-mono text-[12px] font-medium"
                style={{ color: accentSoftHex }}
              >
                {hoveredPoint.bucket.label}
              </div>
              <div className="space-y-2 font-mono text-[12.5px] leading-tight">
                {activeLocations.slice(0, 8).map((loc) => (
                  <div
                    key={loc.code}
                    className="flex items-center justify-between gap-4"
                  >
                    <span className="flex items-center gap-2.5 text-slate-300 truncate">
                      <span
                        className="inline-block h-[3.5px] w-3 rounded-full shrink-0"
                        style={{ backgroundColor: loc.color }}
                      />
                      <span className="truncate">{loc.code}</span>
                    </span>
                    <span className="font-bold text-white tabular-nums">
                      {formatPtBrNumber(hoveredPoint.bucket.values[loc.code] || 0)}
                    </span>
                  </div>
                ))}
                <div className="flex items-center justify-between gap-4 border-t border-white/[0.08] pt-1.5">
                  <span className="flex items-center gap-2.5 text-slate-300">
                    <span
                      className="inline-block h-[3.5px] w-3 rounded-full shrink-0"
                      style={{ backgroundColor: accentSoftHex }}
                    />
                    <span>Total</span>
                  </span>
                  <span className="font-bold text-white tabular-nums">
                    {formatPtBrNumber(hoveredPoint.total)}
                  </span>
                </div>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};

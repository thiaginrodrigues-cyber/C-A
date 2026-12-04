import React, { useMemo, useRef, useState } from 'react';
import {
  ChevronLeft,
  Eye,
  Layers,
  RotateCcw,
} from 'lucide-react';
import type {
  GeneralStockCategory,
  GeneralStockCategorySummary,
} from '../types/warehouse';
import { formatPtBrNumber } from '../utils/excelParser';

export type GeneralStockMetricKey = 'totalL' | 'totalM' | 'diff' | 'compare_lm';
type ScaleMode = 'visual' | 'linear';

interface ChartBarItem {
  id: string;
  label: string;
  shortLabel: string;
  color: string;
  totalL: number;
  totalM: number;
  diff: number;
  sharePct: number;
  rowCount: number;
  isCategory: boolean;
  categorySummary?: GeneralStockCategorySummary;
}

interface GeneralStock3DBarChartProps {
  categories: GeneralStockCategorySummary[];
  headers: {
    pos: string;
    colL: string;
    colM: string;
    colN: string;
  };
  activeMetric: GeneralStockMetricKey;
  onMetricChange: (metric: GeneralStockMetricKey) => void;
  selectedPhase: GeneralStockCategory | null;
  hoveredPhase: string | null;
  onSelectPhase: (phase: GeneralStockCategory | null) => void;
  onHoverPhase: (phase: string | null) => void;
  onInspectCategory: (cat: GeneralStockCategorySummary) => void;
  accentHex?: string;
}

function formatQty(val: number): string {
  const hasDecimals = Math.abs(val % 1) > 0.001;
  return formatPtBrNumber(val, hasDecimals ? 2 : 0);
}

function formatCompactTick(val: number): string {
  const abs = Math.abs(val);
  const sign = val < 0 ? '−' : '';
  if (abs >= 1_000_000) {
    return `${sign}${(abs / 1_000_000).toLocaleString('pt-BR', {
      minimumFractionDigits: 1,
      maximumFractionDigits: 2,
    })}M`;
  }
  if (abs >= 1_000) {
    return `${sign}${(abs / 1_000).toLocaleString('pt-BR', {
      maximumFractionDigits: 1,
    })}k`;
  }
  return `${sign}${Math.round(abs)}`;
}

function getShortPhaseLabel(name: string): string {
  const map: Record<string, string> = {
    'Posição de estoque': 'Pos. Estoque',
    'Sem utilização': 'Sem Utiliz.',
    'Sem endereço': 'Sem Endereço',
    Reintegração: 'Reintegração',
    Recebimento: 'Recebimento',
    Pendencias: 'Pendencias',
    Devolução: 'Devolução',
    Importado: 'Importado',
    'Pré Sorter': 'Pré Sorter',
  };
  return map[name] || (name.length > 14 ? `${name.slice(0, 12)}…` : name);
}

function adjustHexBrightness(hex: string, factor: number): string {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return hex;
  const num = parseInt(clean, 16);
  const r = Math.max(0, Math.min(255, Math.round(((num >> 16) & 0xff) * factor)));
  const g = Math.max(0, Math.min(255, Math.round(((num >> 8) & 0xff) * factor)));
  const b = Math.max(0, Math.min(255, Math.round((num & 0xff) * factor)));
  return `#${((1 << 24) + (r << 16) + (g << 8) + b).toString(16).slice(1)}`;
}

function mixHexWithWhite(hex: string, whiteWeight = 0.36): string {
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return hex;
  const num = parseInt(clean, 16);
  const r = Math.round(((num >> 16) & 0xff) * (1 - whiteWeight) + 255 * whiteWeight);
  const g = Math.round(((num >> 8) & 0xff) * (1 - whiteWeight) + 255 * whiteWeight);
  const b = Math.round((num & 0xff) * (1 - whiteWeight) + 255 * whiteWeight);
  return `#${((1 << 24) + (r << 16) + (g << 8) + b).toString(16).slice(1)}`;
}

const DEFAULT_DEPTH_X = 17;
const DEFAULT_DEPTH_Y = 12;

export const GeneralStock3DBarChart: React.FC<GeneralStock3DBarChartProps> = ({
  categories,
  headers,
  activeMetric,
  onMetricChange,
  selectedPhase,
  hoveredPhase,
  onSelectPhase,
  onHoverPhase,
  onInspectCategory,
  accentHex = '#3B82F6',
}) => {
  const [depthX, setDepthX] = useState(DEFAULT_DEPTH_X);
  const [depthY, setDepthY] = useState(DEFAULT_DEPTH_Y);
  const [isDragging, setIsDragging] = useState(false);
  const [scaleMode, setScaleMode] = useState<ScaleMode>('visual');
  const [drillToVariations, setDrillToVariations] = useState(false);
  const [sortByValue, setSortByValue] = useState(true);
  const [hideZeroBars, setHideZeroBars] = useState(true);
  const [hoveredBarId, setHoveredBarId] = useState<string | null>(null);
  const [tooltipPos, setTooltipPos] = useState<{ xPct: number; yPct: number } | null>(null);

  const svgRef = useRef<SVGSVGElement | null>(null);
  const dragRef = useRef<{
    x: number;
    y: number;
    startDx: number;
    startDy: number;
    moved: boolean;
  } | null>(null);

  const selectedCategoryObj = useMemo(() => {
    if (!selectedPhase) return null;
    return categories.find((c) => c.category === selectedPhase) || null;
  }, [categories, selectedPhase]);

  const effectiveDrill = Boolean(selectedCategoryObj && drillToVariations);

  const items: ChartBarItem[] = useMemo(() => {
    if (effectiveDrill && selectedCategoryObj) {
      const topVars = [...selectedCategoryObj.variations]
        .sort((a, b) => Math.abs(b.totalL) - Math.abs(a.totalL))
        .slice(0, 12);
      const totalScopeL = Math.max(
        1,
        selectedCategoryObj.variations.reduce((acc, v) => acc + Math.max(0, v.totalL), 0)
      );
      return topVars.map((v) => ({
        id: v.rawPosition,
        label: v.rawPosition,
        shortLabel:
          v.rawPosition.length > 13
            ? `${v.rawPosition.slice(0, 11)}…`
            : v.rawPosition,
        color: selectedCategoryObj.color,
        totalL: v?.totalL ?? 0,
        totalM: v?.totalM ?? 0,
        diff: v?.diff ?? 0,
        sharePct: (v?.totalL ?? 0) > 0 ? ((v.totalL) / totalScopeL) * 100 : 0,
        rowCount: v?.rowCount ?? 0,
        isCategory: false,
        categorySummary: selectedCategoryObj,
      }));
    }

    let list = (categories || []).map((c) => ({
      id: c.category,
      label: c.category,
      shortLabel: getShortPhaseLabel(c.category),
      color: c.color,
      totalL: c?.totalL ?? 0,
      totalM: c?.totalM ?? 0,
      diff: c?.diff ?? 0,
      sharePct: c?.shareL ?? 0,
      rowCount: c?.rowCount ?? 0,
      isCategory: true,
      categorySummary: c,
    }));

    if (hideZeroBars) {
      const nonZero = list.filter((item) => {
        if (activeMetric === 'compare_lm') {
          return Math.abs(item.totalL) > 0.001 || Math.abs(item.totalM) > 0.001;
        }
        const val =
          activeMetric === 'totalL'
            ? item.totalL
            : activeMetric === 'totalM'
              ? item.totalM
              : item.diff;
        return Math.abs(val) > 0.001 || item.label === selectedPhase;
      });
      if (nonZero.length > 0) list = nonZero;
    }

    if (sortByValue) {
      list.sort((a, b) => {
        const valA =
          activeMetric === 'compare_lm'
            ? Math.max(Math.abs(a.totalL), Math.abs(a.totalM))
            : activeMetric === 'totalL'
              ? Math.abs(a.totalL)
              : activeMetric === 'totalM'
                ? Math.abs(a.totalM)
                : Math.abs(a.diff);
        const valB =
          activeMetric === 'compare_lm'
            ? Math.max(Math.abs(b.totalL), Math.abs(b.totalM))
            : activeMetric === 'totalL'
              ? Math.abs(b.totalL)
              : activeMetric === 'totalM'
                ? Math.abs(b.totalM)
                : Math.abs(b.diff);
        return valB - valA;
      });
    }

    return list;
  }, [
    categories,
    effectiveDrill,
    selectedCategoryObj,
    hideZeroBars,
    sortByValue,
    activeMetric,
    selectedPhase,
  ]);

  const maxMetricValue = useMemo(() => {
    let max = 0;
    for (const item of items) {
      if (activeMetric === 'compare_lm') {
        max = Math.max(max, Math.abs(item.totalL), Math.abs(item.totalM));
      } else {
        const v =
          activeMetric === 'totalL'
            ? item.totalL
            : activeMetric === 'totalM'
              ? item.totalM
              : item.diff;
        max = Math.max(max, Math.abs(v));
      }
    }
    return max > 0 ? max : 1;
  }, [items, activeMetric]);

  const activeHoverItem = useMemo(() => {
    const key = hoveredBarId || (!effectiveDrill ? hoveredPhase : null);
    if (!key) return null;
    return items.find((i) => i.id === key) || null;
  }, [hoveredBarId, hoveredPhase, effectiveDrill, items]);

  // Open-air floating SVG stage coordinates (no enclosing frame)
  const SVG_W = 1140;
  const SVG_H = 380;
  const PAD_X = 34;
  const PLOT_TOP = 54;
  const PLOT_BOTTOM = 294;
  const PLOT_H = PLOT_BOTTOM - PLOT_TOP; // 240
  const PLOT_W = SVG_W - PAD_X * 2; // 1072

  const computeBarHeight = (absValue: number): number => {
    if (absValue <= 0.0001) return 0;
    const ratio = Math.min(1, absValue / maxMetricValue);
    if (scaleMode === 'visual') {
      return Math.max(22, Math.pow(ratio, 0.4) * PLOT_H);
    }
    return Math.max(10, ratio * PLOT_H);
  };

  const handleStagePointerDown = (e: React.PointerEvent<SVGSVGElement>) => {
    dragRef.current = {
      x: e.clientX,
      y: e.clientY,
      startDx: depthX,
      startDy: depthY,
      moved: false,
    };
    setIsDragging(true);
  };

  const handleStagePointerMove = (e: React.PointerEvent<SVGSVGElement>) => {
    if (!dragRef.current) return;
    const dx = e.clientX - dragRef.current.x;
    const dy = e.clientY - dragRef.current.y;
    if (Math.abs(dx) > 4 || Math.abs(dy) > 4) {
      dragRef.current.moved = true;
    }
    setDepthX(Math.max(-28, Math.min(28, dragRef.current.startDx + dx * 0.14)));
    setDepthY(Math.max(4, Math.min(24, dragRef.current.startDy - dy * 0.1)));
  };

  const handleStagePointerUp = () => {
    dragRef.current = null;
    setIsDragging(false);
  };

  const isGrouped = activeMetric === 'compare_lm';
  const count = Math.max(1, items.length);
  const slotWidth = PLOT_W / count;
  const singleBarW = Math.min(54, Math.max(26, slotWidth * 0.48));
  const groupedSubW = Math.min(26, Math.max(14, slotWidth * 0.25));
  const groupedGap = Math.max(5, Math.min(9, slotWidth * 0.06));
  const tiltLabels = items.length > 10;

  const renderFloatingPrism = (
    key: string,
    x: number,
    w: number,
    h: number,
    colorHex: string,
    isSelected: boolean,
    isHovered: boolean,
    isDimmed: boolean
  ) => {
    const safeH = Math.max(4, h);
    const yTop = PLOT_BOTTOM - safeH;
    const dx = depthX;
    const dy = depthY;

    const safeId = key.replace(/[^a-zA-Z0-9_-]/g, '_');
    const frontGradId = `prism-front-${safeId}`;
    const sideGradId = `prism-side-${safeId}`;
    const topGradId = `prism-top-${safeId}`;
    const auraGradId = `prism-aura-${safeId}`;

    const topLight = mixHexWithWhite(colorHex, isHovered || isSelected ? 0.48 : 0.36);
    const topMid = mixHexWithWhite(colorHex, 0.14);
    const sideTop = adjustHexBrightness(colorHex, 0.68);
    const sideBot = adjustHexBrightness(colorHex, 0.36);
    const frontBot = adjustHexBrightness(colorHex, 0.62);
    const liftY = isHovered || isSelected ? -9 : 0;

    const showRightSide = dx >= 0;
    const sidePoints = showRightSide
      ? `${x + w},${yTop} ${x + w + dx},${yTop - dy} ${x + w + dx},${PLOT_BOTTOM - dy} ${x + w},${PLOT_BOTTOM}`
      : `${x},${yTop} ${x + dx},${yTop - dy} ${x + dx},${PLOT_BOTTOM - dy} ${x},${PLOT_BOTTOM}`;

    const topPoints = `${x},${yTop} ${x + dx},${yTop - dy} ${x + w + dx},${yTop - dy} ${x + w},${yTop}`;

    const shadowCx = x + w / 2 + dx * 0.4;
    const shadowCy = PLOT_BOTTOM + 14;
    const shadowRx = w * (isHovered || isSelected ? 0.68 : 0.78);
    const shadowRy = isHovered || isSelected ? 6.5 : 8.5;

    return (
      <g style={{ opacity: isDimmed ? 0.24 : 1, transition: 'opacity 180ms ease' }}>
        <defs>
          <linearGradient id={frontGradId} x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor={colorHex} stopOpacity="0.96" />
            <stop offset="100%" stopColor={frontBot} stopOpacity="0.72" />
          </linearGradient>
          <linearGradient id={sideGradId} x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor={sideTop} stopOpacity="0.92" />
            <stop offset="100%" stopColor={sideBot} stopOpacity="0.65" />
          </linearGradient>
          <linearGradient id={topGradId} x1="0" y1="0" x2="1" y2="1">
            <stop offset="0%" stopColor={topLight} stopOpacity="1" />
            <stop offset="100%" stopColor={topMid} stopOpacity="0.95" />
          </linearGradient>
          <radialGradient id={auraGradId} cx="50%" cy="50%" r="50%">
            <stop
              offset="0%"
              stopColor={colorHex}
              stopOpacity={isHovered || isSelected ? '0.46' : '0.24'}
            />
            <stop offset="55%" stopColor={colorHex} stopOpacity="0.08" />
            <stop offset="100%" stopColor={colorHex} stopOpacity="0" />
          </radialGradient>
        </defs>

        {/* Soft Ambient Levitation Shadow + Color Glow (NO floor rectangle or hard border) */}
        <ellipse
          cx={shadowCx}
          cy={shadowCy + 4}
          rx={shadowRx * 1.25}
          ry={shadowRy * 1.4}
          fill="rgba(0,0,0,0.55)"
        />
        <ellipse
          cx={shadowCx}
          cy={shadowCy}
          rx={shadowRx * 1.35}
          ry={shadowRy * 1.15}
          fill={`url(#${auraGradId})`}
        />

        {/* Levitating 3D Monolith */}
        <g
          style={{
            transform: `translateY(${liftY}px)`,
            transition: 'transform 220ms cubic-bezier(0.16, 1, 0.3, 1)',
          }}
        >
          {/* Side Extrusion Face */}
          <polygon points={sidePoints} fill={`url(#${sideGradId})`} />

          {/* Front Luminous Face */}
          <rect
            x={x}
            y={yTop}
            width={w}
            height={safeH}
            rx={2}
            fill={`url(#${frontGradId})`}
          />

          {/* Subtle Left Glass Specular Edge */}
          <rect
            x={x + 1.5}
            y={yTop + 2}
            width={Math.max(2, w * 0.16)}
            height={Math.max(0, safeH - 4)}
            rx={1}
            fill="rgba(255,255,255,0.12)"
          />

          {/* Illuminated Top Bevel Cap */}
          <polygon
            points={topPoints}
            fill={`url(#${topGradId})`}
            stroke={
              isHovered || isSelected
                ? 'rgba(255,255,255,0.65)'
                : 'rgba(255,255,255,0.28)'
            }
            strokeWidth={isHovered || isSelected ? 1.1 : 0.7}
          />
        </g>
      </g>
    );
  };

  return (
    <div className="relative w-full py-1">
      {/* Unboxed Floating Header & Controls */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5 min-w-0">
          <h3 className="text-sm font-bold tracking-tight text-white">
            {effectiveDrill && selectedCategoryObj
              ? `Variações 3D · ${selectedCategoryObj.category}`
              : 'Visão Espacial 3D'}
          </h3>

          {effectiveDrill && (
            <button
              type="button"
              onClick={() => setDrillToVariations(false)}
              className="inline-flex items-center gap-1 rounded-full bg-white/[0.07] px-3 py-1 text-[11px] font-medium text-slate-200 transition-colors hover:bg-white/[0.14] whitespace-nowrap shrink-0"
            >
              <ChevronLeft className="h-3 w-3" />
              Voltar para Fases
            </button>
          )}

          {!effectiveDrill && selectedCategoryObj && (
            <button
              type="button"
              onClick={() => setDrillToVariations(true)}
              className="inline-flex items-center gap-1.5 rounded-full bg-cyan-500/15 px-3 py-1 text-[11px] font-medium text-cyan-200 transition-colors hover:bg-cyan-500/25 whitespace-nowrap shrink-0"
            >
              <Layers className="h-3 w-3" />
              Variações de {selectedCategoryObj.category} em 3D
            </button>
          )}
        </div>

        {/* Floating Glass Controls (Zero outer card frame) */}
        <div className="flex flex-wrap items-center gap-2">
          <div
            className="inline-flex items-center gap-0.5 rounded-full bg-white/[0.045] p-1 backdrop-blur-md"
            role="group"
            aria-label="Métrica do gráfico 3D"
          >
            {(
              [
                { id: 'totalL', label: headers.colL },
                { id: 'totalM', label: headers.colM },
                { id: 'diff', label: headers.colN },
                { id: 'compare_lm', label: 'Comparativo' },
              ] as { id: GeneralStockMetricKey; label: string }[]
            ).map((opt) => {
              const active = activeMetric === opt.id;
              return (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => onMetricChange(opt.id)}
                  className={`rounded-full px-3 py-1 font-mono text-[10.5px] font-medium transition-all whitespace-nowrap shrink-0 ${
                    active
                      ? 'text-white shadow-md'
                      : 'text-slate-400 hover:text-slate-100'
                  }`}
                  style={active ? { backgroundColor: accentHex } : undefined}
                >
                  {opt.label}
                </button>
              );
            })}
          </div>

          <div
            className="inline-flex items-center gap-0.5 rounded-full bg-white/[0.045] p-1 backdrop-blur-md"
            role="group"
            aria-label="Escala do gráfico 3D"
          >
            <button
              type="button"
              onClick={() => setScaleMode('visual')}
              title="Realça posições menores mantendo a hierarquia"
              className={`rounded-full px-2.5 py-1 font-mono text-[10px] transition-colors whitespace-nowrap shrink-0 ${
                scaleMode === 'visual'
                  ? 'bg-white/15 text-white'
                  : 'text-slate-400 hover:text-slate-100'
              }`}
            >
              Equilibrada
            </button>
            <button
              type="button"
              onClick={() => setScaleMode('linear')}
              title="Altura proporcional ao maior volume"
              className={`rounded-full px-2.5 py-1 font-mono text-[10px] transition-colors whitespace-nowrap shrink-0 ${
                scaleMode === 'linear'
                  ? 'bg-white/15 text-white'
                  : 'text-slate-400 hover:text-slate-100'
              }`}
            >
              Linear
            </button>
          </div>

          {!effectiveDrill && (
            <div className="inline-flex items-center gap-1">
              <button
                type="button"
                onClick={() => setSortByValue((v) => !v)}
                className="rounded-full bg-white/[0.045] px-3 py-1.5 font-mono text-[10px] text-slate-300 backdrop-blur-md transition-colors hover:bg-white/[0.1] hover:text-white whitespace-nowrap shrink-0"
              >
                {sortByValue ? 'Por volume' : 'A–Z'}
              </button>
              <button
                type="button"
                onClick={() => setHideZeroBars((v) => !v)}
                className="rounded-full bg-white/[0.045] px-3 py-1.5 font-mono text-[10px] text-slate-300 backdrop-blur-md transition-colors hover:bg-white/[0.1] hover:text-white whitespace-nowrap shrink-0"
              >
                {hideZeroBars ? 'Ativas' : 'Todas'}
              </button>
            </div>
          )}

          <div className="hidden md:inline-flex items-center gap-0.5 rounded-full bg-white/[0.045] p-1 backdrop-blur-md">
            <button
              type="button"
              onClick={() => {
                setDepthX(17);
                setDepthY(12);
              }}
              className={`rounded-full px-2.5 py-1 font-mono text-[10px] transition-colors ${
                depthX > 8 ? 'bg-white/15 text-white' : 'text-slate-400 hover:text-white'
              }`}
            >
              3D Dir.
            </button>
            <button
              type="button"
              onClick={() => {
                setDepthX(-17);
                setDepthY(12);
              }}
              className={`rounded-full px-2.5 py-1 font-mono text-[10px] transition-colors ${
                depthX < -8 ? 'bg-white/15 text-white' : 'text-slate-400 hover:text-white'
              }`}
            >
              3D Esq.
            </button>
            <button
              type="button"
              onClick={() => {
                setDepthX(DEFAULT_DEPTH_X);
                setDepthY(DEFAULT_DEPTH_Y);
              }}
              title="Resetar ângulo 3D"
              className="rounded-full p-1.5 text-slate-400 hover:text-white"
            >
              <RotateCcw className="h-3 w-3" />
            </button>
          </div>
        </div>
      </div>

      {/* Subtle Live Legend / Grouped Key */}
      {(activeHoverItem || isGrouped) && (
        <div className="mt-2 flex flex-wrap items-center justify-between gap-2 text-xs">
          {activeHoverItem ? (
            <div className="flex flex-wrap items-center gap-x-4 gap-y-1">
              <span className="font-semibold text-white">{activeHoverItem.label}</span>
              <span className="font-mono text-[11px] text-cyan-300 tabular-nums">
                {headers.colL}:{' '}
                <strong className="text-white">{formatQty(activeHoverItem.totalL)}</strong>
              </span>
              <span className="font-mono text-[11px] text-violet-300 tabular-nums">
                {headers.colM}:{' '}
                <strong className="text-white">{formatQty(activeHoverItem.totalM)}</strong>
              </span>
              <span
                className={`font-mono text-[11px] tabular-nums ${
                  activeHoverItem.diff < -0.0001 ? 'text-red-300' : 'text-emerald-300'
                }`}
              >
                {headers.colN}: <strong>{formatQty(activeHoverItem.diff)}</strong>
              </span>
              <span className="font-mono text-[11px] text-slate-400 tabular-nums">
                {activeHoverItem.sharePct.toLocaleString('pt-BR', {
                  minimumFractionDigits: 1,
                  maximumFractionDigits: 1,
                })}
                %
              </span>
            </div>
          ) : (
            <span />
          )}

          {isGrouped && (
            <div className="flex items-center gap-3 font-mono text-[10.5px] text-slate-300">
              <span className="inline-flex items-center gap-1.5">
                <span className="h-2.5 w-2.5 rounded-xs bg-cyan-400" />
                {headers.colL}
              </span>
              <span className="inline-flex items-center gap-1.5">
                <span className="h-2.5 w-2.5 rounded-xs bg-violet-400" />
                {headers.colM}
              </span>
            </div>
          )}
        </div>
      )}

      {/* Pure Floating Open-Space 3D Stage (ZERO enclosing box, ZERO grid lines) */}
      {items.length === 0 ? (
        <div className="mt-6 flex h-[260px] items-center justify-center text-xs text-slate-500">
          Nenhum volume encontrado para exibir no gráfico 3D.
        </div>
      ) : (
        <div className="relative mt-2 w-full">
          <svg
            ref={svgRef}
            viewBox={`0 0 ${SVG_W} ${SVG_H}`}
            className={`block h-auto w-full select-none overflow-visible ${
              isDragging ? 'cursor-grabbing' : 'cursor-grab'
            }`}
            onPointerDown={handleStagePointerDown}
            onPointerMove={handleStagePointerMove}
            onPointerUp={handleStagePointerUp}
            onPointerLeave={handleStagePointerUp}
          >
            <defs>
              <radialGradient id="open-stage-ambient" cx="50%" cy="76%" r="54%">
                <stop offset="0%" stopColor={accentHex} stopOpacity="0.14" />
                <stop offset="55%" stopColor={accentHex} stopOpacity="0.04" />
                <stop offset="100%" stopColor={accentHex} stopOpacity="0" />
              </radialGradient>
            </defs>

            {/* Ambient Horizon Glow in Open Space */}
            <ellipse
              cx={SVG_W / 2}
              cy={PLOT_BOTTOM + 8}
              rx={PLOT_W * 0.5}
              ry={78}
              fill="url(#open-stage-ambient)"
            />

            {/* Floating 3D Columns */}
            {items.map((item, idx) => {
              const cx = PAD_X + slotWidth * idx + slotWidth / 2;
              const rawVal =
                activeMetric === 'totalL'
                  ? item.totalL
                  : activeMetric === 'totalM'
                    ? item.totalM
                    : item.diff;

              const hPrimary = computeBarHeight(Math.abs(isGrouped ? item.totalL : rawVal));
              const hSecondary = computeBarHeight(Math.abs(item.totalM));
              const tallestH = isGrouped ? Math.max(hPrimary, hSecondary) : hPrimary;

              const isSelected = !effectiveDrill && selectedPhase === item.id;
              const isHovered =
                hoveredBarId === item.id || (!effectiveDrill && hoveredPhase === item.id);
              const isDimmed = Boolean(
                (!effectiveDrill && selectedPhase && !isSelected && !isHovered) ||
                  (hoveredBarId && hoveredBarId !== item.id)
              );

              const barColor =
                activeMetric === 'diff' && item.diff < -0.0001
                  ? '#EF4444'
                  : item.color;

              const displayValue = isGrouped ? item.totalL : rawVal;
              const labelY =
                PLOT_BOTTOM - tallestH - depthY - 14 - (isHovered || isSelected ? 9 : 0);

              return (
                <g
                  key={item.id}
                  className="cursor-pointer"
                  onMouseEnter={(e) => {
                    setHoveredBarId(item.id);
                    if (item.isCategory) onHoverPhase(item.id);
                    const rect = svgRef.current?.getBoundingClientRect();
                    if (rect) {
                      setTooltipPos({
                        xPct: ((e.clientX - rect.left) / rect.width) * 100,
                        yPct: ((e.clientY - rect.top) / rect.height) * 100,
                      });
                    }
                  }}
                  onMouseMove={(e) => {
                    const rect = svgRef.current?.getBoundingClientRect();
                    if (rect) {
                      setTooltipPos({
                        xPct: ((e.clientX - rect.left) / rect.width) * 100,
                        yPct: ((e.clientY - rect.top) / rect.height) * 100,
                      });
                    }
                  }}
                  onMouseLeave={() => {
                    setHoveredBarId(null);
                    setTooltipPos(null);
                    if (item.isCategory) onHoverPhase(null);
                  }}
                  onClick={() => {
                    if (dragRef.current?.moved) return;
                    if (item.isCategory) {
                      const next =
                        selectedPhase === (item.id as GeneralStockCategory)
                          ? null
                          : (item.id as GeneralStockCategory);
                      onSelectPhase(next);
                    } else if (item.categorySummary) {
                      onInspectCategory(item.categorySummary);
                    }
                  }}
                >
                  {/* Invisible Slot Hit Area */}
                  <rect
                    x={cx - slotWidth / 2}
                    y={PLOT_TOP - 24}
                    width={slotWidth}
                    height={PLOT_H + 115}
                    fill="transparent"
                  />

                  {/* Floating Value Callout */}
                  <text
                    x={cx + depthX * 0.45}
                    y={Math.max(20, labelY)}
                    textAnchor="middle"
                    fill={isHovered || isSelected ? '#FFFFFF' : '#CBD5E1'}
                    fontSize={isHovered || isSelected ? '12.5' : '11'}
                    fontWeight="700"
                    fontFamily="var(--font-mono)"
                    style={{
                      opacity: isDimmed ? 0.3 : 1,
                      transition: 'opacity 180ms ease',
                    }}
                  >
                    {formatCompactTick(displayValue)}
                  </text>

                  {/* Floating 3D Prism(s) */}
                  {isGrouped ? (
                    <>
                      {renderFloatingPrism(
                        `${idx}-${item.id}-l`,
                        cx - groupedSubW - groupedGap / 2,
                        groupedSubW,
                        hPrimary,
                        '#22D3EE',
                        isSelected,
                        Boolean(isHovered),
                        isDimmed
                      )}
                      {renderFloatingPrism(
                        `${idx}-${item.id}-m`,
                        cx + groupedGap / 2,
                        groupedSubW,
                        hSecondary,
                        '#A78BFA',
                        isSelected,
                        Boolean(isHovered),
                        isDimmed
                      )}
                    </>
                  ) : (
                    renderFloatingPrism(
                      `${idx}-${item.id}`,
                      cx - singleBarW / 2,
                      singleBarW,
                      hPrimary,
                      barColor,
                      isSelected,
                      Boolean(isHovered),
                      isDimmed
                    )
                  )}

                  {/* Crisp Floating Axis Label */}
                  <text
                    x={cx}
                    y={PLOT_BOTTOM + 40}
                    textAnchor={tiltLabels ? 'end' : 'middle'}
                    transform={
                      tiltLabels ? `rotate(-20 ${cx} ${PLOT_BOTTOM + 40})` : undefined
                    }
                    fill={isSelected ? '#FFFFFF' : isHovered ? '#F8FAFC' : '#94A3B8'}
                    fontSize="11.5"
                    fontWeight={isSelected || isHovered ? '700' : '500'}
                    fontFamily="var(--font-sans)"
                    style={{
                      opacity: isDimmed ? 0.42 : 1,
                      transition: 'opacity 180ms ease',
                    }}
                  >
                    {item.shortLabel}
                  </text>
                </g>
              );
            })}
          </svg>

          {/* Floating Glass HUD Tooltip */}
          {activeHoverItem && tooltipPos && (
            <div
              className="pointer-events-none absolute z-20 hidden w-60 rounded-2xl border border-white/15 bg-[#0C1018]/92 p-3.5 shadow-[0_24px_60px_rgba(0,0,0,0.75)] backdrop-blur-xl sm:block"
              style={{
                left: `${Math.min(74, Math.max(6, tooltipPos.xPct + 2))}%`,
                top: `${Math.min(55, Math.max(4, tooltipPos.yPct - 18))}%`,
              }}
            >
              <div className="flex items-center justify-between gap-2 pb-2">
                <span className="truncate text-xs font-bold text-white">
                  {activeHoverItem.label}
                </span>
                <span className="font-mono text-[10.5px] text-slate-400 tabular-nums shrink-0">
                  {activeHoverItem.sharePct.toLocaleString('pt-BR', {
                    minimumFractionDigits: 1,
                    maximumFractionDigits: 1,
                  })}
                  %
                </span>
              </div>

              <div className="space-y-1.5 font-mono text-[11px] tabular-nums">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-cyan-300">{headers.colL}</span>
                  <span className="font-bold text-white">{formatQty(activeHoverItem.totalL)}</span>
                </div>
                <div className="flex items-center justify-between gap-2">
                  <span className="text-violet-300">{headers.colM}</span>
                  <span className="font-semibold text-slate-200">
                    {formatQty(activeHoverItem.totalM)}
                  </span>
                </div>
                <div className="flex items-center justify-between gap-2 pt-1">
                  <span className="text-emerald-300">{headers.colN}</span>
                  <span
                    className={`font-bold ${
                      activeHoverItem.diff < -0.0001 ? 'text-red-300' : 'text-emerald-300'
                    }`}
                  >
                    {formatQty(activeHoverItem.diff)}
                  </span>
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* Quiet Floating Action Strip when a FASE is selected */}
      {selectedCategoryObj && (
        <div className="mt-2 flex flex-wrap items-center justify-between gap-2 pt-1 text-xs">
          <div className="flex items-center gap-2 text-slate-300">
            <span>
              Posição ativa:{' '}
              <strong className="text-white">{selectedCategoryObj.category}</strong>
            </span>
            <span aria-hidden="true" className="text-slate-600">
              ·
            </span>
            <span className="font-mono text-[11px] text-slate-400 tabular-nums">
              {selectedCategoryObj.variations.length} variações
            </span>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => onInspectCategory(selectedCategoryObj)}
              className="inline-flex items-center gap-1.5 rounded-full bg-white/[0.08] px-3.5 py-1 text-[11px] font-medium text-slate-100 transition-colors hover:bg-white/[0.15] whitespace-nowrap shrink-0"
            >
              <Eye className="h-3 w-3" />
              Detalhar ({formatPtBrNumber(selectedCategoryObj?.rowCount ?? 0)} linhas)
            </button>
            <button
              type="button"
              onClick={() => {
                setDrillToVariations(false);
                onSelectPhase(null);
              }}
              className="inline-flex items-center gap-1 rounded-full px-3 py-1 text-[11px] font-medium text-slate-400 transition-colors hover:bg-white/[0.07] hover:text-white whitespace-nowrap shrink-0"
            >
              Mostrar todas
            </button>
          </div>
        </div>
      )}
    </div>
  );
};

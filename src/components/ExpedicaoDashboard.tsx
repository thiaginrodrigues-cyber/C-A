import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  Barcode,
  Box,
  Calendar,
  ChevronDown,
  ChevronRight,
  Download,
  History,
  Layers,
  Package,
  Search,
  Truck,
  Upload,
  X,
} from 'lucide-react';
import type { ExpedicaoGroupTotals, SavedSnapshot } from '../types/warehouse';
import { formatPtBrNumber } from '../utils/excelParser';
import {
  buildExpedicaoAnalytics,
  exportExpedicaoToExcel,
  getExpedicaoSummaryFromSnapshot,
  type ExpedicaoOlpnSummaryItem,
  type ExpedicaoOrderGroup,
  type ExpedicaoPltNode,
} from '../utils/expedicaoEngine';
import { formatIsoDatePtBr, getSnapshotReportDateKey } from '../utils/snapshotStorage';

interface ExpedicaoDashboardProps {
  activeSnapshot: SavedSnapshot | null;
  snapshots: SavedSnapshot[];
  section: 'overview' | 'comparativo' | 'recovered';
  onChangeSection?: (section: 'overview' | 'comparativo' | 'recovered') => void;
  readOnly?: boolean;
  onRequestUpload?: () => void;
  onSelectSnapshot?: (snapshotId: string) => void;
}

type ExplorerViewMode = 'plt' | 'olpn' | 'sku';

const INITIAL_COLUMN_LIMIT = 40;
const INITIAL_SKU_LIMIT = 60;

function formatPct(value: number): string {
  if (!Number.isFinite(value) || value <= 0) return '0,0%';
  return `${value.toLocaleString('pt-BR', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  })}%`;
}

function computeTotalsFromPlts(plts: ExpedicaoPltNode[]): ExpedicaoGroupTotals {
  let totalPecas = 0;
  let totalRows = 0;
  let uniquePlts = 0;
  const olpnSet = new Set<string>();
  const skuSet = new Set<string>();

  for (const p of plts) {
    totalPecas += p.totalPecas;
    totalRows += p.rowCount;
    if (!p.isUnassigned) uniquePlts += 1;
    for (const o of p.olpns) {
      if (!o.isUnassigned) olpnSet.add(o.olpn);
      for (const s of o.skus) {
        if (!s.isUnassigned) skuSet.add(s.sku);
      }
    }
  }

  return {
    totalPecas,
    uniqueOlpns: olpnSet.size,
    uniqueSkus: skuSet.size,
    uniquePlts,
    totalRows,
  };
}

function computeTotalsFromOlpns(olpns: ExpedicaoOlpnSummaryItem[]): ExpedicaoGroupTotals {
  let totalPecas = 0;
  let totalRows = 0;
  let uniqueOlpns = 0;
  const pltSet = new Set<string>();
  const skuSet = new Set<string>();

  for (const o of olpns) {
    totalPecas += o.totalPecas;
    totalRows += o.rowCount;
    if (!o.isUnassigned) uniqueOlpns += 1;
    for (const p of o.plts) pltSet.add(p);
    for (const s of o.skus) {
      if (!s.isUnassigned) skuSet.add(s.sku);
    }
  }

  return {
    totalPecas,
    uniqueOlpns,
    uniqueSkus: skuSet.size,
    uniquePlts: pltSet.size,
    totalRows,
  };
}

export const ExpedicaoDashboard: React.FC<ExpedicaoDashboardProps> = ({
  activeSnapshot,
  snapshots,
  section,
  onChangeSection,
  readOnly = false,
  onRequestUpload,
  onSelectSnapshot,
}) => {
  const [viewMode, setViewMode] = useState<ExplorerViewMode>('plt');
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedOnda, setSelectedOnda] = useState<string>('ALL');
  const [selectedTipoOrdem, setSelectedTipoOrdem] = useState<string>('ALL');
  const [selectedDate, setSelectedDate] = useState<string>('ALL');
  const [onlyPending, setOnlyPending] = useState<boolean>(false);
  const [expandedPlts, setExpandedPlts] = useState<Record<string, boolean>>({});
  const [expandedOlpns, setExpandedOlpns] = useState<Record<string, boolean>>({});
  const [expandedFlatOlpns, setExpandedFlatOlpns] = useState<Record<string, boolean>>({});
  const [cabideLimit, setCabideLimit] = useState(INITIAL_COLUMN_LIMIT);
  const [b2bLimit, setB2bLimit] = useState(INITIAL_COLUMN_LIMIT);
  const [otherLimit, setOtherLimit] = useState(INITIAL_COLUMN_LIMIT);
  const [skuLimit, setSkuLimit] = useState(INITIAL_SKU_LIMIT);

  const summary = useMemo(
    () => getExpedicaoSummaryFromSnapshot(activeSnapshot),
    [activeSnapshot]
  );

  const reportDateIso = useMemo(() => {
    if (!activeSnapshot) return undefined;
    return getSnapshotReportDateKey(activeSnapshot);
  }, [activeSnapshot]);

  const analytics = useMemo(
    () => (summary ? buildExpedicaoAnalytics(summary, reportDateIso) : null),
    [summary, reportDateIso]
  );

  const reportDateLabel = useMemo(() => {
    if (!reportDateIso) return '';
    return formatIsoDatePtBr(reportDateIso);
  }, [reportDateIso]);

  const normalizedQuery = searchQuery.trim().toLowerCase();
  const hasActiveFilter =
    Boolean(normalizedQuery) ||
    selectedOnda !== 'ALL' ||
    selectedTipoOrdem !== 'ALL' ||
    selectedDate !== 'ALL' ||
    onlyPending;

  const resetLimits = () => {
    setCabideLimit(INITIAL_COLUMN_LIMIT);
    setB2bLimit(INITIAL_COLUMN_LIMIT);
    setOtherLimit(INITIAL_COLUMN_LIMIT);
    setSkuLimit(INITIAL_SKU_LIMIT);
  };

  // Filter PLT -> OLPN -> SKU tree (matches PLT, Onda, Tipo da Ordem, Data, Pendente, OLPN, and SKU)
  const filteredPlts = useMemo(() => {
    if (!analytics) return [];

    const basePlts = analytics.plts.filter((pltNode) => {
      if (onlyPending && !pltNode.isPending) return false;
      if (selectedDate !== 'ALL' && !pltNode.dates.includes(selectedDate)) return false;
      if (selectedOnda !== 'ALL' && !pltNode.ondas.includes(selectedOnda)) return false;
      if (selectedTipoOrdem !== 'ALL' && !pltNode.tiposOrdem.includes(selectedTipoOrdem)) {
        return false;
      }
      return true;
    });

    if (!normalizedQuery) return basePlts;

    const matched: ExpedicaoPltNode[] = [];
    for (const pltNode of basePlts) {
      const pltMatches =
        pltNode.plt.toLowerCase().includes(normalizedQuery) ||
        pltNode.ondaLabel.toLowerCase().includes(normalizedQuery) ||
        pltNode.tipoOrdemLabel.toLowerCase().includes(normalizedQuery) ||
        pltNode.dateLabel.toLowerCase().includes(normalizedQuery);
      if (pltMatches) {
        matched.push(pltNode);
        continue;
      }

      const matchingOlpns = [];
      for (const olpnNode of pltNode.olpns) {
        const olpnMatches = olpnNode.olpn.toLowerCase().includes(normalizedQuery);
        if (olpnMatches) {
          matchingOlpns.push(olpnNode);
          continue;
        }
        const matchingSkus = olpnNode.skus.filter((s) =>
          s.sku.toLowerCase().includes(normalizedQuery)
        );
        if (matchingSkus.length > 0) {
          const skuSum = matchingSkus.reduce((acc, s) => acc + s.qty, 0);
          matchingOlpns.push({
            ...olpnNode,
            skus: matchingSkus,
            uniqueSkus: matchingSkus.filter((s) => !s.isUnassigned).length,
            totalPecas: skuSum,
          });
        }
      }

      if (matchingOlpns.length > 0) {
        const pltSum = matchingOlpns.reduce((acc, o) => acc + o.totalPecas, 0);
        const skuSet = new Set<string>();
        for (const o of matchingOlpns) {
          for (const s of o.skus) {
            if (!s.isUnassigned) skuSet.add(s.sku);
          }
        }
        matched.push({
          ...pltNode,
          olpns: matchingOlpns,
          uniqueOlpns: matchingOlpns.filter((o) => !o.isUnassigned).length,
          uniqueSkus: skuSet.size,
          totalPecas: pltSum,
        });
      }
    }
    return matched;
  }, [analytics, normalizedQuery, selectedOnda, selectedTipoOrdem, selectedDate, onlyPending]);

  const filteredOlpns = useMemo(() => {
    if (!analytics) return [];
    const base = analytics.olpnList.filter((item) => {
      if (onlyPending && !item.isPending) return false;
      if (selectedDate !== 'ALL' && !item.dates.includes(selectedDate)) return false;
      if (selectedOnda !== 'ALL' && !item.ondas.includes(selectedOnda)) return false;
      if (selectedTipoOrdem !== 'ALL' && !item.tiposOrdem.includes(selectedTipoOrdem)) {
        return false;
      }
      return true;
    });
    if (!normalizedQuery) return base;
    return base.filter(
      (item) =>
        item.olpn.toLowerCase().includes(normalizedQuery) ||
        item.plts.some((p) => p.toLowerCase().includes(normalizedQuery)) ||
        item.ondas.some((o) => o.toLowerCase().includes(normalizedQuery)) ||
        item.tiposOrdem.some((t) => t.toLowerCase().includes(normalizedQuery)) ||
        item.dateLabel.toLowerCase().includes(normalizedQuery) ||
        item.skus.some((s) => s.sku.toLowerCase().includes(normalizedQuery))
    );
  }, [analytics, normalizedQuery, selectedOnda, selectedTipoOrdem, selectedDate, onlyPending]);

  const filteredSkus = useMemo(() => {
    if (!analytics) return [];
    if (!normalizedQuery) return analytics.skuList;
    return analytics.skuList.filter(
      (item) =>
        item.sku.toLowerCase().includes(normalizedQuery) ||
        item.plts.some((p) => p.toLowerCase().includes(normalizedQuery)) ||
        item.olpns.some((o) => o.toLowerCase().includes(normalizedQuery))
    );
  }, [analytics, normalizedQuery]);

  // Split PLTs and OLPNs into Cabide vs B2B Transferência (+ Outros if any)
  const splitPlts = useMemo(() => {
    const cabide: ExpedicaoPltNode[] = [];
    const b2b: ExpedicaoPltNode[] = [];
    const outros: ExpedicaoPltNode[] = [];
    for (const p of filteredPlts) {
      if (p.orderGroup === 'cabide') cabide.push(p);
      else if (p.orderGroup === 'b2b_transferencia') b2b.push(p);
      else outros.push(p);
    }
    return { cabide, b2b, outros };
  }, [filteredPlts]);

  const splitOlpns = useMemo(() => {
    const cabide: ExpedicaoOlpnSummaryItem[] = [];
    const b2b: ExpedicaoOlpnSummaryItem[] = [];
    const outros: ExpedicaoOlpnSummaryItem[] = [];
    for (const o of filteredOlpns) {
      if (o.orderGroup === 'cabide') cabide.push(o);
      else if (o.orderGroup === 'b2b_transferencia') b2b.push(o);
      else outros.push(o);
    }
    return { cabide, b2b, outros };
  }, [filteredOlpns]);

  const activeGroupTotals = useMemo(() => {
    if (!analytics) {
      const zero: ExpedicaoGroupTotals = {
        totalPecas: 0,
        uniqueOlpns: 0,
        uniqueSkus: 0,
        uniquePlts: 0,
        totalRows: 0,
      };
      return { cabide: zero, b2b: zero, outros: zero };
    }
    if (!hasActiveFilter) {
      return {
        cabide: analytics.groupTotals.cabide,
        b2b: analytics.groupTotals.b2bTransferencia,
        outros: analytics.groupTotals.outros,
      };
    }
    if (viewMode === 'olpn') {
      return {
        cabide: computeTotalsFromOlpns(splitOlpns.cabide),
        b2b: computeTotalsFromOlpns(splitOlpns.b2b),
        outros: computeTotalsFromOlpns(splitOlpns.outros),
      };
    }
    return {
      cabide: computeTotalsFromPlts(splitPlts.cabide),
      b2b: computeTotalsFromPlts(splitPlts.b2b),
      outros: computeTotalsFromPlts(splitPlts.outros),
    };
  }, [analytics, hasActiveFilter, viewMode, splitPlts, splitOlpns]);

  // History rows for 'recovered' sub-tab
  const historyRows = useMemo(() => {
    return snapshots.map((snap, idx) => {
      const s = getExpedicaoSummaryFromSnapshot(snap);
      const prevSnap = idx > 0 ? snapshots[idx - 1] : null;
      const prevSum = prevSnap ? getExpedicaoSummaryFromSnapshot(prevSnap) : null;
      return {
        id: snap.id,
        label: snap.label,
        fileName: snap.workbook?.fileName || snap.label,
        dateIso: getSnapshotReportDateKey(snap),
        dateLabel: formatIsoDatePtBr(getSnapshotReportDateKey(snap)),
        hasData: Boolean(s),
        totalPecas: s?.totalPecas ?? 0,
        uniqueOlpns: s?.uniqueOlpns ?? 0,
        uniqueSkus: s?.uniqueSkus ?? 0,
        uniquePlts: s?.uniquePlts ?? 0,
        totalRows: s?.totalRows ?? 0,
        deltaPecas: s && prevSum ? s.totalPecas - prevSum.totalPecas : null,
        deltaPlts: s && prevSum ? s.uniquePlts - prevSum.uniquePlts : null,
      };
    });
  }, [snapshots]);

  const togglePlt = (nodeKey: string) => {
    setExpandedPlts((prev) => ({ ...prev, [nodeKey]: !prev[nodeKey] }));
  };

  const toggleOlpn = (key: string) => {
    setExpandedOlpns((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const toggleFlatOlpn = (nodeKey: string) => {
    setExpandedFlatOlpns((prev) => ({ ...prev, [nodeKey]: !prev[nodeKey] }));
  };

  const switchViewMode = (mode: ExplorerViewMode) => {
    setViewMode(mode);
    resetLimits();
    if (section === 'overview' && onChangeSection) {
      onChangeSection('comparativo');
    }
  };

  const toggleOnlyPending = () => {
    if (section === 'overview' && onChangeSection) {
      setOnlyPending(true);
      if (viewMode === 'sku') setViewMode('plt');
      resetLimits();
      onChangeSection('comparativo');
      return;
    }
    setOnlyPending((prev) => !prev);
    if (viewMode === 'sku') setViewMode('plt');
    resetLimits();
  };

  // History & Comparison view
  if (section === 'recovered') {
    return (
      <div className="space-y-6">
        <section className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/75 p-6 backdrop-blur-md">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.06] pb-4">
            <div className="flex items-center gap-2.5">
              <div className="flex h-8 w-8 items-center justify-center rounded-xl border border-[#DFC48F]/30 bg-[#DFC48F]/10 text-[#DFC48F]">
                <History className="h-4 w-4" />
              </div>
              <div>
                <h2 className="font-mono text-xs font-bold tracking-wider text-white">
                  EXPEDIÇÃO · HISTÓRICO DE EXTRAÇÕES
                </h2>
              </div>
            </div>
            <span className="rounded-full border border-white/10 bg-white/[0.04] px-3 py-1 font-mono text-[10.5px] text-slate-300">
              {historyRows.length} {historyRows.length === 1 ? 'extração' : 'extrações'}
            </span>
          </div>

          <div className="mt-4 overflow-x-auto">
            <table className="w-full min-w-[760px] text-left">
              <thead>
                <tr className="border-b border-white/[0.07] font-mono text-[10px] uppercase tracking-wider text-slate-400">
                  <th className="px-3 py-2.5">Data</th>
                  <th className="px-3 py-2.5">Arquivo</th>
                  <th className="px-3 py-2.5 text-right">Peças</th>
                  <th className="px-3 py-2.5 text-right">OLPN</th>
                  <th className="px-3 py-2.5 text-right">SKUs</th>
                  <th className="px-3 py-2.5 text-right">PLT</th>
                  <th className="px-3 py-2.5 text-right">Variação Peças</th>
                  <th className="px-3 py-2.5 text-right">Ação</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-white/[0.05] text-xs">
                {historyRows.map((row) => {
                  const isActive = activeSnapshot?.id === row.id;
                  return (
                    <tr
                      key={row.id}
                      className={`transition-colors ${
                        isActive ? 'bg-[#DFC48F]/[0.06]' : 'hover:bg-white/[0.025]'
                      }`}
                    >
                      <td className="px-3 py-3 font-mono font-semibold text-white whitespace-nowrap">
                        {row.dateLabel}
                      </td>
                      <td
                        className="px-3 py-3 text-slate-300 max-w-[240px] truncate"
                        title={row.fileName}
                      >
                        {row.fileName}
                      </td>
                      <td className="px-3 py-3 text-right font-mono font-bold text-white tabular-nums">
                        {row.hasData ? formatPtBrNumber(row.totalPecas) : '—'}
                      </td>
                      <td className="px-3 py-3 text-right font-mono font-semibold text-cyan-300 tabular-nums">
                        {row.hasData ? formatPtBrNumber(row.uniqueOlpns) : '—'}
                      </td>
                      <td className="px-3 py-3 text-right font-mono font-semibold text-amber-200 tabular-nums">
                        {row.hasData ? formatPtBrNumber(row.uniqueSkus) : '—'}
                      </td>
                      <td className="px-3 py-3 text-right font-mono font-semibold text-emerald-300 tabular-nums">
                        {row.hasData ? formatPtBrNumber(row.uniquePlts) : '—'}
                      </td>
                      <td className="px-3 py-3 text-right font-mono tabular-nums">
                        {row.deltaPecas === null ? (
                          <span className="text-slate-500">Base</span>
                        ) : row.deltaPecas === 0 ? (
                          <span className="text-slate-400">0</span>
                        ) : (
                          <span
                            className={row.deltaPecas > 0 ? 'text-amber-300' : 'text-emerald-300'}
                          >
                            {row.deltaPecas > 0 ? '+' : ''}
                            {formatPtBrNumber(row.deltaPecas)}
                          </span>
                        )}
                      </td>
                      <td className="px-3 py-3 text-right">
                        {onSelectSnapshot && (
                          <button
                            type="button"
                            onClick={() => onSelectSnapshot(row.id)}
                            className="rounded-lg border border-white/10 bg-white/[0.04] px-2.5 py-1 font-mono text-[10px] font-semibold text-slate-200 transition-colors hover:border-[#DFC48F]/40 hover:text-[#F3E1B9]"
                          >
                            {isActive ? 'Selecionada' : 'Abrir'}
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </section>
      </div>
    );
  }

  // Legacy snapshot uploaded before Expedição structure
  if (!summary || !analytics) {
    return (
      <section className="glow-card rounded-2xl border border-amber-500/30 bg-amber-500/[0.06] p-8 text-center backdrop-blur-md">
        <div className="mx-auto flex h-12 w-12 items-center justify-center rounded-xl border border-amber-400/30 bg-amber-500/15 text-amber-300">
          <Truck className="h-6 w-6" />
        </div>
        <h2 className="mt-4 text-base font-bold text-white">
          Reanexe a planilha de EXPEDIÇÃO para ativar a leitura
        </h2>
        {!readOnly && onRequestUpload && (
          <button
            type="button"
            onClick={onRequestUpload}
            className="mt-5 inline-flex items-center gap-2 rounded-full border border-[#DFC48F]/45 bg-[#DFC48F]/15 px-5 py-2 font-mono text-xs font-semibold text-[#F3E1B9] transition-colors hover:bg-[#DFC48F]/25"
          >
            <Upload className="h-3.5 w-3.5" />
            Anexar Planilha de Expedição
          </button>
        )}
      </section>
    );
  }

  const { totals, pending } = analytics;
  const hasPendingAlerts = pending.totalPecas > 0 || pending.uniquePlts > 0;
  const denomPecas = hasActiveFilter
    ? activeGroupTotals.cabide.totalPecas +
      activeGroupTotals.b2b.totalPecas +
      activeGroupTotals.outros.totalPecas
    : totals.totalPecas;

  const renderGroupHeader = (
    title: string,
    groupKey: ExpedicaoOrderGroup,
    groupTotals: ExpedicaoGroupTotals,
    accent: 'gold' | 'sky' | 'slate'
  ) => {
    const share = denomPecas > 0 ? (groupTotals.totalPecas / denomPecas) * 100 : 0;
    const headerBorder =
      accent === 'gold'
        ? 'border-[#DFC48F]/30 bg-[#DFC48F]/[0.06]'
        : accent === 'sky'
          ? 'border-sky-400/30 bg-sky-500/[0.06]'
          : 'border-white/10 bg-white/[0.03]';
    const titleColor =
      accent === 'gold'
        ? 'text-[#F3E1B9]'
        : accent === 'sky'
          ? 'text-sky-200'
          : 'text-slate-200';
    const dotColor =
      accent === 'gold'
        ? 'bg-[#DFC48F]'
        : accent === 'sky'
          ? 'bg-sky-400'
          : 'bg-slate-400';

    return (
      <div className={`rounded-xl border p-4 ${headerBorder}`}>
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <span className={`h-2 w-2 rounded-full ${dotColor}`} />
            <h4 className={`font-mono text-xs font-bold tracking-wider uppercase ${titleColor}`}>
              {title}
            </h4>
            <span className="rounded-md border border-white/10 bg-[#0B0D11]/70 px-2 py-0.5 font-mono text-[10px] font-semibold text-slate-300 tabular-nums">
              {formatPct(share)}
            </span>
          </div>
          <button
            type="button"
            onClick={() =>
              exportExpedicaoToExcel(
                summary,
                activeSnapshot?.label || 'expedicao',
                undefined,
                groupKey,
                { reportDateIso, onlyPending }
              )
            }
            title={`Exportar Excel · ${title}`}
            className="inline-flex items-center gap-1 rounded-lg border border-white/10 bg-[#0B0D11]/75 px-2.5 py-1 font-mono text-[10px] font-semibold text-slate-200 transition-colors hover:border-emerald-400/40 hover:text-emerald-200"
          >
            <Download className="h-3 w-3" />
            Excel
          </button>
        </div>

        <div className="mt-3 grid grid-cols-2 gap-2 sm:grid-cols-4">
          <div className="rounded-lg border border-white/[0.07] bg-[#0B0D11]/85 px-3 py-2">
            <div className="font-mono text-[9.5px] uppercase tracking-wider text-slate-400">
              Peças
            </div>
            <div className="mt-0.5 font-mono text-base font-bold text-white tabular-nums">
              {formatPtBrNumber(groupTotals.totalPecas)}
            </div>
          </div>
          <div className="rounded-lg border border-cyan-500/15 bg-[#0B0D11]/85 px-3 py-2">
            <div className="font-mono text-[9.5px] uppercase tracking-wider text-cyan-300/80">
              OLPN
            </div>
            <div className="mt-0.5 font-mono text-base font-bold text-cyan-100 tabular-nums">
              {formatPtBrNumber(groupTotals.uniqueOlpns)}
            </div>
          </div>
          <div className="rounded-lg border border-amber-500/15 bg-[#0B0D11]/85 px-3 py-2">
            <div className="font-mono text-[9.5px] uppercase tracking-wider text-amber-300/80">
              SKUs
            </div>
            <div className="mt-0.5 font-mono text-base font-bold text-amber-100 tabular-nums">
              {formatPtBrNumber(groupTotals.uniqueSkus)}
            </div>
          </div>
          <div className="rounded-lg border border-emerald-500/15 bg-[#0B0D11]/85 px-3 py-2">
            <div className="font-mono text-[9.5px] uppercase tracking-wider text-emerald-300/80">
              PLT
            </div>
            <div className="mt-0.5 font-mono text-base font-bold text-emerald-100 tabular-nums">
              {formatPtBrNumber(groupTotals.uniquePlts)}
            </div>
          </div>
        </div>
      </div>
    );
  };

  const renderPltCard = (pltNode: ExpedicaoPltNode) => {
    const matchedDirectlyAtPltLevel =
      Boolean(normalizedQuery) &&
      (pltNode.plt.toLowerCase().includes(normalizedQuery) ||
        pltNode.ondaLabel.toLowerCase().includes(normalizedQuery) ||
        pltNode.tipoOrdemLabel.toLowerCase().includes(normalizedQuery) ||
        pltNode.dateLabel.toLowerCase().includes(normalizedQuery));
    const isPltOpen =
      Boolean(expandedPlts[pltNode.nodeKey]) ||
      (Boolean(normalizedQuery) && !matchedDirectlyAtPltLevel);

    return (
      <div
        key={pltNode.nodeKey}
        className={`overflow-hidden rounded-xl border bg-[#0B0D11]/75 transition-colors ${
          pltNode.isPending
            ? 'border-rose-500/35 hover:border-rose-400/55'
            : 'border-white/[0.07] hover:border-white/[0.14]'
        }`}
      >
        {/* Level 1: PLT Row */}
        <div className="flex flex-wrap items-center justify-between gap-2.5 px-3.5 py-2.5">
          <button
            type="button"
            onClick={() => togglePlt(pltNode.nodeKey)}
            className="flex min-w-0 flex-1 items-center gap-2 text-left"
          >
            <span
              className={`flex h-6 w-6 shrink-0 items-center justify-center rounded-md border ${
                pltNode.isPending
                  ? 'border-rose-400/35 bg-rose-500/15 text-rose-300'
                  : 'border-emerald-400/25 bg-emerald-500/10 text-emerald-300'
              }`}
            >
              {isPltOpen ? (
                <ChevronDown className="h-3.5 w-3.5" />
              ) : (
                <ChevronRight className="h-3.5 w-3.5" />
              )}
            </span>
            <div className="min-w-0 flex-1">
              <div className="flex flex-wrap items-center gap-x-2 gap-y-1">
                <span className="font-mono text-[9.5px] font-semibold uppercase tracking-wider text-emerald-400/80">
                  PLT
                </span>
                <span
                  className={`truncate font-mono text-xs font-bold ${
                    pltNode.isUnassigned ? 'text-slate-400 italic' : 'text-white'
                  }`}
                >
                  {pltNode.plt}
                </span>
                {pltNode.ondaLabel && (
                  <span className="inline-flex items-center gap-1 rounded-md border border-[#DFC48F]/30 bg-[#DFC48F]/10 px-1.5 py-0.5 font-mono text-[9.5px] font-semibold text-[#F3E1B9]">
                    <span className="text-[#DFC48F]/75">ONDA</span>
                    <span>{pltNode.ondaLabel}</span>
                  </span>
                )}
                {pltNode.tipoOrdemLabel && (
                  <span className="inline-flex items-center rounded-md border border-sky-400/20 bg-sky-500/10 px-1.5 py-0.5 font-mono text-[9.5px] font-medium text-sky-200">
                    {pltNode.tipoOrdemLabel}
                  </span>
                )}
                {pltNode.dateLabel && (
                  <span
                    className={`inline-flex items-center gap-1 rounded-md border px-1.5 py-0.5 font-mono text-[9.5px] font-semibold ${
                      pltNode.isPending
                        ? 'border-rose-400/40 bg-rose-500/15 text-rose-200'
                        : 'border-white/10 bg-white/[0.04] text-slate-300'
                    }`}
                  >
                    <Calendar className="h-2.5 w-2.5 shrink-0" />
                    <span>{pltNode.dateLabel}</span>
                    {pltNode.daysOld !== null && (
                      <span className={pltNode.isPending ? 'text-rose-300' : 'text-slate-400'}>
                        · {pltNode.daysOld}d
                      </span>
                    )}
                  </span>
                )}
                {pltNode.isPending && (
                  <span className="inline-flex items-center gap-1 rounded-md border border-rose-400/45 bg-rose-500/20 px-1.5 py-0.5 font-mono text-[9px] font-bold uppercase tracking-wider text-rose-200">
                    <AlertTriangle className="h-2.5 w-2.5" />
                    PENDENTE
                  </span>
                )}
              </div>
            </div>
          </button>

          <div className="flex items-center gap-3.5">
            <div className="text-right">
              <div className="font-mono text-[9px] uppercase tracking-wider text-slate-500">
                OLPN
              </div>
              <div className="font-mono text-xs font-semibold text-cyan-300 tabular-nums">
                {formatPtBrNumber(pltNode.uniqueOlpns)}
              </div>
            </div>
            <div className="text-right">
              <div className="font-mono text-[9px] uppercase tracking-wider text-slate-500">
                SKUs
              </div>
              <div className="font-mono text-xs font-semibold text-amber-200 tabular-nums">
                {formatPtBrNumber(pltNode.uniqueSkus)}
              </div>
            </div>
            <div className="min-w-[58px] text-right">
              <div className="font-mono text-[9px] uppercase tracking-wider text-slate-500">
                Peças
              </div>
              <div className="font-mono text-xs font-bold text-white tabular-nums">
                {formatPtBrNumber(pltNode.totalPecas)}
              </div>
            </div>
            <button
              type="button"
              onClick={() =>
                exportExpedicaoToExcel(
                  summary,
                  activeSnapshot?.label || 'expedicao',
                  pltNode.plt,
                  pltNode.orderGroup,
                  { reportDateIso }
                )
              }
              title={`Exportar vínculos do PLT ${pltNode.plt}`}
              className="inline-flex h-7 w-7 items-center justify-center rounded-lg border border-white/10 bg-white/[0.04] text-slate-300 transition-colors hover:border-emerald-400/40 hover:text-emerald-200"
            >
              <Download className="h-3 w-3" />
            </button>
          </div>
        </div>

        {/* Level 2: OLPNs linked to this PLT */}
        {isPltOpen && (
          <div className="border-t border-white/[0.06] bg-[#07090D]/80 px-3 py-2.5 pl-5 sm:pl-8">
            <div className="space-y-1.5 border-l border-emerald-500/25 pl-3">
              {pltNode.olpns.map((olpnNode) => {
                const olpnExpandKey = `${pltNode.nodeKey}::${olpnNode.olpn}`;
                const isOlpnOpen =
                  Boolean(expandedOlpns[olpnExpandKey]) ||
                  Boolean(normalizedQuery && !matchedDirectlyAtPltLevel);
                return (
                  <div
                    key={olpnExpandKey}
                    className="overflow-hidden rounded-lg border border-white/[0.06] bg-[#0E1117]/90"
                  >
                    <button
                      type="button"
                      onClick={() => toggleOlpn(olpnExpandKey)}
                      className="flex w-full flex-wrap items-center justify-between gap-2 px-3 py-2 text-left transition-colors hover:bg-white/[0.03]"
                    >
                      <div className="flex min-w-0 items-center gap-2">
                        {isOlpnOpen ? (
                          <ChevronDown className="h-3.5 w-3.5 shrink-0 text-cyan-300" />
                        ) : (
                          <ChevronRight className="h-3.5 w-3.5 shrink-0 text-cyan-400/75" />
                        )}
                        <span className="font-mono text-[9.5px] font-semibold uppercase tracking-wider text-cyan-400/80">
                          OLPN
                        </span>
                        <span
                          className={`truncate font-mono text-xs font-semibold ${
                            olpnNode.isUnassigned ? 'text-slate-400 italic' : 'text-cyan-100'
                          }`}
                        >
                          {olpnNode.olpn}
                        </span>
                      </div>
                      <div className="flex items-center gap-4">
                        <span className="font-mono text-[11px] text-amber-200 tabular-nums">
                          {formatPtBrNumber(olpnNode.uniqueSkus)}{' '}
                          {olpnNode.uniqueSkus === 1 ? 'SKU' : 'SKUs'}
                        </span>
                        <span className="min-w-[60px] text-right font-mono text-xs font-bold text-white tabular-nums">
                          {formatPtBrNumber(olpnNode.totalPecas)} pç
                        </span>
                      </div>
                    </button>

                    {/* Level 3: SKUs linked to this OLPN */}
                    {isOlpnOpen && (
                      <div className="border-t border-white/[0.05] bg-[#090B10]/90 px-3 py-2 pl-6">
                        <div className="border-l border-cyan-500/25 pl-3">
                          <table className="w-full text-left">
                            <thead>
                              <tr className="font-mono text-[9.5px] uppercase tracking-wider text-slate-500">
                                <th className="py-1 pr-3">SKU</th>
                                <th className="py-1 pl-2 text-right">Peças</th>
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-white/[0.04] font-mono text-[11px]">
                              {olpnNode.skus.map((skuNode) => (
                                <tr key={skuNode.sku} className="hover:bg-white/[0.02]">
                                  <td
                                    className={`py-1.5 pr-3 font-semibold ${
                                      skuNode.isUnassigned
                                        ? 'text-slate-400 italic'
                                        : 'text-amber-100'
                                    }`}
                                  >
                                    {skuNode.sku}
                                  </td>
                                  <td className="py-1.5 pl-2 text-right font-bold text-white tabular-nums">
                                    {formatPtBrNumber(skuNode.qty)}
                                  </td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
        )}
      </div>
    );
  };

  const renderOlpnCard = (item: ExpedicaoOlpnSummaryItem) => {
    const isOpen = Boolean(expandedFlatOlpns[item.nodeKey]);
    return (
      <div
        key={item.nodeKey}
        className={`overflow-hidden rounded-xl border bg-[#0B0D11]/75 ${
          item.isPending ? 'border-rose-500/35' : 'border-white/[0.07]'
        }`}
      >
        <button
          type="button"
          onClick={() => toggleFlatOlpn(item.nodeKey)}
          className="flex w-full flex-wrap items-center justify-between gap-2.5 px-3.5 py-2.5 text-left transition-colors hover:bg-white/[0.025]"
        >
          <div className="flex min-w-0 flex-1 items-center gap-2">
            {isOpen ? (
              <ChevronDown className="h-3.5 w-3.5 shrink-0 text-cyan-300" />
            ) : (
              <ChevronRight className="h-3.5 w-3.5 shrink-0 text-cyan-400/75" />
            )}
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <span className="font-mono text-[9.5px] font-semibold text-cyan-400/80">
                  OLPN
                </span>
                <span
                  className={`truncate font-mono text-xs font-bold ${
                    item.isUnassigned ? 'text-slate-400 italic' : 'text-cyan-100'
                  }`}
                >
                  {item.olpn}
                </span>
                {item.isPending && (
                  <span className="inline-flex items-center gap-1 rounded-md border border-rose-400/45 bg-rose-500/20 px-1.5 py-0.5 font-mono text-[9px] font-bold uppercase text-rose-200">
                    PENDENTE{item.daysOld !== null ? ` · ${item.daysOld}d` : ''}
                  </span>
                )}
              </div>
              <div className="mt-0.5 flex flex-wrap items-center gap-x-2 gap-y-0.5 font-mono text-[10px] text-slate-400">
                <span>
                  PLT:{' '}
                  <span className="text-emerald-300">
                    {item.plts.length > 0 ? item.plts.join(', ') : '(Sem PLT)'}
                  </span>
                </span>
                {item.ondas.length > 0 && (
                  <span>
                    Onda: <span className="text-[#F3E1B9]">{item.ondas.join(', ')}</span>
                  </span>
                )}
                {item.dateLabel && (
                  <span>
                    Data:{' '}
                    <span className={item.isPending ? 'text-rose-200' : 'text-slate-200'}>
                      {item.dateLabel}
                    </span>
                  </span>
                )}
              </div>
            </div>
          </div>

          <div className="flex items-center gap-4">
            <div className="text-right">
              <div className="font-mono text-[9px] uppercase tracking-wider text-slate-500">
                SKUs
              </div>
              <div className="font-mono text-xs font-semibold text-amber-200 tabular-nums">
                {formatPtBrNumber(item.uniqueSkus)}
              </div>
            </div>
            <div className="min-w-[64px] text-right">
              <div className="font-mono text-[9px] uppercase tracking-wider text-slate-500">
                Peças
              </div>
              <div className="font-mono text-xs font-bold text-white tabular-nums">
                {formatPtBrNumber(item.totalPecas)}
              </div>
            </div>
          </div>
        </button>

        {isOpen && (
          <div className="border-t border-white/[0.05] bg-[#07090D]/80 px-5 py-2.5">
            <table className="w-full text-left font-mono text-[11px]">
              <thead>
                <tr className="text-[9.5px] uppercase tracking-wider text-slate-500">
                  <th className="py-1 pr-3">SKU</th>
                  <th className="py-1 pl-2 text-right">Peças</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-white/[0.04]">
                {item.skus.map((s) => (
                  <tr key={s.sku}>
                    <td className="py-1.5 pr-3 font-semibold text-amber-100">{s.sku}</td>
                    <td className="py-1.5 pl-2 text-right font-bold text-white tabular-nums">
                      {formatPtBrNumber(s.qty)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    );
  };

  return (
    <div className="space-y-6">
      {/* 1. Executive Visão Geral — 4 KPI Cards + Alerta Pendentes (> 5 dias) */}
      {section === 'overview' && (
      <section className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/75 p-6 backdrop-blur-md">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.06] pb-4">
          <div className="flex items-center gap-2.5">
            <div className="flex h-9 w-9 items-center justify-center rounded-xl border border-[#DFC48F]/30 bg-[#DFC48F]/10 text-[#DFC48F]">
              <Truck className="h-4.5 w-4.5" />
            </div>
            <h2 className="font-mono text-xs font-bold tracking-wider text-white">
              EXPEDIÇÃO · VISÃO GERAL
            </h2>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {reportDateLabel && (
              <span className="inline-flex items-center rounded-full border border-white/10 bg-white/[0.04] px-3 py-1 font-mono text-[10.5px] font-medium text-slate-300">
                Relatório: {reportDateLabel}
              </span>
            )}
            <button
              type="button"
              onClick={() =>
                exportExpedicaoToExcel(
                  summary,
                  activeSnapshot?.label || 'expedicao',
                  undefined,
                  undefined,
                  { reportDateIso }
                )
              }
              className="inline-flex items-center gap-1.5 rounded-full border border-emerald-400/35 bg-emerald-500/15 px-3.5 py-1 font-mono text-[10.5px] font-semibold text-emerald-200 transition-colors hover:bg-emerald-500/25"
            >
              <Download className="h-3 w-3" />
              Exportar Excel
            </button>
          </div>
        </div>

        <div className="mt-5 grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
          {/* Card 1: Peças / Quantidade */}
          <div className="rounded-xl border border-white/[0.08] bg-[#0B0D11]/80 p-4">
            <div className="flex items-center gap-1.5">
              <Package className="h-3.5 w-3.5 text-slate-300" />
              <span className="font-mono text-[10.5px] font-semibold tracking-wider text-slate-300">
                PEÇAS / QUANTIDADE
              </span>
            </div>
            <div className="mt-3 font-mono text-3xl font-bold tracking-tight text-white tabular-nums">
              {formatPtBrNumber(totals.totalPecas)}
            </div>
          </div>

          {/* Card 2: OLPN / Quantidade */}
          <button
            type="button"
            onClick={() => switchViewMode('olpn')}
            className={`rounded-xl border p-4 text-left transition-all ${
              viewMode === 'olpn'
                ? 'border-cyan-400/55 bg-cyan-500/[0.11] shadow-[0_0_24px_rgba(34,211,238,0.08)]'
                : 'border-cyan-500/20 bg-cyan-500/[0.04] hover:border-cyan-400/40 hover:bg-cyan-500/[0.07]'
            }`}
          >
            <div className="flex items-center gap-1.5">
              <Box className="h-3.5 w-3.5 text-cyan-300" />
              <span className="font-mono text-[10.5px] font-semibold tracking-wider text-cyan-300">
                OLPN / QUANTIDADE
              </span>
            </div>
            <div className="mt-3 font-mono text-3xl font-bold tracking-tight text-cyan-100 tabular-nums">
              {formatPtBrNumber(totals.uniqueOlpns)}
            </div>
          </button>

          {/* Card 3: SKUs / Quantidade */}
          <button
            type="button"
            onClick={() => switchViewMode('sku')}
            className={`rounded-xl border p-4 text-left transition-all ${
              viewMode === 'sku'
                ? 'border-amber-400/55 bg-amber-500/[0.11] shadow-[0_0_24px_rgba(251,191,36,0.08)]'
                : 'border-amber-500/20 bg-amber-500/[0.04] hover:border-amber-400/40 hover:bg-amber-500/[0.07]'
            }`}
          >
            <div className="flex items-center gap-1.5">
              <Barcode className="h-3.5 w-3.5 text-amber-300" />
              <span className="font-mono text-[10.5px] font-semibold tracking-wider text-amber-300">
                SKUs / QUANTIDADE
              </span>
            </div>
            <div className="mt-3 font-mono text-3xl font-bold tracking-tight text-amber-100 tabular-nums">
              {formatPtBrNumber(totals.uniqueSkus)}
            </div>
          </button>

          {/* Card 4: Pallets (PLT) / Quantidade */}
          <button
            type="button"
            onClick={() => switchViewMode('plt')}
            className={`rounded-xl border p-4 text-left transition-all ${
              viewMode === 'plt'
                ? 'border-emerald-400/55 bg-emerald-500/[0.11] shadow-[0_0_24px_rgba(52,211,153,0.08)]'
                : 'border-emerald-500/20 bg-emerald-500/[0.04] hover:border-emerald-400/40 hover:bg-emerald-500/[0.07]'
            }`}
          >
            <div className="flex items-center gap-1.5">
              <Layers className="h-3.5 w-3.5 text-emerald-300" />
              <span className="font-mono text-[10.5px] font-semibold tracking-wider text-emerald-300">
                PALLETS (PLT) / QUANTIDADE
              </span>
            </div>
            <div className="mt-3 font-mono text-3xl font-bold tracking-tight text-emerald-100 tabular-nums">
              {formatPtBrNumber(totals.uniquePlts)}
            </div>
          </button>
        </div>

        {/* Dedicated Alert Card: PENDENTES (> 5 DIAS) */}
        <div
          className={`mt-4 rounded-xl border p-4 transition-all ${
            onlyPending
              ? 'border-rose-400/70 bg-rose-500/[0.14] shadow-[0_0_28px_rgba(244,63,94,0.14)]'
              : hasPendingAlerts
                ? 'border-rose-500/40 bg-rose-500/[0.07]'
                : 'border-emerald-500/30 bg-emerald-500/[0.05]'
          }`}
        >
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2.5">
              <div
                className={`flex h-8 w-8 items-center justify-center rounded-lg border ${
                  hasPendingAlerts
                    ? 'border-rose-400/40 bg-rose-500/20 text-rose-300'
                    : 'border-emerald-400/35 bg-emerald-500/15 text-emerald-300'
                }`}
              >
                <AlertTriangle className="h-4 w-4" />
              </div>
              <span
                className={`font-mono text-xs font-bold tracking-wider uppercase ${
                  hasPendingAlerts ? 'text-rose-200' : 'text-emerald-200'
                }`}
              >
                ALERTA · PENDENTES (&gt; 5 DIAS)
              </span>
              <span className="rounded-md border border-white/10 bg-[#0B0D11]/75 px-2 py-0.5 font-mono text-[10px] text-slate-300">
                Ref: {analytics.referenceDateLabel}
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={toggleOnlyPending}
                className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-1.5 font-mono text-[10.5px] font-semibold transition-colors ${
                  onlyPending
                    ? 'border-rose-300/60 bg-rose-500/30 text-white'
                    : hasPendingAlerts
                      ? 'border-rose-400/40 bg-rose-500/15 text-rose-200 hover:bg-rose-500/25'
                      : 'border-white/10 bg-white/[0.04] text-slate-300 hover:bg-white/[0.08]'
                }`}
              >
                {onlyPending ? 'Exibindo Pendentes (Limpar)' : 'Filtrar Pendentes'}
              </button>
              <button
                type="button"
                onClick={() =>
                  exportExpedicaoToExcel(
                    summary,
                    activeSnapshot?.label || 'expedicao',
                    undefined,
                    undefined,
                    { reportDateIso, onlyPending: true }
                  )
                }
                className="inline-flex items-center gap-1.5 rounded-lg border border-white/10 bg-[#0B0D11]/75 px-3 py-1.5 font-mono text-[10.5px] font-semibold text-slate-200 transition-colors hover:border-rose-400/45 hover:text-rose-200"
              >
                <Download className="h-3 w-3" />
                Excel Pendentes
              </button>
            </div>
          </div>

          <div className="mt-3.5 grid grid-cols-2 gap-2.5 sm:grid-cols-3 lg:grid-cols-6">
            <div className="rounded-lg border border-rose-500/25 bg-[#0B0D11]/85 px-3 py-2.5">
              <div className="font-mono text-[9.5px] uppercase tracking-wider text-rose-300/85">
                Peças Pendentes
              </div>
              <div className="mt-1 font-mono text-xl font-bold text-rose-100 tabular-nums">
                {formatPtBrNumber(pending.totalPecas)}
              </div>
            </div>
            <div className="rounded-lg border border-rose-500/20 bg-[#0B0D11]/85 px-3 py-2.5">
              <div className="font-mono text-[9.5px] uppercase tracking-wider text-emerald-300/85">
                PLT Pendentes
              </div>
              <div className="mt-1 font-mono text-xl font-bold text-white tabular-nums">
                {formatPtBrNumber(pending.uniquePlts)}
              </div>
            </div>
            <div className="rounded-lg border border-white/[0.07] bg-[#0B0D11]/85 px-3 py-2.5">
              <div className="font-mono text-[9.5px] uppercase tracking-wider text-cyan-300/85">
                OLPN Pendentes
              </div>
              <div className="mt-1 font-mono text-xl font-bold text-cyan-100 tabular-nums">
                {formatPtBrNumber(pending.uniqueOlpns)}
              </div>
            </div>
            <div className="rounded-lg border border-white/[0.07] bg-[#0B0D11]/85 px-3 py-2.5">
              <div className="font-mono text-[9.5px] uppercase tracking-wider text-amber-300/85">
                SKUs Pendentes
              </div>
              <div className="mt-1 font-mono text-xl font-bold text-amber-100 tabular-nums">
                {formatPtBrNumber(pending.uniqueSkus)}
              </div>
            </div>
            <div className="rounded-lg border border-[#DFC48F]/25 bg-[#0B0D11]/85 px-3 py-2.5">
              <div className="font-mono text-[9.5px] uppercase tracking-wider text-[#DFC48F]">
                Cabide (&gt; 5d)
              </div>
              <div className="mt-1 font-mono text-lg font-bold text-[#F3E1B9] tabular-nums">
                {formatPtBrNumber(pending.cabidePecas)}{' '}
                <span className="text-[10.5px] font-medium text-slate-400">
                  ({formatPtBrNumber(pending.cabidePlts)} PLT)
                </span>
              </div>
            </div>
            <div className="rounded-lg border border-sky-400/25 bg-[#0B0D11]/85 px-3 py-2.5">
              <div className="font-mono text-[9.5px] uppercase tracking-wider text-sky-300">
                B2B Transf. (&gt; 5d)
              </div>
              <div className="mt-1 font-mono text-lg font-bold text-sky-100 tabular-nums">
                {formatPtBrNumber(pending.b2bPecas)}{' '}
                <span className="text-[10.5px] font-medium text-slate-400">
                  ({formatPtBrNumber(pending.b2bPlts)} PLT)
                </span>
              </div>
            </div>
          </div>
        </div>
      </section>
      )}

      {/* 2. Aba COMPARATIVO — Vínculo Hierárquico CABIDE × B2B TRANSFERÊNCIA (PLT -> OLPN -> SKU) */}
      {section === 'comparativo' && (
      <section className="glow-card rounded-2xl border border-white/[0.08] bg-[#101217]/75 p-6 backdrop-blur-md">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-white/[0.06] pb-4">
          <h3 className="font-mono text-xs font-bold tracking-wider text-white">
            CABIDE × B2B TRANSFERÊNCIA · PLT → OLPN → SKU
          </h3>

          <div className="flex flex-wrap items-center gap-2">
            {/* Mode switcher */}
            <div className="inline-flex items-center rounded-xl border border-white/[0.08] bg-[#0B0D11]/85 p-1">
              <button
                type="button"
                onClick={() => switchViewMode('plt')}
                className={`rounded-lg px-3 py-1.5 font-mono text-[10.5px] font-semibold transition-colors ${
                  viewMode === 'plt'
                    ? 'bg-emerald-500/20 text-emerald-200 border border-emerald-400/35'
                    : 'text-slate-400 hover:text-white border border-transparent'
                }`}
              >
                Por PLT ({formatPtBrNumber(totals.uniquePlts)})
              </button>
              <button
                type="button"
                onClick={() => switchViewMode('olpn')}
                className={`rounded-lg px-3 py-1.5 font-mono text-[10.5px] font-semibold transition-colors ${
                  viewMode === 'olpn'
                    ? 'bg-cyan-500/20 text-cyan-200 border border-cyan-400/35'
                    : 'text-slate-400 hover:text-white border border-transparent'
                }`}
              >
                Por OLPN ({formatPtBrNumber(totals.uniqueOlpns)})
              </button>
              <button
                type="button"
                onClick={() => switchViewMode('sku')}
                className={`rounded-lg px-3 py-1.5 font-mono text-[10.5px] font-semibold transition-colors ${
                  viewMode === 'sku'
                    ? 'bg-amber-500/20 text-amber-200 border border-amber-400/35'
                    : 'text-slate-400 hover:text-white border border-transparent'
                }`}
              >
                Por SKU ({formatPtBrNumber(totals.uniqueSkus)})
              </button>
            </div>

            <button
              type="button"
              onClick={() =>
                void exportExpedicaoToExcel(
                  summary,
                  activeSnapshot?.label || 'expedicao',
                  undefined,
                  undefined,
                  { reportDateIso, onlyPending }
                )
              }
              title="Exportar comparativo Cabide × B2B Transferência em Excel formatado"
              className="inline-flex h-9 items-center gap-1.5 rounded-xl border border-[#DFC48F]/35 bg-[#DFC48F]/12 px-3.5 font-mono text-[10.5px] font-semibold tracking-wider text-[#F3E1B9] transition-colors hover:border-[#DFC48F]/60 hover:bg-[#DFC48F]/20 hover:text-white whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              Exportar Excel
            </button>
          </div>
        </div>

        {(!analytics.hasPltMeta || !analytics.hasRowGroupSplit || !analytics.hasDateData) && (
          <div className="mt-4 flex flex-wrap items-center justify-between gap-2 rounded-xl border border-amber-500/30 bg-amber-500/10 px-4 py-2.5 text-[11px] text-amber-200">
            <span>
              Reanexe a planilha de Expedição para carregar <strong>datas</strong>, ativar o alerta{' '}
              <strong>Pendente (&gt; 5 dias)</strong> e separar por linha <strong>Cabide</strong> e{' '}
              <strong>B2B Transferência</strong>.
            </span>
            {!readOnly && onRequestUpload && (
              <button
                type="button"
                onClick={onRequestUpload}
                className="rounded-lg border border-amber-400/40 bg-amber-500/20 px-2.5 py-1 font-mono text-[10px] font-semibold text-amber-100 hover:bg-amber-500/30"
              >
                Reanexar
              </button>
            )}
          </div>
        )}

        {/* Search, Onda, Tipo, Data, Pending filters & Quick actions */}
        <div className="mt-4 flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-1 flex-wrap items-center gap-2 min-w-[240px]">
            <div className="relative flex-1 min-w-[210px] max-w-sm">
              <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500" />
              <input
                id="expedicao-hierarchy-search"
                name="expedicaoHierarchySearch"
                type="text"
                value={searchQuery}
                onChange={(e) => {
                  setSearchQuery(e.target.value);
                  resetLimits();
                }}
                placeholder="Buscar por PLT, Onda, Data, Tipo, OLPN ou SKU..."
                className="w-full rounded-xl border border-white/[0.08] bg-[#0B0D11]/85 py-2 pl-9 pr-8 font-mono text-xs text-slate-100 placeholder:text-slate-500 focus:border-[#DFC48F]/45 focus:outline-none"
              />
              {searchQuery && (
                <button
                  type="button"
                  onClick={() => setSearchQuery('')}
                  aria-label="Limpar busca"
                  className="absolute right-2.5 top-1/2 -translate-y-1/2 rounded p-0.5 text-slate-400 hover:bg-white/10 hover:text-white"
                >
                  <X className="h-3.5 w-3.5" />
                </button>
              )}
            </div>

            {analytics.availableDates.length > 0 && viewMode !== 'sku' && (
              <select
                id="expedicao-date-filter"
                name="expedicaoDateFilter"
                aria-label="Filtrar por Data"
                value={selectedDate}
                onChange={(e) => {
                  setSelectedDate(e.target.value);
                  resetLimits();
                }}
                className="rounded-xl border border-white/[0.08] bg-[#0B0D11]/85 px-3 py-2 font-mono text-[11px] text-slate-200 focus:border-rose-400/45 focus:outline-none"
              >
                <option value="ALL" className="bg-[#0B0D11] text-slate-200">
                  Data: Todas ({analytics.availableDates.length})
                </option>
                {analytics.availableDates.map((d) => (
                  <option key={d.iso} value={d.iso} className="bg-[#0B0D11] text-slate-100">
                    {d.label}
                    {d.daysOld !== null ? ` (${d.daysOld}d${d.isPending ? ' · PENDENTE' : ''})` : ''}
                  </option>
                ))}
              </select>
            )}

            {analytics.availableOndas.length > 0 && viewMode !== 'sku' && (
              <select
                id="expedicao-onda-filter"
                name="expedicaoOndaFilter"
                aria-label="Filtrar por Onda"
                value={selectedOnda}
                onChange={(e) => {
                  setSelectedOnda(e.target.value);
                  resetLimits();
                }}
                className="rounded-xl border border-white/[0.08] bg-[#0B0D11]/85 px-3 py-2 font-mono text-[11px] text-[#F3E1B9] focus:border-[#DFC48F]/45 focus:outline-none"
              >
                <option value="ALL" className="bg-[#0B0D11] text-slate-200">
                  Onda: Todas ({analytics.availableOndas.length})
                </option>
                {analytics.availableOndas.map((onda) => (
                  <option key={onda} value={onda} className="bg-[#0B0D11] text-slate-100">
                    Onda: {onda}
                  </option>
                ))}
              </select>
            )}

            {analytics.availableTiposOrdem.length > 0 && viewMode !== 'sku' && (
              <select
                id="expedicao-tipo-ordem-filter"
                name="expedicaoTipoOrdemFilter"
                aria-label="Filtrar por Tipo da Ordem"
                value={selectedTipoOrdem}
                onChange={(e) => {
                  setSelectedTipoOrdem(e.target.value);
                  resetLimits();
                }}
                className="rounded-xl border border-white/[0.08] bg-[#0B0D11]/85 px-3 py-2 font-mono text-[11px] text-sky-200 focus:border-sky-400/45 focus:outline-none"
              >
                <option value="ALL" className="bg-[#0B0D11] text-slate-200">
                  Tipo da Ordem: Todos ({analytics.availableTiposOrdem.length})
                </option>
                {analytics.availableTiposOrdem.map((tipo) => (
                  <option key={tipo} value={tipo} className="bg-[#0B0D11] text-slate-100">
                    {tipo}
                  </option>
                ))}
              </select>
            )}

            {viewMode !== 'sku' && (
              <button
                type="button"
                onClick={toggleOnlyPending}
                className={`inline-flex items-center gap-1.5 rounded-xl border px-3 py-2 font-mono text-[11px] font-semibold transition-colors ${
                  onlyPending
                    ? 'border-rose-400/60 bg-rose-500/25 text-rose-100'
                    : 'border-white/[0.08] bg-[#0B0D11]/85 text-rose-300/90 hover:border-rose-400/40'
                }`}
              >
                <AlertTriangle className="h-3 w-3" />
                Pendentes (&gt; 5d)
              </button>
            )}

            {(selectedOnda !== 'ALL' ||
              selectedTipoOrdem !== 'ALL' ||
              selectedDate !== 'ALL' ||
              onlyPending) && (
              <button
                type="button"
                onClick={() => {
                  setSelectedOnda('ALL');
                  setSelectedTipoOrdem('ALL');
                  setSelectedDate('ALL');
                  setOnlyPending(false);
                  resetLimits();
                }}
                className="inline-flex items-center gap-1 rounded-xl border border-white/10 bg-white/[0.04] px-2.5 py-2 font-mono text-[10.5px] text-slate-300 hover:bg-white/[0.08] hover:text-white"
              >
                <X className="h-3 w-3" />
                Limpar
              </button>
            )}
          </div>

          {viewMode === 'plt' && (
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  const next: Record<string, boolean> = {};
                  splitPlts.cabide.slice(0, 15).forEach((p) => {
                    next[p.nodeKey] = true;
                  });
                  splitPlts.b2b.slice(0, 15).forEach((p) => {
                    next[p.nodeKey] = true;
                  });
                  setExpandedPlts(next);
                }}
                className="rounded-lg border border-white/10 bg-white/[0.04] px-2.5 py-1.5 font-mono text-[10px] text-slate-300 transition-colors hover:bg-white/[0.08] hover:text-white"
              >
                Expandir PLTs
              </button>
              <button
                type="button"
                onClick={() => {
                  setExpandedPlts({});
                  setExpandedOlpns({});
                }}
                className="rounded-lg border border-white/10 bg-white/[0.04] px-2.5 py-1.5 font-mono text-[10px] text-slate-300 transition-colors hover:bg-white/[0.08] hover:text-white"
              >
                Recolher
              </button>
            </div>
          )}
        </div>

        {/* VIEW 1: 2 COLUMNS (CABIDE | B2B TRANSFERÊNCIA) BY PLT */}
        {viewMode === 'plt' && (
          <div className="mt-5 space-y-5">
            <div className="grid grid-cols-1 items-start gap-5 xl:grid-cols-2">
              {/* Column 1: CABIDE */}
              <div className="space-y-3 rounded-2xl border border-[#DFC48F]/20 bg-[#0D0F14]/70 p-4">
                {renderGroupHeader('CABIDE', 'cabide', activeGroupTotals.cabide, 'gold')}

                <div className="space-y-2">
                  {splitPlts.cabide.length === 0 ? (
                    <div className="rounded-xl border border-white/[0.06] bg-[#0B0D11]/55 py-8 text-center text-xs text-slate-500">
                      Nenhum PLT de Cabide encontrado.
                    </div>
                  ) : (
                    <>
                      {splitPlts.cabide.slice(0, cabideLimit).map(renderPltCard)}
                      {splitPlts.cabide.length > cabideLimit && (
                        <div className="pt-2 text-center">
                          <button
                            type="button"
                            onClick={() => setCabideLimit((prev) => prev + 50)}
                            className="rounded-full border border-[#DFC48F]/30 bg-[#DFC48F]/10 px-4 py-1.5 font-mono text-[10.5px] font-semibold text-[#F3E1B9] transition-colors hover:bg-[#DFC48F]/20"
                          >
                            Mostrar mais ({formatPtBrNumber(splitPlts.cabide.length - cabideLimit)}{' '}
                            restantes)
                          </button>
                        </div>
                      )}
                    </>
                  )}
                </div>
              </div>

              {/* Column 2: B2B TRANSFERÊNCIA */}
              <div className="space-y-3 rounded-2xl border border-sky-400/20 bg-[#0D0F14]/70 p-4">
                {renderGroupHeader(
                  'B2B TRANSFERÊNCIA',
                  'b2b_transferencia',
                  activeGroupTotals.b2b,
                  'sky'
                )}

                <div className="space-y-2">
                  {splitPlts.b2b.length === 0 ? (
                    <div className="rounded-xl border border-white/[0.06] bg-[#0B0D11]/55 py-8 text-center text-xs text-slate-500">
                      Nenhum PLT de B2B Transferência encontrado.
                    </div>
                  ) : (
                    <>
                      {splitPlts.b2b.slice(0, b2bLimit).map(renderPltCard)}
                      {splitPlts.b2b.length > b2bLimit && (
                        <div className="pt-2 text-center">
                          <button
                            type="button"
                            onClick={() => setB2bLimit((prev) => prev + 50)}
                            className="rounded-full border border-sky-400/30 bg-sky-500/10 px-4 py-1.5 font-mono text-[10.5px] font-semibold text-sky-200 transition-colors hover:bg-sky-500/20"
                          >
                            Mostrar mais ({formatPtBrNumber(splitPlts.b2b.length - b2bLimit)}{' '}
                            restantes)
                          </button>
                        </div>
                      )}
                    </>
                  )}
                </div>
              </div>
            </div>

            {splitPlts.outros.length > 0 && (
              <div className="space-y-3 rounded-2xl border border-white/[0.08] bg-[#0D0F14]/70 p-4">
                {renderGroupHeader('OUTROS TIPOS', 'outros', activeGroupTotals.outros, 'slate')}
                <div className="space-y-2">
                  {splitPlts.outros.slice(0, otherLimit).map(renderPltCard)}
                  {splitPlts.outros.length > otherLimit && (
                    <div className="pt-2 text-center">
                      <button
                        type="button"
                        onClick={() => setOtherLimit((prev) => prev + 50)}
                        className="rounded-full border border-white/10 bg-white/[0.04] px-4 py-1.5 font-mono text-[10.5px] font-semibold text-slate-200 transition-colors hover:bg-white/[0.08]"
                      >
                        Mostrar mais ({formatPtBrNumber(splitPlts.outros.length - otherLimit)}{' '}
                        restantes)
                      </button>
                    </div>
                  )}
                </div>
              </div>
            )}
          </div>
        )}

        {/* VIEW 2: 2 COLUMNS (CABIDE | B2B TRANSFERÊNCIA) BY OLPN */}
        {viewMode === 'olpn' && (
          <div className="mt-5 space-y-5">
            <div className="grid grid-cols-1 items-start gap-5 xl:grid-cols-2">
              <div className="space-y-3 rounded-2xl border border-[#DFC48F]/20 bg-[#0D0F14]/70 p-4">
                {renderGroupHeader('CABIDE', 'cabide', activeGroupTotals.cabide, 'gold')}
                <div className="space-y-2">
                  {splitOlpns.cabide.length === 0 ? (
                    <div className="rounded-xl border border-white/[0.06] bg-[#0B0D11]/55 py-8 text-center text-xs text-slate-500">
                      Nenhuma OLPN de Cabide encontrada.
                    </div>
                  ) : (
                    <>
                      {splitOlpns.cabide.slice(0, cabideLimit).map(renderOlpnCard)}
                      {splitOlpns.cabide.length > cabideLimit && (
                        <div className="pt-2 text-center">
                          <button
                            type="button"
                            onClick={() => setCabideLimit((prev) => prev + 50)}
                            className="rounded-full border border-[#DFC48F]/30 bg-[#DFC48F]/10 px-4 py-1.5 font-mono text-[10.5px] font-semibold text-[#F3E1B9] transition-colors hover:bg-[#DFC48F]/20"
                          >
                            Mostrar mais ({formatPtBrNumber(splitOlpns.cabide.length - cabideLimit)}{' '}
                            restantes)
                          </button>
                        </div>
                      )}
                    </>
                  )}
                </div>
              </div>

              <div className="space-y-3 rounded-2xl border border-sky-400/20 bg-[#0D0F14]/70 p-4">
                {renderGroupHeader(
                  'B2B TRANSFERÊNCIA',
                  'b2b_transferencia',
                  activeGroupTotals.b2b,
                  'sky'
                )}
                <div className="space-y-2">
                  {splitOlpns.b2b.length === 0 ? (
                    <div className="rounded-xl border border-white/[0.06] bg-[#0B0D11]/55 py-8 text-center text-xs text-slate-500">
                      Nenhuma OLPN de B2B Transferência encontrada.
                    </div>
                  ) : (
                    <>
                      {splitOlpns.b2b.slice(0, b2bLimit).map(renderOlpnCard)}
                      {splitOlpns.b2b.length > b2bLimit && (
                        <div className="pt-2 text-center">
                          <button
                            type="button"
                            onClick={() => setB2bLimit((prev) => prev + 50)}
                            className="rounded-full border border-sky-400/30 bg-sky-500/10 px-4 py-1.5 font-mono text-[10.5px] font-semibold text-sky-200 transition-colors hover:bg-sky-500/20"
                          >
                            Mostrar mais ({formatPtBrNumber(splitOlpns.b2b.length - b2bLimit)}{' '}
                            restantes)
                          </button>
                        </div>
                      )}
                    </>
                  )}
                </div>
              </div>
            </div>

            {splitOlpns.outros.length > 0 && (
              <div className="space-y-3 rounded-2xl border border-white/[0.08] bg-[#0D0F14]/70 p-4">
                {renderGroupHeader('OUTROS TIPOS', 'outros', activeGroupTotals.outros, 'slate')}
                <div className="space-y-2">
                  {splitOlpns.outros.slice(0, otherLimit).map(renderOlpnCard)}
                  {splitOlpns.outros.length > otherLimit && (
                    <div className="pt-2 text-center">
                      <button
                        type="button"
                        onClick={() => setOtherLimit((prev) => prev + 50)}
                        className="rounded-full border border-white/10 bg-white/[0.04] px-4 py-1.5 font-mono text-[10.5px] font-semibold text-slate-200 transition-colors hover:bg-white/[0.08]"
                      >
                        Mostrar mais ({formatPtBrNumber(splitOlpns.outros.length - otherLimit)}{' '}
                        restantes)
                      </button>
                    </div>
                  )}
                </div>
              </div>
            )}
          </div>
        )}

        {/* VIEW 3: BY UNIQUE SKU */}
        {viewMode === 'sku' && (
          <div className="mt-4 space-y-4">
            <div className="overflow-x-auto rounded-xl border border-white/[0.07] bg-[#0B0D11]/75">
              {filteredSkus.length === 0 ? (
                <div className="py-10 text-center text-xs text-slate-400">
                  Nenhum SKU encontrado para &quot;{searchQuery}&quot;.
                </div>
              ) : (
                <table className="w-full min-w-[720px] text-left">
                  <thead>
                    <tr className="border-b border-white/[0.07] font-mono text-[10px] uppercase tracking-wider text-slate-400">
                      <th className="px-4 py-3">SKU</th>
                      <th className="px-3 py-3 text-right">PLTs</th>
                      <th className="px-3 py-3 text-right">OLPNs</th>
                      <th className="px-3 py-3">Pallets vinculados</th>
                      <th className="px-3 py-3 text-right text-[#F3E1B9]">Cabide</th>
                      <th className="px-3 py-3 text-right text-sky-200">B2B Transf.</th>
                      <th className="px-4 py-3 text-right">Peças</th>
                      <th className="px-4 py-3 text-right">% Total</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-white/[0.05] text-xs">
                    {filteredSkus.slice(0, skuLimit).map((item) => (
                      <tr key={item.sku} className="hover:bg-white/[0.025]">
                        <td
                          className={`px-4 py-2.5 font-mono font-bold ${
                            item.isUnassigned ? 'text-slate-400 italic' : 'text-amber-100'
                          }`}
                        >
                          {item.sku}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono font-semibold text-emerald-300 tabular-nums">
                          {formatPtBrNumber(item.uniquePlts)}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono font-semibold text-cyan-300 tabular-nums">
                          {formatPtBrNumber(item.uniqueOlpns)}
                        </td>
                        <td
                          className="px-3 py-2.5 font-mono text-[11px] text-slate-400 max-w-[240px] truncate"
                          title={item.plts.join(', ')}
                        >
                          {item.plts.length > 0
                            ? item.plts.slice(0, 4).join(', ') +
                              (item.plts.length > 4 ? ` +${item.plts.length - 4}` : '')
                            : '(Sem PLT)'}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono font-semibold text-[#F3E1B9] tabular-nums">
                          {item.cabidePecas > 0 ? formatPtBrNumber(item.cabidePecas) : '—'}
                        </td>
                        <td className="px-3 py-2.5 text-right font-mono font-semibold text-sky-200 tabular-nums">
                          {item.b2bPecas > 0 ? formatPtBrNumber(item.b2bPecas) : '—'}
                        </td>
                        <td className="px-4 py-2.5 text-right font-mono font-bold text-white tabular-nums">
                          {formatPtBrNumber(item.totalPecas)}
                        </td>
                        <td className="px-4 py-2.5 text-right font-mono text-[11px] text-slate-400 tabular-nums">
                          {formatPct(item.sharePecas)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>

            {filteredSkus.length > skuLimit && (
              <div className="flex justify-center">
                <button
                  type="button"
                  onClick={() => setSkuLimit((prev) => prev + 80)}
                  className="rounded-full border border-white/10 bg-white/[0.04] px-5 py-2 font-mono text-[11px] font-semibold text-slate-200 transition-colors hover:border-[#DFC48F]/40 hover:bg-white/[0.08] hover:text-white"
                >
                  Mostrar mais ({formatPtBrNumber(filteredSkus.length - skuLimit)} restantes)
                </button>
              </div>
            )}
          </div>
        )}
      </section>
      )}
    </div>
  );
};
